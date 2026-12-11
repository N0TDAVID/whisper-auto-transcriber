"""
minutes.py - local meeting-minutes app on top of the WhisperX service.

  python minutes.py serve            web UI + live mode + background indexer (http://127.0.0.1:8765)
  python minutes.py ingest           one pass: index new transcripts and summarize them
  python minutes.py ask "question"   search past transcripts and answer with Claude

Transcription of files is done by whisper-service.ps1 (WhisperX + diarization).
This app indexes its output into SQLite FTS5, summarizes with the Claude Code CLI
(`claude -p`, authenticated with your Claude subscription), and runs a live mode
that transcribes in near real time and answers questions from past transcripts.

Run it as your own Windows user (not as a service), because `claude login`
credentials are stored per user.
"""
import argparse
import asyncio
import datetime as dt
import glob
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import wave
from pathlib import Path

# =============================
# Configuration (environment variables override defaults)
# =============================
ROOT = Path(os.environ.get("WHISPER_ROOT", r"C:\whisper"))
WATCH_DIR = ROOT / "watch"
TRANSCRIPT_DIR = ROOT / "transcripts"
COMPLETED_DIR = ROOT / "completed"
LIVE_DIR = ROOT / "live"
DB_PATH = ROOT / "minutes.db"
WEB_DIR = Path(__file__).resolve().parent / "web"

LANGUAGE = os.environ.get("WHISPER_LANGUAGE", "en")
CLAUDE_BIN = os.environ.get("CLAUDE_BIN", "claude")
SUMMARY_MODEL = os.environ.get("MINUTES_SUMMARY_MODEL", "sonnet")
ANSWER_MODEL = os.environ.get("MINUTES_ANSWER_MODEL", "haiku")
LIVE_MODEL = os.environ.get("MINUTES_LIVE_MODEL", "small")
LIVE_DEVICE = os.environ.get("MINUTES_LIVE_DEVICE", "cuda")
LIVE_COMPUTE = os.environ.get("MINUTES_LIVE_COMPUTE", "float16")
SCAN_INTERVAL = 10  # seconds between transcript folder scans
MIN_LIVE_SECONDS = 10  # shorter live sessions are discarded instead of queued for WhisperX

AUDIO_EXTS = {".m4a", ".wav", ".mp3", ".flac", ".aac", ".ogg", ".wma", ".m4b", ".webm"}
SAMPLE_RATE = 16000

TEMPLATES = {
    "meeting": "This is a business meeting. Focus on decisions, owners, deadlines and unresolved issues.",
    "call": "This is a 1:1 or phone call. Focus on what each side asked for, commitments and follow-ups.",
    "interview": "This is an interview. Focus on the questions asked, the candidate's or guest's answers, and notable claims.",
    "lecture": "This is a lecture or presentation. Focus on concepts taught, definitions, examples and anything flagged as important.",
    "memo": "This is a personal voice memo. Focus on ideas, to-dos and reminders.",
}

SUMMARY_SCHEMA = """Return ONLY a JSON object (no markdown fences, no prose) with exactly this shape:
{
  "title": "short descriptive title, max 8 words",
  "summary": "1-3 short paragraphs",
  "key_points": ["..."],
  "decisions": ["..."],
  "action_items": [{"task": "...", "owner": "name or null", "due": "date/time as stated or null"}],
  "open_questions": ["..."],
  "speakers": {"SPEAKER_00": "real name if it can be inferred from the conversation, else null"}
}
Use empty lists when nothing applies. Do not invent facts that are not in the transcript."""


# =============================
# Windows CUDA DLL paths (same fix the service applies for whisperx.exe)
# =============================
def _add_cuda_dll_dirs():
    if os.name != "nt":
        return
    import site
    for sp in site.getsitepackages():
        for sub in ("cudnn", "cublas", "cuda_nvrtc"):
            p = Path(sp) / "nvidia" / sub / "bin"
            if p.is_dir():
                os.add_dll_directory(str(p))
                os.environ["PATH"] = str(p) + os.pathsep + os.environ["PATH"]


# =============================
# Database
# =============================
SCHEMA = """
CREATE TABLE IF NOT EXISTS meetings(
  id INTEGER PRIMARY KEY,
  base TEXT UNIQUE,
  title TEXT,
  recorded TEXT,
  duration REAL,
  template TEXT DEFAULT 'meeting',
  status TEXT,
  error TEXT,
  summary TEXT
);
CREATE TABLE IF NOT EXISTS segments(
  id INTEGER PRIMARY KEY,
  meeting_id INTEGER,
  start REAL,
  end REAL,
  speaker TEXT,
  text TEXT
);
CREATE INDEX IF NOT EXISTS segments_meeting ON segments(meeting_id, start);
CREATE VIRTUAL TABLE IF NOT EXISTS docs USING fts5(
  text, kind UNINDEXED, meeting_id UNINDEXED, ref UNINDEXED,
  tokenize='porter unicode61'
);
"""


def db():
    con = sqlite3.connect(DB_PATH, timeout=30)
    con.row_factory = sqlite3.Row
    return con


def init_db():
    ROOT.mkdir(parents=True, exist_ok=True)
    with db() as con:
        con.execute("PRAGMA journal_mode=WAL")
        con.executescript(SCHEMA)


def fmt_ts(seconds):
    seconds = int(seconds or 0)
    return f"{seconds // 3600:02d}:{seconds % 3600 // 60:02d}:{seconds % 60:02d}"


# =============================
# Claude (via Claude Code CLI, uses the logged-in subscription)
# =============================
_CLAUDE_CWD = Path(tempfile.gettempdir()) / "minutes-claude"


def ask_claude(prompt, model, timeout=600):
    """Send prompt on stdin to `claude -p` and return the text result.

    The prompt goes through stdin so no transcript text is ever parsed by cmd.exe.
    ANTHROPIC_API_KEY is removed so the CLI uses the subscription login instead of API billing.
    The CLI runs in an empty directory so it does not pick up any project files.
    """
    exe = shutil.which(CLAUDE_BIN)
    if not exe:
        raise RuntimeError(f"'{CLAUDE_BIN}' not found in PATH. Install Claude Code and run 'claude login'.")
    _CLAUDE_CWD.mkdir(exist_ok=True)
    env = dict(os.environ)
    env.pop("ANTHROPIC_API_KEY", None)
    r = subprocess.run(
        [exe, "-p", "--output-format", "json", "--model", model],
        input=prompt, capture_output=True, text=True, encoding="utf-8", errors="replace",
        timeout=timeout, cwd=_CLAUDE_CWD, env=env,
    )
    if r.returncode != 0:
        raise RuntimeError((r.stderr or r.stdout or f"claude exited {r.returncode}").strip()[:2000])
    out = json.loads(r.stdout)
    if out.get("is_error"):
        raise RuntimeError(str(out.get("result"))[:2000])
    return (out.get("result") or "").strip()


def parse_json_object(text):
    m = re.search(r"\{.*\}", text, re.S)
    if not m:
        raise ValueError("Claude did not return JSON: " + text[:300])
    return json.loads(m.group(0))


# =============================
# Ingest and summarize
# =============================
def load_segments(base):
    jpath = TRANSCRIPT_DIR / f"{base}.json"
    if jpath.exists():
        data = json.loads(jpath.read_text(encoding="utf-8"))
        return [
            {"start": float(s.get("start") or 0), "end": float(s.get("end") or 0),
             "speaker": s.get("speaker") or "", "text": (s.get("text") or "").strip()}
            for s in data.get("segments", []) if (s.get("text") or "").strip()
        ]
    tpath = TRANSCRIPT_DIR / f"{base}.txt"
    lines = [l.strip() for l in tpath.read_text(encoding="utf-8", errors="replace").splitlines() if l.strip()]
    return [{"start": 0.0, "end": 0.0, "speaker": "", "text": l} for l in lines]


def recorded_time(base, fallback):
    for p in glob.glob(str(COMPLETED_DIR / (glob.escape(base) + ".*"))):
        return dt.datetime.fromtimestamp(os.path.getmtime(p)).isoformat(timespec="minutes")
    return dt.datetime.fromtimestamp(os.path.getmtime(fallback)).isoformat(timespec="minutes")


def ingest(base, source_file):
    segs = load_segments(base)
    duration = max((s["end"] for s in segs), default=0.0)
    with db() as con:
        cur = con.execute(
            "INSERT INTO meetings(base, title, recorded, duration, status) VALUES(?,?,?,?, 'pending')",
            (base, base, recorded_time(base, source_file), duration),
        )
        mid = cur.lastrowid
        for s in segs:
            sid = con.execute(
                "INSERT INTO segments(meeting_id, start, end, speaker, text) VALUES(?,?,?,?,?)",
                (mid, s["start"], s["end"], s["speaker"], s["text"]),
            ).lastrowid
            con.execute("INSERT INTO docs(text, kind, meeting_id, ref) VALUES(?, 'seg', ?, ?)", (s["text"], mid, sid))
    print(f"[ingest] {base}: {len(segs)} segments")
    return mid


def transcript_text(mid, speakers=None):
    speakers = speakers or {}
    with db() as con:
        rows = con.execute("SELECT start, speaker, text FROM segments WHERE meeting_id=? ORDER BY id", (mid,)).fetchall()
    out = []
    for r in rows:
        who = speakers.get(r["speaker"]) or r["speaker"] or "Unknown"
        out.append(f"[{fmt_ts(r['start'])}] {who}: {r['text']}")
    return "\n".join(out)


def summarize(mid, template=None):
    with db() as con:
        m = con.execute("SELECT * FROM meetings WHERE id=?", (mid,)).fetchone()
        template = template or m["template"] or "meeting"
        con.execute("UPDATE meetings SET status='summarizing', template=?, error=NULL WHERE id=?", (template, mid))
    try:
        prompt = (
            "You are writing meeting minutes from a diarized transcript. Speaker labels like SPEAKER_00 come "
            "from automatic diarization.\n" + TEMPLATES.get(template, TEMPLATES["meeting"]) + "\n\n"
            + SUMMARY_SCHEMA + "\n\n<transcript>\n" + transcript_text(mid) + "\n</transcript>"
        )
        summary = parse_json_object(ask_claude(prompt, SUMMARY_MODEL))
        flat = "\n".join(
            [summary.get("title", ""), summary.get("summary", "")]
            + summary.get("key_points", []) + summary.get("decisions", [])
            + [a.get("task", "") if isinstance(a, dict) else str(a) for a in summary.get("action_items", [])]
        )
        with db() as con:
            con.execute(
                "UPDATE meetings SET summary=?, title=?, status='done' WHERE id=?",
                (json.dumps(summary), summary.get("title") or m["base"], mid),
            )
            con.execute("DELETE FROM docs WHERE kind='sum' AND meeting_id=?", (mid,))
            con.execute("INSERT INTO docs(text, kind, meeting_id, ref) VALUES(?, 'sum', ?, ?)", (flat, mid, mid))
        print(f"[summary] {m['base']}: done")
    except Exception as e:
        with db() as con:
            con.execute("UPDATE meetings SET status='error', error=? WHERE id=?", (str(e)[:2000], mid))
        print(f"[summary] {m['base']}: {e}")


def scan_once():
    """Index transcripts that are not in the DB yet, then summarize anything still pending."""
    if not TRANSCRIPT_DIR.exists():
        return
    with db() as con:
        known = {r["base"] for r in con.execute("SELECT base FROM meetings")}
    now = time.time()
    candidates = {}
    for p in TRANSCRIPT_DIR.iterdir():
        if p.suffix not in (".json", ".txt") or p.stem.startswith("temp_") or p.stem in known:
            continue
        candidates.setdefault(p.stem, []).append(p)
    for base, files in candidates.items():
        j = next((f for f in files if f.suffix == ".json"), None)
        if j and now - j.stat().st_mtime > 5:
            ingest(base, j)
        elif not j and now - files[0].stat().st_mtime > 120:
            # txt-only transcript (from before diarization was enabled); the delay avoids
            # racing WhisperX while it is still writing the .json for the same file
            ingest(base, files[0])
    with db() as con:
        pending = [r["id"] for r in con.execute("SELECT id FROM meetings WHERE status='pending'")]
    for mid in pending:
        summarize(mid)


def indexer_loop(stop):
    while not stop.is_set():
        try:
            scan_once()
        except Exception:
            traceback.print_exc()
        stop.wait(SCAN_INTERVAL)


# =============================
# Search and answer
# =============================
STOPWORDS = set("""
a about above after again against all am an and any are as at be because been before being below between both but by
can could did do does doing down during each few for from further had has have having he her here hers herself him
himself his how i if in into is it its itself just let me more most my myself no nor not now of off on once only or
other our ours ourselves out over own same she should so some such than that the their theirs them themselves then
there these they this those through to too under until up very was we were what when where which while who whom why
will with would you your yours yourself yourselves yeah okay ok um uh like know think going get got gonna wanna really
also one two well right sure thing things something anything remember tell said say says mean guys people
""".split())


def fts_query(text):
    words = [w.strip("'") for w in re.findall(r"[A-Za-z0-9']+", text.lower())]
    words = [w for w in dict.fromkeys(words) if len(w) > 2 and w not in STOPWORDS][:12]
    return " OR ".join(f'"{w}"' for w in words), len(words)


def search(text, limit=8, exclude_base=None):
    q, n = fts_query(text)
    if not n:
        return []
    with db() as con:
        rows = con.execute(
            """SELECT docs.kind, docs.meeting_id, docs.ref, bm25(docs) AS score,
                      snippet(docs, 0, '[', ']', '...', 20) AS snip, m.title, m.recorded, m.base, m.summary
               FROM docs JOIN meetings m ON m.id = docs.meeting_id
               WHERE docs MATCH ? ORDER BY score LIMIT ?""",
            (q, limit * 2),
        ).fetchall()
        hits = []
        for r in rows:
            if exclude_base and r["base"] == exclude_base:
                continue
            speakers = (json.loads(r["summary"]) if r["summary"] else {}).get("speakers") or {}
            hit = {"kind": r["kind"], "meeting_id": r["meeting_id"], "title": r["title"],
                   "recorded": r["recorded"], "snippet": r["snip"], "score": r["score"]}
            if r["kind"] == "seg":
                s = con.execute("SELECT start, speaker FROM segments WHERE id=?", (r["ref"],)).fetchone()
                hit["segment_id"] = r["ref"]
                hit["start"] = s["start"]
                hit["speaker"] = speakers.get(s["speaker"]) or s["speaker"]
            hits.append(hit)
            if len(hits) >= limit:
                break
    return hits


def hit_context(hits):
    """Expand each hit into a readable excerpt: +-3 segments around a segment hit, or the summary."""
    blocks = []
    with db() as con:
        for h in hits:
            m = con.execute("SELECT title, recorded, summary FROM meetings WHERE id=?", (h["meeting_id"],)).fetchone()
            summary = json.loads(m["summary"]) if m["summary"] else {}
            head = f'Meeting "{m["title"]}" ({m["recorded"]})'
            if h["kind"] == "sum":
                blocks.append(f"{head} - summary:\n{summary.get('summary', '')}")
                continue
            speakers = summary.get("speakers") or {}
            rows = con.execute(
                "SELECT start, speaker, text FROM segments WHERE meeting_id=? AND id BETWEEN ? AND ? ORDER BY id",
                (h["meeting_id"], h["segment_id"] - 3, h["segment_id"] + 3),
            ).fetchall()
            lines = [f"[{fmt_ts(r['start'])}] {speakers.get(r['speaker']) or r['speaker'] or 'Unknown'}: {r['text']}"
                     for r in rows]
            blocks.append(head + " - excerpt:\n" + "\n".join(lines))
    return "\n\n".join(blocks)


def answer(question, hits, live_context=""):
    if not hits:
        return None
    prompt = (
        "Someone just asked a question. Answer it using ONLY the excerpts from past recordings below. "
        "Cite the meeting title and date for each fact. Be brief (under 80 words), plain text. "
        "If the excerpts do not contain the answer, reply with exactly NO_ANSWER and nothing else.\n\n"
        + (f"<current_conversation>\n{live_context}\n</current_conversation>\n\n" if live_context else "")
        + f"<question>{question}</question>\n\n<past_excerpts>\n{hit_context(hits)}\n</past_excerpts>"
    )
    text = ask_claude(prompt, ANSWER_MODEL, timeout=120)
    return None if text.strip().upper().startswith("NO_ANSWER") else text


QUESTION_RE = re.compile(r"[^.?!]*\?")


def detect_questions(text):
    return [q.strip() for q in QUESTION_RE.findall(text) if len(q.split()) >= 4 and fts_query(q)[1] >= 2]


# =============================
# Live transcription
# =============================
_live_model = None
_gpu_lock = threading.Lock()


def get_live_model():
    global _live_model
    if _live_model is None:
        _add_cuda_dll_dirs()
        from faster_whisper import WhisperModel  # installed as a WhisperX dependency
        print(f"[live] loading {LIVE_MODEL} on {LIVE_DEVICE} ({LIVE_COMPUTE})")
        _live_model = WhisperModel(LIVE_MODEL, device=LIVE_DEVICE, compute_type=LIVE_COMPUTE)
    return _live_model


def transcribe_chunk(pcm, prompt):
    import numpy as np
    audio = np.frombuffer(pcm, np.int16).astype(np.float32) / 32768.0
    with _gpu_lock:
        segs, _ = get_live_model().transcribe(
            audio, language=LANGUAGE or None, beam_size=1, vad_filter=True,
            condition_on_previous_text=False, initial_prompt=prompt or None,
        )
        return [(s.start, s.end, s.text.strip()) for s in segs if s.text.strip()]


class LiveChunker:
    """Buffers 16 kHz mono int16 PCM and cuts it at pauses so each chunk holds whole phrases.

    Cut when there was >= 1 s of speech followed by >= 600 ms of silence, or when the buffer
    reaches 12 s. Pure silence is dropped after 3 s. The speech threshold adapts to the noise floor.
    """
    FRAME = 480  # 30 ms

    def __init__(self):
        self.buf = bytearray()
        self.offset = 0.0  # session time at the start of buf
        self.noise = None
        self.speech_ms = 0
        self.silence_ms = 0

    def feed(self, data):
        import numpy as np
        self.buf += data
        x = np.frombuffer(data[: len(data) // 2 * 2], np.int16).astype(np.float32)
        for i in range(0, len(x) - self.FRAME + 1, self.FRAME):
            rms = float(np.sqrt(np.mean(x[i:i + self.FRAME] ** 2)))
            self.noise = rms if self.noise is None else min(rms, self.noise * 1.002 + 0.1)
            if rms > max(self.noise * 3.0, 150.0):
                self.speech_ms += 30
                self.silence_ms = 0
            else:
                self.silence_ms += 30
        dur = len(self.buf) / (SAMPLE_RATE * 2)
        if (self.speech_ms >= 1000 and self.silence_ms >= 600) or dur >= 12:
            return self.cut()
        if self.speech_ms == 0 and dur >= 3:
            self.offset += dur
            self.buf = bytearray()
        return None

    def cut(self):
        if not self.buf:
            return None
        chunk, offset = bytes(self.buf), self.offset
        self.offset += len(self.buf) / (SAMPLE_RATE * 2)
        self.buf = bytearray()
        self.speech_ms = self.silence_ms = 0
        return chunk, offset


# =============================
# Web app
# =============================
def create_app():
    from fastapi import BackgroundTasks, FastAPI, File, HTTPException, UploadFile, WebSocket, WebSocketDisconnect
    from fastapi.responses import FileResponse

    app = FastAPI(title="Minutes")
    stop = threading.Event()

    @app.on_event("startup")
    def _start():
        init_db()
        threading.Thread(target=indexer_loop, args=(stop,), daemon=True).start()

    @app.on_event("shutdown")
    def _stop():
        stop.set()

    @app.get("/")
    def index():
        return FileResponse(WEB_DIR / "index.html")

    @app.get("/api/meetings")
    def meetings():
        with db() as con:
            rows = con.execute(
                "SELECT id, title, recorded, duration, status FROM meetings ORDER BY recorded DESC"
            ).fetchall()
        queued = sorted(p.name for p in WATCH_DIR.glob("*") if p.suffix.lower() in AUDIO_EXTS) if WATCH_DIR.exists() else []
        return {"meetings": [dict(r) for r in rows], "queued": queued, "templates": list(TEMPLATES)}

    @app.get("/api/meetings/{mid}")
    def meeting(mid: int):
        with db() as con:
            m = con.execute("SELECT * FROM meetings WHERE id=?", (mid,)).fetchone()
            if not m:
                raise HTTPException(404)
            segs = con.execute(
                "SELECT id, start, end, speaker, text FROM segments WHERE meeting_id=? ORDER BY id", (mid,)
            ).fetchall()
        d = dict(m)
        d["summary"] = json.loads(m["summary"]) if m["summary"] else None
        d["segments"] = [dict(s) for s in segs]
        return d

    @app.post("/api/meetings/{mid}/summarize")
    def resummarize(mid: int, body: dict, tasks: BackgroundTasks):
        template = body.get("template") or "meeting"
        if template not in TEMPLATES:
            raise HTTPException(400, "unknown template")
        with db() as con:
            con.execute("UPDATE meetings SET status='summarizing' WHERE id=?", (mid,))
        tasks.add_task(summarize, mid, template)
        return {"ok": True}

    @app.patch("/api/meetings/{mid}")
    def rename(mid: int, body: dict):
        with db() as con:
            con.execute("UPDATE meetings SET title=? WHERE id=?", (str(body.get("title", "")).strip()[:200], mid))
        return {"ok": True}

    @app.get("/api/search")
    def api_search(q: str):
        return {"hits": search(q, limit=20)}

    @app.post("/api/ask")
    async def api_ask(body: dict):
        question = str(body.get("question", "")).strip()
        hits = await asyncio.to_thread(search, question)
        try:
            text = await asyncio.to_thread(answer, question, hits)
        except Exception as e:
            text = f"Claude error: {e}"
        return {"hits": hits, "answer": text}

    @app.post("/api/upload")
    async def upload(file: UploadFile = File(...)):
        name = Path(file.filename or "upload").name
        if Path(name).suffix.lower() not in AUDIO_EXTS:
            raise HTTPException(400, "unsupported audio format")
        LIVE_DIR.mkdir(parents=True, exist_ok=True)
        WATCH_DIR.mkdir(parents=True, exist_ok=True)
        tmp = LIVE_DIR / (name + ".part")
        with open(tmp, "wb") as f:
            while chunk := await file.read(1 << 20):
                f.write(chunk)
        # write outside the watch folder, then move, so the service never sees a partial file
        shutil.move(str(tmp), str(WATCH_DIR / name))
        return {"queued": name}

    @app.websocket("/ws/live")
    async def live(ws: WebSocket):
        await ws.accept()
        send_lock = asyncio.Lock()

        async def send(obj):
            async with send_lock:
                try:
                    await ws.send_json(obj)
                except Exception:
                    pass

        started = dt.datetime.now()
        name = f"Live {started:%Y-%m-%d %H%M%S}"
        LIVE_DIR.mkdir(parents=True, exist_ok=True)
        wav_path = LIVE_DIR / f"{name}.wav"
        wav = wave.open(str(wav_path), "wb")
        wav.setnchannels(1)
        wav.setsampwidth(2)
        wav.setframerate(SAMPLE_RATE)
        chunker = LiveChunker()
        chunks = asyncio.Queue()
        history = []  # recent live lines, used as context for answers
        state = {"auto": True, "qid": 0}
        answer_slots = asyncio.Semaphore(2)
        asked = set()  # normalized questions already handled this session
        qa_tasks = set()

        def spawn_question(question, manual):
            key = " ".join(re.findall(r"\w+", question.lower()))
            if not manual and key in asked:
                return
            asked.add(key)
            t = asyncio.create_task(handle_question(question, manual))
            qa_tasks.add(t)
            t.add_done_callback(qa_tasks.discard)

        async def handle_question(question, manual):
            state["qid"] += 1
            qid = state["qid"]
            hits = await asyncio.to_thread(search, question, 6)
            await send({"type": "hits", "id": qid, "question": question, "hits": hits, "manual": manual})
            if not hits:
                return
            async with answer_slots:
                try:
                    text = await asyncio.to_thread(answer, question, hits, "\n".join(history[-15:]))
                except Exception as e:
                    text = f"Claude error: {e}"
            await send({"type": "answer", "id": qid, "text": text})

        async def transcriber():
            while (item := await chunks.get()) is not None:
                pcm, offset = item
                try:
                    segs = await asyncio.to_thread(transcribe_chunk, pcm, " ".join(history[-3:])[-400:])
                except Exception as e:
                    await send({"type": "error", "text": f"transcription failed: {e}"})
                    continue
                for s0, _, text in segs:
                    history.append(text)
                    await send({"type": "segment", "start": offset + s0, "text": text})
                    if state["auto"]:
                        for q in detect_questions(text):
                            spawn_question(q, False)

        worker = asyncio.create_task(transcriber())
        await send({"type": "ready", "name": name})
        # warm the model in the background so the first chunk is not delayed by loading
        asyncio.create_task(asyncio.to_thread(get_live_model))
        stopped = False
        try:
            while True:
                msg = await ws.receive()
                if msg["type"] == "websocket.disconnect":
                    break
                if msg.get("bytes"):
                    wav.writeframes(msg["bytes"])
                    cut = chunker.feed(msg["bytes"])
                    if cut:
                        chunks.put_nowait(cut)
                elif msg.get("text"):
                    cmd = json.loads(msg["text"])
                    if cmd.get("type") == "config":
                        state["auto"] = bool(cmd.get("auto", True))
                    elif cmd.get("type") == "ask" and cmd.get("question", "").strip():
                        spawn_question(cmd["question"].strip(), True)
                    elif cmd.get("type") == "stop":
                        stopped = True
                        break
        except WebSocketDisconnect:
            pass
        finally:
            last = chunker.cut()
            if last:
                chunks.put_nowait(last)
            chunks.put_nowait(None)
            if stopped:
                await worker
            wav.close()
            seconds = wav_path.stat().st_size / (SAMPLE_RATE * 2)
            if seconds >= MIN_LIVE_SECONDS:
                WATCH_DIR.mkdir(parents=True, exist_ok=True)
                shutil.move(str(wav_path), str(WATCH_DIR / wav_path.name))
                await send({"type": "saved", "name": wav_path.name, "seconds": seconds})
            else:
                wav_path.unlink(missing_ok=True)
                await send({"type": "saved", "name": None, "seconds": seconds})
            if stopped:
                # let answers that are still in flight reach the page before closing
                if qa_tasks:
                    await asyncio.wait(list(qa_tasks), timeout=120)
                try:
                    await ws.close()
                except Exception:
                    pass

    return app


# =============================
# CLI
# =============================
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("serve")
    s.add_argument("--host", default="127.0.0.1")
    s.add_argument("--port", type=int, default=8765)
    sub.add_parser("ingest")
    a = sub.add_parser("ask")
    a.add_argument("question")
    args = ap.parse_args()

    init_db()
    if args.cmd == "serve":
        import uvicorn
        uvicorn.run(create_app(), host=args.host, port=args.port)
    elif args.cmd == "ingest":
        scan_once()
    elif args.cmd == "ask":
        hits = search(args.question)
        for h in hits:
            print(f"- {h['title']} ({h['recorded']}): {h['snippet']}")
        print("\n" + (answer(args.question, hits) or "Not found in past transcripts."))


if __name__ == "__main__":
    sys.exit(main())
