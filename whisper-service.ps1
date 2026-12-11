# whisper-service.ps1
# WhisperX Auto-Transcriber Windows Service
# 
# Supported Audio Formats:
# - M4A (AAC)
# - MP3
# - WAV
# - FLAC
# - AAC
# - OGG
# - WMA
# - M4B (Audiobook)
# - WebM
#
# =============================
# Configuration Parameters
# =============================
[string]$WatchPath     = "C:\whisper\watch"
[string]$OutputPath    = "C:\whisper\transcripts"
[string]$CompletedPath = "C:\whisper\completed"
[string]$FailedPath    = "C:\whisper\failed"
[string]$LogPath       = "C:\whisper\logs"
[string]$Language      = "en"
[int]$CheckInterval    = 5  # seconds
[string]$Model         = "large-v3"  # use "medium" on GPUs with less than 10GB VRAM
[string]$HfToken       = $env:HF_TOKEN  # Hugging Face token for pyannote diarization; empty disables diarization
[int]$MinSpeakers      = 0  # 0 = let diarization decide
[int]$MaxSpeakers      = 0

# =============================
# Validation Functions
# =============================
function Test-Directory {
    param([string]$Path)
    if ([string]::IsNullOrEmpty($Path)) {
        Write-Error "Path parameter is null or empty"
        exit 1
    }
    if (-not (Test-Path $Path)) {
        try {
            New-Item -ItemType Directory -Path $Path -Force | Out-Null
            Write-Host "Created missing directory: $Path"
        } catch {
            Write-Error "Failed to create directory: $Path. $_"
            exit 1
        }
    }
}

function Validate-LanguageCode {
    param([string]$Lang)
    if ($Lang -notmatch '^[a-z]{2}$') {
        Write-Error "Invalid language code: $Lang. Must be a two-letter code (e.g., 'en')."
        exit 1
    }
}

function Validate-CheckInterval {
    param([int]$Interval)
    if ($Interval -le 0) {
        Write-Error "CheckInterval must be a positive integer."
        exit 1
    }
}

# =============================
# Run Validations
# =============================
Test-Directory $WatchPath
Test-Directory $OutputPath
Test-Directory $CompletedPath
Test-Directory $FailedPath
Test-Directory $LogPath
Validate-LanguageCode $Language
Validate-CheckInterval $CheckInterval

Write-Host "Configuration parameters initialized and validated successfully."

# =============================
# Logging Function
# =============================
function Write-Log {
    param(
        [Parameter(Mandatory=$true)][string]$Message,
        [ValidateSet('INFO','WARN','ERROR')][string]$Level = 'INFO'
    )
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $logLine = "[$timestamp] [$Level] $Message"
    $logFileName = "whisper-service-" + (Get-Date -Format 'yyyyMMdd') + ".log"
    $logFile = Join-Path $LogPath $logFileName
    
    try {
        # Ensure log directory exists
        if (-not (Test-Path $LogPath)) {
            New-Item -ItemType Directory -Path $LogPath -Force | Out-Null
        }
        # Write to log file
        Add-Content -Path $logFile -Value $logLine -ErrorAction SilentlyContinue
    } catch {
        Write-Host "[ERROR][Log] Failed to write to log file: $logFile. $($_.Exception.Message)" -ForegroundColor Red
    }
    
    # Console output with color coding
    switch ($Level) {
        'INFO'  { Write-Host $logLine -ForegroundColor Green }
        'WARN'  { Write-Host $logLine -ForegroundColor Yellow }
        'ERROR' { Write-Host $logLine -ForegroundColor Red }
        default { Write-Host $logLine }
    }
}

# =============================
# Utility Functions
# =============================
function Get-UniqueFileName {
    param(
        [string]$Directory,
        [string]$BaseName,
        [string]$Extension
    )
    $counter = 1
    $fileName = $BaseName + $Extension
    $filePath = Join-Path $Directory $fileName
    
    while (Test-Path $filePath) {
        $fileName = "${BaseName}_${counter}${Extension}"
        $filePath = Join-Path $Directory $fileName
        $counter++
    }
    
    return $filePath
}

function Get-PythonExecutablePath {
    try {
        $pythonPath = python -c "import sys; print(sys.executable)" 2>$null
        if ($pythonPath) {
            return $pythonPath.Trim()
        }
    } catch { }
    return $null
}

function Get-WhisperXExecutablePath {
    try {
        $pythonPath = Get-PythonExecutablePath
        if ($pythonPath) {
            $pythonDir = Split-Path $pythonPath
            $scriptsDir = Join-Path $pythonDir "Scripts"
            $whisperxPath = Join-Path $scriptsDir "whisperx.exe"
            if (Test-Path $whisperxPath) {
                return $whisperxPath
            }
        }
    } catch { }
    return $null
}

function Get-PythonSitePackagesPath {
    try {
        $pythonSitePackages = python -c "import site; print(site.getsitepackages()[1])" 2>$null
        if ($pythonSitePackages) {
            return $pythonSitePackages.Trim()
        }
    } catch { }
    return $null
}

# =============================
# File Processing Functions
# =============================
function Process-AudioFile {
    param(
        [Parameter(Mandatory=$true)][string]$FilePath
    )
    
    # Validate input file
    if (-not (Test-Path $FilePath)) {
        Write-Log -Message "Audio file does not exist: $FilePath" -Level "ERROR"
        return
    }
    
    # Validate supported audio formats
    $supportedExtensions = @('.m4a', '.wav', '.mp3', '.flac', '.aac', '.ogg', '.wma', '.m4b', '.webm')
    $fileExt = [System.IO.Path]::GetExtension($FilePath)
    if ($null -ne $fileExt) { $fileExt = $fileExt.ToLower() } else { $fileExt = '' }
    if ($supportedExtensions -notcontains $fileExt) {
        Write-Log -Message "Unsupported audio format: $fileExt. Supported: $($supportedExtensions -join ', ')" -Level "ERROR"
        return
    }
    
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($FilePath)
    Write-Log -Message "Starting transcription for: $FilePath" -Level "INFO"
    
    # Check if whisperx CLI is available - use full path as fallback
    $whisperxCmd = Get-Command whisperx -ErrorAction SilentlyContinue
    if (-not $whisperxCmd) {
        # Try to find whisperx dynamically
        $whisperxPath = Get-WhisperXExecutablePath
        if ($whisperxPath -and (Test-Path $whisperxPath)) {
            $whisperxCmd = @{ Source = $whisperxPath }
            Write-Log -Message "Using whisperx from full path: $whisperxPath" -Level "INFO"
        } else {
            Write-Log -Message "WhisperX CLI executable not found in PATH or at expected location. Please ensure WhisperX is installed." -Level "ERROR"
            return
        }
    }
    
    try {
        # Add cuDNN and CUDA DLL paths to environment for this process
        $pythonSitePackages = Get-PythonSitePackagesPath
        if ($pythonSitePackages) {
            $cudnnPath = Join-Path $pythonSitePackages "nvidia\cudnn\bin"
            $cublasPath = Join-Path $pythonSitePackages "nvidia\cublas\bin"
            $nvrtcPath = Join-Path $pythonSitePackages "nvidia\cuda_nvrtc\bin"
            
            # Only add paths that exist
            $pathsToAdd = @()
            if (Test-Path $cudnnPath) { $pathsToAdd += $cudnnPath }
            if (Test-Path $cublasPath) { $pathsToAdd += $cublasPath }
            if (Test-Path $nvrtcPath) { $pathsToAdd += $nvrtcPath }
            
            if ($pathsToAdd.Count -gt 0) {
                $env:PATH = ($pathsToAdd -join ";") + ";" + $env:PATH
                Write-Log -Message "Added CUDA library paths to environment" -Level "INFO"
            } else {
                Write-Log -Message "CUDA library paths not found, continuing without explicit path addition" -Level "WARN"
            }
        } else {
            Write-Log -Message "Could not determine Python site-packages path, continuing without explicit CUDA path addition" -Level "WARN"
        }
        
        # Build whisperx command arguments as an array for proper handling
        $quotedFilePath = "`"$FilePath`""
        # "all" writes .json (segments with speakers and timestamps, read by minutes.py) plus .txt/.srt/.vtt/.tsv
        $whisperxArgs = @(
            "--model", $Model,
            "--language", $Language,
            "--output_format", "all",
            "--output_dir", $OutputPath,
            "--device", "cuda",
            "--compute_type", "float16"
        )
        if ($HfToken) {
            $whisperxArgs += @("--diarize", "--hf_token", $HfToken)
            if ($MinSpeakers -gt 0) { $whisperxArgs += @("--min_speakers", $MinSpeakers) }
            if ($MaxSpeakers -gt 0) { $whisperxArgs += @("--max_speakers", $MaxSpeakers) }
        } else {
            Write-Log -Message "HF_TOKEN not set, running without speaker diarization" -Level "WARN"
        }
        $whisperxArgs += $quotedFilePath
        
        $loggedArgs = ($whisperxArgs -join ' ')
        if ($HfToken) { $loggedArgs = $loggedArgs.Replace($HfToken, "***") }
        Write-Log -Message "Running whisperx command: $($whisperxCmd.Source) $loggedArgs" -Level "INFO"
        
        # Execute whisperx command directly with proper exit code handling
        $process = Start-Process -FilePath $whisperxCmd.Source -ArgumentList $whisperxArgs -PassThru -NoNewWindow -RedirectStandardOutput "$OutputPath\temp_output.txt" -RedirectStandardError "$OutputPath\temp_error.txt" -Wait
        
        Write-Log -Message "WhisperX process completed with exit code: $($process.ExitCode)" -Level "INFO"
        
        # Check temp output and error files before evaluation
        $outputContent = ""
        $errorContent = ""
        if (Test-Path "$OutputPath\temp_output.txt") {
            $outputContent = Get-Content "$OutputPath\temp_output.txt" -ErrorAction SilentlyContinue
            if ($outputContent) {
                Write-Log -Message "WhisperX output: $($outputContent -join ' ')" -Level "INFO"
            }
        }
        if (Test-Path "$OutputPath\temp_error.txt") {
            $errorContent = Get-Content "$OutputPath\temp_error.txt" -ErrorAction SilentlyContinue
            if ($errorContent) {
                Write-Log -Message "WhisperX stderr: $($errorContent -join ' ')" -Level "INFO"
            }
        }
        
        # Check if transcript file was actually created (this is the real success indicator)
        $expectedTranscriptFile = Join-Path $OutputPath "$baseName.json"
        $transcriptCreated = Test-Path $expectedTranscriptFile
        
        if ($transcriptCreated) {
            Write-Log -Message "Successfully processed: $FilePath" -Level "INFO"
            Write-Log -Message "Transcript file created: $expectedTranscriptFile" -Level "INFO"
            
            # Move processed file to completed directory
            $destPath = Get-UniqueFileName -Directory $CompletedPath -BaseName $baseName -Extension $fileExt
            Move-Item -Path $FilePath -Destination $destPath -Force
            Write-Log -Message "Moved to completed: $destPath" -Level "INFO"
        } else {
            Write-Log -Message "WhisperX completed but no transcript file found for ${FilePath}. Exit code: $($process.ExitCode)" -Level "ERROR"
            if ($errorContent) {
                Write-Log -Message "Error details: $($errorContent -join ' ')" -Level "ERROR"
            }
            
            # Check what files were actually created in the output directory
            $createdFiles = Get-ChildItem -Path $OutputPath -Filter "*.txt" | Where-Object {$_.LastWriteTime -gt (Get-Date).AddMinutes(-5)}
            if ($createdFiles) {
                Write-Log -Message "Recently created files in output directory: $($createdFiles.Name -join ', ')" -Level "INFO"
            }
            
            # Move failed file to failed directory
            $destPath = Get-UniqueFileName -Directory $FailedPath -BaseName $baseName -Extension $fileExt
            Move-Item -Path $FilePath -Destination $destPath -Force
            Write-Log -Message "Moved to failed: $destPath" -Level "ERROR"
        }
        
        # Clean up temp files
        Remove-Item "$OutputPath\temp_output.txt" -ErrorAction SilentlyContinue
        Remove-Item "$OutputPath\temp_error.txt" -ErrorAction SilentlyContinue
        
    } catch {
        Write-Log -Message "Exception in Process-AudioFile for ${FilePath}: $($_.Exception.Message)" -Level "ERROR"
        
        # Move failed file to failed directory
        $destPath = Get-UniqueFileName -Directory $FailedPath -BaseName $baseName -Extension $fileExt
        Move-Item -Path $FilePath -Destination $destPath -Force
        Write-Log -Message "Moved to failed: $destPath" -Level "ERROR"
    }
}

# =============================
# File System Watcher Functions
# =============================
function Start-FileSystemWatcher {
    param([string]$Path)
    
    if ($global:FileSystemWatcher) {
        $global:FileSystemWatcher.EnableRaisingEvents = $false
        $global:FileSystemWatcher.Dispose()
    }
    
    $global:FileSystemWatcher = New-Object System.IO.FileSystemWatcher
    $global:FileSystemWatcher.Path = $Path
    $global:FileSystemWatcher.Filter = "*.m4a;*.mp3;*.wav;*.flac;*.aac;*.ogg;*.wma;*.m4b;*.webm"
    $global:FileSystemWatcher.IncludeSubdirectories = $false
    $global:FileSystemWatcher.NotifyFilter = [System.IO.NotifyFilters]::FileName
    
    # Register event handlers
    Register-ObjectEvent -InputObject $global:FileSystemWatcher -EventName Created -Action {
        $filePath = $Event.SourceEventArgs.FullPath
        Write-Log -Message "New audio file detected: $filePath" -Level "INFO"
        # File will be processed in the main loop
    }
    
    $global:FileSystemWatcher.EnableRaisingEvents = $true
    Write-Log -Message "FileSystemWatcher started for path: $Path" -Level "INFO"
}

function Stop-FileSystemWatcher {
    if ($global:FileSystemWatcher) {
        try {
            $global:FileSystemWatcher.EnableRaisingEvents = $false
            $global:FileSystemWatcher.Dispose()
            Write-Log -Message "FileSystemWatcher stopped." -Level "INFO"
        } catch {
            Write-Log -Message "Error stopping FileSystemWatcher: $($_.Exception.Message)" -Level "ERROR"
        }
    }
}

# =============================
# Graceful Shutdown Functions
# =============================
function Stop-ServiceGracefully {
    Write-Log -Message "Initiating graceful shutdown..." -Level "INFO"
    
    try {
        # Stop FileSystemWatcher
        Stop-FileSystemWatcher
        
        Write-Log -Message "Graceful shutdown complete." -Level "INFO"
    } catch {
        Write-Log -Message "Exception during graceful shutdown: $($_.Exception.Message)" -Level "ERROR"
    }
}

# Register graceful shutdown handler
$null = Register-EngineEvent PowerShell.Exiting -Action { Stop-ServiceGracefully }

# =============================
# Start the Service
# =============================
try {
    Write-Log -Message "Starting WhisperX Service..." -Level "INFO"
    
    # Start FileSystemWatcher
    Start-FileSystemWatcher -Path $WatchPath
    
    Write-Log -Message "Service started successfully. Entering main loop..." -Level "INFO"
    
    # Main service loop
    while ($true) {
        try {
            # Check if FileSystemWatcher is still working
            if ($global:FileSystemWatcher -and -not $global:FileSystemWatcher.EnableRaisingEvents) {
                Write-Log -Message "FileSystemWatcher stopped, restarting..." -Level "WARN"
                Start-FileSystemWatcher -Path $WatchPath
            }
            
            # Process any audio files in the watch directory
            $audioExtensions = @("*.m4a", "*.mp3", "*.wav", "*.flac", "*.aac", "*.ogg", "*.wma", "*.m4b", "*.webm")
            $files = @()
            foreach ($ext in $audioExtensions) {
                $files += Get-ChildItem -Path $WatchPath -Filter $ext -ErrorAction SilentlyContinue
            }
            
            foreach ($file in $files) {
                Write-Log -Message "Processing file: $($file.FullName)" -Level "INFO"
                Process-AudioFile -FilePath $file.FullName
            }
            
            # Sleep for a short interval to prevent high CPU usage
            Start-Sleep -Seconds $CheckInterval
        } catch {
            Write-Log -Message "Error in main loop: $($_.Exception.Message)" -Level "ERROR"
            Start-Sleep -Seconds $CheckInterval
        }
    }
} catch {
    Write-Log -Message "Critical error in service: $($_.Exception.Message)" -Level "ERROR"
    throw
} 
