param(
    [switch]$BlankOnly,
    [switch]$NoWait
)

$ErrorActionPreference = "Stop"
$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$PythonW = Join-Path $ProjectRoot ".venv\Scripts\pythonw.exe"
$PythonExe = Join-Path $ProjectRoot ".venv\Scripts\python.exe"
$Entrypoint = Join-Path $ProjectRoot "pipeline.py"
$EnvFile = Join-Path $ProjectRoot ".env"
$ConfigFile = Join-Path $ProjectRoot "Config\config.json"
$LogsDir = Join-Path $ProjectRoot "Logs"
$PidFile = Join-Path $LogsDir "watcher.pid"
$StopFile = Join-Path $LogsDir "watcher.stop"
$StatusFile = Join-Path $LogsDir "watcher_status.json"
$StdOutLog = Join-Path $LogsDir "watcher_stdout.log"
$StdErrLog = Join-Path $LogsDir "watcher_stderr.log"

if (-not (Test-Path $EnvFile)) { throw "Missing .env at $EnvFile. Copy .env.example and fill credentials first." }
if (-not (Test-Path $ConfigFile)) { throw "Missing config at $ConfigFile." }

New-Item -ItemType Directory -Path $LogsDir -Force | Out-Null

# Prevent duplicate background instances
if (Test-Path $PidFile) {
    $ExistingPid = (Get-Content $PidFile -ErrorAction SilentlyContinue | Select-Object -First 1)
    if ($ExistingPid -and (Get-Process -Id ([int]$ExistingPid) -ErrorAction SilentlyContinue)) {
        Write-Output "BL-HAWB SharePoint watcher is already running (PID $ExistingPid)."
        exit 0
    }
    Remove-Item $PidFile -Force -ErrorAction SilentlyContinue
}

if (Test-Path $StopFile) { Remove-Item $StopFile -Force -ErrorAction SilentlyContinue }

$Runner = if (Test-Path $PythonW) { $PythonW } else { $PythonExe }
if (-not (Test-Path $Runner)) {
    throw "Virtual environment Python not found at $Runner"
}

$ArgList = "`"$Entrypoint`" watch"
if ($BlankOnly) { $ArgList += " --blank-only" }

$Proc = Start-Process `
    -FilePath $Runner `
    -ArgumentList $ArgList `
    -WorkingDirectory $ProjectRoot `
    -WindowStyle Hidden `
    -RedirectStandardOutput $StdOutLog `
    -RedirectStandardError $StdErrLog `
    -PassThru

Set-Content -Path $PidFile -Value $Proc.Id -Encoding ASCII
Write-Output "Started BL-HAWB SharePoint watcher in background (PID $($Proc.Id))."

if ($NoWait) { exit 0 }

for ($i = 0; $i -lt 20; $i++) {
    Start-Sleep -Milliseconds 500
    if ($Proc.HasExited) {
        Write-Error "Watcher exited early (code $($Proc.ExitCode)). Check $StdErrLog and $LogsDir\watcher.log"
        exit 1
    }
    if (Test-Path $StatusFile) {
        $St = Get-Content $StatusFile -Raw | ConvertFrom-Json
        if ($St.pid -eq $Proc.Id -and $St.state -eq "RUNNING") {
            Write-Output "Ready: state=$($St.state) | mode=$($St.mode) | watch=$($St.watch_folder)"
            exit 0
        }
        if ($St.pid -eq $Proc.Id -and $St.state -eq "AUTH_ERROR") {
            Write-Error "Watcher stopped with auth error: $($St.last_error)"
            exit 1
        }
    }
}

Write-Warning "Watcher started (PID $($Proc.Id)) but status file did not report RUNNING within 10s. Check $LogsDir\watcher.log"
exit 1
