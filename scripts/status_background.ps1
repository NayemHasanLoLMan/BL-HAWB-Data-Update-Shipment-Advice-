$ErrorActionPreference = "SilentlyContinue"
$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$LogsDir = Join-Path $ProjectRoot "Logs"
$PidFile = Join-Path $LogsDir "watcher.pid"
$StatusFile = Join-Path $LogsDir "watcher_status.json"

if (Test-Path $PidFile) {
    $ServicePid = [int](Get-Content $PidFile | Select-Object -First 1)
    $Proc = if ($ServicePid) { Get-Process -Id $ServicePid -ErrorAction SilentlyContinue } else { $null }
    if ($Proc) {
        Write-Output "Process: RUNNING (PID $ServicePid)"
    } else {
        Write-Output "Process: STOPPED (stale PID $ServicePid)"
    }
} else {
    Write-Output "Process: STOPPED (no PID file)"
}

if (Test-Path $StatusFile) {
    Write-Output (Get-Content $StatusFile -Raw)
} else {
    Write-Output "Status: no watcher_status.json yet"
}
