$ErrorActionPreference = "SilentlyContinue"
$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$LogsDir = Join-Path $ProjectRoot "Logs"
$PidFile = Join-Path $LogsDir "watcher.pid"
$StopFile = Join-Path $LogsDir "watcher.stop"

if (-not (Test-Path $PidFile)) {
    Write-Output "No watcher.pid found; watcher is not running."
    exit 0
}

$ServicePid = [int](Get-Content $PidFile | Select-Object -First 1)
$Proc = if ($ServicePid) { Get-Process -Id $ServicePid -ErrorAction SilentlyContinue } else { $null }

if ($Proc) {
    New-Item -ItemType File -Path $StopFile -Force | Out-Null
    Write-Output "Sent graceful stop signal to BL-HAWB watcher (PID $ServicePid)..."
    for ($i = 0; $i -lt 20; $i++) {
        Start-Sleep -Milliseconds 500
        if (-not (Get-Process -Id $ServicePid -ErrorAction SilentlyContinue)) {
            Write-Output "Watcher stopped cleanly."
            break
        }
    }
    if (Get-Process -Id $ServicePid -ErrorAction SilentlyContinue) {
        Stop-Process -Id $ServicePid -Force
        Write-Output "Force-stopped BL-HAWB watcher (PID $ServicePid)."
    }
} else {
    Write-Output "Recorded PID $ServicePid was not running."
}

Remove-Item $PidFile -Force -ErrorAction SilentlyContinue
Remove-Item $StopFile -Force -ErrorAction SilentlyContinue
