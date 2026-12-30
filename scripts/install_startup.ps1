param(
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"
$TaskName = "BLHAWBShipmentAdviceWatcher"
$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$StartScript = Join-Path $ProjectRoot "scripts\start_background.ps1"
$StartupDir = [Environment]::GetFolderPath("Startup")
$VbsPath = Join-Path $StartupDir "$TaskName.vbs"

if ($Uninstall) {
    try {
        if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
            Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
            Write-Output "Removed Scheduled Task '$TaskName'."
        }
    } catch {}
    if (Test-Path $VbsPath) {
        Remove-Item $VbsPath -Force
        Write-Output "Removed Startup launcher '$VbsPath'."
    }
    Write-Output "Startup registration removed."
    exit 0
}

$PsArgs = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$StartScript`""

try {
    $Action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument $PsArgs -WorkingDirectory $ProjectRoot
    $Trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
    $Settings = New-ScheduledTaskSettingsSet `
        -AllowStartIfOnBatteries `
        -DontStopIfGoingOnBatteries `
        -ExecutionTimeLimit (New-TimeSpan -Hours 0) `
        -RestartCount 3 `
        -RestartInterval (New-TimeSpan -Minutes 1)

    Register-ScheduledTask `
        -TaskName $TaskName `
        -Action $Action `
        -Trigger $Trigger `
        -Settings $Settings `
        -Description "Auto-starts BL-HAWB SharePoint Watcher & EpicOMS Section II RPA at login." `
        -Force | Out-Null

    if (Test-Path $VbsPath) { Remove-Item $VbsPath -Force -ErrorAction SilentlyContinue }
    Write-Output "Installed Windows Startup Scheduled Task '$TaskName' (runs at login for $env:USERNAME)."
    Write-Output "Start now anytime with: .\scripts\start_background.ps1"
    exit 0
} catch {
    Write-Warning "Task Scheduler unavailable ($($_.Exception.Message)); falling back to Windows Startup folder."
}

$VbsBody = @"
Set WshShell = CreateObject("WScript.Shell")
WshShell.Run "powershell.exe $PsArgs", 0, False
"@
Set-Content -Path $VbsPath -Value $VbsBody -Encoding ASCII
Write-Output "Installed Windows Startup launcher at '$VbsPath'."
Write-Output "Start now anytime with: .\scripts\start_background.ps1"
