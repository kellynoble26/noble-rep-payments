# Install the Cash Flow Carnival update on NobleOfficeMgr.
# Run this in Windows PowerShell as Kelly. It does not ask for the passcode
# and it does not print the passcode. Invoice checks can use this same
# Task Scheduler folder and the same Windows user later.
#
# Setup, once:
# 1. Clone the repo, if it is not already there:
#      git clone https://github.com/kellynoble26/noble-rep-payments.git C:\Users\kelly\NobleOfficeMgr\noble-rep-payments
# 2. Set the passcode for this Windows user only, then sign out and back in
#    so the scheduled task can see it. Do not put it in a file or in git:
#      [Environment]::SetEnvironmentVariable("FIELD_LEDGER_PASSCODE", "<the passcode>", "User")
# 3. GitHub push:
#      - Install Git Credential Manager if it is not already installed.
#      - In the repo folder, run: git push origin main
#      - Sign in with an account that can push main. The credential stays
#        in Windows Credential Manager.
#      - If GitHub rejects the push because main requires a pull request,
#        a bypass for this PC's account is required before the live page
#        can update by itself.
# 4. Classic Outlook on this PC must already be signed in to both
#    mgr@noblegcllc.com (Store: mgr@noblegcllc.com) and
#    mgr@noblewandd.com (Store: mgr@noblewandd.com). The updater reads
#    those stores only. It does not move, mark, delete, or send mail, and
#    it does not use Gmail OAuth, gmail-client.json, or gmail-token.json.
#    The task runs only while Kelly is logged on, so Outlook can be read.
#    The screen can be locked. If the PC is asleep, the missed run starts
#    after it wakes and looks back over the gap.
# 5. Install the task:
#      powershell -ExecutionPolicy Bypass -File tools\install_cash_flow_task.ps1
# 6. Check without publishing:
#      py -3 tools\cash_flow_update.py --check
#    --check needs classic Outlook, Monies_Received_2026.xlsx, and
#    FIELD_LEDGER_PASSCODE. No Gmail setup is required.
#
# Failures are written to:
#   C:\Users\kelly\NobleOfficeMgr\logs\cash-flow-carnival.log
# and the task shows as failed in Task Scheduler under \NobleOfficeMgr.

[CmdletBinding()]
param(
    [string]$RepoPath = "C:\Users\kelly\NobleOfficeMgr\noble-rep-payments",
    [string]$TaskFolder = "\NobleOfficeMgr\",
    [string]$TaskName = "Cash Flow Carnival"
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path "C:\Users\kelly\NobleOfficeMgr\logs" | Out-Null
New-Item -ItemType Directory -Force -Path "C:\Users\kelly\NobleOfficeMgr\cash-flow-carnival" | Out-Null

$scriptPath = Join-Path $RepoPath "tools\cash_flow_update.py"
if (-not (Test-Path $scriptPath)) {
    Write-Error "Clone the repo to $RepoPath first. The setup steps are at the top of this script."
}

$python = Get-Command py -ErrorAction SilentlyContinue
if (-not $python) {
    $python = Get-Command python -ErrorAction SilentlyContinue
}
if (-not $python) {
    Write-Error "Install Python 3 on this PC, then run this installer again."
}
$pythonExe = $python.Source
$pipArgs = @("-m", "pip", "install", "--user", "openpyxl", "cryptography", "pywin32")
$runArgs = "`"$scriptPath`""
if ($python.Name -like "py*") {
    $pipArgs = @("-3") + $pipArgs
    $runArgs = "-3 $runArgs"
}
& $pythonExe @pipArgs
if ($LASTEXITCODE -ne 0) {
    Write-Error "Could not install the Python packages this task needs."
}

$passcode = [Environment]::GetEnvironmentVariable("FIELD_LEDGER_PASSCODE", "User")
if ([string]::IsNullOrEmpty($passcode)) {
    Write-Warning "FIELD_LEDGER_PASSCODE is not set for this Windows user. The task will fail until it is set and you sign in again."
} else {
    Write-Host "FIELD_LEDGER_PASSCODE is set. The value was not printed."
}
Remove-Variable passcode

$user = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
$action = New-ScheduledTaskAction -Execute $pythonExe -Argument $runArgs -WorkingDirectory $RepoPath
$start = Get-Date "06:00"
$trigger = New-ScheduledTaskTrigger -Daily -At $start
$repeat = New-ScheduledTaskTrigger -Once -At $start -RepetitionInterval (New-TimeSpan -Hours 2) -RepetitionDuration (New-TimeSpan -Days 1)
$trigger.Repetition = $repeat.Repetition
$settings = New-ScheduledTaskSettingsSet `
    -StartWhenAvailable `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -MultipleInstances IgnoreNew `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 30)

Register-ScheduledTask `
    -TaskName $TaskName `
    -TaskPath $TaskFolder `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Principal $principal `
    -Force | Out-Null

Write-Host "Installed $TaskFolder$TaskName for $user."
Write-Host "It runs every 2 hours, and a missed run starts after the PC wakes."
Write-Host "A run with no new payments does not commit or push."
Write-Host "Log: C:\Users\kelly\NobleOfficeMgr\logs\cash-flow-carnival.log"
