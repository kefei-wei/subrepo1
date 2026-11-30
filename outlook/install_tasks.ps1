<#
Registers two Windows scheduled tasks for the email agent, under \EmailAgent\:
  Analyze  - every hour: collect new mail and analyze changed threads
  Digest   - at each -DigestTimes time: analyze, then email you the digest

Run from this folder in a normal (NOT elevated) PowerShell window:
  powershell -ExecutionPolicy Bypass -File .\install_tasks.ps1
  powershell -ExecutionPolicy Bypass -File .\install_tasks.ps1 -DigestTimes 07:30,15:30 -WeekdaysOnly
  powershell -ExecutionPolicy Bypass -File .\install_tasks.ps1 -Uninstall

The tasks run as you, only while you're logged on, so they can talk to your
running Outlook. Don't run them "with highest privileges": an elevated process
can't attach to a non-elevated Outlook.
#>
param(
    [string]   $Python = "",
    [string[]] $DigestTimes = @("07:30", "15:30"),
    [int]      $AnalyzeMinute = 5,
    [switch]   $WeekdaysOnly,
    [switch]   $Uninstall
)
$ErrorActionPreference = "Stop"
$TaskPath = "\EmailAgent\"

if ($Uninstall) {
    Get-ScheduledTask -TaskPath $TaskPath -ErrorAction SilentlyContinue |
        Unregister-ScheduledTask -Confirm:$false
    Write-Host "Removed EmailAgent tasks."
    return
}

$Here   = Split-Path -Parent $MyInvocation.MyCommand.Path
$Script = Join-Path $Here "email_agent.py"

if (-not $Python) {
    $cmd = Get-Command pythonw.exe -ErrorAction SilentlyContinue
    if (-not $cmd) { throw "pythonw.exe not found on PATH. Pass -Python 'C:\path\to\pythonw.exe'" }
    $Python = $cmd.Source
}
Write-Host "Using $Python"

$User      = "$env:USERDOMAIN\$env:USERNAME"
$Principal = New-ScheduledTaskPrincipal -UserId $User -LogonType Interactive -RunLevel Limited
$Settings  = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries `
                -DontStopIfGoingOnBatteries -RunOnlyIfNetworkAvailable `
                -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 30)

# ---- hourly analysis: a daily trigger that repeats every hour for the whole day
$at = [datetime]::Today.AddMinutes($AnalyzeMinute)
$hourly = New-ScheduledTaskTrigger -Daily -At $at
$hourly.Repetition = (New-ScheduledTaskTrigger -Once -At $at `
                        -RepetitionInterval (New-TimeSpan -Hours 1) `
                        -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 55)).Repetition
$analyzeAction = New-ScheduledTaskAction -Execute $Python -Argument "`"$Script`" --analyze" -WorkingDirectory $Here
Register-ScheduledTask -TaskPath $TaskPath -TaskName "Analyze" -Action $analyzeAction `
    -Trigger $hourly -Principal $Principal -Settings $Settings -Force `
    -Description "Hourly: collect new Outlook mail and analyze changed threads with Claude" | Out-Null

# ---- digest emails
$digestTriggers = foreach ($t in $DigestTimes) {
    if ($WeekdaysOnly) {
        New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At $t
    } else {
        New-ScheduledTaskTrigger -Daily -At $t
    }
}
$digestAction = New-ScheduledTaskAction -Execute $Python -Argument "`"$Script`" --analyze --digest" -WorkingDirectory $Here
Register-ScheduledTask -TaskPath $TaskPath -TaskName "Digest" -Action $digestAction `
    -Trigger $digestTriggers -Principal $Principal -Settings $Settings -Force `
    -Description "Email yourself the action-item digest" | Out-Null

Write-Host "Registered \EmailAgent\Analyze (hourly at :$('{0:D2}' -f $AnalyzeMinute)) and \EmailAgent\Digest ($($DigestTimes -join ', '))."
Write-Host "Test now with:  Start-ScheduledTask -TaskPath '$TaskPath' -TaskName Analyze   then check logs\agent.log"
