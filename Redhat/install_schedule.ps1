# Created by YOGESHWARAN TL
# Creates the Windows task "RedHat Daily 1206AM": runs run_nightly.bat every day at 00:06.
# The PC must be switched on and this user logged in (Chrome needs the desktop).
# Sleep is OK - the task wakes the PC.
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$bat = Join-Path $here "run_nightly.bat"
$action = New-ScheduledTaskAction -Execute "cmd.exe" -Argument "/c `"$bat`"" -WorkingDirectory $here
$trigger = New-ScheduledTaskTrigger -Daily -At "00:06"
$settings = New-ScheduledTaskSettingsSet -WakeToRun -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive
Register-ScheduledTask -TaskName "RedHat Daily 1206AM" -Action $action -Trigger $trigger `
    -Settings $settings -Principal $principal -Force | Out-Null
Get-ScheduledTask -TaskName "RedHat Daily 1206AM" | Get-ScheduledTaskInfo | Select-Object TaskName, NextRunTime
