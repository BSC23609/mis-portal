<#
  setup_al_sales_task.ps1 - registers "BSC AL Sales Refresh" (every 15 min) on the VM.
  Run ONCE, in an Administrator PowerShell / cmd:
      powershell -ExecutionPolicy Bypass -File C:\scripts\setup_al_sales_task.ps1
  Trigger is daily-anchored + AtStartup so it re-arms after a reboot (a plain -Once repetition does not).
#>
$name = "BSC AL Sales Refresh"
$act  = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File C:\scripts\refresh_al_sales.ps1"
$t1 = New-ScheduledTaskTrigger -Daily -At 00:05
$t1.Repetition = (New-ScheduledTaskTrigger -Once -At 00:05 -RepetitionInterval (New-TimeSpan -Minutes 15) -RepetitionDuration (New-TimeSpan -Hours 24)).Repetition
$t2 = New-ScheduledTaskTrigger -AtStartup
$set = New-ScheduledTaskSettingsSet -StartWhenAvailable -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 5) -ExecutionTimeLimit (New-TimeSpan -Minutes 20) -MultipleInstances IgnoreNew
$pr  = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType S4U -RunLevel Highest
Register-ScheduledTask -TaskName $name -Action $act -Trigger @($t1,$t2) -Settings $set -Principal $pr -Force | Out-Null
Start-ScheduledTask -TaskName $name
Start-Sleep 20
Get-ScheduledTask -TaskName $name | Get-ScheduledTaskInfo | Select-Object LastRunTime, LastTaskResult, NextRunTime | Format-List
Get-Content C:\scripts\refresh_al_sales.log -Tail 4
