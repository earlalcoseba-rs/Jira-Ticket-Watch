<#
  Jira Ticket Watch - uninstall (run Uninstall.cmd)
  Stops the app, removes it from sign-in and the Start menu, and deletes the installed copy.
  Asks before deleting your saved settings, history and Jira token.
#>
$install = Join-Path $env:LOCALAPPDATA 'Programs\Jira Ticket Watch'
$data    = Join-Path $env:LOCALAPPDATA 'JiraTicketWatch'

# 2026-12-22: the Task Scheduler task goes first (it was removed after the shortcuts), or its 5-minute check could start the app again
$task = Get-ScheduledTask -TaskName 'Jira Ticket Watch' -ErrorAction SilentlyContinue
if ($task -and @($task.Actions | Where-Object { $_.Arguments -like "*$install*" }).Count) { Unregister-ScheduledTask -TaskName 'Jira Ticket Watch' -Confirm:$false -ErrorAction SilentlyContinue }
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
    Where-Object { $_.CommandLine -like "*$install*JiraTicketWatch.ps1*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Seconds 1

$name = 'Jira Ticket Watch.lnk'
Remove-Item (Join-Path ([Environment]::GetFolderPath('Startup')) $name), (Join-Path ([Environment]::GetFolderPath('Programs')) $name) -ErrorAction SilentlyContinue
# 2026-12-21: and the Task Scheduler sign-in task, if it is this install's (since 2026-12-22 done above)
# $task = Get-ScheduledTask -TaskName 'Jira Ticket Watch' -ErrorAction SilentlyContinue
# if ($task -and @($task.Actions | Where-Object { $_.Arguments -like "*$install*" }).Count) { Unregister-ScheduledTask -TaskName 'Jira Ticket Watch' -Confirm:$false -ErrorAction SilentlyContinue }
Remove-Item $install -Recurse -Force -ErrorAction SilentlyContinue
Write-Host 'The app is stopped and removed. It will no longer start at sign-in.'

$ans = Read-Host 'Also delete your settings, notification history and saved Jira token? (y/N)'
if ($ans -match '^[yY]') {
    Remove-Item $data -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item 'HKCU:\Software\Classes\AppUserModelId\ADH.JiraTicketWatch' -Recurse -ErrorAction SilentlyContinue
    Write-Host 'Deleted. You can also revoke the token at https://id.atlassian.com/manage-profile/security/api-tokens'
}
else { Write-Host "Kept in $data (setting it up again will reuse them)." }
