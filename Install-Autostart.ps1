<#
  Makes Jira Ticket Watch start when you sign in to Windows, by putting a shortcut
  in your Startup folder. Also adds it to the Start menu.
  2026-12-21: also adds a Task Scheduler task, "Jira Ticket Watch", that starts it 1 minute after you sign in.
  Some PCs start Startup-folder programs late or not at all (one every 30 seconds, after everything else);
  the task doesn't wait in that line. If both start it, the second copy sees the first one and closes.
  If the task can't be made (a company policy, say), the Startup shortcut still works on its own.
  2026-12-22: the task also looks every 5 minutes whether the app is still running, and starts it again if it stopped
  by itself. If you closed it with Exit, it stays closed until you start it or sign in again (see -Auto in the app).
  Undo:  powershell -ExecutionPolicy Bypass -File Install-Autostart.ps1 -Remove
#>
param([switch]$Remove)

$name    = 'Jira Ticket Watch.lnk'
$startup = Join-Path ([Environment]::GetFolderPath('Startup')) $name
$menu    = Join-Path ([Environment]::GetFolderPath('Programs')) $name
$taskName = 'Jira Ticket Watch'   # 2026-12-21
$script = Join-Path $PSScriptRoot 'JiraTicketWatch.ps1'

# 2026-12-21: the sign-in task of this copy of the app (not one left by a copy in another folder)
function Get-SignInTask {
    $t = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    if ($t -and (@($t.Actions | Where-Object { $_.Arguments -like "*$script*" }).Count)) { $t }
}

if ($Remove) {
    # Remove-Item $startup, $menu -ErrorAction SilentlyContinue   # before 2026-12-21: the Start menu entry stays, so it can still be opened by hand (Uninstall removes it)
    Remove-Item $startup -ErrorAction SilentlyContinue
    if (Get-SignInTask) { Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue }   # 2026-12-21
    'Removed. It will no longer start at sign-in (exit the running copy from its tray icon).'
    return
}

# $script = Join-Path $PSScriptRoot 'JiraTicketWatch.ps1'   # before 2026-12-21: moved up, -Remove needs it too
$sh = New-Object -ComObject WScript.Shell
foreach ($path in @($startup, $menu)) {
    $lnk = $sh.CreateShortcut($path)
    $lnk.TargetPath       = "$env:WINDIR\System32\conhost.exe"
    $lnk.Arguments        = "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File `"$script`""
    if ($path -eq $startup) { $lnk.Arguments += ' -Auto' }   # 2026-12-22: no "already running" message when the task was first
    $lnk.WorkingDirectory = $PSScriptRoot
    $lnk.IconLocation     = "$env:WINDIR\System32\shell32.dll,156"
    $lnk.Description      = 'Notifies you when Jira emails arrive about your tickets'
    $lnk.Save()
}

# 2026-12-21: the sign-in task (your account only, no admin rights; keeps running on battery, no time limit)
$taskNote = ''
try {
    $user    = "$env:USERDOMAIN\$env:USERNAME"
    # 2026-12-22: added -Auto
    $action  = New-ScheduledTaskAction -Execute "$env:WINDIR\System32\conhost.exe" -Argument "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File `"$script`" -Auto" -WorkingDirectory $PSScriptRoot
    $trigger = New-ScheduledTaskTrigger -AtLogOn -User $user
    $trigger.Delay = 'PT1M'
    # 2026-12-22: the check every 5 minutes. While the app runs from this task, IgnoreNew below makes it cost nothing.
    $check   = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(5) -RepetitionInterval (New-TimeSpan -Minutes 5)
    $set     = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew -StartWhenAvailable
    $princ   = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
    # Register-ScheduledTask ... -Description 'Starts Jira Ticket Watch 1 minute after you sign in' -Trigger $trigger ...   # before 2026-12-22
    Register-ScheduledTask -TaskName $taskName -Description 'Starts Jira Ticket Watch 1 minute after you sign in, and again within 5 minutes if it stops by itself' -Action $action -Trigger $trigger, $check -Settings $set -Principal $princ -Force -ErrorAction Stop | Out-Null
    $taskNote = "`n  Task Scheduler: $taskName (1 minute after sign-in; restarts it if it stops)"
}
catch { $taskNote = "`n  (Could not add the Task Scheduler task: $($_.Exception.Message). The Startup shortcut still starts it.)" }

# "Installed: it will start each time you sign in.`n  $startup`n  $menu"   # before 2026-12-21
"Installed: it will start each time you sign in.`n  $startup`n  $menu$taskNote"
