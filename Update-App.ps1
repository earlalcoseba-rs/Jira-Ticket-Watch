<#
  Jira Ticket Watch - installs a downloaded update (added 2026-12-17)
  The app starts this (from %LOCALAPPDATA%\JiraTicketWatch\update) and then closes itself. This waits for it to close,
  copies the new files into the app folder, and starts the app again. The old files are kept in update\previous
  and put back if any copy fails, so a failed update leaves the old version running.
  Settings, token, tickets and history are in %LOCALAPPDATA%\JiraTicketWatch and are not touched.
#>
param(
    [Parameter(Mandatory)] [string]$Source,    # folder of the new JiraTicketWatch.ps1 (repo layout or the team zip's app\ folder)
    [Parameter(Mandatory)] [string]$Target,    # the installed app folder
    [int]$WaitPid,                             # the running app, which closes itself
    [string]$Version,
    [Parameter(Mandatory)] [string]$StateDir
)
$ErrorActionPreference = 'Stop'
$log = Join-Path $StateDir 'watcher.log'
function Write-UpdateLog([string]$m) { Add-Content -Path $log -Value ('{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $m) -Encoding UTF8 }

# the files that make up the app; README comes from team\README.md (repo) or ..\README.md (team zip)
# $files = 'JiraTicketWatch.ps1', 'JiraEvents.ps1', 'Set-JiraToken.ps1', 'Install-Autostart.ps1', 'Start Jira Ticket Watch.cmd', 'Update-App.ps1'   # before 2026-12-23
# 2026-12-23 (1.5.0): OutputMessenger.ps1 added
$files = 'JiraTicketWatch.ps1', 'JiraEvents.ps1', 'OutputMessenger.ps1', 'Set-JiraToken.ps1', 'Install-Autostart.ps1', 'Start Jira Ticket Watch.cmd', 'Update-App.ps1'
$readme = @((Join-Path $Source 'team\README.md'), (Join-Path (Split-Path $Source) 'README.md')) | Where-Object { Test-Path $_ } | Select-Object -First 1

if ($WaitPid) { try { Wait-Process -Id $WaitPid -Timeout 60 -ErrorAction Stop } catch { } }
Start-Sleep -Milliseconds 500

$backup = Join-Path $StateDir 'update\previous'
$ok = $true
try {
    if (Test-Path $backup) { Remove-Item $backup -Recurse -Force }
    New-Item -ItemType Directory -Force $backup | Out-Null
    foreach ($f in @($files) + 'README.md') { $p = Join-Path $Target $f; if (Test-Path $p) { Copy-Item $p $backup -Force } }
    foreach ($f in $files) { $p = Join-Path $Source $f; if (Test-Path $p) { Copy-Item $p $Target -Force } }
    if ($readme) { Copy-Item $readme (Join-Path $Target 'README.md') -Force }
    Set-Content -Path (Join-Path $StateDir 'update\updated.txt') -Value $Version -Encoding ASCII
    Write-UpdateLog "Updated to $Version"
}
catch {
    $ok = $false
    Write-UpdateLog "Update to $Version failed ($($_.Exception.Message)); putting the previous version back"
    Get-ChildItem $backup -File -ErrorAction SilentlyContinue | ForEach-Object { Copy-Item $_.FullName $Target -Force -ErrorAction SilentlyContinue }
}

# 2026-12-21: copies set to start at sign-in (Startup shortcut pointing here) also get the Task Scheduler task,
# which Install-Autostart.ps1 adds since 1.3.1; Startup-folder programs can start very late on some PCs
if ($ok) {
    try {
        $lnkPath = Join-Path ([Environment]::GetFolderPath('Startup')) 'Jira Ticket Watch.lnk'
        $hasTask = Get-ScheduledTask -TaskName 'Jira Ticket Watch' -ErrorAction SilentlyContinue
        # if ((Test-Path $lnkPath) -and -not $hasTask -and ...) {   # before 2026-12-22
        # 2026-12-22 (1.4.1): a task from 1.3.1 or 1.4.0 has no -Auto and no 5-minute check; make it again with them
        $oldTask = $hasTask -and @($hasTask.Actions | Where-Object { $_.Arguments -like "*$(Join-Path $Target 'JiraTicketWatch.ps1')*" -and $_.Arguments -notlike '* -Auto*' }).Count
        if ((Test-Path $lnkPath) -and (-not $hasTask -or $oldTask) -and (Test-Path (Join-Path $Target 'Install-Autostart.ps1'))) {
            $lnkArgs = (New-Object -ComObject WScript.Shell).CreateShortcut($lnkPath).Arguments
            if ($lnkArgs -like "*$(Join-Path $Target 'JiraTicketWatch.ps1')*") {
                & (Join-Path $Target 'Install-Autostart.ps1') | Out-Null
                # Write-UpdateLog 'Added the Task Scheduler sign-in task'   # before 2026-12-22
                Write-UpdateLog $(if ($oldTask) { 'Sign-in task updated: it also restarts the app if it stops' } else { 'Added the Task Scheduler sign-in task' })
            }
        }
    }
    catch { Write-UpdateLog "Could not add the sign-in task: $($_.Exception.Message)" }
}

# start the app again (the new version, or the old one if the copy failed)
# Start-Process -FilePath "$env:WINDIR\System32\conhost.exe" -ArgumentList "--headless powershell.exe ... -File JiraTicketWatch.ps1" -WorkingDirectory $Target   # before 2026-12-22
# 2026-12-22: through the sign-in task if this copy has one, so its 5-minute check sees the app running; otherwise directly
Remove-Item (Join-Path $StateDir 'update\updating.txt') -Force -ErrorAction SilentlyContinue
$main = Join-Path $Target 'JiraTicketWatch.ps1'
$started = $false
try {
    $task = Get-ScheduledTask -TaskName 'Jira Ticket Watch' -ErrorAction SilentlyContinue
    if ($task -and @($task.Actions | Where-Object { $_.Arguments -like "*$main*" }).Count) {
        Start-ScheduledTask -TaskName 'Jira Ticket Watch' -ErrorAction Stop
        for ($i = 0; $i -lt 40 -and -not $started; $i++) {   # up to 20 seconds
            Start-Sleep -Milliseconds 500
            $m = $null
            if ([Threading.Mutex]::TryOpenExisting('Local\ADH.JiraTicketWatch', [ref]$m)) { $m.Dispose(); $started = $true }
        }
    }
}
catch { Write-UpdateLog "The sign-in task could not start the app ($($_.Exception.Message)); starting it directly" }
if (-not $started) {
    $auto = if ((Get-Content -Raw $main) -match '\[switch\]\$Auto\b') { ' -Auto' } else { '' }   # a version put back may not know -Auto
    Start-Process -FilePath "$env:WINDIR\System32\conhost.exe" -ArgumentList "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File `"$main`"$auto" -WorkingDirectory $Target
}
# the downloaded copy (update\vX.Y.Z) is cleared by the app on its next start
