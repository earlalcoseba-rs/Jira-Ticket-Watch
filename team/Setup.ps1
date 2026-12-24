<#
  Jira Ticket Watch - setup (run Setup.cmd, not this file directly)
  Written by Claude on 2026-12-16 for Earl Alcoseba's team.

  1. Copies the app to %LOCALAPPDATA%\Programs\Jira Ticket Watch (your own copy, not a shared folder)
  2. Starts it now and every time you sign in to Windows
  3. The app then opens a window to sign in to Jira (your site, email and your own API token)

  Running it again updates the app and keeps your settings and token.
#>
$ErrorActionPreference = 'Stop'
$src     = Join-Path $PSScriptRoot 'app'
$install = Join-Path $env:LOCALAPPDATA 'Programs\Jira Ticket Watch'
$data    = Join-Path $env:LOCALAPPDATA 'JiraTicketWatch'

function Write-Step([string]$t) { Write-Host ''; Write-Host $t -ForegroundColor Cyan }

Write-Host 'Jira Ticket Watch setup' -ForegroundColor White
Write-Host 'Pops up a card within about 30 seconds when someone comments on or changes a Jira ticket assigned to you or reported by you. No Outlook needed.'

# files from a downloaded zip are marked as "from the internet"; clear that so Windows lets them run
Get-ChildItem -Path $PSScriptRoot -Recurse -File | Unblock-File -ErrorAction SilentlyContinue


Write-Step 'Installing the app...'
# 2026-12-22: pause its sign-in task first, or its 5-minute check could start the app while files are copied
# (Install-Autostart.ps1, below, makes the task again)
Get-ScheduledTask -TaskName 'Jira Ticket Watch' -ErrorAction SilentlyContinue |
    Where-Object { @($_.Actions | Where-Object { $_.Arguments -like "*$install*" }).Count } |
    Disable-ScheduledTask -ErrorAction SilentlyContinue | Out-Null
# stop an older copy of the app (yours, from a previous setup) so its files can be replaced
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
    Where-Object { $_.CommandLine -like "*$install*JiraTicketWatch.ps1*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Seconds 1
New-Item -ItemType Directory -Force $install | Out-Null
Copy-Item -Path (Join-Path $src '*') -Destination $install -Recurse -Force
Copy-Item -Path (Join-Path $PSScriptRoot 'README.md') -Destination $install -Force
Write-Host "Installed to $install"

# 2026-12-17: the sign-in moved into the app: on its first start it opens a "Sign in to Jira" window (site, email,
# token, checked with Jira). Before that, setup asked for them here, in this PowerShell window:
# Write-Step 'Connecting to your Jira account...'
# $tokenPath = Join-Path $data 'jira-token.bin'
# $runToken = $true
# if (Test-Path $tokenPath) {
#     $ans = Read-Host 'A Jira token is already saved on this PC. Keep it? (Y/n)'
#     if ($ans -notmatch '^[nN]') { $runToken = $false; Write-Host 'Keeping your saved token.' }
# }
# while ($runToken) {
#     Write-Host 'A browser tab opens where you create a Jira API token. Only you see it; it is saved encrypted for your Windows login.'
#     & (Join-Path $install 'Set-JiraToken.ps1')
#     if (Test-Path $tokenPath) { break }
#     $ans = Read-Host 'The token was not saved. Try again? (Y/n)'
#     if ($ans -match '^[nN]') {
#         Write-Host 'Continuing without it. The app needs the token: it shows no updates until you add one.' -ForegroundColor Yellow
#         Write-Host "Add it later by running: $install\Set-JiraToken.ps1" -ForegroundColor Yellow
#         break
#     }
# }


Write-Step 'Starting it at sign-in...'
# & (Join-Path $install 'Install-Autostart.ps1') | Out-Null   # before 2026-12-21
# Write-Host 'Done: it starts each time you sign in to Windows, and it is in the Start menu as "Jira Ticket Watch".'   # before 2026-12-21
$auto = & (Join-Path $install 'Install-Autostart.ps1') | Out-String
Write-Host 'Done: it starts each time you sign in to Windows, and it is in the Start menu as "Jira Ticket Watch".'
if ($auto -match 'Could not add the Task Scheduler task') { Write-Host 'Note: Windows would not add the Task Scheduler task, so it starts from the Startup folder only. On some PCs that can take several minutes after sign-in.' -ForegroundColor Yellow }

Write-Step 'Starting the app now...'
Start-Process -FilePath "$env:WINDIR\System32\conhost.exe" -ArgumentList "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File `"$install\JiraTicketWatch.ps1`"" -WorkingDirectory $install
Start-Sleep -Seconds 6
$running = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -like "*$install*JiraTicketWatch.ps1*" }).Count
if ($running) {
    Write-Host 'Running. Look for the envelope icon in the system tray (it may be under the ^ arrow).' -ForegroundColor Green
    # if (-not (Test-Path (Join-Path $data 'jira-token.bin'))) { Write-Host 'A "Sign in to Jira" window opens next: fill in your Jira site, email and API token there.' -ForegroundColor Green }   # before 2026-12-24 (after 1.5.6)
    # 2026-12-24 (after 1.5.6): a new install opens the first-time setup (sign-in, then a few choices)
    if (-not (Test-Path (Join-Path $data 'jira-token.bin'))) { Write-Host 'A "Welcome" window opens next: sign in to Jira there (site, email, API token) and pick how the app works. It starts watching once you finish.' -ForegroundColor Green }
}
else { Write-Host "It did not start. Details may be in $data\watcher.log" -ForegroundColor Red }

Write-Host ''
# Write-Host 'Try it: right-click the tray icon for Recent updates, Today''s briefing, Theme (light / dark) and Settings.'   # before 2026-12-24 (after 1.5.6): the menu changed in 1.5.4
Write-Host 'Try it: click the tray icon to check for updates now; right-click it for Recent updates, the Daily brief and Settings.'
Write-Host 'To send yourself a sample card, run:'
Write-Host "  powershell -ExecutionPolicy Bypass -File `"$install\JiraTicketWatch.ps1`" -TestToast"
