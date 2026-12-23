<#
  Builds the zip to share with the team: Team package\Jira Ticket Watch.zip
  Written by Claude on 2026-12-16. Run it again after changing the app to make a new zip.

      powershell -ExecutionPolicy Bypass -File Build-TeamPackage.ps1

  The zip holds the app and the team setup (team\ folder), but none of your own files:
  no settings.json, no seed-tickets.json, and nothing from %LOCALAPPDATA% (token, history, tickets).
#>
$ErrorActionPreference = 'Stop'
$here  = $PSScriptRoot
$out   = Join-Path $here 'Team package'
$stage = Join-Path ([IO.Path]::GetTempPath()) ('JTW-build-' + [guid]::NewGuid().ToString('N'))
$root  = Join-Path $stage 'Jira Ticket Watch'
$app   = Join-Path $root 'app'
New-Item -ItemType Directory -Force $app, $out | Out-Null

foreach ($f in 'Setup.cmd', 'Setup.ps1', 'Uninstall.cmd', 'Uninstall.ps1', 'README.md') { Copy-Item (Join-Path $here "team\$f") $root }
# foreach ($f in 'JiraTicketWatch.ps1', 'JiraEvents.ps1', 'Set-JiraToken.ps1', 'Install-Autostart.ps1', 'Start Jira Ticket Watch.cmd') { Copy-Item (Join-Path $here $f) $app }   # before 2026-12-17
# foreach ($f in 'JiraTicketWatch.ps1', 'JiraEvents.ps1', 'Set-JiraToken.ps1', 'Install-Autostart.ps1', 'Start Jira Ticket Watch.cmd', 'Update-App.ps1') { Copy-Item (Join-Path $here $f) $app }   # before 2026-12-23
foreach ($f in 'JiraTicketWatch.ps1', 'JiraEvents.ps1', 'OutputMessenger.ps1', 'Set-JiraToken.ps1', 'Install-Autostart.ps1', 'Start Jira Ticket Watch.cmd', 'Update-App.ps1') { Copy-Item (Join-Path $here $f) $app }   # 2026-12-23 (1.5.0): OutputMessenger.ps1 added

# safety check: nothing personal goes out
$bad = @(Get-ChildItem $root -Recurse -File | Where-Object { $_.Name -in 'settings.json', 'seed-tickets.json', 'tickets.json', 'jira-token.bin', 'history.csv', 'state.json', 'cards.json' })
$me  = (Get-Content -Raw -Encoding UTF8 (Join-Path $here 'settings.json') | ConvertFrom-Json).JiraEmail
if ($me) { $bad += @(Get-ChildItem $root -Recurse -File | Where-Object { (Get-Content -Raw $_.FullName) -match [regex]::Escape($me) }) }
if ($bad.Count) { Remove-Item $stage -Recurse -Force; throw "Stopped: personal data found in $($bad.Name -join ', ')" }

$zip = Join-Path $out 'Jira Ticket Watch.zip'
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path $root -DestinationPath $zip
Remove-Item $stage -Recurse -Force
"Built $zip"
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::OpenRead($zip).Entries | ForEach-Object { "  $($_.FullName)  ($($_.Length) bytes)" }
