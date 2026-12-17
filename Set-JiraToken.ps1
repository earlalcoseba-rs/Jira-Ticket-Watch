<#
  Connects Jira Ticket Watch to your Jira account with an API token. The app needs it:
  every update it shows comes from Jira (your tickets, what people wrote, field changes),
  and it builds the morning briefing.

  Run it in a PowerShell window:
      powershell -ExecutionPolicy Bypass -File Set-JiraToken.ps1

  The token is saved encrypted for your Windows login only, in
  %LOCALAPPDATA%\JiraTicketWatch\jira-token.bin (never in a shared or OneDrive folder).
  Remove it:  powershell -ExecutionPolicy Bypass -File Set-JiraToken.ps1 -Remove

  2026-12-16 (team version): also saves your Jira name, and writes your settings to
  %LOCALAPPDATA%\JiraTicketWatch\settings.json unless a settings.json sits next to this script.
#>
param([switch]$Remove)

$stateDir  = Join-Path $env:LOCALAPPDATA 'JiraTicketWatch'
$tokenPath = Join-Path $stateDir 'jira-token.bin'
# $settings  = Join-Path $PSScriptRoot 'settings.json'   # before 2026-12-16: settings always next to the script
$settings  = if (Test-Path (Join-Path $PSScriptRoot 'settings.json')) { Join-Path $PSScriptRoot 'settings.json' } else { Join-Path $stateDir 'settings.json' }
New-Item -ItemType Directory -Force $stateDir | Out-Null

if ($Remove) { Remove-Item $tokenPath -ErrorAction SilentlyContinue; 'Token removed.'; return }

Write-Host 'Opening the Atlassian page where you create an API token...'
Start-Process 'https://id.atlassian.com/manage-profile/security/api-tokens'
Write-Host 'Click "Create API token", name it "Jira Ticket Watch", copy it, then paste it below.'

$email = Read-Host 'Your Atlassian sign-in email'
$token = Read-Host 'Paste the API token (hidden)' -AsSecureString
if (-not $email -or $token.Length -eq 0) { 'Nothing saved.'; return }

# check it works before saving
$bstr  = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($token)
$plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
[Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
$auth  = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("${email}:$plain"))
$plain = $null
$site  = 'yourcompany.atlassian.net'
if (Test-Path $settings) { $s = Get-Content -Raw -Encoding UTF8 $settings | ConvertFrom-Json; if ($s.JiraSite) { $site = $s.JiraSite } }
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $me = Invoke-RestMethod -Uri "https://$site/rest/api/3/myself" -Headers @{ Authorization = "Basic $auth"; Accept = 'application/json' }
}
catch { Write-Host "That did not work: $($_.Exception.Message)" -ForegroundColor Red; 'Nothing saved.'; return }

$token | ConvertFrom-SecureString | Set-Content $tokenPath
# your email and Jira name go into your settings (the app adds the other settings on its first run)
$s = if (Test-Path $settings) { Get-Content -Raw -Encoding UTF8 $settings | ConvertFrom-Json } else { New-Object psobject }
foreach ($kv in @(@('JiraEmail', $email), @('MyName', [string]$me.displayName))) {
    if ($s.PSObject.Properties[$kv[0]]) { $s.($kv[0]) = $kv[1] } else { $s | Add-Member NoteProperty $kv[0] $kv[1] }
}
ConvertTo-Json -InputObject $s -Depth 4 | Set-Content -Encoding UTF8 $settings
Write-Host "Saved. Signed in to Jira as $($me.displayName). The app will sync your ticket list within 10 minutes (or use 'Your tickets...' > 'Sync from Jira')." -ForegroundColor Green
