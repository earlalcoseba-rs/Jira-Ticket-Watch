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
# param([switch]$Remove)   # before 2026-12-17
param([switch]$Remove, [switch]$NoBrowser)   # -NoBrowser: don't open the token page again (2026-12-17)

$stateDir  = Join-Path $env:LOCALAPPDATA 'JiraTicketWatch'
$tokenPath = Join-Path $stateDir 'jira-token.bin'
# $settings  = Join-Path $PSScriptRoot 'settings.json'   # before 2026-12-16: settings always next to the script
$settings  = if (Test-Path (Join-Path $PSScriptRoot 'settings.json')) { Join-Path $PSScriptRoot 'settings.json' } else { Join-Path $stateDir 'settings.json' }
New-Item -ItemType Directory -Force $stateDir | Out-Null

if ($Remove) { Remove-Item $tokenPath -ErrorAction SilentlyContinue; 'Token removed.'; return }

if (-not $NoBrowser) {
    Write-Host 'Opening the Atlassian page where you create an API token...'
    Start-Process 'https://id.atlassian.com/manage-profile/security/api-tokens'
}
# Write-Host 'Click "Create API token", name it "Jira Ticket Watch", copy it, then paste it below.'   # before 2026-12-17
Write-Host 'Check that page is signed in with your WORK Atlassian account (top right).'
Write-Host 'Click "Create API token" (not "with scopes"), name it "Jira Ticket Watch", copy it, then paste it below.'
Write-Host 'To paste into the hidden prompt, right-click in this window (or Ctrl+V), once, then press Enter.'

# 2026-12-17: the Jira site is asked for (and saved) instead of assumed, so any company's Jira works
$site = ''
if (Test-Path $settings) { try { $s0 = Get-Content -Raw -Encoding UTF8 $settings | ConvertFrom-Json; if ($s0.JiraSite) { $site = [string]$s0.JiraSite } } catch { } }
$prompt = if ($site) { "Your Jira site (press Enter to keep $site)" } else { 'Your Jira site, as in the address bar (for example yourcompany.atlassian.net)' }
$typed = (Read-Host $prompt).Trim()
if ($typed) {
    # accept a pasted address: drop https://, any path, and add .atlassian.net to a bare name
    $typed = ($typed -replace '^[a-zA-Z]+://', '' -split '[/?#]')[0].Trim().ToLower()
    if ($typed -notmatch '\.') { $typed = "$typed.atlassian.net" }
    $site = $typed
}
if (-not $site) { 'Nothing saved (no Jira site given).'; return }

# $email = Read-Host 'Your Atlassian sign-in email'   # before 2026-12-17: a stray space broke sign-in
$email = (Read-Host 'Your work Atlassian sign-in email').Trim()
$token = Read-Host 'Paste the API token (hidden)' -AsSecureString
if (-not $email -or $token.Length -eq 0) { 'Nothing saved.'; return }

# check it works before saving
$bstr  = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($token)
$plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
[Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
# 2026-12-17: drop spaces or line breaks picked up when copying the token; save the cleaned token
$plain = $plain.Trim()
if (-not $plain) { 'Nothing saved.'; return }
$token = ConvertTo-SecureString $plain -AsPlainText -Force
$auth  = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("${email}:$plain"))
$plain = $null
# before 2026-12-17 one company's Jira site was built in here; now asked for above
# if (Test-Path $settings) { $s = Get-Content -Raw -Encoding UTF8 $settings | ConvertFrom-Json; if ($s.JiraSite) { $site = $s.JiraSite } }
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $me = Invoke-RestMethod -Uri "https://$site/rest/api/3/myself" -Headers @{ Authorization = "Basic $auth"; Accept = 'application/json' }
}
# catch { Write-Host "That did not work: $($_.Exception.Message)" -ForegroundColor Red; 'Nothing saved.'; return }   # before 2026-12-17
catch {
    # 2026-12-17: say what usually causes each failure, so people can fix it themselves
    $code = $null; if ($_.Exception.Response) { $code = [int]$_.Exception.Response.StatusCode }
    Write-Host "That did not work: $($_.Exception.Message)" -ForegroundColor Red
    if ($code -eq 401) {
        Write-Host "Jira did not accept this email and token together ($email). Check:" -ForegroundColor Yellow
        Write-Host '  1. The token page was signed in with your WORK Atlassian account when you created the token.'
        Write-Host '     (A browser signed in to a personal Atlassian account makes a token for that account.)'
        Write-Host "  2. The email is the one you use to sign in to $site, not a personal email."
        Write-Host '  3. You clicked "Create API token", not "Create API token with scopes" (scoped tokens do not work here).'
        Write-Host '  4. The whole token was pasted: copy it again and paste once with right-click.'
        Write-Host "  5. $site is your company's Jira address (as in your browser's address bar when you open Jira)."
        Write-Host '  If all of these are right, your company may block tokens from outside its network: ask your Atlassian admin.'
    }
    elseif ($code -eq 403) {
        Write-Host "Jira knows you but refused access to $site. Your company may allow tokens only from its network or" -ForegroundColor Yellow
        Write-Host 'devices, or your account has no Jira access there: ask your Atlassian admin.' -ForegroundColor Yellow
    }
    elseif ($code -eq 404) {
        Write-Host "There is no Jira at $site. Check the address: open Jira in your browser and copy the part before the first /" -ForegroundColor Yellow
        Write-Host '(for example yourcompany.atlassian.net).' -ForegroundColor Yellow
    }
    elseif (-not $code) {
        Write-Host "Could not reach $site. Check the internet connection (and VPN, if you use one), then try again." -ForegroundColor Yellow
    }
    Write-Host 'Try again:  powershell -ExecutionPolicy Bypass -File "' -NoNewline; Write-Host "$PSCommandPath`" -NoBrowser"
    'Nothing saved.'; return
}

$token | ConvertFrom-SecureString | Set-Content $tokenPath
# your email and Jira name go into your settings (the app adds the other settings on its first run)
$s = if (Test-Path $settings) { Get-Content -Raw -Encoding UTF8 $settings | ConvertFrom-Json } else { New-Object psobject }
# foreach ($kv in @(@('JiraEmail', $email), @('MyName', [string]$me.displayName))) {   # before 2026-12-17
# 2026-12-17: MyAccountId too, so a change of account doesn't keep the previous person's id (the app leaves out "your own" updates by it)
foreach ($kv in @(@('JiraSite', $site), @('JiraEmail', $email), @('MyName', [string]$me.displayName), @('MyAccountId', [string]$me.accountId))) {
    if ($s.PSObject.Properties[$kv[0]]) { $s.($kv[0]) = $kv[1] } else { $s | Add-Member NoteProperty $kv[0] $kv[1] }
}
ConvertTo-Json -InputObject $s -Depth 4 | Set-Content -Encoding UTF8 $settings
Write-Host "Saved. Signed in to Jira as $($me.displayName). The app will sync your ticket list within 10 minutes (or use 'Your tickets...' > 'Sync from Jira')." -ForegroundColor Green
