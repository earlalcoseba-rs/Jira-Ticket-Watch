<#
  Jira Ticket Watch
  -----------------
  Sits in the system tray and checks Jira every 30 seconds for new comments and changes on
  the tickets assigned to you or reported by you (plus projects in AlwaysIncludeProjects, and @mentions on
  tickets you watch). No Outlook needed. Each update shows a card in the bottom-right corner
  that stays until you close it. Show more reads the whole note; Open ticket opens Jira.
  Weekdays at 8:00 it also shows a briefing of your open tickets.

  Written by Claude on 2026-12-17 for Earl Alcoseba, from Jira Mail Watcher (which read Jira
  emails in classic Outlook). Which updates count, and why, lives in JiraEvents.ps1.
  Needs a Jira API token: run Set-JiraToken.ps1 once.

  Files
    JiraTicketWatch.ps1        this app
    JiraEvents.ps1             which Jira updates become notifications (tested by tests\JiraEvents.Tests.ps1)
    OutputMessenger.ps1        reads your Output Messenger messages, if you use it (tested by tests\OutputMessenger.Tests.ps1)
    settings.json            your settings (created on first run, safe to edit)
    seed-tickets.json          your tickets as of 2026-12-16, used on first run only
    %LOCALAPPDATA%\JiraTicketWatch\
        tickets.json           the live list of your tickets
        history.csv            every notification shown
        jira-token.bin         Jira API token (required), encrypted for your Windows login only
        watcher.log            errors
        cards.json             notification cards still open (shown again after a restart)

  Run it:   Start Jira Ticket Watch.cmd
  Test it:  powershell -NoProfile -ExecutionPolicy Bypass -File JiraTicketWatch.ps1 -Once -LookbackHours 24
  Sample:   ... -TestToast                              (one sample card in the running app)
            ... -TestChat                               (one sample Output Messenger card, the purple kind)
  Re-send:  ... -Once -LookbackHours 2 -OnlyKey REP-1941   (a missed notification, as a card)
  Briefing: ... -Briefing                                (open it now)   ... -Once -Briefing (print it)
  Settings: ... -ShowSettings                            (open the settings window in the running app)
#>
[CmdletBinding()]
param(
    [switch]$Once,              # scan one time, print what would be notified, change nothing, then exit (notifies only with -OnlyKey)
    [double]$LookbackHours = 1, # with -Once: how far back to scan
    [switch]$NoToast,           # with -Once: print only, no notifications
    [switch]$TestToast,         # show one sample notification and exit
    [switch]$TestChat,          # show one sample Output Messenger card (purple) in the running app and exit (2026-12-23)
    [string]$OnlyKey,           # with -Once: only this ticket, e.g. REP-1941 (re-sends a missed notification)
    [switch]$Briefing,          # open today's briefing in the running app; with -Once: print its rows instead
    [switch]$ShowSettings,      # open the settings window in the running app (2026-12-17)
    [switch]$ClearCache,        # have the running app clear its cache, as Clear cache in its tray menu does (2026-12-23)
    [switch]$ClearMemory,       # have the running app give back memory, as Clear memory in its tray menu does (2026-12-23)
    [switch]$Auto               # started by Windows, not by you (2026-12-22): sign-in, and the check every 5 minutes that restarts it
)

$ErrorActionPreference = 'Stop'

# 2026-12-22 (1.4.1), auto-restart: the Task Scheduler task runs this with -Auto every 5 minutes. It ends here, before
# anything is loaded, when the app is running, when you closed it with Exit during this Windows sign-in, or while an
# update is copying files. (Task Scheduler's own "restart on failure" didn't bring the app back when tested.)
function Get-SignInId { try { [string](& "$env:WINDIR\System32\whoami.exe" /logonid) } catch { '' } }   # new at each Windows sign-in
if ($Auto) {
    $autoMutex = $null
    if ([Threading.Mutex]::TryOpenExisting('Local\ADH.JiraTicketWatch', [ref]$autoMutex)) { $autoMutex.Dispose(); return }
    $autoClosed = Join-Path $env:LOCALAPPDATA 'JiraTicketWatch\closed.txt'
    if ((Test-Path $autoClosed) -and ([string](Get-Content $autoClosed -TotalCount 1) -eq (Get-SignInId))) { return }
    $autoUpdating = Get-Item (Join-Path $env:LOCALAPPDATA 'JiraTicketWatch\update\updating.txt') -ErrorAction SilentlyContinue
    if ($autoUpdating -and $autoUpdating.LastWriteTime -gt (Get-Date).AddMinutes(-5)) { return }
}

Add-Type -AssemblyName System.Windows.Forms, System.Drawing, Microsoft.VisualBasic
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# Notification cards (added 2026-12-16): a window that stays on top without taking the keyboard
# focus away from what you are typing, plus the Windows call that says whether Do not disturb,
# a presentation or a full-screen app is on.
$script:CardsAvailable = $true
try {
    if (-not ('JMW.CardForm' -as [type])) {
        Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
namespace JMW {
    public class CardForm : Form {
        protected override bool ShowWithoutActivation { get { return true; } }
        protected override CreateParams CreateParams {
            get {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000 | 0x00000080 | 0x00000008;   // no activate, tool window (not in Alt+Tab), topmost
                return cp;
            }
        }
        [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
        protected override void OnHandleCreated(EventArgs e) {
            base.OnHandleCreated(e);
            try { int round = 2; DwmSetWindowAttribute(Handle, 33, ref round, 4); } catch { }   // Windows 11 rounded corners
        }
    }
    public static class Shell {
        [DllImport("shell32.dll")] public static extern int SHQueryUserNotificationState(out int state);
    }
}
'@
    }
}
catch { $script:CardsAvailable = $false }

$AppName  = 'Jira Ticket Watch'
# 2026-12-29 (1.5.8), Earl: "in the about, can you add the repo where this can be downloaded". Who made the app and
# where it is published, shown under Settings > About. $AppHome stays the same when someone points UpdateRepo at a
# copy of their own.
$AppAuthor = 'Earl Alcoseba'
$AppHome   = 'https://github.com/earlalcoseba-rs/Jira-Ticket-Watch'
$AppId    = 'ADH.JiraTicketWatch'
$AppDir   = $PSScriptRoot
$StateDir = Join-Path $env:LOCALAPPDATA 'JiraTicketWatch'
New-Item -ItemType Directory -Force $StateDir | Out-Null

# 2026-12-16, team version: settings live with each person's own data, in %LOCALAPPDATA%\JiraTicketWatch.
# Earl's original copy keeps using the settings.json next to the script, if it is there.
# $SettingsPath = Join-Path $AppDir 'settings.json'
$SettingsPath = if (Test-Path (Join-Path $AppDir 'settings.json')) { Join-Path $AppDir 'settings.json' } else { Join-Path $StateDir 'settings.json' }
$SeedPath     = Join-Path $AppDir 'seed-tickets.json'
$TicketsPath  = Join-Path $StateDir 'tickets.json'
$StatePath    = Join-Path $StateDir 'state.json'
$HistoryPath  = Join-Path $StateDir 'history.csv'
$TokenPath    = Join-Path $StateDir 'jira-token.bin'
$LogPath      = Join-Path $StateDir 'watcher.log'
$IconPngPath  = Join-Path $StateDir 'icon.png'
$CardsPath    = Join-Path $StateDir 'cards.json'   # notification cards still open, shown again after a restart
$InboxDir     = Join-Path $StateDir 'inbox'        # -TestToast / -Once -OnlyKey drop cards here for the running app
# 2026-12-17 (version 1.2.0): Remind me later, Focus mode and next-step notes
$SnoozePath   = Join-Path $StateDir 'reminders.json'   # cards put away with Remind me later, and when they come back
$FocusPath    = Join-Path $StateDir 'focus.json'       # a focus session in progress, and the updates it is holding
$NotesPath    = Join-Path $StateDir 'next-steps.json'  # your next-step note per ticket
$FocusLogPath = Join-Path $StateDir 'focus-log.csv'    # 1.3.0: each finished focus session (for Your progress)
# 2026-12-22 (1.4.1), auto-restart; both hold the id of the Windows sign-in
$RunningPath  = Join-Path $StateDir 'running.txt'      # there while the app runs; still there at the next start = it stopped unexpectedly
$ClosedPath   = Join-Path $StateDir 'closed.txt'       # you chose Exit: don't start it again until your next sign-in
# 2026-12-24 (after 1.5.6), first-time setup
$SetupMarkPath = Join-Path $StateDir 'setup.started'   # there from the moment the first-time setup opens until it is finished

# 2026-12-17: the version, for updates. Raise it for each release, and tag the commit to match (v1.1.0 for '1.1.0');
# installed copies pick up the highest vX.Y.Z tag on GitHub (see "updates" below).
# $AppVersion = '1.1.0'   # 2026-12-17: updates, sign-in window
# $AppVersion = '1.2.0'   # 2026-12-17: Remind me later, Focus mode, next-step notes
# $AppVersion = '1.3.0'   # 2026-12-17: Your progress (week and month to date, past periods)
# $AppVersion = '1.3.1'   # 2026-12-21: start at sign-in through Task Scheduler too; on/off in Settings
# $AppVersion = '1.4.0'   # 2026-12-21: one window with tabs (Daily brief, weekly, monthly); background loading and cache
# $AppVersion = '1.4.1'   # 2026-12-22: restarts by itself if it stops; Recent updates and Your tickets open only once
# $AppVersion = '1.5.0'   # 2026-12-23: Output Messenger messages as purple cards (with suggested replies), in Recent updates and in the briefing
# $AppVersion = '1.5.1'   # 2026-12-23: Settings with tabs down the left (fits a laptop screen, no scrollbars); My progress no longer scrolls sideways
# $AppVersion = '1.5.2'   # 2026-12-23: every chat message is listed, viewed or not; Clear viewed chats; Open chat also when Output Messenger is in the tray
# $AppVersion = '1.5.3'   # 2026-12-24: a chat message Output Messenger left marked unread for good no longer stays in the briefing
# $AppVersion = '1.5.4'   # 2026-12-24: a click on the tray icon checks now and says what it found; shorter tray menu; Clear cache and Clear memory under Settings > Maintenance
# $AppVersion = '1.5.5'   # 2026-12-24: how long the note after a click on the tray icon stays is a setting (Settings > Notifications)
# $AppVersion = '1.5.6'   # 2026-12-24: setting for a card for every chat message you receive, also ones read right away (Settings > Output Messenger)
# $AppVersion = '1.5.7'   # 2026-12-24: first-time setup on a new install (sign in, choose how it works) before the app starts watching; Run setup again under Settings > Maintenance
# $AppVersion = '1.5.8'   # 2026-12-29: Settings > About (version, who made the app, the page it can be downloaded from, Copy link)
# $AppVersion = '1.5.9'   # 2026-12-30: copy a card's text (Copy link, right-click menu); the morning briefing is a short summary with buttons for the Daily brief and your progress
# $AppVersion = '1.6.0'   # 2027-01-01: a number on the briefing opens the Daily brief showing only those tickets (filter chips, Show all); the window and the lists open at the right of the screen
# $AppVersion = '1.6.1'   # 2027-01-01: Check for updates is back in the tray menu
$AppVersion = '1.6.2'     # 2027-01-01: the Daily brief tab no longer repeats under its chips which tickets are overdue, due next and waiting

$Arrow = [string][char]0x2192   # right arrow, kept out of the file so it stays plain ASCII
$Dot   = [string][char]0x00B7   # middle dot

. (Join-Path $AppDir 'JiraEvents.ps1')   # which Jira updates become notifications, and why
# 1.5.0 (2026-12-23): Output Messenger messages. The file is optional: without it the app works as before.
$OmScript = Join-Path $AppDir 'OutputMessenger.ps1'
$script:OmLoaded = Test-Path $OmScript
if ($script:OmLoaded) { . $OmScript } else { function Test-OmEvent($e) { $false } }

# first run on a PC that had Jira Mail Watcher: bring over its settings, token, ticket list and history
function Copy-FromMailWatcher {
    $old = Join-Path $env:LOCALAPPDATA 'JiraMailWatcher'
    if (-not (Test-Path $old)) { return }
    if ((Test-Path (Join-Path $StateDir 'settings.json')) -or (Test-Path $TokenPath) -or (Test-Path $TicketsPath)) { return }
    $copied = @()
    foreach ($f in 'settings.json', 'jira-token.bin', 'tickets.json', 'history.csv') {
        $src = Join-Path $old $f
        if (Test-Path $src) { Copy-Item $src (Join-Path $StateDir $f); $copied += $f }
    }
    $sp = Join-Path $StateDir 'settings.json'
    if (Test-Path $sp) {
        try {
            $o = Get-Content -Raw -Encoding UTF8 $sp | ConvertFrom-Json
            $o.PSObject.Properties.Remove('JiraSender')
            if ($o.PSObject.Properties['CheckEverySeconds'] -and [int]$o.CheckEverySeconds -eq 15) { $o.CheckEverySeconds = 30 }
            $o | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 $sp
        }
        catch { }
    }
    if ($copied.Count) { Write-Log "Copied settings, token and tickets from Jira Mail Watcher ($($copied -join ', '))" }
}

# ---------------------------------------------------------------- settings
$Defaults = [ordered]@{
    # before 2026-12-17 one company's Jira site was built in here; it now comes from settings.json
    JiraSite                      = ''   # your company's Jira, e.g. yourcompany.atlassian.net (Set-JiraToken.ps1 asks for it)
    MyName                        = ''   # your name as Jira shows it (filled in from Jira)
    MyAccountId                   = ''   # your Jira account id (filled in from Jira), so your own updates are left out
    CheckEverySeconds             = 30
    IncludeMentionsOnOtherTickets = $true
    # AlwaysIncludeProjects       = @('HELPDESK')   # before 2026-12-17: one company's IT project was built in
    AlwaysIncludeProjects         = @()   # project keys whose updates always count as yours, e.g. @('HELPDESK')
    IgnoreActors                  = @()
    MaxSeparateNotifications      = 3
    CatchUpHours                  = 12
    JiraEmail                     = ''
    RefreshTicketsEveryMinutes    = 10
    RefreshJql                    = '(assignee = currentUser() OR reporter = currentUser()) AND (statusCategory != Done OR updated >= -60d)'
    NotificationStyle             = 'cards'   # 'cards' (stay until closed) or 'toasts' (Windows notifications)
    MaxVisibleCards               = 5
    CardOpacity                   = 0.85      # 1 = solid; lower = more see-through
    CardSound                     = $true
    Theme                         = 'system'  # 'light', 'dark' or 'system' (match Windows)
    Briefing                      = $true     # morning briefing of your open tickets
    BriefingTime                  = '08:00'
    BriefingWeekdaysOnly          = $true     # Monday to Friday
    BriefingOpacity               = 0.97      # the briefing is a list to read, so almost solid
    BriefingFull                  = $false    # 2026-12-30 (after 1.5.8): $false = the morning briefing is a short summary with buttons; $true = it lists every ticket, as before
    BriefingJql                   = '(assignee = currentUser() OR reporter = currentUser()) AND statusCategory != Done'
    AutoUpdate                    = $true     # 2026-12-17: install new versions from GitHub by itself, then restart
    UpdateRepo                    = 'earlalcoseba-rs/Jira-Ticket-Watch'   # where new versions come from (GitHub tags vX.Y.Z)
    UpdateCheckHours              = 6
    # 1.3.0, Your progress: which tickets are documentation (Confluence pages you create count too)
    DocumentationJql              = 'summary ~ "documentation"'
    # 1.5.0 (2026-12-23): Output Messenger. Off until you turn it on in Settings, because it reads your own chat
    # messages from this PC. Does nothing on a PC without Output Messenger.
    OutputMessenger               = $false    # unread messages as purple cards, in Recent updates and in the briefing
    OutputMessengerDays           = 14        # the briefing lists unread messages from this many days back
    OutputMessengerReplies        = $true     # suggested replies on the purple cards: click one to copy it (stock replies, no AI)
    # 2026-12-23 (after 1.5.1): true = a chat leaves Recent updates by itself once you have viewed it in Output Messenger.
    # false = every message you receive stays listed until you press Clear viewed chats in Recent updates.
    OutputMessengerClearViewed    = $false
    # 2026-12-24 (after 1.5.4): seconds the note stays that a click on the tray icon shows ("No new updates"); 2 to 60
    CheckNoteSeconds              = 5
    # 2026-12-24 (after 1.5.5): true = a purple card for every message you receive, also one you have read by the time
    # the app checks (the chat was open). Such a card stays until you close it. false = a card only for unread messages.
    OutputMessengerCardAll        = $false
    # 2026-12-24 (after 1.5.6): true once the first-time setup is finished (or you were signed in before it existed).
    # Until then a new install shows the setup and checks nothing. Settings > Maintenance > Run setup again shows it again.
    SetupDone                     = $false
}

# Break tests, 2026-12-23: a value of the wrong kind in settings.json was taken as it came. "false" in quotes counted
# as true (any text does), which turned Output Messenger ON for someone who had written it off; a word where a number
# goes stopped the check that used it. Get-Settings now makes every true/false and number setting the kind it should be,
# and falls back to the built-in value when it cannot tell.
# ConvertTo-SettingFlag and ConvertTo-SettingNumber are in JiraEvents.ps1 (tested by tests\JiraEvents.Tests.ps1).

$script:SettingsProblem = ''

function Get-Settings {
    $s = [ordered]@{}
    foreach ($k in $Defaults.Keys) { $s[$k] = $Defaults[$k] }
    $help = 'Edit and save; the app picks changes up on its next check. MyName: your name as Jira shows it (filled in from Jira). IncludeMentionsOnOtherTickets: alert when someone @mentions you on any ticket (false = only your own tickets). JiraSite: your company''s Jira address, e.g. yourcompany.atlassian.net (Set-JiraToken.ps1 fills it in). AlwaysIncludeProjects: project keys whose updates are always yours, e.g. ["HELPDESK"] for your own IT requests. CheckEverySeconds: how often Jira is checked. IgnoreActors: names whose updates you do not want, e.g. "Automation for Jira". NotificationStyle: cards (stay until you close them) or toasts (Windows notifications). MaxVisibleCards: cards shown at once. CardOpacity: 1 = solid, lower = more see-through. CardSound: true/false. Theme: light, dark, or system (match Windows). CheckNoteSeconds: how many seconds the note stays that a click on the tray icon shows (2 to 60). Briefing: the weekday morning list of your open tickets (true/false); BriefingTime: when (24-hour, e.g. 08:00); BriefingWeekdaysOnly: Monday to Friday only; BriefingOpacity: 1 = solid; BriefingJql: which tickets it lists. OutputMessenger: true/false (off until you turn it on, here or in Settings), show unread Output Messenger messages as purple cards, in Recent updates and in the briefing (nothing happens on a PC without Output Messenger); OutputMessengerDays: how many days back the briefing looks for unread messages; OutputMessengerReplies: true/false, suggested replies on those cards (click one to copy it, then paste it in the chat); OutputMessengerClearViewed: true/false, true takes a chat out of Recent updates by itself once you have viewed it in Output Messenger (false: it stays until you press Clear viewed chats there); OutputMessengerCardAll: true/false, true shows a card for every message you receive, also one you have already read in an open chat (that card stays until you close it; false: a card only for unread messages). SetupDone: true once the first-time setup is finished; the app sets it (to see the setup again use Settings > Maintenance > Run setup again). BriefingFull: false = the morning briefing is a short summary (four numbers, and buttons for the Daily brief and your weekly and monthly progress); true = it lists every open ticket, as it did before. JiraEmail + Set-JiraToken.ps1: your Jira sign-in (required; the app gets every update from Jira).'
    # Break tests, 2026-12-23: a settings.json that is empty, cut off or has a typing mistake in it was an error here.
    # At start that ended the app with nothing on screen (and the sign-in task kept starting it again). Now the file is
    # left as it is, the app carries on with the settings it last read (the built-in ones at start), and the log says why.
    $file = $null; $unreadable = ''
    if (Test-Path $SettingsPath) {
        try { $file = Get-Content -Raw -Encoding UTF8 $SettingsPath | ConvertFrom-Json } catch { $unreadable = $_.Exception.Message }
        if (-not $unreadable -and ($null -eq $file -or $file -isnot [pscustomobject])) { $unreadable = 'it is empty or is not a list of settings' }
    }
    if ($unreadable) {
        if ($unreadable.Length -gt 160) { $unreadable = $unreadable.Substring(0, 157) + '...' }
        if ($script:SettingsProblem -ne $unreadable) { Write-Log "settings.json could not be read ($unreadable). Using the $(if ($script:S) { 'settings read last' } else { 'built-in settings' }) until it is fixed; the file is left as it is."; $script:SettingsProblem = $unreadable }
        if ($script:S) { return $script:S }
    }
    elseif (Test-Path $SettingsPath) {
    # if (Test-Path $SettingsPath) {   # before 2026-12-23
        # $file = Get-Content -Raw -Encoding UTF8 $SettingsPath | ConvertFrom-Json
        if ($script:SettingsProblem) { Write-Log 'settings.json can be read again'; $script:SettingsProblem = '' }
        foreach ($p in $file.PSObject.Properties) { if (-not $p.Name.StartsWith('_')) { $s[$p.Name] = $p.Value } }
        # a settings file made by Set-JiraToken (or an older version) gets the settings it is missing, so they can be found and edited
        $missing = @($Defaults.Keys | Where-Object { -not $file.PSObject.Properties[$_] })
        if ($missing.Count -and -not $script:DryRun) {
            $out = [ordered]@{ _help = $help }
            foreach ($p in $file.PSObject.Properties) { if ($p.Name -ne '_help') { $out[$p.Name] = $p.Value } }
            foreach ($k in $missing) { $out[$k] = $Defaults[$k] }
            try { ConvertTo-Json -InputObject $out -Depth 4 | Set-Content -Encoding UTF8 $SettingsPath } catch { }
        }
    }
    else {
        $out = [ordered]@{ _help = $help }
        foreach ($k in $Defaults.Keys) { $out[$k] = $Defaults[$k] }
        ConvertTo-Json -InputObject $out -Depth 4 | Set-Content -Encoding UTF8 $SettingsPath
    }
    # 2026-12-23: every true/false and number setting is made the kind it should be (see ConvertTo-SettingFlag)
    foreach ($k in @($Defaults.Keys)) {
        $d = $Defaults[$k]
        if ($d -is [bool]) { $s[$k] = ConvertTo-SettingFlag $s[$k] $d }
        elseif ($d -is [int] -or $d -is [double]) { $s[$k] = ConvertTo-SettingNumber $s[$k] $d }
    }
    $s.AlwaysIncludeProjects = @($s.AlwaysIncludeProjects)
    $s.IgnoreActors          = @($s.IgnoreActors)
    [pscustomobject]$s
}

function Write-Log([string]$msg) {
    try { Add-Content -Encoding UTF8 -Path $LogPath -Value ("{0:yyyy-MM-dd HH:mm:ss}  {1}" -f (Get-Date), $msg) } catch { }
}

# ---------------------------------------------------------------- tickets (yours)
function Get-Tickets {
    $arr = @()
    # PowerShell 5.1 passes a JSON array down the pipeline as one object; ForEach-Object unrolls it
    if (Test-Path $TicketsPath)  { $arr = @(Get-Content -Raw -Encoding UTF8 $TicketsPath | ConvertFrom-Json | ForEach-Object { $_ }) }
    elseif (Test-Path $SeedPath) { $arr = @(Get-Content -Raw -Encoding UTF8 $SeedPath    | ConvertFrom-Json | ForEach-Object { $_ }) }
    $h = @{}
    foreach ($t in $arr) {
        if (-not $t.Key) { continue }
        $h[[string]$t.Key] = [pscustomobject]@{
            Key = [string]$t.Key; Roles = @($t.Roles | Where-Object { $_ }); Summary = [string]$t.Summary
            Status = [string]$t.Status; Source = [string]$t.Source
        }
    }
    $h
}

function Save-Tickets {
    if ($script:DryRun) { return }
    $list = @($script:Tickets.Values | Sort-Object Key)
    ConvertTo-Json -InputObject $list -Depth 4 | Set-Content -Encoding UTF8 $TicketsPath
}

function Add-TicketRole([string]$Key, [string]$Role, [string]$Summary, [string]$Source) {
    $t = $script:Tickets[$Key]
    if (-not $t) {
        $t = [pscustomobject]@{ Key = $Key; Roles = @(); Summary = $Summary; Status = ''; Source = $Source }
        $script:Tickets[$Key] = $t
    }
    if ($t.Roles -notcontains $Role) { $t.Roles = @($t.Roles) + $Role }
    if ($Summary -and -not $t.Summary) { $t.Summary = $Summary }
    Save-Tickets
}

function Remove-TicketRole([string]$Key, [string]$Role) {
    $t = $script:Tickets[$Key]
    if (-not $t) { return }
    $t.Roles = @($t.Roles | Where-Object { $_ -ne $Role })
    if ($t.Roles.Count -eq 0 -and $t.Source -ne 'manual') { $script:Tickets.Remove($Key) }
    Save-Tickets
}

# Get-RoleText is in JiraEvents.ps1

# ---------------------------------------------------------------- Jira (required)
# function Test-JiraToken { (Test-Path $TokenPath) -and [bool]$script:S.JiraEmail }   # before 2026-12-17
function Test-JiraToken { (Test-Path $TokenPath) -and [bool]$script:S.JiraEmail -and [bool]$script:S.JiraSite }   # no built-in site any more

function Get-JiraHeaders {
    if (-not (Test-JiraToken)) { return $null }
    $sec   = Get-Content $TokenPath | ConvertTo-SecureString
    $bstr  = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
    $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    $auth  = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("$($script:S.JiraEmail):$plain"))
    @{ Authorization = "Basic $auth"; Accept = 'application/json' }
}

# Jira comment bodies come as a tree of nodes (Atlassian Document Format); this flattens one to plain text
function ConvertFrom-Adf($node) {
    if ($null -eq $node) { return '' }
    switch ([string]$node.type) {
        'text'       { return [string]$node.text }
        'mention'    { return [string]$node.attrs.text }
        'emoji'      { return [string]$node.attrs.shortName }
        'hardBreak'  { return "`n" }
        'inlineCard' { return [string]$node.attrs.url }
        'media'      { return '[attachment]' }
        'rule'       { return "`n" }
    }
    $s = (@($node.content) | Where-Object { $_ } | ForEach-Object { ConvertFrom-Adf $_ }) -join ''
    switch ([string]$node.type) {
        'listItem'   { $s = '- ' + $s.Trim() + "`n" }
        'tableCell'  { $s = $s.Trim() + ' | ' }
        'tableHeader' { $s = $s.Trim() + ' | ' }
        { $_ -in 'paragraph', 'heading', 'codeBlock', 'blockquote', 'tableRow', 'mediaSingle', 'mediaGroup', 'panel' } { $s = $s + "`n" }
    }
    $s
}

# A ticket's latest comments and change history, as Jira returns them (JiraEvents.ps1 decides what is new and yours)
function Get-IssueActivity([string]$Key, $Headers) {
    $base = "https://$($script:S.JiraSite)/rest/api/3"
    $a = [pscustomobject]@{ Comments = @(); Histories = @() }
    try {
        $res = Invoke-RestMethod -Uri "$base/issue/$Key/comment?orderBy=-created&maxResults=50" -Headers $Headers -TimeoutSec 20
        $a.Comments = @($res.comments)
    }
    catch { Write-Log "Could not read comments for ${Key}: $($_.Exception.Message)" }
    try {
        $first = Invoke-RestMethod -Uri "$base/issue/$Key/changelog?maxResults=1" -Headers $Headers -TimeoutSec 20
        $start = [Math]::Max(0, [int]$first.total - 25)
        $res   = Invoke-RestMethod -Uri "$base/issue/$Key/changelog?startAt=$start&maxResults=25" -Headers $Headers -TimeoutSec 20
        $a.Histories = @($res.values)
    }
    catch { Write-Log "Could not read changes for ${Key}: $($_.Exception.Message)" }
    $a
}

# your name and account id as Jira knows them, so the app can tell your own comments and assignments apart
function Initialize-MyName {
    if (($script:S.MyName -and $script:S.MyAccountId) -or -not (Test-JiraToken)) { return }
    if ($script:NameTriedAt -and ((Get-Date) - $script:NameTriedAt).TotalMinutes -lt 10) { return }
    $script:NameTriedAt = Get-Date
    try {
        $me = Invoke-RestMethod -Uri "https://$($script:S.JiraSite)/rest/api/3/myself" -Headers (Get-JiraHeaders) -TimeoutSec 20
        if (-not $me.displayName) { return }
        $o = Get-Content -Raw -Encoding UTF8 $SettingsPath | ConvertFrom-Json
        foreach ($pair in @(@('MyName', [string]$me.displayName), @('MyAccountId', [string]$me.accountId))) {
            if ($o.PSObject.Properties[$pair[0]]) { $o.($pair[0]) = $pair[1] } else { $o | Add-Member NoteProperty $pair[0] $pair[1] }
        }
        $o | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 $SettingsPath
        $script:S = Get-Settings
        Write-Log "Your Jira name: $($me.displayName)"
    }
    catch { Write-Log "Could not read your name from Jira: $($_.Exception.Message)" }
}

function Update-TicketsFromJira([switch]$Quiet) {
    if (-not (Test-JiraToken)) {
        # if (-not $Quiet) { [Windows.Forms.MessageBox]::Show("No Jira API token is set up yet.`n`nRun Set-JiraToken.ps1 in the app folder once, and the app will keep your ticket list in sync with Jira.", $AppName) | Out-Null }   # before 2026-12-17
        if (-not $Quiet) { Show-SignInWindow 'Sign in so the app can keep your ticket list in sync with Jira.' }
        return
    }
    try {
        $hdr   = Get-JiraHeaders
        $base  = "https://$($script:S.JiraSite)/rest/api/3"
        $myId  = (Invoke-RestMethod -Uri "$base/myself" -Headers $hdr).accountId

        $found = @{}
        $next  = $null
        do {
            $body = @{ jql = $script:S.RefreshJql; fields = @('summary', 'status', 'assignee', 'reporter'); maxResults = 100 }
            if ($next) { $body.nextPageToken = $next }
            $res = Invoke-RestMethod -Method Post -Uri "$base/search/jql" -Headers $hdr -ContentType 'application/json' -Body (ConvertTo-Json $body -Depth 4)
            foreach ($i in $res.issues) {
                $r = @()
                if ($i.fields.assignee.accountId -eq $myId) { $r += 'assignee' }
                if ($i.fields.reporter.accountId -eq $myId) { $r += 'reporter' }
                $found[$i.key] = [pscustomobject]@{ Key = $i.key; Roles = $r; Summary = $i.fields.summary; Status = $i.fields.status.name; Source = 'jira' }
            }
            $next = $res.nextPageToken
        } while ($next -and -not $res.isLast)

        # keep tickets you added by hand; everything else now comes from Jira
        foreach ($t in @($script:Tickets.Values)) { if ($t.Source -eq 'manual' -and -not $found.ContainsKey($t.Key)) { $found[$t.Key] = $t } }
        $script:Tickets = $found
        Save-Tickets
        $script:LastRefresh = Get-Date
        Write-Log "Ticket list synced from Jira: $($found.Count) tickets"
        if (-not $Quiet) { [Windows.Forms.MessageBox]::Show("Ticket list synced from Jira: $($found.Count) tickets.", $AppName) | Out-Null }
    }
    catch {
        Write-Log "Jira sync failed: $($_.Exception.Message)"
        if (-not $Quiet) { [Windows.Forms.MessageBox]::Show("Could not sync from Jira:`n$($_.Exception.Message)", $AppName) | Out-Null }
    }
}

# ---------------------------------------------------------------- Jira check (replaces reading Jira emails in Outlook)
# One search for tickets changed since the last check, then each one's new comments and changes.
# Sets $script:Status; $script:ScanOk says whether the search worked (the last-check time only moves on when it did).
function Invoke-JiraScan([datetime]$SinceUtc) {
    $script:ScanOk = $false
    $h = Get-JiraHeaders
    # if (-not $h) { $script:Status = 'No Jira token. Run Set-JiraToken.ps1'; return @() }   # before 2026-12-17
    if (-not $h) { $script:Status = 'Not signed in to Jira'; return @() }   # short: the tray tip holds 63 characters
    if (-not $script:S.MyAccountId -and -not $script:S.MyName) { $script:Status = 'Reading your name from Jira'; return @() }
    $base    = "https://$($script:S.JiraSite)/rest/api/3"
    $minutes = [int][Math]::Ceiling(((Get-Date).ToUniversalTime() - $SinceUtc).TotalMinutes) + 2
    $jql     = Get-WatchJql @($script:S.AlwaysIncludeProjects) $minutes
    $issues  = @()
    try {
        $next = $null
        do {
            # $body = @{ jql = $jql; fields = @('summary', 'status', 'project'); maxResults = 100 }   # before 2026-12-17
            $body = @{ jql = $jql; fields = @('summary', 'status', 'project', 'priority', 'duedate'); maxResults = 100 }   # priority and due date decide what gets through Focus mode
            if ($next) { $body.nextPageToken = $next }
            $res = Invoke-RestMethod -Method Post -Uri "$base/search/jql" -Headers $h -ContentType 'application/json' -Body (ConvertTo-Json $body -Depth 4) -TimeoutSec 30
            $issues += @($res.issues | Where-Object { $_ })
            $next = $res.nextPageToken
        } while ($next -and -not $res.isLast)
    }
    catch {
        $problem = Get-ScanProblem $_
        if ($problem -ne $script:Status) { Write-Log "Jira check failed: $($_.Exception.Message)" }   # once, not every 30 seconds
        $script:Status = $problem
        return @()
    }
    $me     = @{ Name = [string]$script:S.MyName; AccountId = [string]$script:S.MyAccountId }
    $since  = $SinceUtc.ToLocalTime()
    $events = New-Object System.Collections.ArrayList
    foreach ($i in $issues) {
        try {
            $a = Get-IssueActivity $i.key $h
            $e = Get-JiraChangeEvent -Issue $i -Comments $a.Comments -Histories $a.Histories -Since $since -Me $me -Tickets $script:Tickets `
                -Settings $script:S -Shown $script:Shown -Arrow $Arrow -Dot $Dot -ConvertAdf { param($n) ConvertFrom-Adf $n }
            $t = $script:Tickets[[string]$i.key]
            if ($t -and ($t.Summary -ne [string]$i.fields.summary -or $t.Status -ne [string]$i.fields.status.name)) {
                $t.Summary = [string]$i.fields.summary; $t.Status = [string]$i.fields.status.name; Save-Tickets
            }
            if (-not $e) { continue }
            $e | Add-Member NoteProperty Priority ([string]$i.fields.priority.name) -Force
            $e | Add-Member NoteProperty Due ([string]$i.fields.duedate) -Force
            if ($e.RoleChange -eq 'add-assignee') { Add-TicketRole $e.Key 'assignee' $e.Summary 'jira' }
            elseif ($e.RoleChange -eq 'remove-assignee') { Remove-TicketRole $e.Key 'assignee' }
            [void]$events.Add($e)
        }
        catch { Write-Log "Could not check $($i.key): $($_.Exception.Message)" }
    }
    $script:Status = 'Watching'
    $script:ScanOk = $true
    @($events | Sort-Object Time)
}

# the comment text of an update, as cards, Recent updates and history show it
function Get-CommentText($e, [int]$Max = 0) {
    $t = (@($e.Comments) | ForEach-Object {
            $who = if (@($e.Comments | Select-Object -ExpandProperty Author -Unique).Count -gt 1) { "$($_.Author): " } else { '' }
            $who + $_.Text
        }) -join "`n`n"
    if ($Max -gt 0 -and $t.Length -gt $Max) { $t = $t.Substring(0, $Max - 3).TrimEnd() + '...' }
    $t
}

# ---------------------------------------------------------------- state (comments and changes already shown, last check)
function Get-State {
    $script:Shown = @{}
    $script:LastScanUtc = $null
    <# before the break tests (2026-12-23): a state.json that was cut off (the PC lost power while it was being
       written) or otherwise unreadable was an error here, and the app could not start at all until the file was deleted
    if (Test-Path $StatePath) {
        $st = Get-Content -Raw -Encoding UTF8 $StatePath | ConvertFrom-Json
        if ($st.LastScanUtc) { $script:LastScanUtc = ([datetime]::Parse($st.LastScanUtc, $null, 'RoundtripKind')).ToUniversalTime() }
        if ($st.Shown) { foreach ($p in $st.Shown.PSObject.Properties) { $script:Shown[$p.Name] = $p.Value } }
        if ($st.LastBriefing) { $script:LastBriefing = [string]$st.LastBriefing }
        if ($st.OmMark) { $script:OmMark = [string]$st.OmMark }   # 1.5.0: where the Output Messenger log had been read up to
    }
    #>
    if (-not (Test-Path $StatePath)) { return }
    try {
        $st = Get-Content -Raw -Encoding UTF8 $StatePath | ConvertFrom-Json
        if ($null -eq $st) { return }
        if ($st -isnot [pscustomobject]) { throw 'it is not a list of values' }
        if ($st.LastScanUtc) { $script:LastScanUtc = ([datetime]::Parse([string]$st.LastScanUtc, $null, 'RoundtripKind')).ToUniversalTime() }
        if ($st.Shown -is [pscustomobject]) { foreach ($p in $st.Shown.PSObject.Properties) { $script:Shown[$p.Name] = $p.Value } }
        if ($st.LastBriefing) { $script:LastBriefing = [string]$st.LastBriefing }
        if ($st.OmMark) { $script:OmMark = [string]$st.OmMark }   # 1.5.0: where the Output Messenger log had been read up to
        if ($st.OmLog) { $script:OmMarkLog = [string]$st.OmLog }  # 2026-12-23: the log that mark belongs to
        # 2026-12-23 (after 1.5.1): the chat rows you cleared from Recent updates
        $script:OmCleared = [ordered]@{}
        foreach ($id in @($st.OmCleared)) { if ($id -is [string] -and $id.StartsWith('om:')) { $script:OmCleared[$id] = $true } }
    }
    catch {
        # the app starts as it does the first time; the unreadable file is kept next to it for a look
        $why = $_.Exception.Message; if ($why.Length -gt 160) { $why = $why.Substring(0, 157) + '...' }
        Write-Log "state.json could not be read ($why). Starting without it; the unreadable file was kept as state.json.bad"
        try { Copy-Item $StatePath "$StatePath.bad" -Force } catch { }
        $script:Shown = @{}; $script:LastScanUtc = $null
    }
}

function Save-State {
    if ($script:DryRun) { return }
    $cut = (Get-Date).AddDays(-30)
    foreach ($k in @($script:Shown.Keys)) { try { if ([datetime]$script:Shown[$k] -lt $cut) { $script:Shown.Remove($k) } } catch { $script:Shown.Remove($k) } }
    # $o = [ordered]@{ LastScanUtc = $script:LastScanUtc.ToString('o'); Shown = $script:Shown; LastBriefing = [string]$script:LastBriefing }   # before 2026-12-23
    # $o = [ordered]@{ LastScanUtc = $script:LastScanUtc.ToString('o'); Shown = $script:Shown; LastBriefing = [string]$script:LastBriefing; OmMark = [string]$script:OmMark }   # before the break tests (2026-12-23)
    # ConvertTo-Json -InputObject $o -Depth 4 | Set-Content -Encoding UTF8 $StatePath
    # $o = [ordered]@{ LastScanUtc = $script:LastScanUtc.ToString('o'); Shown = $script:Shown; LastBriefing = [string]$script:LastBriefing; OmMark = [string]$script:OmMark; OmLog = [string]$script:OmMarkLog }   # before Clear viewed chats (2026-12-23)
    # OmCleared: the chat rows cleared from Recent updates, the newest 1,000 (the list shows 300 rows)
    $cleared = @(); if ($script:OmCleared) { $cleared = @($script:OmCleared.Keys | Select-Object -Last 1000) }
    $o = [ordered]@{ LastScanUtc = $script:LastScanUtc.ToString('o'); Shown = $script:Shown; LastBriefing = [string]$script:LastBriefing; OmMark = [string]$script:OmMark; OmLog = [string]$script:OmMarkLog; OmCleared = $cleared }
    # 2026-12-23: written to a second file and then swapped in, so a stop halfway never leaves half a state.json
    $json = ConvertTo-Json -InputObject $o -Depth 4
    try {
        $tmp = "$StatePath.tmp"
        Set-Content -Encoding UTF8 -Path $tmp -Value $json
        Move-Item -Path $tmp -Destination $StatePath -Force
    }
    catch { Set-Content -Encoding UTF8 -Path $StatePath -Value $json }
}

function Add-History($e) {
    if ($script:DryRun) { return }
    # history.csv from before 2026-12-16 has no Comment column; add it so new rows keep their text
    if ((Test-Path $HistoryPath) -and -not ((Get-Content $HistoryPath -TotalCount 1) -match '"Comment"')) {
        $old = @(Import-Csv -Encoding UTF8 $HistoryPath | Select-Object *, @{ n = 'Comment'; e = { '' } })
        $old | Export-Csv -Path $HistoryPath -NoTypeInformation -Encoding UTF8
    }
    # 1.5.0: an Output Messenger message goes in as 'Chat' with the person or room under Summary; its EntryId starts
    # with om:, which is how Recent updates knows to color it
    $om = Test-OmEvent $e
    [pscustomobject]@{
        # Time = $e.Time.ToString('yyyy-MM-dd HH:mm'); Key = $e.Key; From = $e.Actor; What = $e.What   # before 2026-12-23
        # Changes = ($e.Changes -join ' | '); Why = $e.Reason; Summary = $e.Summary; EntryId = $e.EntryId; Url = $e.Url
        Time = $e.Time.ToString('yyyy-MM-dd HH:mm'); Key = $(if ($om) { 'Chat' } else { $e.Key }); From = $e.Actor; What = $e.What
        Changes = ($e.Changes -join ' | '); Why = $e.Reason; Summary = $(if ($om) { "Output Messenger $Dot $($e.Title)" } else { $e.Summary }); EntryId = $e.EntryId; Url = $e.Url
        Comment = (Get-CommentText $e)
    } | Export-Csv -Path $HistoryPath -Append -NoTypeInformation -Encoding UTF8
}

# ---------------------------------------------------------------- icon + notifications
function New-AppIcon {
    $bmp = New-Object Drawing.Bitmap 64, 64
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
    # macOS-style app icon: a blue rounded square with a white envelope
    $g.FillPath((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(255, $MacBlue.R, $MacBlue.G, $MacBlue.B))), (Get-RoundPath 62 62 14))
    # envelope
    $pen = New-Object Drawing.Pen ([Drawing.Color]::White), 4
    $g.DrawRectangle($pen, 14, 20, 36, 25)
    $g.DrawLines($pen, [Drawing.Point[]]@((New-Object Drawing.Point 14, 20), (New-Object Drawing.Point 32, 35), (New-Object Drawing.Point 50, 20)))
    $g.Dispose()
    try { $bmp.Save($IconPngPath, [Drawing.Imaging.ImageFormat]::Png) } catch { }
    $script:AppIconBitmap = $bmp   # also drawn as the icon tile on each card
    [Drawing.Icon]::FromHandle($bmp.GetHicon())
}

function Register-ToastApp {
    $k = "HKCU:\Software\Classes\AppUserModelId\$AppId"
    if (-not (Test-Path $k)) { New-Item -Path $k -Force | Out-Null }
    Set-ItemProperty -Path $k -Name DisplayName -Value $AppName
    Set-ItemProperty -Path $k -Name IconUri -Value $IconPngPath
}

function ConvertTo-XmlText([string]$s) { [Security.SecurityElement]::Escape($s) }

function Show-Toast([string]$Title, [string[]]$Lines, [string]$Url, [string]$Attribution, [switch]$Long) {
    try {
        [void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
        [void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime]
        $texts = (@($Title) + @($Lines | Where-Object { $_ } | Select-Object -First 2) | ForEach-Object { "<text>$(ConvertTo-XmlText $_)</text>" }) -join ''
        $attr  = if ($Attribution) { "<text placement=""attribution"">$(ConvertTo-XmlText $Attribution)</text>" } else { '' }
        $u     = ConvertTo-XmlText $Url
        $xml = @"
<toast activationType="protocol" launch="$u" duration="$(if ($Long) { 'long' } else { 'short' })">
  <visual><binding template="ToastGeneric">$texts$attr<image placement="appLogoOverride" hint-crop="circle" src="$(ConvertTo-XmlText $IconPngPath)"/></binding></visual>
  <actions><action content="Open ticket" activationType="protocol" arguments="$u"/></actions>
</toast>
"@
        $doc = New-Object Windows.Data.Xml.Dom.XmlDocument
        $doc.LoadXml($xml)
        $toast = New-Object Windows.UI.Notifications.ToastNotification $doc
        [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($AppId).Show($toast)
    }
    catch {
        Write-Log "Toast failed, using tray balloon: $($_.Exception.Message)"
        if ($script:Tray) {
            $script:BalloonUrl = $Url
            $script:Tray.ShowBalloonTip(10000, $Title, (($Lines | Where-Object { $_ }) -join "`n"), 'Info')
        }
    }
}

function Send-Notifications($events) {
    $events = @($events | Where-Object { $_ })
    if ($events.Count -eq 0) { return }
    foreach ($e in $events) { Add-History $e }
    if ($script:Paused) { return }
    if ($script:S.NotificationStyle -eq 'toasts' -or -not $script:CardsAvailable) { Send-Toasts $events; return }
    # if ($script:IsMainApp) { Add-Cards $events; return }   # before 2026-12-17
    if ($script:IsMainApp) { Add-IncomingCards $events; return }   # Focus mode holds back what isn't urgent
    # this is a second copy (-TestToast or -Once -OnlyKey): hand the cards to the running app
    if (Test-AppRunning) { Send-ToRunningApp $events }
    else { Write-Output 'The tray app is not running, so a Windows notification was shown instead of a card.'; Send-Toasts $events }
}

# Windows notifications: used when NotificationStyle is 'toasts', or when the tray app is not running
function Send-Toasts($events) {
    if ($events.Count -gt $script:S.MaxSeparateNotifications) {
        $keys = @($events | Select-Object -ExpandProperty Key -Unique)
        $url  = "https://$($script:S.JiraSite)/issues/?jql=" + [uri]::EscapeDataString("key in ($($keys -join ','))")
        Show-Toast "$($events.Count) Jira updates on your tickets" @(($keys -join ', '), 'Open Recent updates from the tray icon for details') $url ''
        return
    }
    foreach ($e in $events) {
        $sum = if ($e.Summary.Length -gt 70) { $e.Summary.Substring(0, 67) + '...' } else { $e.Summary }
        $changeText = (@($e.Changes) | Select-Object -First 3) -join "`n"
        if (@($e.Comments).Count) {
            # Title: ticket. Body: who wrote what, then any field changes.
            $authors = (@($e.Comments) | Select-Object -ExpandProperty Author -Unique) -join ', '
            $internal = if (@($e.Comments | Where-Object { -not $_.Internal }).Count -eq 0) { ' (internal note)' } else { '' }
            $title = if ($sum) { "$($e.Key) $Dot $sum" } else { "$($e.Key) $Dot $authors commented" }
            $body  = "$authors$internal`: " + (Get-CommentText $e 450)
            Show-Toast $title @($body, $changeText) $e.Url $e.Reason -Long
        }
        elseif ($changeText -and $sum) {
            Show-Toast "$($e.Key) $Dot $sum" @("$($e.Actor) updated:`n$changeText", '') $e.Url $e.Reason -Long
        }
        else {
            Show-Toast "$($e.Key) $Dot $($e.What)" @($e.Summary, $changeText) $e.Url $e.Reason
        }
    }
}

# ---------------------------------------------------------------- notification cards
# One card per ticket, in the bottom-right corner, on top of other windows until you close it.
# A new update on a ticket that already has a card is added to that card. Newer cards sit above
# older ones; past MaxVisibleCards (or the screen height) the oldest wait behind a "+N more" line.
# Cards stay hidden during Do not disturb, presentations and full-screen apps, then appear.
$script:CardMap   = @{}
$script:CardOrder = New-Object System.Collections.ArrayList   # ticket keys, oldest card first
$script:CardTrash = New-Object System.Collections.ArrayList   # closed cards, disposed on the next tick
$script:CardsHeld = $false
$script:CardsPendingSound = $false
$CardWidth   = 400
$MacBlue     = [Drawing.Color]::FromArgb(0, 122, 255)   # app icon tile (same in light and dark)

# fonts: macOS uses SF Pro, which Windows does not have; Segoe UI Variable (Windows 11) is the closest
function Get-UiFont([string]$Weight = 'Text', [single]$Size = 9.5) {
    if ($null -eq $script:HasVariableFont) {
        $script:HasVariableFont = [bool]@((New-Object Drawing.Text.InstalledFontCollection).Families | Where-Object { $_.Name -eq 'Segoe UI Variable Text' }).Count
    }
    $name = if ($script:HasVariableFont) { if ($Weight -eq 'Semibold') { 'Segoe UI Variable Text Semibold' } else { 'Segoe UI Variable Text' } }
            else { if ($Weight -eq 'Semibold') { 'Segoe UI Semibold' } else { 'Segoe UI' } }
    New-Object Drawing.Font($name, $Size)
}
$script:CardBorderPen = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(200, 200, 200))   # set from the theme by Set-Palette

# ---------------------------------------------------------------- light / dark theme (added 2026-12-16)
# Theme setting: 'light', 'dark' or 'system' (follows Windows' app mode). Cards and the briefing use these colors.
function Get-ThemeName {
    $t = ([string]$script:S.Theme).ToLower()
    if ($t -eq 'dark' -or $t -eq 'light') { return $t }
    if ($t -eq 'system') {
        try { if ((Get-ItemPropertyValue 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' 'AppsUseLightTheme') -eq 0) { return 'dark' } } catch { }
    }
    'light'
}

function Set-Palette {
    $c = { param($r, $g, $b) [Drawing.Color]::FromArgb($r, $g, $b) }
    $name = Get-ThemeName
    # macOS look (2026-12-17): system grays, #1D1D1F / #F5F5F7 text, macOS blue accent
    if ($name -eq 'dark') {
        $script:P = @{
            Back = & $c 44 44 46; Border = & $c 72 72 74; Title = & $c 245 245 247; Text = & $c 245 245 247; Body = & $c 229 229 234
            Muted = & $c 152 152 157; Faint = & $c 152 152 157; Hover = & $c 58 58 60; StripBack = & $c 38 38 40; StripText = & $c 200 200 205
            Sep = & $c 58 58 60; RowLine = & $c 52 52 54; Last = & $c 210 210 215; Sum2 = & $c 210 210 215
            Accent = & $c 10 132 255; Link = & $c 64 156 255
            ButtonBack = & $c 58 58 60; ButtonBorder = & $c 72 72 74; ButtonText = & $c 245 245 247
            Pill = & $c 72 72 74; CloseBack = & $c 72 72 74; CloseFore = & $c 229 229 234
            NoneBack = & $c 58 58 60; NoneFore = & $c 152 152 157; LaterBack = & $c 40 60 84; LaterFore = & $c 200 222 255
            # 1.5.0: Output Messenger is purple, so it is never taken for a Jira update (blue): accent, card background, text
            Om = & $c 191 90 242; OmBack = & $c 62 50 76; OmLink = & $c 214 166 255
            OmChip = & $c 90 70 110   # a suggested reply on the card
        }
    }
    else {
        $script:P = @{
            Back = & $c 245 245 247; Border = & $c 214 214 219; Title = & $c 29 29 31; Text = & $c 29 29 31; Body = & $c 44 44 46
            Muted = & $c 134 134 139; Faint = & $c 134 134 139; Hover = & $c 229 229 234; StripBack = & $c 236 236 240; StripText = & $c 72 72 74
            Sep = & $c 222 222 227; RowLine = & $c 229 229 234; Last = & $c 58 58 60; Sum2 = & $c 58 58 60
            Accent = & $c 0 122 255; Link = & $c 0 122 255
            ButtonBack = & $c 229 229 234; ButtonBorder = & $c 214 214 219; ButtonText = & $c 29 29 31
            Pill = & $c 229 229 234; CloseBack = & $c 255 255 255; CloseFore = & $c 72 72 74
            NoneBack = & $c 232 232 237; NoneFore = & $c 110 110 115; LaterBack = & $c 222 236 255; LaterFore = & $c 29 29 31
            Om = & $c 175 82 222; OmBack = & $c 240 230 248; OmLink = & $c 137 58 180   # 1.5.0: Output Messenger purple
            OmChip = & $c 224 205 240
        }
    }
    $script:CardBorderPen = New-Object Drawing.Pen ($script:P.Border)
    $script:ThemeApplied = $name
}

# redraw open cards, the strip and the briefing in the current theme
function Update-Theme {
    Set-Palette
    if (-not $script:IsMainApp) { return }
    foreach ($k in @($script:CardOrder)) { Remove-CardForm $script:CardMap[$k] }
    if ($script:CardStrip -and -not $script:CardStrip.IsDisposed) { $script:CardStrip.Hide(); [void]$script:CardTrash.Add($script:CardStrip) }
    $script:CardStrip = $null
    if ((Test-BriefingOpen) -and $script:BriefingRows) {
        $old = $script:BriefingForm
        # $script:BriefingForm = New-BriefingForm $script:BriefingRows   # before 2026-12-30 (after 1.5.8): always the full list
        $script:BriefingForm = New-BriefingPopup $script:BriefingRows
        $old.Hide(); [void]$script:CardTrash.Add($old)
    }
    Reset-Hub   # 1.4.0: the tabbed window, in the new theme
    Update-CardStack
}

# the tray menu's Theme choices write the setting, so it sticks after a restart
function Set-ThemeSetting([string]$name) {
    try {
        $o = Get-Content -Raw -Encoding UTF8 $SettingsPath | ConvertFrom-Json
        if ($o.PSObject.Properties['Theme']) { $o.Theme = $name } else { $o | Add-Member NoteProperty Theme $name }
        $o | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 $SettingsPath
    }
    catch { Write-Log "Could not save the theme: $($_.Exception.Message)" }
    $script:S = Get-Settings
    Update-Theme
}
$Ellipsis    = [string][char]0x2026

function Test-AppRunning {
    $m = $null
    if ([Threading.Mutex]::TryOpenExisting("Local\$AppId", [ref]$m)) { $m.Dispose(); return $true }
    $false
}

function ConvertTo-PlainEvent($e) {
    [ordered]@{
        Time = ([datetime]$e.Time).ToString('o'); Key = $e.Key; Actor = $e.Actor; What = $e.What
        Changes = @($e.Changes | Where-Object { $_ })
        Comments = @($e.Comments | Where-Object { $_ } | ForEach-Object { [ordered]@{ Author = $_.Author; Internal = [bool]$_.Internal; Text = $_.Text } })
        Summary = $e.Summary; Reason = $e.Reason; Url = $e.Url; EntryId = $e.EntryId
        Priority = [string]$e.Priority; Due = [string]$e.Due   # 2026-12-17, for Focus mode
        Source = [string]$e.Source; Title = [string]$e.Title   # 1.5.0: 'om' and the person or room, for Output Messenger cards
        Seen = [bool]$e.Seen   # 2026-12-24 (after 1.5.5): a chat message that was already read when its card was made (OutputMessengerCardAll)
    }
}

function ConvertTo-CardEvent($o) {
    $t = $o.Time
    if ($t -isnot [datetime]) { $t = [datetime]::Parse([string]$t, $null, [Globalization.DateTimeStyles]::RoundtripKind) }
    if ($t.Kind -eq 'Utc') { $t = $t.ToLocalTime() }
    [pscustomobject]@{
        Time = $t; Key = [string]$o.Key; Actor = [string]$o.Actor; What = [string]$o.What
        Changes = @($o.Changes | Where-Object { $_ } | ForEach-Object { [string]$_ })
        Comments = @($o.Comments | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ Author = [string]$_.Author; Internal = [bool]$_.Internal; Text = [string]$_.Text } })
        Summary = [string]$o.Summary; Reason = [string]$o.Reason; Url = [string]$o.Url; EntryId = [string]$o.EntryId; Subject = ''
        Priority = [string]$o.Priority; Due = [string]$o.Due
        Source = [string]$o.Source; Title = [string]$o.Title   # 1.5.0
        Seen = [bool]$o.Seen   # 2026-12-24 (after 1.5.5)
    }
}

function Send-ToRunningApp($events) {
    New-Item -ItemType Directory -Force $InboxDir | Out-Null
    $tmp = Join-Path $InboxDir ([guid]::NewGuid().ToString() + '.tmp')
    ConvertTo-Json -InputObject @($events | ForEach-Object { ConvertTo-PlainEvent $_ }) -Depth 6 | Set-Content -Encoding UTF8 $tmp
    Rename-Item $tmp ([IO.Path]::GetFileName([IO.Path]::ChangeExtension($tmp, '.json')))
    Write-Output "Sent $($events.Count) card(s) to the running app."
}

function Save-Cards {
    if (-not $script:IsMainApp) { return }
    try {
        $all = @(foreach ($k in $script:CardOrder) { foreach ($e in $script:CardMap[$k].Events) { ConvertTo-PlainEvent $e } })
        ConvertTo-Json -InputObject $all -Depth 6 | Set-Content -Encoding UTF8 $CardsPath
    }
    catch { Write-Log "Could not save open cards: $($_.Exception.Message)" }
}

function Restore-Cards {
    if (-not (Test-Path $CardsPath)) { return }
    try {
        $ev = @(Get-Content -Raw -Encoding UTF8 $CardsPath | ConvertFrom-Json | ForEach-Object { $_ } | Where-Object { $_ } | ForEach-Object { ConvertTo-CardEvent $_ })
        if ($ev.Count) { Add-Cards $ev -Quiet }
    }
    catch { Write-Log "Could not restore open cards: $($_.Exception.Message)" }
}

function Test-QuietTime {
    # 2 full-screen app, 3 full-screen game, 4 presentation mode, 6 quiet time / Do not disturb, 7 full-screen store app
    try { $st = 0; [void][JMW.Shell]::SHQueryUserNotificationState([ref]$st); if (@(2, 3, 4, 6, 7) -contains $st) { return $true } } catch { }
    # Windows notifications turned off altogether
    try { if ((Get-ItemPropertyValue 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Notifications\Settings' 'NOC_GLOBAL_SETTING_TOASTS_ENABLED') -eq 0) { return $true } } catch { }
    $false
}

function Format-CardTime([datetime]$t) {
    if ($t.Date -eq (Get-Date).Date) { $t.ToString('h:mm tt') } else { $t.ToString('MMM d, h:mm tt') }
}

function Get-EventText($e) {
    # 1.5.0: an Output Messenger update is just the messages; in a room each one says who wrote it
    if (Test-OmEvent $e) {
        $msgs = @($e.Comments | Where-Object { $_ })
        $named = ([string]$e.Reason -match 'room') -or (@($msgs | Select-Object -ExpandProperty Author -Unique).Count -gt 1)
        return ((@($msgs | ForEach-Object { if ($named) { "$($_.Author): $($_.Text)" } else { [string]$_.Text } }) -join "`n") -replace '(\r?\n[ \t]*){3,}', "`n`n").Trim()
    }
    $parts = @()
    $comments = @($e.Comments | Where-Object { $_ })
    if ($comments.Count) {
        $authors = @($comments | Select-Object -ExpandProperty Author -Unique)
        if ($authors.Count -gt 1) { $parts += (Get-CommentText $e) }    # already names each author
        else {
            $internal = if (@($comments | Where-Object { -not $_.Internal }).Count -eq 0) { ' (internal note)' } else { '' }
            $parts += "$($authors[0])$internal`: " + (Get-CommentText $e)
        }
    }
    $changes = @($e.Changes | Where-Object { $_ })
    if ($changes.Count) { $parts += $(if ($parts.Count) { $changes -join "`n" } else { "$($e.Actor) updated:`n" + ($changes -join "`n") }) }
    if (-not $parts.Count) { $parts += $e.What }
    (($parts -join "`n`n") -replace '(\r?\n[ \t]*){3,}', "`n`n").Trim()
}

function Get-CardText($card) {
    $ev = @($card.Events)
    if ($ev.Count -eq 1) { return Get-EventText $ev[0] }
    (@($ev | Sort-Object Time -Descending | ForEach-Object { "[$(Format-CardTime $_.Time)] " + (Get-EventText $_) }) -join "`n`n")
}

function Get-ShortText([string]$t, [int]$MaxLines = 5, [int]$MaxChars = 300) {
    $short = (@($t -split "\r?\n") | Select-Object -First $MaxLines) -join "`n"
    if ($short.Length -gt $MaxChars) { $short = $short.Substring(0, $MaxChars) }
    if ($short.Length -lt $t.Length) { return @{ Text = $short.TrimEnd().TrimEnd('.', ',', ';', ':').TrimEnd() + $Ellipsis; Cut = $true } }
    @{ Text = $t; Cut = $false }
}

function Measure-TextHeight([string]$t, [Drawing.Font]$font, [int]$width) {
    $flags = [Windows.Forms.TextFormatFlags]'WordBreak, TextBoxControl, NoPrefix'
    [Windows.Forms.TextRenderer]::MeasureText($t, $font, (New-Object Drawing.Size $width, 0), $flags).Height
}

# macOS look (2026-12-17): rounded corners (4 px, at Earl's request) and a hairline border. The window is cut to a rounded
# shape itself because Windows does not round borderless windows in every session, and cannot draw a
# soft shadow around a custom shape, so there is no shadow.
$CardRadius = 4    # Earl asked for 4 px corners (2026-12-17)
function Get-RoundPath([int]$w, [int]$h, [int]$r) {
    $d = [Math]::Max(2, 2 * $r)
    $path = New-Object Drawing.Drawing2D.GraphicsPath
    $path.AddArc(0, 0, $d, $d, 180, 90)
    $path.AddArc($w - $d, 0, $d, $d, 270, 90)
    $path.AddArc($w - $d, $h - $d, $d, $d, 0, 90)
    $path.AddArc(0, $h - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    $path
}

function Set-CardShape($f) {
    $f.Region = New-Object Drawing.Region (Get-RoundPath $f.Width $f.Height $CardRadius)
    $o = 0.85
    try { $o = [double]$script:S.CardOpacity } catch { }
    $f.Opacity = [Math]::Min(1.0, [Math]::Max(0.5, $o))
}

function Write-CardBorder($f, [Drawing.Graphics]$g) {
    $g.SmoothingMode = 'AntiAlias'
    $g.DrawPath($script:CardBorderPen, (Get-RoundPath ($f.Width - 1) ($f.Height - 1) $CardRadius))
}

function New-CardLabel([string]$text, [Drawing.Font]$font, [Drawing.Color]$color) {
    $l = New-Object Windows.Forms.Label
    $l.UseMnemonic = $false; $l.AutoSize = $false; $l.Text = $text; $l.Font = $font; $l.ForeColor = $color; $l.BackColor = [Drawing.Color]::Transparent
    $l
}

function Get-DarkerColor([Drawing.Color]$c, [int]$by = 18) {
    [Drawing.Color]::FromArgb([Math]::Max(0, $c.R - $by), [Math]::Max(0, $c.G - $by), [Math]::Max(0, $c.B - $by))
}

# a rounded button (4 px corners like the cards, at Earl's request), drawn smooth; Back/Fore are its colors, the corners show the card
function New-PillButton([string]$Text, [Drawing.Color]$Back, [Drawing.Color]$Fore, [Drawing.Font]$Font, [int]$x, [int]$y, [int]$w, [int]$h) {
    $b = New-Object Windows.Forms.Label
    $b.UseMnemonic = $false; $b.AutoSize = $false; $b.Text = $Text; $b.Font = $Font; $b.Cursor = 'Hand'
    $b.BackColor = $script:P.Back; $b.SetBounds($x, $y, $w, $h)
    $b.Tag = @{ Back = $Back; Fore = $Fore; Hover = $false }
    $b.add_Paint({ param($sender, $evt)
            $g = $evt.Graphics; $g.Clear($sender.BackColor); $g.SmoothingMode = 'AntiAlias'
            $c = if ($sender.Tag.Hover) { Get-DarkerColor $sender.Tag.Back } else { $sender.Tag.Back }
            $g.FillPath((New-Object Drawing.SolidBrush $c), (Get-RoundPath ($sender.Width - 1) ($sender.Height - 1) $CardRadius))
            [Windows.Forms.TextRenderer]::DrawText($g, $sender.Text, $sender.Font, $sender.ClientRectangle, $sender.Tag.Fore, [Windows.Forms.TextFormatFlags]'HorizontalCenter, VerticalCenter, NoPrefix, SingleLine') })
    $b.add_MouseEnter({ $this.Tag.Hover = $true; $this.Invalidate() })
    $b.add_MouseLeave({ $this.Tag.Hover = $false; $this.Invalidate() })
    $b
}

# macOS-style close button: a small round x in the top-left corner, shown while the mouse is over the card
function New-CloseCircle([scriptblock]$OnClick) {
    $x = New-Object Windows.Forms.Label
    $x.UseMnemonic = $false; $x.AutoSize = $false; $x.Text = ''; $x.Cursor = 'Hand'; $x.Visible = $false
    $x.BackColor = $script:P.Back; $x.SetBounds(5, 5, 20, 20)
    $x.add_Paint({ param($sender, $evt)
            $g = $evt.Graphics; $g.Clear($sender.BackColor); $g.SmoothingMode = 'AntiAlias'
            $g.FillEllipse((New-Object Drawing.SolidBrush $script:P.CloseBack), 1, 1, 17, 17)
            $g.DrawEllipse((New-Object Drawing.Pen $script:P.Border), 1, 1, 17, 17)
            $pen = New-Object Drawing.Pen $script:P.CloseFore, 1.6
            $g.DrawLine($pen, 6.5, 6.5, 12.5, 12.5); $g.DrawLine($pen, 12.5, 6.5, 6.5, 12.5) })
    $x.add_Click($OnClick)
    $x
}

# shows the close circle while the mouse is anywhere over the card (the form or any control on it)
function Register-CloseHover($f, $close) {
    $f.Tag = @{ Key = $f.Tag; Close = $close }
    $show = { $c = $this.FindForm(); if (-not $c) { $c = $this }; $c.Tag.Close.Visible = $true }
    $hide = {
        $c = $this.FindForm(); if (-not $c) { $c = $this }
        if (-not $c.ClientRectangle.Contains($c.PointToClient([Windows.Forms.Cursor]::Position))) { $c.Tag.Close.Visible = $false }
    }
    $all = @($f) + @($f.Controls) + @($f.Controls | ForEach-Object { $_.Controls })
    foreach ($ctl in $all) { if ($ctl) { $ctl.add_MouseEnter($show); $ctl.add_MouseLeave($hide) } }
}

function Get-CardKey($ctl) { $f = $ctl.FindForm(); if ($f.Tag -is [hashtable]) { $f.Tag.Key } else { $f.Tag } }

function New-CardForm($card) {
    $W = $CardWidth; $tx = 58; $iw = $W - $tx - 18
    $ev   = @($card.Events)
    $last = $ev[-1]
    $f = New-Object JMW.CardForm
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.StartPosition = 'Manual'; $f.TopMost = $true
    $f.BackColor = $script:P.Back; $f.Width = $W; $f.Tag = $card.Key; $f.Text = "$AppName - $($card.Key)"
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    # 1.5.0 (2026-12-23): an Output Messenger card is purple (background, icon, button), so it is told from a Jira one at a glance
    $isOm = Test-OmEvent $last
    if ($isOm) { $f.BackColor = $script:P.OmBack }

    # app icon tile, top left
    $icon = New-Object Windows.Forms.PictureBox
    $icon.SizeMode = 'Zoom'; $icon.Image = $script:AppIconBitmap; $icon.BackColor = [Drawing.Color]::Transparent; $icon.SetBounds(16, 16, 32, 32)
    if ($isOm) { $icon.Image = Get-OmIconBitmap }

    $summary = if ($last.Summary) { $last.Summary } elseif ($script:Tickets[$card.Key]) { $script:Tickets[$card.Key].Summary } else { '' }
    # $title = New-CardLabel $(if ($summary) { "$($card.Key) $Dot $summary" } else { $card.Key }) (Get-UiFont Semibold 10.5) ($script:P.Title)   # before 2026-12-23
    $titleText = if ($isOm) { $(if ($last.Title) { [string]$last.Title } else { ([string]$card.Key) -replace '^OM:', '' }) } elseif ($summary) { "$($card.Key) $Dot $summary" } else { $card.Key }
    $title = New-CardLabel $titleText (Get-UiFont Semibold 10.5) ($script:P.Title)
    $title.AutoEllipsis = $true; $title.Cursor = 'Hand'; $title.SetBounds($tx, 13, $iw - 76, 22)
    $title.add_Click({ Open-CardTicket (Get-CardKey $this) })

    # time, top right (gray, small), as on macOS
    $whenText = if ($last.Time -gt (Get-Date).AddMinutes(-1)) { 'now' } else { Format-CardTime $last.Time }
    $time = New-CardLabel $whenText (Get-UiFont Text 8.5) ($script:P.Muted)
    $time.TextAlign = 'MiddleRight'; $time.SetBounds($W - 18 - 74, 13, 74, 22)

    $metaText = if ($ev.Count -gt 1) { "$($last.Reason) $Dot $($ev.Count) updates" } else { $last.Reason }
    if ($isOm) {
        $n = @($ev | ForEach-Object { $_.Comments } | Where-Object { $_ }).Count
        $metaText = "$($last.Reason) $Dot $n unread $(if ($n -eq 1) { 'message' } else { 'messages' })"
    }
    if ($card.Reminder) { $metaText = "Reminder $Dot $metaText" }   # 2026-12-17: back from Remind me later
    # $meta = New-CardLabel $metaText (Get-UiFont Text 9) ($script:P.Muted)   # before 2026-12-23
    $meta = New-CardLabel $metaText $(if ($isOm) { Get-UiFont Semibold 9 } else { Get-UiFont Text 9 }) $(if ($isOm) { $script:P.OmLink } else { $script:P.Muted })
    # $meta.AutoEllipsis = $true; $meta.SetBounds($tx, 35, $iw, 18)   # before 2026-12-30 (after 1.5.8)
    # 2026-12-30 (after 1.5.8): a Copy link at the right end of this line (see "copying from a card" below)
    $hasCopy = $card.Key -ne 'PREVIEW'
    $meta.AutoEllipsis = $true; $meta.SetBounds($tx, 35, $(if ($hasCopy) { $iw - 58 } else { $iw }), 18)
    $copy = New-CardLabel 'Copy' (Get-UiFont Text 8.5) $(if ($isOm) { $script:P.OmLink } else { $script:P.Link })
    $copy.TextAlign = 'MiddleRight'; $copy.Cursor = 'Hand'; $copy.SetBounds($W - 18 - 54, 35, 54, 18); $copy.Visible = $hasCopy
    $copy.add_Click({ Copy-FromCard (Get-CardKey $this) 'text' })

    $full  = Get-CardText $card
    $short = Get-ShortText $full
    $shown = if ($card.Expanded) { $full } else { $short.Text }
    $bodyFont = Get-UiFont Text 9.5
    $maxH = [int]([Windows.Forms.Screen]::PrimaryScreen.WorkingArea.Height * 0.55)
    $h = Measure-TextHeight $shown $bodyFont $iw
    $scroll = $h -gt $maxH
    $lblW = $iw
    if ($scroll) { $lblW = $iw - [Windows.Forms.SystemInformation]::VerticalScrollBarWidth - 4; $h = Measure-TextHeight $shown $bodyFont $lblW }
    $body = New-CardLabel $shown $bodyFont ($script:P.Body)
    $body.SetBounds(0, 0, $lblW, $h + 4)
    $panel = New-Object Windows.Forms.Panel
    $panel.AutoScroll = $scroll
    $panelH = [Math]::Min($h + 4, $maxH)
    $panel.SetBounds($tx, 58, $iw, $panelH)
    $panel.Controls.Add($body)
    # the mouse wheel scrolls a long note
    $body.add_MouseWheel({ param($sender, $evt)
            $p = $sender.Parent
            if ($p.AutoScroll) { $p.AutoScrollPosition = New-Object Drawing.Point 0, ([Math]::Max(0, - $p.AutoScrollPosition.Y - $evt.Delta)) } })

    # $y = 58 + $panelH + 12   # before 2026-12-17
    # $open = New-PillButton 'Open ticket' $script:P.Accent ([Drawing.Color]::White) (Get-UiFont Semibold 9) $tx $y 104 28
    # $open.add_Click({ Open-CardTicket (Get-CardKey $this) })
    # $f.Controls.Add($open)
    # if ($short.Cut -or $card.Expanded) {
    #     $more = New-PillButton $(if ($card.Expanded) { 'Show less' } else { 'Show more' }) $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($tx + 112) $y 96 28
    #     $more.add_Click({ Switch-CardExpanded (Get-CardKey $this) })
    #     $f.Controls.Add($more)
    # }
    # $f.Height = $y + 28 + 16
    # 2026-12-17: your next-step note for the ticket (or a link to add one), then Open ticket / Show more / Later
    $y = 58 + $panelH + 10
    # if ($card.Key -ne 'PREVIEW') {   # before 2026-12-23
    if ($card.Key -ne 'PREVIEW' -and -not $isOm) {   # next-step notes are for tickets
        $note = Get-NextStep $card.Key
        if ($note) {
            $nb = New-NoteBox "Next step: $note" $tx $y $iw
            $nb.add_Click({ Show-NextStepWindow (Get-CardKey $this) })
            $f.Controls.Add($nb); $y += $nb.Height + 10
        }
        else {
            $add = New-CardLabel '+ Add a next step' (Get-UiFont Text 9) ($script:P.Link); $add.Cursor = 'Hand'; $add.SetBounds($tx, $y - 2, 160, 20)
            $add.add_Click({ Show-NextStepWindow (Get-CardKey $this) })
            $f.Controls.Add($add); $y += 24
        }
    }
    # 2026-12-23: suggested replies on an Output Messenger card, picked from the newest message by simple rules
    # (Get-OmReplySuggestions in OutputMessenger.ps1). Clicking one copies it and brings Output Messenger to the front,
    # for you to paste and send: this app cannot send a message itself.
    # if ($isOm -and $script:OmLoaded -and $script:S.OutputMessengerReplies) {   # before the break tests (2026-12-23): "false" in quotes counted as on
    if ($isOm -and $script:OmLoaded -and (ConvertTo-SettingFlag $script:S.OutputMessengerReplies $true)) {
        $newest = @($last.Comments | Where-Object { $_ })[-1]
        $replies = @(Get-OmReplySuggestions ([string]$newest.Text))
        if ($replies.Count) {
            $capText = if ($card.Copied) { 'Copied. Paste it in the chat with Ctrl+V.' } else { 'Suggested replies (click one to copy it):' }
            $cap = New-CardLabel $capText (Get-UiFont Text 8.5) $(if ($card.Copied) { $script:P.OmLink } else { $script:P.Muted })
            $cap.SetBounds($tx, $y - 4, $iw, 18); $f.Controls.Add($cap); $y += 18
            $cx = $tx; $chipFont = Get-UiFont Text 9
            foreach ($reply in $replies) {
                $chipW = [Math]::Min($iw, [Windows.Forms.TextRenderer]::MeasureText($reply, $chipFont).Width + 18)
                if ($cx -gt $tx -and ($cx + $chipW) -gt ($tx + $iw)) { $cx = $tx; $y += 30 }   # next line
                $chip = New-PillButton $reply $script:P.OmChip $script:P.OmLink $chipFont $cx $y $chipW 24
                $chip.Tag.Reply = $reply
                $chip.add_Click({ Copy-OmReply (Get-CardKey $this) $this.Tag.Reply })
                $f.Controls.Add($chip); $cx += $chipW + 6
            }
            $y += 24 + 12
        }
    }
    $bx = $tx
    # $open = New-PillButton 'Open ticket' $script:P.Accent ([Drawing.Color]::White) (Get-UiFont Semibold 9) $bx $y 100 28   # before 2026-12-23
    $open = New-PillButton $(if ($isOm) { 'Open chat' } else { 'Open ticket' }) $(if ($isOm) { $script:P.Om } else { $script:P.Accent }) ([Drawing.Color]::White) (Get-UiFont Semibold 9) $bx $y 100 28
    $open.add_Click({ Open-CardTicket (Get-CardKey $this) })
    $f.Controls.Add($open); $bx += 108
    if ($short.Cut -or $card.Expanded) {
        $more = New-PillButton $(if ($card.Expanded) { 'Show less' } else { 'Show more' }) $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) $bx $y 92 28
        $more.add_Click({ Switch-CardExpanded (Get-CardKey $this) })
        $f.Controls.Add($more); $bx += 100
    }
    if ($card.Key -ne 'PREVIEW') {
        $later = New-PillButton 'Later' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) $bx $y 72 28
        $later.add_Click({ Show-LaterMenu (Get-CardKey $this) $this })
        $f.Controls.Add($later)
    }
    $f.Height = $y + 28 + 16
    Set-CardShape $f
    $close = New-CloseCircle { Remove-Card (Get-CardKey $this) }
    # $f.Controls.AddRange(@($close, $icon, $title, $time, $meta, $panel))   # before 2026-12-30 (after 1.5.8)
    $f.Controls.AddRange(@($close, $icon, $title, $time, $copy, $meta, $panel))   # first added is on top: the x sits over the icon's corner
    # 1.5.0: buttons and the x paint the card's color behind their rounded corners; on a purple card that is the purple
    if ($isOm) { foreach ($c in @($f.Controls)) { if ($c -is [Windows.Forms.Label] -and $c.BackColor -eq $script:P.Back) { $c.BackColor = $f.BackColor } } }
    Register-CloseHover $f $close
    # 2026-12-30 (after 1.5.8): a right-click on the card offers what can be copied from it. Not on its buttons and
    # links (the ones with the hand): Windows counts a right-click on those as a click, so they would also do their job.
    if ($hasCopy) {
        $f.Tag.Copy = $copy
        $onRight = { param($sender, $evt) if ($evt.Button -eq 'Right') { Show-CardCopyMenu (Get-CardKey $sender) $sender $evt.Location } }
        foreach ($ctl in (@($f) + @($f.Controls) + @($f.Controls | ForEach-Object { $_.Controls }))) {
            if ($ctl -and $ctl.Cursor -ne [Windows.Forms.Cursors]::Hand) { $ctl.add_MouseUp($onRight) }
        }
    }
    $f
}

# ---- copying from a card (2026-12-30, after 1.5.8). Earl: "I would like to copy text from the notifications".
# A card never takes the keyboard from the window you are typing in, so its text cannot be selected with the mouse
# and Ctrl+C. Instead the Copy link on the card copies all of its text (also the part behind Show more), and a
# right-click anywhere on the card offers the text, the ticket number or the ticket's link.
function Get-CardCopyChoices($card) {
    if (-not $card) { return @() }
    if (Test-OmEvent @($card.Events)[-1]) { return @(@{ Text = 'Copy text'; What = 'text' }) }
    @(@{ Text = 'Copy text'; What = 'text' }, @{ Text = 'Copy ticket number'; What = 'key' }, @{ Text = 'Copy link to the ticket'; What = 'link' })
}

function Get-CardCopyText($card, [string]$What = 'text') {
    if (-not $card -or -not @($card.Events).Count) { return '' }
    $last = @($card.Events)[-1]
    $t = switch ($What) {
        'key'   { if (Test-OmEvent $last) { '' } else { [string]$card.Key } }
        'link'  { if (Test-OmEvent $last) { '' } else { [string]$last.Url } }
        default { [string](Get-CardText $card) }
    }
    ([string]$t -replace '\r?\n', "`r`n").Trim()   # line ends as Notepad, Outlook and chat boxes expect them
}

$script:CopyNote = $null   # the card's Copy link while it says Copied, and until when
function Copy-FromCard([string]$k, [string]$What = 'text') {
    $card = $script:CardMap[$k]
    if (-not $card) { return }
    $text = Get-CardCopyText $card $What
    if (-not $text) { return }
    $said = 'Copied'
    try { Set-ClipboardText $text }
    catch { Write-Log "Could not copy from the card: $($_.Exception.Message)"; $said = 'Not copied' }
    $f = $card.Form
    if ($f -and -not $f.IsDisposed -and $f.Tag -is [hashtable] -and $f.Tag.Copy) {
        $f.Tag.Copy.Text = $said
        $script:CopyNote = @{ Label = $f.Tag.Copy; Until = (Get-Date).AddSeconds(2) }
    }
}

# the Copy link says Copied for 2 seconds (called from Invoke-CardTick, once a second)
function Invoke-CopyNoteTick {
    $n = $script:CopyNote
    if (-not $n -or (Get-Date) -lt $n.Until) { return }
    $script:CopyNote = $null
    if ($n.Label -and -not $n.Label.IsDisposed) { $n.Label.Text = 'Copy' }
}

function Show-CardCopyMenu([string]$k, $anchor, $at) {
    $card = $script:CardMap[$k]
    if (-not $card) { return }
    $m = New-Object Windows.Forms.ContextMenuStrip
    $m.ShowImageMargin = $false; $m.BackColor = $script:P.Back; $m.ForeColor = $script:P.Text; $m.Font = Get-UiFont Text 9.5
    foreach ($c in @(Get-CardCopyChoices $card)) {
        $it = $m.Items.Add($c.Text, $null, { Copy-FromCard $this.Tag.Key $this.Tag.What })
        $it.Tag = @{ Key = $k; What = $c.What }; $it.ForeColor = $script:P.Text
    }
    $script:CardCopyMenu = $m   # kept so a test can look at it
    $m.Show($anchor, $at)
}

function Get-CardStrip {
    if ($script:CardStrip -and -not $script:CardStrip.IsDisposed) { return $script:CardStrip }
    $f = New-Object JMW.CardForm
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.StartPosition = 'Manual'; $f.TopMost = $true
    $f.BackColor = $script:P.StripBack; $f.Width = $CardWidth; $f.Height = 30; $f.Text = "$AppName - notifications"
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $font = Get-UiFont Text 9
    $info = New-CardLabel '' $font ($script:P.StripText)
    $info.TextAlign = 'MiddleLeft'; $info.SetBounds(14, 1, 230, 28); $info.Cursor = 'Hand'
    $info.add_Click({ Show-RecentWindow })
    $all = New-CardLabel 'Dismiss all' (Get-UiFont Semibold 9) $script:P.Link
    $all.TextAlign = 'MiddleRight'; $all.SetBounds($CardWidth - 114, 1, 100, 28); $all.Cursor = 'Hand'
    $all.add_Click({ Clear-Cards })
    $f.Controls.AddRange(@($info, $all))
    $script:CardStripInfo = $info
    Set-CardShape $f
    $script:CardStrip = $f
    $f
}

# function Add-Cards($events, [switch]$Quiet) {   # before 2026-12-17
# 2026-12-17: -Urgent marks cards that show during Focus mode; a new update on a card put away with Remind me later
# brings that card back now, with its earlier updates
function Add-Cards($events, [switch]$Quiet, [switch]$Urgent) {
    foreach ($e in @($events | Where-Object { $_ })) {
        $k = $e.Key
        $card = $script:CardMap[$k]
        # if (-not $card) { $card = @{ Key = $k; Events = (New-Object System.Collections.ArrayList); Expanded = $false; Form = $null }; $script:CardMap[$k] = $card }   # before 2026-12-17
        if (-not $card) {
            $card = @{ Key = $k; Events = (New-Object System.Collections.ArrayList); Expanded = $false; Form = $null; Reminder = $false; FocusShow = $false }
            if ($script:Snoozed -and $script:Snoozed.ContainsKey($k)) {
                foreach ($old in @($script:Snoozed[$k].Events)) { [void]$card.Events.Add($old) }
                $script:Snoozed.Remove($k); Save-Snoozed
            }
            $script:CardMap[$k] = $card
        }
        else { [void]$script:CardOrder.Remove($k) }
        if ($Urgent) { $card.FocusShow = $true }
        [void]$card.Events.Add($e)
        $card.Copied = ''                                   # 2026-12-23: a new message gets its own suggested replies
        [void]$script:CardOrder.Add($k)                     # newest card goes on top
        if ($card.Form) { Remove-CardForm $card }           # rebuilt with the new update
    }
    if (-not $Quiet) { $script:CardsPendingSound = $true }
    Save-Cards
    Update-CardStack
}

# ---------------------------------------------------------------- next-step notes (added 2026-12-17)
# One short line per ticket: the next thing to do on it. It shows on that ticket's cards and in the morning
# briefing, so after a switch you see where you left off. Kept in next-steps.json.
$script:Notes = @{}

function Get-Notes {
    $script:Notes = @{}
    if (-not (Test-Path $NotesPath)) { return }
    try { (Get-Content -Raw -Encoding UTF8 $NotesPath | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $script:Notes[$_.Name] = [string]$_.Value.Text } }
    catch { Write-Log "Could not read next steps: $($_.Exception.Message)" }
}

function Get-NextStep([string]$k) { if ($script:Notes.ContainsKey($k)) { $script:Notes[$k] } else { '' } }

function Set-NextStep([string]$k, [string]$Text) {
    $Text = ($Text -replace '\s+', ' ').Trim()
    if ($Text) { $script:Notes[$k] = $Text } else { $script:Notes.Remove($k) }
    try {
        $o = [ordered]@{}
        foreach ($n in ($script:Notes.Keys | Sort-Object)) { $o[$n] = [ordered]@{ Text = $script:Notes[$n]; Saved = (Get-Date).ToString('o') } }
        ConvertTo-Json -InputObject $o -Depth 4 | Set-Content -Encoding UTF8 $NotesPath
    }
    catch { Write-Log "Could not save the next step: $($_.Exception.Message)" }
    # redraw what shows it: this ticket's card and the briefing
    if ($script:CardMap[$k]) { Remove-CardForm $script:CardMap[$k] }
    if ((Test-BriefingOpen) -and $script:BriefingRows) {
        $old = $script:BriefingForm
        # $script:BriefingForm = New-BriefingForm $script:BriefingRows   # before 2026-12-30 (after 1.5.8): always the full list
        $script:BriefingForm = New-BriefingPopup $script:BriefingRows
        $old.Hide(); [void]$script:CardTrash.Add($old)
    }
    Update-HubTab 'brief'   # 1.4.0: the Daily brief tab shows it too (its signature includes the notes)
    Update-CardStack
}

# a rounded, tinted box with wrapped text (the next step on a card)
function New-NoteBox([string]$Text, [int]$x, [int]$y, [int]$w) {
    $font = Get-UiFont Text 9
    $h = (Measure-TextHeight $Text $font ($w - 16)) + 10
    $b = New-Object Windows.Forms.Label
    $b.UseMnemonic = $false; $b.AutoSize = $false; $b.Text = $Text; $b.Font = $font; $b.Cursor = 'Hand'
    $b.BackColor = $script:P.Back; $b.SetBounds($x, $y, $w, $h)
    $b.add_Paint({ param($sender, $evt)
            $g = $evt.Graphics; $g.Clear($sender.BackColor); $g.SmoothingMode = 'AntiAlias'
            $g.FillPath((New-Object Drawing.SolidBrush $script:P.LaterBack), (Get-RoundPath ($sender.Width - 1) ($sender.Height - 1) $CardRadius))
            $r = New-Object Drawing.Rectangle 8, 5, ($sender.Width - 16), ($sender.Height - 10)
            [Windows.Forms.TextRenderer]::DrawText($g, $sender.Text, $sender.Font, $r, $script:P.LaterFore, [Windows.Forms.TextFormatFlags]'WordBreak, TextBoxControl, NoPrefix') })
    $b
}

function Test-NextStepOpen { [bool]($script:NoteForm -and -not $script:NoteForm.IsDisposed) }

function Show-NextStepWindow([string]$k) {
    # 2026-12-22: already open for this ticket: bring it forward, so what you typed stays. Another ticket's window is replaced.
    if ((Test-NextStepOpen) -and $script:NoteForm.Tag.Key -eq $k) { [void](Show-OpenWindow $script:NoteForm); return }
    if (Test-NextStepOpen) { $script:NoteForm.Close() }
    $W = 440; $cw = $W - 48
    $f = New-Object Windows.Forms.Form
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.TopMost = $true; $f.KeyPreview = $true
    $f.Text = "$AppName - next step"; $f.BackColor = $script:P.Back; $f.Width = $W; $f.Font = Get-UiFont Text 9.5
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $summary = if ($script:Tickets[$k]) { $script:Tickets[$k].Summary } elseif ($script:CardMap[$k]) { @($script:CardMap[$k].Events)[-1].Summary } else { '' }
    $title = New-CardLabel 'Next step' (Get-UiFont Semibold 12) ($script:P.Title); $title.SetBounds(24, 16, 300, 26)
    $sub = New-CardLabel $(if ($summary) { "$k $Dot $summary" } else { $k }) (Get-UiFont Text 9) ($script:P.Muted); $sub.AutoEllipsis = $true; $sub.SetBounds(25, 42, $cw, 18)
    $close = New-CloseCircle { $this.FindForm().Close() }; $close.SetBounds($W - 34, 12, 20, 20); $close.Visible = $true
    Register-WindowDrag $f @($title, $sub)
    $box = Set-InputStyle (New-Object Windows.Forms.TextBox); $box.BorderStyle = 'FixedSingle'; $box.MaxLength = 200
    $box.Text = Get-NextStep $k; $box.SetBounds(24, 70, $cw, 26)
    $hint = New-CardLabel 'One small, concrete action, like "Ask finance for the Q3 file". It shows on this ticket''s cards and in the morning briefing.' (Get-UiFont Text 8.5) ($script:P.Muted)
    $hint.SetBounds(25, 100, $cw, 34)
    $y = 142
    $f.Controls.AddRange(@($close, $title, $sub, $box, $hint))
    if (Get-NextStep $k) {
        $done = New-PillButton 'Done, clear it' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 24 $y 110 30
        $done.add_Click({ $t = $this.FindForm().Tag; $this.FindForm().Close(); Set-NextStep $t.Key '' })
        $f.Controls.Add($done)
    }
    $cancel = New-PillButton 'Cancel' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 24 - 96 - 8 - 96) $y 96 30
    $cancel.add_Click({ $this.FindForm().Close() })
    $save = New-PillButton 'Save' $script:P.Accent ([Drawing.Color]::White) (Get-UiFont Semibold 9) ($W - 24 - 96) $y 96 30
    $save.add_Click({ $t = $this.FindForm().Tag; $text = $t.Box.Text; $this.FindForm().Close(); Set-NextStep $t.Key $text })
    $f.Controls.AddRange(@($cancel, $save))
    $f.Height = $y + 30 + 20
    $f.Tag = @{ Key = $k; Box = $box }
    $f.add_KeyDown({ param($sender, $evt)
            if ($evt.KeyCode -eq 'Escape') { $sender.Close() }
            elseif ($evt.KeyCode -eq 'Enter') { $evt.SuppressKeyPress = $true; $t = $sender.Tag; $text = $t.Box.Text; $sender.Close(); Set-NextStep $t.Key $text } })
    # next to the ticket's card if it is on screen, else in the middle of the screen
    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $cf = if ($script:CardMap[$k]) { $script:CardMap[$k].Form } else { $null }
    $f.StartPosition = 'Manual'
    if ($cf -and $cf.Visible) { $f.Location = New-Object Drawing.Point ([Math]::Max($wa.Left, $cf.Left - $W - 10)), ([Math]::Min($cf.Top, $wa.Bottom - $f.Height)) }
    else { $f.Location = New-Object Drawing.Point ($wa.Left + ($wa.Width - $W) / 2), ($wa.Top + ($wa.Height - $f.Height) / 2) }
    $f.Region = New-Object Drawing.Region (Get-RoundPath $f.Width $f.Height $CardRadius)
    $f.add_Shown({ $b = $this.Tag.Box; [void]$b.Focus(); $b.SelectionStart = $b.Text.Length; $b.SelectionLength = 0 })   # cursor at the end, nothing selected
    $script:NoteForm = $f
    $f.Show(); $f.Activate()
}

# ---------------------------------------------------------------- Focus mode (added 2026-12-17)
# Tray > Focus > 25 / 45 / 90 minutes. Cards on screen step aside and new updates wait, except urgent ones:
# @mentions, tickets newly assigned to you, Highest/Blocker/Critical priority, or due today or overdue.
# A bar in the corner counts down (and fills as time passes). When the time is up, everything that waited
# shows at once, the bar offers another round, and reminders and the briefing that came due catch up.
$script:Focus = $null
$script:FocusDone = $null

function Test-FocusActive { [bool]$script:Focus }

function Test-UrgentEvent($e) {
    if ([string]$e.Reason -match 'Mentioned you|^Assigned to you') { return $true }
    if (@('Highest', 'Blocker', 'Critical') -contains [string]$e.Priority) { return $true }
    $d = [datetime]::MinValue
    if ($e.Due -and [datetime]::TryParse([string]$e.Due, [ref]$d) -and $d.Date -le (Get-Date).Date) { return $true }
    $false
}

function Save-Focus {
    if (-not $script:IsMainApp) { return }
    try {
        if (-not $script:Focus) { Remove-Item $FocusPath -ErrorAction SilentlyContinue; return }
        $o = [ordered]@{ Until = $script:Focus.Until.ToString('o'); Minutes = $script:Focus.Minutes; Held = @($script:Focus.Held | ForEach-Object { ConvertTo-PlainEvent $_ }) }
        if ($script:Focus.Started) { $o.Started = ([datetime]$script:Focus.Started).ToString('o') }
        ConvertTo-Json -InputObject $o -Depth 7 | Set-Content -Encoding UTF8 $FocusPath
    }
    catch { Write-Log "Could not save focus: $($_.Exception.Message)" }
}

function Restore-Focus {
    if (-not (Test-Path $FocusPath)) { return }
    try {
        $o = Get-Content -Raw -Encoding UTF8 $FocusPath | ConvertFrom-Json
        $held = New-Object System.Collections.ArrayList
        foreach ($x in @($o.Held | Where-Object { $_ })) { [void]$held.Add((ConvertTo-CardEvent $x)) }
        $until = [datetime]::Parse([string]$o.Until, $null, [Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime()
        $script:Focus = @{ Until = $until; Minutes = [int]$o.Minutes; Held = $held }
        if ($o.Started) { $script:Focus.Started = [datetime]::Parse([string]$o.Started, $null, [Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime() }
        if ($until -le (Get-Date)) { Stop-Focus }   # it ended while the app was closed: show what waited
    }
    catch { Write-Log "Could not read focus: $($_.Exception.Message)"; Remove-Item $FocusPath -ErrorAction SilentlyContinue }
}

function Start-Focus([int]$Minutes) {
    $held = if ($script:Focus) { $script:Focus.Held } else { New-Object System.Collections.ArrayList }
    if ($script:Focus) { Write-FocusLog }   # switching lengths mid-session: the time so far counts
    $script:Focus = @{ Until = (Get-Date).AddMinutes($Minutes); Minutes = $Minutes; Held = $held; Started = Get-Date }
    $script:FocusDone = $null
    foreach ($c in @($script:CardMap.Values)) { $c.FocusShow = $false }   # cards already on screen step aside
    Save-Focus
    Write-Log "Focus started: $Minutes minutes"
    Update-FocusBar; Update-CardStack
}

# 1.3.0: minutes actually focused go into focus-log.csv, for Your progress
function Write-FocusLog {
    if (-not $script:Focus -or -not $script:IsMainApp) { return }
    $start = if ($script:Focus.Started) { $script:Focus.Started } else { $script:Focus.Until.AddMinutes(- $script:Focus.Minutes) }
    $end = @((Get-Date), $script:Focus.Until) | Sort-Object | Select-Object -First 1
    $mins = [Math]::Round(($end - $start).TotalMinutes)
    if ($mins -lt 1) { return }
    try {
        if (-not (Test-Path $FocusLogPath)) { Set-Content -Path $FocusLogPath -Value 'Start,Minutes' -Encoding ASCII }
        Add-Content -Path $FocusLogPath -Value ('{0},{1}' -f $start.ToString('s'), $mins) -Encoding ASCII
    }
    catch { Write-Log "Could not log focus time: $($_.Exception.Message)" }
}

function Stop-Focus {
    if (-not $script:Focus) { return }
    Write-FocusLog
    $f = $script:Focus
    $script:Focus = $null
    $script:FocusDone = @{ Minutes = $f.Minutes; Count = @($f.Held).Count }
    Save-Focus
    Write-Log "Focus ended: $(@($f.Held).Count) updates had waited"
    foreach ($c in @($script:CardMap.Values)) { $c.FocusShow = $false }
    if (@($f.Held).Count) { Add-Cards @($f.Held) } else { Update-CardStack }
    Update-FocusBar; Update-CardStack
}

function Close-FocusBar {
    $script:FocusDone = $null
    if ($script:FocusBar -and -not $script:FocusBar.IsDisposed) { $script:FocusBar.Hide(); [void]$script:CardTrash.Add($script:FocusBar) }
    $script:FocusBar = $null
    Update-CardStack
}

function Format-FocusLeft {
    $left = $script:Focus.Until - (Get-Date)
    if ($left.TotalSeconds -lt 0) { $left = [TimeSpan]::Zero }
    '{0}:{1:00} left' -f [int][Math]::Floor($left.TotalMinutes), $left.Seconds
}

# the bar in the corner: a countdown while focusing (with a line that fills as time passes), then "Focus done"
function Update-FocusBar {
    if ($script:FocusBar -and -not $script:FocusBar.IsDisposed) { $script:FocusBar.Hide(); [void]$script:CardTrash.Add($script:FocusBar) }
    $script:FocusBar = $null
    if (-not $script:Focus -and -not $script:FocusDone) { return }
    $W = $CardWidth
    $f = New-Object JMW.CardForm
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.StartPosition = 'Manual'; $f.TopMost = $true
    $f.BackColor = $script:P.Back; $f.Width = $W; $f.Height = 50; $f.Text = "$AppName - focus"
    $f.add_Paint({ param($sender, $evt)
            Write-CardBorder $sender $evt.Graphics
            if ($script:Focus) {
                $total = [Math]::Max(1, $script:Focus.Minutes * 60)
                $done = [Math]::Min(1.0, [Math]::Max(0.0, 1 - ($script:Focus.Until - (Get-Date)).TotalSeconds / $total))
                $evt.Graphics.FillRectangle((New-Object Drawing.SolidBrush $script:P.Accent), 1, $sender.Height - 4, [int](($sender.Width - 2) * $done), 3)
            } })
    $big = New-CardLabel '' (Get-UiFont Semibold 10.5) ($script:P.Title); $big.SetBounds(16, 7, 250, 20)
    $small = New-CardLabel '' (Get-UiFont Text 8.5) ($script:P.Muted); $small.SetBounds(16, 26, 250, 17)
    $f.Controls.AddRange(@($big, $small))
    if ($script:Focus) {
        $big.Text = "Focus $Dot $(Format-FocusLeft)"
        $n = @($script:Focus.Held).Count
        $small.Text = if ($n) { "$n update$(if ($n -ne 1) { 's' }) waiting $Dot urgent ones still show" } else { "Until $($script:Focus.Until.ToString('h:mm tt')) $Dot urgent updates still show" }
        $end = New-PillButton 'End now' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 16 - 84) 11 84 28
        $end.add_Click({ Stop-Focus })
        $f.Controls.Add($end)
    }
    else {
        $big.Text = "Focus done $Dot nice work"
        $n = $script:FocusDone.Count
        $small.Text = if ($n) { "$n update$(if ($n -ne 1) { 's' }) came in while you focused" } else { 'Nothing came in while you focused' }
        $again = New-PillButton "Another $($script:FocusDone.Minutes) min" $script:P.Accent ([Drawing.Color]::White) (Get-UiFont Semibold 9) ($W - 16 - 64 - 8 - 112) 11 112 28
        $again.add_Click({ Start-Focus $script:FocusDone.Minutes })
        $ok = New-PillButton 'Close' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 16 - 64) 11 64 28
        $ok.add_Click({ Close-FocusBar })
        $f.Controls.AddRange(@($again, $ok))
        # one sound for the end: the waiting cards bring their own, so only when nothing waited
        if ($script:S.CardSound -and -not $n) { try { $wav = Join-Path $env:WINDIR 'Media\Windows Notify System Generic.wav'; if (Test-Path $wav) { (New-Object Media.SoundPlayer $wav).Play() } } catch { } }
    }
    Set-CardShape $f
    $f.Opacity = [Math]::Max($f.Opacity, 0.95)   # a status bar to glance at: almost solid
    $script:FocusBar = $f
    $script:FocusBarBig = $big
}

# every second: the countdown, and the end of the session
function Invoke-FocusTick {
    if (-not $script:Focus) { return }
    if ((Get-Date) -ge $script:Focus.Until) { Stop-Focus; return }
    if ($script:FocusBar -and -not $script:FocusBar.IsDisposed) {
        $script:FocusBarBig.Text = "Focus $Dot $(Format-FocusLeft)"
        $script:FocusBar.Invalidate()
    }
}

# new updates go through here: during Focus mode only urgent ones show, the rest wait for the end
function Add-IncomingCards($events) {
    if (-not $script:Focus) { Add-Cards $events; return }
    $urgent = @($events | Where-Object { Test-UrgentEvent $_ })
    foreach ($e in @($events | Where-Object { -not (Test-UrgentEvent $_) })) { [void]$script:Focus.Held.Add($e) }
    Save-Focus
    if ($urgent.Count) { Add-Cards $urgent -Urgent } else { Update-FocusBar; Update-CardStack }
}

# ---------------------------------------------------------------- Remind me later (added 2026-12-17)
# Later on a card puts it away until a time you pick; then it comes back as a card marked "Reminder", with a sound.
# A new update on that ticket brings it back right away. Kept in reminders.json, so a restart doesn't lose them.
$script:Snoozed = @{}

function Save-Snoozed {
    if (-not $script:IsMainApp) { return }
    try {
        $all = @(foreach ($k in $script:Snoozed.Keys) {
                [ordered]@{ Key = $k; Until = ([datetime]$script:Snoozed[$k].Until).ToString('o'); Events = @($script:Snoozed[$k].Events | ForEach-Object { ConvertTo-PlainEvent $_ }) } })
        ConvertTo-Json -InputObject $all -Depth 7 | Set-Content -Encoding UTF8 $SnoozePath
    }
    catch { Write-Log "Could not save reminders: $($_.Exception.Message)" }
}

function Restore-Snoozed {
    if (-not (Test-Path $SnoozePath)) { return }
    try {
        foreach ($o in @(Get-Content -Raw -Encoding UTF8 $SnoozePath | ConvertFrom-Json | ForEach-Object { $_ } | Where-Object { $_ })) {
            $ev = New-Object System.Collections.ArrayList
            foreach ($x in @($o.Events | Where-Object { $_ })) { [void]$ev.Add((ConvertTo-CardEvent $x)) }
            $script:Snoozed[[string]$o.Key] = @{ Until = [datetime]::Parse([string]$o.Until, $null, [Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime(); Events = $ev }
        }
    }
    catch { Write-Log "Could not read reminders: $($_.Exception.Message)" }
}

# 9:00 AM on the next weekday
function Get-NextWorkMorning {
    $d = (Get-Date).Date.AddDays(1)
    while (@('Saturday', 'Sunday') -contains $d.DayOfWeek.ToString()) { $d = $d.AddDays(1) }
    $d.AddHours(9)
}

function Show-LaterMenu([string]$k, $anchor) {
    $m = New-Object Windows.Forms.ContextMenuStrip
    $m.ShowImageMargin = $false; $m.BackColor = $script:P.Back; $m.ForeColor = $script:P.Text; $m.Font = Get-UiFont Text 9.5
    $morning = Get-NextWorkMorning
    $dayName = if ($morning.Date -eq (Get-Date).Date.AddDays(1)) { 'Tomorrow' } else { $morning.DayOfWeek.ToString() }
    $choices = @(@('In 30 minutes', (Get-Date).AddMinutes(30)), @('In 1 hour', (Get-Date).AddHours(1)), @('In 2 hours', (Get-Date).AddHours(2)))
    if ((Get-Date).Hour -lt 13) { $choices += , @('This afternoon, 2:00 PM', (Get-Date).Date.AddHours(14)) }
    $choices += , @("$dayName, 9:00 AM", $morning)
    $hdr = $m.Items.Add('Remind me')
    $hdr.Enabled = $false
    foreach ($c in $choices) {
        $it = $m.Items.Add($c[0], $null, { Set-CardReminder $this.Tag.Key $this.Tag.Until })
        $it.Tag = @{ Key = $k; Until = $c[1] }; $it.ForeColor = $script:P.Text
    }
    $m.Show($anchor, (New-Object Drawing.Point 0, $anchor.Height))
}

function Set-CardReminder([string]$k, [datetime]$Until) {
    $card = $script:CardMap[$k]
    if (-not $card) { return }
    $script:Snoozed[$k] = @{ Until = $Until; Events = $card.Events }
    Remove-CardForm $card
    $script:CardMap.Remove($k); [void]$script:CardOrder.Remove($k)
    Save-Snoozed; Save-Cards; Update-CardStack
    Write-Log "Reminder set: $k at $($Until.ToString('ddd h:mm tt'))"
}

# a reminder comes back (its time came, or you picked it from the tray's Reminders list)
function Resume-Card([string]$k, [switch]$Quiet) {
    $s = $script:Snoozed[$k]
    if (-not $s) { return }
    $script:Snoozed.Remove($k); Save-Snoozed
    if (-not $script:CardMap[$k]) { $script:CardMap[$k] = @{ Key = $k; Events = (New-Object System.Collections.ArrayList); Expanded = $false; Form = $null; Reminder = $true; FocusShow = $false } }
    else { $script:CardMap[$k].Reminder = $true }
    Add-Cards @($s.Events) -Quiet:$Quiet
}

# every second: reminders that are due come back (after Focus mode, if one is on)
function Invoke-ReminderTick {
    if (-not $script:Snoozed.Count -or (Test-FocusActive)) { return }
    $now = Get-Date
    foreach ($k in @($script:Snoozed.Keys)) { if ($script:Snoozed[$k].Until -le $now) { Resume-Card $k } }
}

function Remove-CardForm($card) {
    if ($card.Form) { try { $card.Form.Hide() } catch { }; [void]$script:CardTrash.Add($card.Form); $card.Form = $null }
}

function Remove-Card([string]$k) {
    $card = $script:CardMap[$k]
    if (-not $card) { return }
    Remove-CardForm $card
    $script:CardMap.Remove($k); [void]$script:CardOrder.Remove($k)
    Save-Cards; Update-CardStack
}

function Clear-Cards {
    foreach ($k in @($script:CardOrder)) { Remove-CardForm $script:CardMap[$k] }
    $script:CardMap.Clear(); $script:CardOrder.Clear()
    Save-Cards; Update-CardStack
}

function Switch-CardExpanded([string]$k) {
    $card = $script:CardMap[$k]
    if (-not $card) { return }
    $card.Expanded = -not $card.Expanded
    Remove-CardForm $card
    Update-CardStack
}

function Open-CardTicket([string]$k) {
    $card = $script:CardMap[$k]
    if (-not $card) { return }
    # Open-Url (@($card.Events)[-1].Url)   # before 2026-12-23
    if (Test-OmEvent @($card.Events)[-1]) { Open-OutputMessenger } else { Open-Url (@($card.Events)[-1].Url) }   # 1.5.0
    Remove-Card $k          # opening the ticket counts as reading it
}

function Update-CardStack {
    $keys = @($script:CardOrder)
    # 2026-12-23: signed out of Output Messenger, its cards are kept but not shown (they come back when you sign in)
    if ($keys.Count -and (Test-OmHidden)) {
        $omKeys = @($keys | Where-Object { Test-OmEvent @($script:CardMap[$_].Events)[-1] })
        foreach ($k in $omKeys) { $c = $script:CardMap[$k]; if ($c.Form -and -not $c.Form.IsDisposed -and $c.Form.Visible) { $c.Form.Hide() } }
        $keys = @($keys | Where-Object { $omKeys -notcontains $_ })
    }
    if (Test-QuietTime) {
        # Do not disturb, a presentation or a full-screen app: keep the cards and show them afterwards
        foreach ($k in $keys) { $c = $script:CardMap[$k]; if ($c.Form) { $c.Form.Hide() } }
        if ($script:CardStrip -and -not $script:CardStrip.IsDisposed) { $script:CardStrip.Hide() }
        if (Test-BriefingOpen) { $script:BriefingForm.Hide() }
        if ($script:FocusBar -and -not $script:FocusBar.IsDisposed) { $script:FocusBar.Hide() }
        # $script:CardsHeld = ($keys.Count -gt 0) -or (Test-BriefingOpen)   # before 2026-12-17
        $script:CardsHeld = ($keys.Count -gt 0) -or (Test-BriefingOpen) -or [bool]$script:FocusBar
        return
    }
    $script:CardsHeld = $false
    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $gap = 8; $margin = 14
    # the morning briefing sits in the corner itself; notification cards stack above it
    $bottom = $wa.Bottom - $margin
    # 2026-12-17, Focus mode: the focus bar takes the corner; only urgent cards show, the rest (and the briefing) wait
    if ($script:FocusBar -and -not $script:FocusBar.IsDisposed) {
        $fb = $script:FocusBar
        $fb.Location = New-Object Drawing.Point ($wa.Right - $fb.Width - $margin), ($bottom - $fb.Height)
        if (-not $fb.Visible) { $fb.Show() }
        $fb.TopMost = $true
        $bottom = $fb.Top - $gap
    }
    if ($script:Focus) {
        foreach ($k in $keys) { $c = $script:CardMap[$k]; if (-not $c.FocusShow -and $c.Form -and $c.Form.Visible) { $c.Form.Hide() } }
        $keys = @($keys | Where-Object { $script:CardMap[$_].FocusShow })
        if ((Test-BriefingOpen) -and $script:BriefingForm.Visible) { $script:BriefingForm.Hide() }
    }
    if ((Test-BriefingOpen) -and -not $script:Focus) {
    # if (Test-BriefingOpen) {   # before 2026-12-17
        $bf = $script:BriefingForm
        $bf.Location = New-Object Drawing.Point ($wa.Right - $bf.Width - $margin), ($bottom - $bf.Height)
        if (-not $bf.Visible) { $bf.Show() }
        $bf.TopMost = $true
        $bottom = $bf.Top - $gap
    }
    foreach ($k in $keys) { $c = $script:CardMap[$k]; if (-not $c.Form -or $c.Form.IsDisposed) { $c.Form = New-CardForm $c } }
    $stripH = if ($keys.Count -ge 2) { 30 + $gap } else { 0 }
    $avail = $bottom - $wa.Top - $margin - $stripH
    $max = [Math]::Max(1, [int]$script:S.MaxVisibleCards)
    # newest first, as many as fit
    $visible = New-Object System.Collections.ArrayList
    $used = 0
    for ($i = $keys.Count - 1; $i -ge 0; $i--) {
        $c = $script:CardMap[$keys[$i]]
        $h = $c.Form.Height + $gap
        if ($visible.Count -ge $max -or ($visible.Count -gt 0 -and $used + $h -gt $avail)) { break }
        $visible.Insert(0, $c); $used += $h
    }
    foreach ($k in $keys) { $c = $script:CardMap[$k]; if (-not $visible.Contains($c) -and $c.Form.Visible) { $c.Form.Hide() } }
    $hidden = $keys.Count - $visible.Count

    $x = $wa.Right - $CardWidth - $margin
    $y = $bottom
    if ($stripH) {
        $strip = Get-CardStrip
        $script:CardStripInfo.Text = if ($hidden -gt 0) { "+$hidden more (older) $Dot Recent updates" } else { "$($keys.Count) notifications" }
        $y -= 30
        $strip.Location = New-Object Drawing.Point $x, $y
        if (-not $strip.Visible) { $strip.Show() }
        $y -= $gap
    }
    elseif ($script:CardStrip -and -not $script:CardStrip.IsDisposed) { $script:CardStrip.Hide() }
    # oldest at the bottom, newest on top
    foreach ($c in $visible) {
        $y -= $c.Form.Height
        $c.Form.Location = New-Object Drawing.Point $x, $y
        if (-not $c.Form.Visible) { $c.Form.Show() }
        $c.Form.TopMost = $true
        $y -= $gap
    }
    if ($script:CardsPendingSound -and $visible.Count) {
        $script:CardsPendingSound = $false
        if ($script:S.CardSound) {
            try {
                $wav = Join-Path $env:WINDIR 'Media\Windows Notify System Generic.wav'
                if (Test-Path $wav) { (New-Object Media.SoundPlayer $wav).Play() } else { [Media.SystemSounds]::Asterisk.Play() }
            }
            catch { }
        }
    }
    Set-CheckNotePlace   # 2026-12-24 (after 1.5.3): the tray icon's note steps to the left of what is in the corner now
}

# runs every second in the tray app: tidies closed cards, picks up cards from -TestToast / -OnlyKey,
# and hides or brings back cards as Do not disturb / full screen turns on and off
function Invoke-CardTick {
    try {
        foreach ($f in @($script:CardTrash)) { try { $f.Dispose() } catch { } }
        $script:CardTrash.Clear()
        if (Test-Path $InboxDir) {
            foreach ($file in @(Get-ChildItem $InboxDir -Filter *.json)) {
                try {
                    $ev = @(Get-Content -Raw -Encoding UTF8 $file.FullName | ConvertFrom-Json | ForEach-Object { $_ } | Where-Object { $_ } | ForEach-Object { ConvertTo-CardEvent $_ })
                    Remove-Item $file.FullName
                    # if ($ev.Count -and -not $script:Paused) { Add-Cards $ev }   # before 2026-12-17
                    if ($ev.Count -and -not $script:Paused) { Add-IncomingCards $ev }
                }
                catch { Write-Log "Could not read a card from the inbox: $($_.Exception.Message)"; Remove-Item $file.FullName -ErrorAction SilentlyContinue }
            }
            # -ShowSettings from another window asks this app to open its settings window (2026-12-17)
            $sr = Join-Path $InboxDir 'settings.request'
            # if (Test-Path $sr) { Remove-Item $sr -ErrorAction SilentlyContinue; Show-SettingsWindow }   # before 2026-12-24 (after 1.5.6)
            if (Test-Path $sr) { Remove-Item $sr -ErrorAction SilentlyContinue; if ($script:SetupPending) { Show-SetupWindow } else { Show-SettingsWindow } }   # the first-time setup comes first
            # -ClearCache / -ClearMemory from another window (2026-12-23)
            $cr = Join-Path $InboxDir 'clearcache.request'
            if (Test-Path $cr) { Remove-Item $cr -ErrorAction SilentlyContinue; Clear-AppCache }
            $mr = Join-Path $InboxDir 'clearmemory.request'
            if (Test-Path $mr) { Remove-Item $mr -ErrorAction SilentlyContinue; Clear-AppMemory }
        }
        # if ($script:CardOrder.Count -or (Test-BriefingOpen)) {   # before 2026-12-17
        if ($script:CardOrder.Count -or (Test-BriefingOpen) -or $script:FocusBar) {
            $quiet = Test-QuietTime
            if ($quiet -ne $script:CardsHeld) { Update-CardStack }
        }
        Invoke-FocusTick      # 2026-12-17: countdown and the end of a focus session
        Invoke-ReminderTick   # 2026-12-17: cards whose Remind me later time has come
        Invoke-CopyNoteTick   # 2026-12-30 (after 1.5.8): a card's Copy link goes back from Copied to Copy
        # Invoke-ProgressTick   # 1.3.0: Your progress numbers arriving from the background (before 2026-12-21)
        Invoke-BackgroundTick   # 1.4.0: the brief and progress data arriving from the background
        Invoke-BriefingTick
    }
    catch { Write-Log "Card tick failed: $($_.Exception.Message)" }
}

# ---------------------------------------------------------------- Output Messenger (added 2026-12-23, version 1.5.0)
# With OutputMessenger turned on in Settings, each check also reads the Output Messenger log on this PC (read-only,
# see OutputMessenger.ps1). A message you received and have not read yet becomes a purple card, one card per person
# or room, and a row in Recent updates. The card closes by itself once you have read the message in Output Messenger.
# The briefing and the Daily brief tab list who has unread messages for you. No sound: Output Messenger made its own.
# In Focus mode the cards wait for the end, like other updates. With NotificationStyle 'toasts' no card or toast is
# shown (Output Messenger already showed its own), only the row in Recent updates.
$script:OmMark     = ''                    # where the log had been read up to, e.g. M202612:648 (kept in state.json)
$script:OmPaths    = $null
$script:OmPathsAt  = [datetime]::MinValue
$script:OmRooms    = @{}
$script:OmRoomsAt  = [datetime]::MinValue
$script:OmConvs    = $null                 # who has unread messages for you (for the briefing); $null = not read yet
$script:OmSig      = ''
$script:OmProblem  = ''
$OmSqliteDir       = Join-Path $StateDir 'sqlite'
$OmListColor       = [Drawing.Color]::FromArgb(137, 58, 180)   # purple text in Recent updates (a plain white list in both themes)

# function Test-OmOn { [bool]$script:OmLoaded -and [bool]$script:S.OutputMessenger }   # before the break tests (2026-12-23): "false" in quotes counted as on
function Test-OmOn { [bool]$script:OmLoaded -and (ConvertTo-SettingFlag $script:S.OutputMessenger $false) }

# 2026-12-24 (after 1.5.5), Earl: while you chat, every message is read as it arrives, so no card ever showed and the
# app seemed to do nothing. With OutputMessengerCardAll on, every message you receive gets a card. One that was already
# read when its card was made is marked Seen, and a card holding such a message does not close by itself (it would
# close at once): it stays until you close it. Off, it is as before: a card only for unread messages.
function Test-OmCardAll { [bool](ConvertTo-SettingFlag $script:S.OutputMessengerCardAll $false) }

# how many days back the briefing looks for unread messages: a whole number from 0 to 3650, 14 when the setting is not a number
function Get-OmDays { [int][Math]::Min(3650, [Math]::Max(0, [double](ConvertTo-SettingNumber $script:S.OutputMessengerDays 14))) }

$script:OmMarkLog = ''                     # the log file $script:OmMark belongs to (kept in state.json)

# 2026-12-23: the check itself failing (Windows not giving the list of connections) counts as not signed in, so
# messages are hidden rather than shown unchecked, and nothing that draws cards can be stopped by it
function Test-OmSignedInSafe {
    try { [bool](Test-OmSignedIn) }
    catch { Set-OmProblem "Output Messenger: could not check whether you are signed in ($($_.Exception.Message)); its messages stay hidden"; $false }
}

# Turned off in Settings: purple cards and reminders of real messages go. A -TestChat sample has no message behind it and stays.
function Remove-OmCards {
    if (-not $script:IsMainApp -or -not $script:OmLoaded) { return }
    foreach ($k in @($script:CardOrder)) {
        $card = $script:CardMap[$k]
        if ($card -and (Test-OmEvent @($card.Events)[-1]) -and @($card.Events | ForEach-Object { Get-OmEventIds $_ }).Count) { Remove-Card $k }
    }
    $gone = 0
    foreach ($k in @($script:Snoozed.Keys)) {
        $ev = @($script:Snoozed[$k].Events)
        if ($ev.Count -and (Test-OmEvent $ev[-1]) -and @($ev | ForEach-Object { Get-OmEventIds $_ }).Count) { $script:Snoozed.Remove($k); $gone++ }
    }
    if ($gone) { Save-Snoozed }
}

# 2026-12-23: messages are shown only while you are signed in to Output Messenger (Test-OmSignedIn in
# OutputMessenger.ps1: it is running in your Windows session and connected to its server). Signed out, the purple
# cards are hidden, the briefing says to sign in, Recent updates leaves the chat rows out and the log is not read.
# They come back when you sign in. One failed check is let pass (Output Messenger reconnecting), so it takes two
# checks in a row, about a minute, before the messages are hidden; when the app starts it is decided at once.
$script:OmSignedIn  = $null                # $null = not checked yet
$script:OmOutChecks = 0

function Test-OmHidden {
    if (-not (Test-OmOn)) { return $false }
    if ($null -eq $script:OmSignedIn) {
        # $script:OmSignedIn = [bool](Test-OmSignedIn)   # before the break tests (2026-12-23): an error here stopped every card from being drawn
        $script:OmSignedIn = Test-OmSignedInSafe
        if (-not $script:OmSignedIn) { Write-Log 'Output Messenger: you are not signed in to it, so its messages are hidden until you sign in' }
    }
    -not $script:OmSignedIn
}

# the Recent updates list is drawn again, with or without the chat rows
function Reset-OmRecentList {
    if ($script:RecentList -and -not $script:RecentList.IsDisposed) { $script:RecentList.Tag = $null; Update-RecentList }
}

# part of every check: $true when signed in. Hides or brings back the messages when that changes.
function Update-OmSignIn {
    $was = $script:OmSignedIn
    # if (Test-OmSignedIn) {   # before 2026-12-23
    if (Test-OmSignedInSafe) {
        $script:OmOutChecks = 0; $script:OmSignedIn = $true
        if ($was -eq $false) {
            Write-Log 'Output Messenger: signed in again, showing your messages'
            if ($script:IsMainApp) { Reset-OmRecentList; Update-CardStack }
        }
        return $true
    }
    $script:OmOutChecks++
    if ($null -eq $was -or ($was -and $script:OmOutChecks -ge 2)) {
        $script:OmSignedIn = $false
        Write-Log 'Output Messenger: you are not signed in to it, so its messages are hidden until you sign in'
        if ($script:IsMainApp) { Reset-OmRecentList; Update-CardStack }
    }
    if ($script:OmSignedIn -eq $false) { Update-OmUnread $null }   # the briefing shows "sign in" instead of names
    $false
}

function Set-OmProblem([string]$m) { if ($m -and $m -ne $script:OmProblem) { Write-Log $m }; $script:OmProblem = $m }

# where the log is; looked for again every 10 minutes (Output Messenger installed since, or another account signed in)
function Get-OmPaths {
    if (-not (Test-OmOn)) { return $null }
    if (((Get-Date) - $script:OmPathsAt).TotalMinutes -lt 10) { return $script:OmPaths }
    $script:OmPathsAt = Get-Date
    try {
        if (-not (Initialize-OmSqlite $OmSqliteDir)) { $script:OmPaths = $null; Set-OmProblem 'Output Messenger is turned on in Settings, but it is not installed on this PC'; return $null }
        $p = Find-OmProfile
        if (-not $p) { $script:OmPaths = $null; Set-OmProblem 'Output Messenger is turned on in Settings, but it has saved no messages on this PC yet'; return $null }
        if (-not $script:OmPaths -or $script:OmPaths.Log -ne $p.Log) { Write-Log 'Output Messenger: reading your messages from its log on this PC'; $script:OmRoomsAt = [datetime]::MinValue }
        $script:OmPaths = $p
    }
    catch { $script:OmPaths = $null; Set-OmProblem "Output Messenger could not be read: $($_.Exception.Message)" }
    $script:OmPaths
}

function Get-OmRoomNames($p) {
    if (((Get-Date) - $script:OmRoomsAt).TotalMinutes -ge 10) { $script:OmRooms = Get-OmRooms $p; $script:OmRoomsAt = Get-Date }
    $script:OmRooms
}

# new messages become history rows and, in the tray app, purple cards
# function Send-OmNotifications($events) {   # before 2026-12-23 (after 1.5.1)
# 2026-12-23 (after 1.5.1): $cardEvents, when given, are the ones that also get a card (the messages you have not
# viewed yet); every one of $events gets its row in Recent updates.
function Send-OmNotifications($events, $cardEvents) {
    $events = @($events | Where-Object { $_ })
    if (-not $events.Count) { return }
    foreach ($e in $events) { Add-History $e }
    if ($PSBoundParameters.ContainsKey('cardEvents')) { $events = @($cardEvents | Where-Object { $_ }) }
    if (-not $events.Count) { return }
    if ($script:Paused -or -not $script:IsMainApp) { return }
    if ($script:S.NotificationStyle -eq 'toasts' -or -not $script:CardsAvailable) { return }
    if ($script:Focus) {
        foreach ($e in $events) { [void]$script:Focus.Held.Add($e) }
        Save-Focus; Update-FocusBar; Update-CardStack
        return
    }
    Add-Cards $events -Quiet
}

# a card whose messages you have all read in Output Messenger closes by itself (not one you asked to be reminded of)
function Close-ReadOmCards($p) {
    if (-not $script:IsMainApp) { return }
    <# before the break tests (2026-12-23): two queries for every open purple card, at every check
    foreach ($k in @($script:CardOrder)) {
        $card = $script:CardMap[$k]
        if (-not $card -or $card.Reminder -or -not (Test-OmEvent @($card.Events)[-1])) { continue }
        $ids = @($card.Events | ForEach-Object { Get-OmEventIds $_ })
        if ($ids.Count -and (Get-OmUnreadCount $p $ids) -eq 0) { Remove-Card $k }
    }
    #>
    $byCard = @{}; $all = New-Object System.Collections.ArrayList
    foreach ($k in @($script:CardOrder)) {
        $card = $script:CardMap[$k]
        if (-not $card -or $card.Reminder -or -not (Test-OmEvent @($card.Events)[-1])) { continue }
        if (@($card.Events | Where-Object { $_.Seen }).Count) { continue }   # 2026-12-24 (after 1.5.5): shown although already read (OutputMessengerCardAll): stays until you close it
        $ids = @($card.Events | ForEach-Object { Get-OmEventIds $_ })
        if ($ids.Count) { $byCard[$k] = $ids; [void]$all.AddRange($ids) }
    }
    if (-not $byCard.Count) { return }
    $unread = @{}
    foreach ($id in @(Get-OmUnreadIds $p ([string[]]$all.ToArray()))) { $unread[[string]$id] = $true }   # one question to the log for all the cards
    foreach ($k in @($byCard.Keys)) { if (-not @($byCard[$k] | Where-Object { $unread[[string]$_] }).Count) { Remove-Card $k } }
}

# who has unread messages for you; the briefing and the Daily brief tab are drawn again when that changes
function Update-OmUnread($p) {
    $convs = @()
    # if ($p) { $convs = @(Group-OmConversation (Get-OmUnread $p ([int]$script:S.OutputMessengerDays) (Get-OmRoomNames $p))) }   # before 2026-12-23: a setting that is not a number was an error
    if ($p) { $convs = @(Group-OmConversation (Get-OmUnread $p (Get-OmDays) (Get-OmRoomNames $p))) }
    # $sig = if ($p) { 'on:' + ((@($convs | ForEach-Object { $_.Messages } | ForEach-Object { $_.Id }) | Sort-Object) -join ',') } else { '' }   # before the sign-in check (2026-12-23)
    $sig = if ($p) { 'on:' + ((@($convs | ForEach-Object { $_.Messages } | ForEach-Object { $_.Id }) | Sort-Object) -join ',') } elseif (Test-OmHidden) { 'out' } else { '' }
    $script:OmConvs = if ($p) { $convs } else { $null }
    if ($sig -eq $script:OmSig) { return }
    $script:OmSig = $sig
    if (-not $script:IsMainApp) { return }
    if ((Test-BriefingOpen) -and $script:BriefingRows) {
        $old = $script:BriefingForm
        # $script:BriefingForm = New-BriefingForm $script:BriefingRows   # before 2026-12-30 (after 1.5.8): always the full list
        $script:BriefingForm = New-BriefingPopup $script:BriefingRows
        $old.Hide(); [void]$script:CardTrash.Add($old); Update-CardStack
    }
    Update-HubTab 'brief'
}

# part of every check (Invoke-Check). A problem here never stops the Jira check.
function Invoke-OmCheck {
    try {
        $p = Get-OmPaths
        # if (-not $p) { Update-OmUnread $null; return }   # before the break tests (2026-12-23): turned off in Settings, open purple cards stayed
        if (-not $p) { if (-not (Test-OmOn)) { Remove-OmCards }; Update-OmUnread $null; return }
        if (-not (Update-OmSignIn)) { return }   # 2026-12-23: nothing is read or shown while you are signed out of Output Messenger
        # 2026-12-23: the mark belongs to one log. Another account signed in to Output Messenger has its own log, with
        # its own numbering, so reading starts again from the end of that one.
        if ($script:OmMarkLog -and $script:OmMarkLog -ne [string]$p.Log) { Write-Log 'Output Messenger: a different message log (another account); starting from its newest message'; $script:OmMark = '' }
        $script:OmMarkLog = [string]$p.Log
        # $rooms = Get-OmRoomNames $p   # before 2026-12-23
        # $res = Get-OmNewMessages $p ([string]$script:OmMark) $rooms
        # $cut = (Get-Date).AddHours(-[Math]::Max(1, [double]$script:S.CatchUpHours))
        [void](Get-OmTables $p)   # a log that is locked or damaged fails here, quickly, before anything else waits on it
        $rooms = Get-OmRoomNames $p
        # only what is still unread, and nothing older than the app catches up on after being closed
        $cut = (Get-Date).AddHours(-[Math]::Max(1, [double](ConvertTo-SettingNumber $script:S.CatchUpHours 12)))
        $res = Get-OmNewMessages $p ([string]$script:OmMark) $rooms $cut.Date
        if ($res.Reset) { Write-Log 'Output Messenger: its message log is not the one read before (cleared or replaced); starting from its newest message' }
        $script:OmMark = [string]$res.Mark
        # $new = @($res.Messages | Where-Object { $_.Unread -and $_.Time -ge $cut })   # before 2026-12-23 (after 1.5.1)
        # if ($new.Count) { Send-OmNotifications @(Group-OmConversation $new | Sort-Object LastTime | ForEach-Object { ConvertTo-OmEvent $_ }) }
        # 2026-12-23 (after 1.5.1): a message you viewed in Output Messenger before this check came round (the chat
        # was open as it arrived, or you read it within the half minute) was passed over for good, so a conversation
        # you were in never showed anywhere. Now every message you receive gets its row in Recent updates; a card is
        # still shown only for the ones you have not viewed yet.
        $got = @($res.Messages | Where-Object { $_.Time -ge $cut })
        $new = @($got | Where-Object { $_.Unread })
        # 2026-12-24 (after 1.5.2): no card for a message Output Messenger left marked unread although you have
        # written in that chat since, or read a later message there
        if ($new.Count) {
            $still = @{}
            foreach ($id in @(Get-OmUnreadIds $p ([string[]]@($new | ForEach-Object { $_.Id })))) { $still[[string]$id] = $true }
            $new = @($new | Where-Object { $still[[string]$_.Id] })
        }
        if ($got.Count) {
            $rowEvents = @(Group-OmConversation $got | Sort-Object LastTime | ForEach-Object { ConvertTo-OmEvent $_ })
            $cardEvents = @(Group-OmConversation $new | Sort-Object LastTime | ForEach-Object { ConvertTo-OmEvent $_ })
            # 2026-12-24 (after 1.5.5): OutputMessengerCardAll: a card for every message, read or not; the read ones are marked
            if (Test-OmCardAll) {
                $unreadNow = @{}; foreach ($m in $new) { $unreadNow[[string]$m.Id] = $true }
                foreach ($e in $rowEvents) { $e | Add-Member NoteProperty Seen ([bool](Test-OmEntryViewed ([string]$e.EntryId) $unreadNow)) -Force }
                $cardEvents = $rowEvents
            }
            $script:CheckNew = [int]$script:CheckNew + $cardEvents.Count   # 2026-12-24 (after 1.5.3): unread chats count as new in the tray icon's note
            Send-OmNotifications $rowEvents $cardEvents
        }
        Close-ReadOmCards $p
        Update-OmUnread $p
        if ($script:IsMainApp) { Update-RecentList }   # an open Recent updates window gets the new chat rows, and loses the viewed ones when that is turned on
        $script:OmProblem = ''
    }
    catch { Set-OmProblem "Output Messenger check failed: $($_.Exception.Message)" }
}

# brings Output Messenger's window to the front (or starts it)
# 2026-12-23 (after 1.5.1): the window is now found and shown by Show-OmWindow in OutputMessenger.ps1, also when it is
# hidden (closed to the tray) or Windows first refuses to put it in front; the function before that is kept below.
function Open-OutputMessenger {
    try {
        $r = if ($script:OmLoaded) { Show-OmWindow } else { 'none' }
        if ($r -eq 'front') { return }
        if ($r -eq 'behind') { Write-Log 'Open chat: Windows kept Output Messenger behind the window in front (its taskbar button flashes); click it there'; return }
        # not running: starting it shows it
        $exe = if ($script:OmLoaded -and (Get-OmProgramDir)) { Join-Path (Get-OmProgramDir) 'OutputMessenger.exe' } else { '' }
        if ($exe -and (Test-Path $exe)) { Start-Process $exe } else { Write-Log 'Open chat: Output Messenger is not running and was not found on this PC' }
    }
    catch { Write-Log "Could not open Output Messenger: $($_.Exception.Message)" }
}

<# before 2026-12-23 (after 1.5.1)
function Open-OutputMessenger {
    try {
        if (-not ('JMW.OmWin' -as [type])) {
            Add-Type -Namespace JMW -Name OmWin -MemberDefinition @'
[DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
[DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
'@
        }
        $proc = @(Get-Process OutputMessenger -ErrorAction SilentlyContinue | Sort-Object StartTime)[0]
        if ($proc -and $proc.MainWindowHandle -ne [IntPtr]::Zero) {
            if ([JMW.OmWin]::IsIconic($proc.MainWindowHandle)) { [void][JMW.OmWin]::ShowWindow($proc.MainWindowHandle, 9) }   # 9 = restore
            [void][JMW.OmWin]::SetForegroundWindow($proc.MainWindowHandle)
            return
        }
        # no window to bring forward (closed to the tray, or not running): starting it shows it
        $exe = if ($proc -and $proc.Path) { $proc.Path } elseif ($script:OmLoaded -and (Get-OmProgramDir)) { Join-Path (Get-OmProgramDir) 'OutputMessenger.exe' } else { '' }
        if ($exe -and (Test-Path $exe)) { Start-Process $exe }
    }
    catch { Write-Log "Could not open Output Messenger: $($_.Exception.Message)" }
}
#>

# ---------------------------------------------------------------- Clear viewed chats (added 2026-12-23, after 1.5.1)
# Every message you receive is a purple row in Recent updates. A row is "viewed" once you have read all its messages
# in Output Messenger. Viewed rows leave the list when you press Clear viewed chats there (the rows you cleared are
# remembered in state.json), or by themselves with OutputMessengerClearViewed turned on in Settings. Nothing is
# removed from history.csv or from Output Messenger; the rows are only left out of the list.
if ($null -eq $script:OmCleared) { $script:OmCleared = [ordered]@{} }

function Test-OmAutoClear { (Test-OmOn) -and (ConvertTo-SettingFlag $script:S.OutputMessengerClearViewed $false) }

# which of these chat rows (their EntryIds) are viewed: one question to Output Messenger's log for all of them
function Get-OmViewedRows($p, [string[]]$EntryIds) {
    $ids = @($EntryIds | ForEach-Object { Get-OmEventIds ([pscustomobject]@{ EntryId = $_ }) } | Select-Object -Unique)
    if (-not $ids.Count) { return @() }
    $unread = @{}
    foreach ($id in @(Get-OmUnreadIds $p ([string[]]$ids))) { $unread[[string]$id] = $true }
    @(Get-OmViewedEntryIds $EntryIds $unread)
}

# the chat rows Recent updates leaves out, as keys: the ones you cleared and, with the setting on, the viewed ones
function Get-OmHiddenRows($rows) {
    $hide = @{}
    $om = @($rows | ForEach-Object { [string]$_.EntryId } | Where-Object { $_.StartsWith('om:') })
    if (-not $om.Count) { return $hide }
    foreach ($id in $om) { if ($script:OmCleared.Contains($id)) { $hide[$id] = $true } }
    if ((Test-OmAutoClear) -and $script:OmPaths) {
        try { foreach ($id in @(Get-OmViewedRows $script:OmPaths ([string[]]@($om | Where-Object { -not $hide[$_] })))) { $hide[[string]$id] = $true } }
        catch { }   # the log is busy: the rows stay for now and go at the next check
    }
    $hide
}

# The Clear viewed chats button: returns the line shown next to it.
function Clear-OmViewedChats {
    if (-not (Test-OmOn)) { return 'Output Messenger is turned off in Settings.' }
    if (Test-OmHidden) { return 'Sign in to Output Messenger first.' }
    $p = Get-OmPaths
    if (-not $p) { return 'Output Messenger''s messages could not be read on this PC.' }
    try {
        $rows = @(); if (Test-Path $HistoryPath) { $rows = @(Import-Csv -Encoding UTF8 $HistoryPath) }
        $om = @($rows | ForEach-Object { [string]$_.EntryId } | Where-Object { $_.StartsWith('om:') -and -not $script:OmCleared.Contains($_) } | Select-Object -Unique)
        $viewed = @(Get-OmViewedRows $p ([string[]]$om))
    }
    catch { return "Could not check which chats you have viewed: $($_.Exception.Message)" }
    foreach ($id in $viewed) { $script:OmCleared[[string]$id] = $true }
    $left = $om.Count - $viewed.Count
    if ($viewed.Count) {
        if ($script:LastScanUtc) { Save-State }
        Write-Log "Cleared $($viewed.Count) viewed $(if ($viewed.Count -eq 1) { 'chat' } else { 'chats' }) from Recent updates"
        Reset-OmRecentList
    }
    $what = if ($viewed.Count) { "Cleared $($viewed.Count) viewed $(if ($viewed.Count -eq 1) { 'chat' } else { 'chats' })." } else { 'No viewed chats to clear.' }
    if ($left -gt 0) { $what += " $left not viewed yet $(if ($left -eq 1) { 'stays' } else { 'stay' })." }
    $what
}

# a suggested reply was clicked on a card: it goes to the clipboard and Output Messenger comes to the front. The card
# stays, saying it was copied, and closes by itself once the message is read there.
function Set-ClipboardText([string]$Text) { [Windows.Forms.Clipboard]::SetText($Text) }   # on its own so a test can stand in for it

function Copy-OmReply([string]$k, [string]$Text) {
    if (-not $Text) { return }
    # try { [Windows.Forms.Clipboard]::SetText($Text) }   # before 2026-12-23
    try { Set-ClipboardText $Text }
    catch { Write-Log "Could not copy the reply: $($_.Exception.Message)"; return }
    $card = $script:CardMap[$k]
    if ($card) { $card.Copied = $Text; Remove-CardForm $card }
    Open-OutputMessenger
    Update-CardStack
}

# the icon tile on an Output Messenger card: a purple square with a white speech bubble
function Get-OmIconBitmap {
    if ($script:OmIcon -and $script:OmIconTheme -eq $script:ThemeApplied) { return $script:OmIcon }
    $bmp = New-Object Drawing.Bitmap 64, 64
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'
    $purple = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(255, $script:P.Om.R, $script:P.Om.G, $script:P.Om.B))
    $white  = New-Object Drawing.SolidBrush ([Drawing.Color]::White)
    $g.FillPath($purple, (Get-RoundPath 62 62 14))
    $bubble = Get-RoundPath 38 26 9
    $move = New-Object Drawing.Drawing2D.Matrix; $move.Translate(12, 14); $bubble.Transform($move)
    $g.FillPath($white, $bubble)
    $g.FillPolygon($white, [Drawing.Point[]]@((New-Object Drawing.Point 20, 36), (New-Object Drawing.Point 20, 50), (New-Object Drawing.Point 34, 38)))
    foreach ($x in 22, 29, 36) { $g.FillEllipse($purple, $x, 24, 5, 5) }
    $g.Dispose()
    $script:OmIcon = $bmp; $script:OmIconTheme = $script:ThemeApplied
    $bmp
}

# The Output Messenger part of the briefing: a purple heading, then a line per person or room with unread messages.
# $W is the width it may fill. Returns @{ Panel; Height } or $null when Output Messenger is off or not read yet.
function New-OmBriefPanel([int]$W) {
    # if (-not (Test-OmOn) -or $null -eq $script:OmConvs) { return $null }   # before the sign-in check (2026-12-23)
    if (-not (Test-OmOn)) { return $null }
    if (Test-OmHidden) {
        # signed out of Output Messenger: one line saying so, and no names or messages
        $pad = 20
        $p = New-Object Windows.Forms.Panel; $p.BackColor = $script:P.Back
        $head = New-CardLabel "Output Messenger $Dot sign in to Output Messenger to see your messages here" (Get-UiFont Semibold 9.5) ($script:P.Muted)
        $head.TextAlign = 'MiddleLeft'; $head.SetBounds($pad - 2, 6, $W - 2 * $pad - 100, 22)
        $open = New-CardLabel 'Open chat' (Get-UiFont Semibold 9) ($script:P.OmLink)
        $open.TextAlign = 'MiddleRight'; $open.SetBounds($W - $pad - 100 + 4, 6, 100, 22); $open.Cursor = 'Hand'
        $open.add_Click({ Open-OutputMessenger })
        $p.Controls.AddRange(@($head, $open))
        $p.Size = New-Object Drawing.Size $W, 36
        return @{ Panel = $p; Height = 36 }
    }
    if ($null -eq $script:OmConvs) { return $null }
    $convs = @($script:OmConvs); $pad = 20
    $p = New-Object Windows.Forms.Panel; $p.BackColor = $script:P.Back
    $tip = New-Object Windows.Forms.ToolTip; $tip.ShowAlways = $true; $tip.AutoPopDelay = 30000; $tip.InitialDelay = 400
    $p.Tag = $tip   # keeps the tooltips alive with the panel
    $headColor = if ($convs.Count) { $script:P.OmLink } else { $script:P.Muted }
    $head = New-CardLabel "Output Messenger $Dot $(Get-OmSummaryLine $convs $Dot)" (Get-UiFont Semibold 9.5) $headColor
    $head.TextAlign = 'MiddleLeft'; $head.SetBounds($pad - 2, 6, $W - 2 * $pad - 100, 22)
    $open = New-CardLabel 'Open chat' (Get-UiFont Semibold 9) ($script:P.OmLink)
    $open.TextAlign = 'MiddleRight'; $open.SetBounds($W - $pad - 100 + 4, 6, 100, 22); $open.Cursor = 'Hand'
    $open.add_Click({ Open-OutputMessenger })
    $p.Controls.AddRange(@($head, $open))
    $y = 32
    $nameFont = Get-UiFont Semibold 9.5; $textFont = Get-UiFont Text 9
    foreach ($c in @($convs | Select-Object -First 4)) {
        $row = New-Object Windows.Forms.Panel; $row.SetBounds(0, $y, $W, 24); $row.BackColor = $script:P.Back; $row.Cursor = 'Hand'
        $bar = New-Object Windows.Forms.Panel; $bar.BackColor = $script:P.Om; $bar.SetBounds(0, 1, 6, 22)
        $nameText = if ($c.Count -gt 1) { "$($c.Name) ($($c.Count))" } else { [string]$c.Name }
        $nw = [Math]::Min(260, [Windows.Forms.TextRenderer]::MeasureText($nameText, $nameFont).Width + 14)   # Get-FitText keeps 8 px of the width free
        $name = New-CardLabel (Get-FitText $nameText $nameFont $nw) $nameFont ($script:P.Text)
        $name.TextAlign = 'MiddleLeft'; $name.SetBounds(18, 1, $nw, 22)
        $lastText = "$(Format-WhenShort $c.LastTime): $(if ($c.IsRoom) { "$($c.LastFrom): " })$($c.LastText)"
        $tw = $W - (18 + $nw + 6) - 16
        $last = New-CardLabel (Get-FitText $lastText $textFont $tw) $textFont ($script:P.Last)
        $last.TextAlign = 'MiddleLeft'; $last.SetBounds(18 + $nw + 6, 1, $tw, 22)
        $all = (@($c.Messages | ForEach-Object { "$($_.Time.ToString('MMM d, h:mm tt'))  $(if ($c.IsRoom) { "$($_.From): " })$($_.Text)" }) -join "`n")
        if ($all.Length -gt 900) { $all = $all.Substring(0, 897) + '...' }
        foreach ($ctl in @($row, $bar, $name, $last)) { $ctl.Cursor = 'Hand'; $ctl.add_Click({ Open-OutputMessenger }); $tip.SetToolTip($ctl, (($all -replace '(.{1,90})(\s|$)', "`$1`n").Trim())) }
        $row.Controls.AddRange(@($bar, $name, $last))
        $p.Controls.Add($row)
        $y += 24
    }
    if ($convs.Count -gt 4) {
        $more = New-CardLabel "+$($convs.Count - 4) more in Output Messenger" (Get-UiFont Text 8.5) ($script:P.Muted)
        $more.SetBounds(18, $y + 2, $W - 36, 18); $p.Controls.Add($more); $y += 22
    }
    $y += 8
    $p.Size = New-Object Drawing.Size $W, $y
    @{ Panel = $p; Height = $y }
}

# the same, as lines of text (for ... -Once and ... -Once -Briefing)
function Get-OmBriefText {
    if (-not (Test-OmOn)) { return @('Output Messenger: off (turn it on in Settings)') }
    $p = Get-OmPaths
    if (-not $p) { return @("Output Messenger: $(if ($script:OmProblem) { $script:OmProblem } else { 'not found on this PC' })") }
    if (Test-OmHidden) { return @('Output Messenger: not signed in (sign in to Output Messenger to see your messages)') }   # 2026-12-23
    $convs = @(Group-OmConversation (Get-OmUnread $p (Get-OmDays) (Get-OmRoomNames $p)))   # Get-OmDays since 2026-12-23 (was [int]$script:S.OutputMessengerDays)
    $lines = @("Output Messenger: $(Get-OmSummaryLine $convs '-')")
    foreach ($c in $convs) {
        $t = [string]$c.LastText; if ($t.Length -gt 90) { $t = $t.Substring(0, 87) + '...' }
        $lines += "  $($c.Name) ($($c.Count)), $(Format-WhenShort $c.LastTime): $(($t -replace '\s+', ' '))"
    }
    $lines
}

# ---------------------------------------------------------------- morning briefing (added 2026-12-16)
# Weekdays at 8:00 (or the first time the app runs after that on a weekday), one card lists every open
# ticket assigned to you or reported by you: the left bar's color is the priority, the label on the
# right is how soon it is due, and the last line is what was last done, by whom and when.
$script:LastBriefing   = ''
$script:BriefingAt     = $null   # 1.4.0: when the briefing rows were last loaded (the Daily brief tab reuses them)
$script:BriefError     = ''
$script:BriefingRetry  = [datetime]::MinValue
$BriefingWidth = 660

function Test-BriefingOpen { [bool]($script:BriefingForm -and -not $script:BriefingForm.IsDisposed) }

function Get-PriorityStyle([string]$p) {
    switch ($p) {
        'Highest' { return @{ Rank = 1; Color = [Drawing.Color]::FromArgb(176, 28, 28) } }
        'High'    { return @{ Rank = 2; Color = [Drawing.Color]::FromArgb(232, 96, 40) } }
        'Medium'  { return @{ Rank = 3; Color = [Drawing.Color]::FromArgb(226, 172, 24) } }
        'Low'     { return @{ Rank = 4; Color = [Drawing.Color]::FromArgb(110, 140, 170) } }
        'Lowest'  { return @{ Rank = 5; Color = [Drawing.Color]::FromArgb(170, 180, 190) } }
    }
    @{ Rank = 3; Color = [Drawing.Color]::FromArgb(190, 190, 190) }
}

function Get-DueStyle($due) {
    $white = [Drawing.Color]::White; $dark = [Drawing.Color]::FromArgb(45, 45, 45)
    if (-not $due) { return @{ Text = 'No due date'; Back = $script:P.NoneBack; Fore = $script:P.NoneFore; Days = 9999 } }
    $days = ([datetime]$due - (Get-Date).Date).Days
    if ($days -lt 0)  { return @{ Text = "Overdue $(-$days)d"; Back = [Drawing.Color]::FromArgb(196, 36, 36); Fore = $white; Days = $days } }
    if ($days -eq 0)  { return @{ Text = 'Due today'; Back = [Drawing.Color]::FromArgb(236, 120, 0); Fore = $white; Days = $days } }
    if ($days -eq 1)  { return @{ Text = 'Due tomorrow'; Back = [Drawing.Color]::FromArgb(236, 120, 0); Fore = $white; Days = $days } }
    if ($days -le 6)  { return @{ Text = 'Due ' + ([datetime]$due).ToString('ddd MMM d'); Back = [Drawing.Color]::FromArgb(250, 214, 80); Fore = $dark; Days = $days } }
    @{ Text = 'Due ' + ([datetime]$due).ToString('MMM d'); Back = $script:P.LaterBack; Fore = $script:P.LaterFore; Days = $days }
}

function Format-WhenShort([datetime]$t) {
    $d = ((Get-Date).Date - $t.Date).Days
    if ($d -eq 0) { return 'today ' + $t.ToString('h:mm tt') }
    if ($d -eq 1) { return 'yesterday ' + $t.ToString('h:mm tt') }
    if ($d -lt 7) { return $t.ToString('ddd h:mm tt') }
    "$($t.ToString('MMM d')) ($d days ago)"
}

function Test-BotAuthor($a) {
    if (-not $a) { return $true }
    ([string]$a.accountType -eq 'app') -or ([string]$a.displayName -match '^Automation for Jira$') -or (@($script:S.IgnoreActors) -contains [string]$a.displayName)
}

# one changelog item in plain words, e.g. "Status: In Progress", "Due date set to Fri Dec 18", "Attached report.xlsx"
function Format-BriefingChange($it) {
    $field = [string]$it.field
    $old = [string]$it.fromString; $new = [string]$it.toString
    if ($field -in 'Rank', 'RemoteIssueLink', 'WorklogId', 'Comment') { return }
    if ($new.Length -gt 50) { $new = $new.Substring(0, 47) + '...' }
    switch ($field) {
        'duedate'     { if ($it.to) { try { return 'Due date set to ' + ([datetime]::ParseExact(([string]$it.to).Substring(0, 10), 'yyyy-MM-dd', $null)).ToString('ddd MMM d') } catch { return 'Due date changed' } } else { return 'Due date removed' } }
        'Attachment'  { if ($new) { return "Attached $new" } else { return "Removed attachment $old" } }
        'status'      { return "Status: $new" }
        'assignee'    { if ($new) { return "Assigned to $new" } else { return 'Unassigned' } }
        'resolution'  { if ($new) { return "Resolved: $new" } else { return 'Reopened' } }
        'summary'     { return 'Title changed' }
        'description' { return 'Description edited' }
        'environment' { return 'Environment edited' }
        'Link'        { if ($new) { return $new } else { return "Link removed: $old" } }
    }
    $name = (Get-Culture).TextInfo.ToTitleCase($field)
    if ($old -match ', ' -or $new -match ', ') { return "$name changed" }
    if (-not $new) { return "$name cleared" }
    "${name}: $new"
}

# the newest comment or field change on a ticket, by a person (you included)
function Get-LastActivity([string]$Key, $h, [string]$base) {
    $best = $null
    $lastComment = $null
    try {
        $res = Invoke-RestMethod -Uri "$base/issue/$Key/comment?orderBy=-created&maxResults=10" -Headers $h -TimeoutSec 20
        # people only: Automation for Jira and other bots are not "what was done", nor someone waiting on you
        $c = @($res.comments | Where-Object { -not (Test-BotAuthor $_.author) })[0]
        if ($c) {
            $text = ((ConvertFrom-Adf $c.body) -replace '\s+', ' ').Trim()
            $lastComment = [pscustomobject]@{ Who = [string]$c.author.displayName; When = (ConvertFrom-JiraTime $c.created); Text = $text; IsComment = $true }
            $best = $lastComment
        }
    }
    catch { Write-Log "Briefing: could not read comments for ${Key}: $($_.Exception.Message)" }
    try {
        $first = Invoke-RestMethod -Uri "$base/issue/$Key/changelog?maxResults=1" -Headers $h -TimeoutSec 20
        $total = [int]$first.total
        if ($total -gt 0) {
            $res = Invoke-RestMethod -Uri "$base/issue/$Key/changelog?startAt=$([Math]::Max(0, $total - 10))&maxResults=10" -Headers $h -TimeoutSec 20
            foreach ($hist in @($res.values | Sort-Object { ConvertFrom-JiraTime $_.created } -Descending)) {
                if (Test-BotAuthor $hist.author) { continue }
                $parts = @(foreach ($it in $hist.items) { Format-BriefingChange $it })
                if (-not $parts.Count) { continue }
                $when = ConvertFrom-JiraTime $hist.created
                if (-not $best -or $when -gt $best.When) {
                    $best = [pscustomobject]@{ Who = [string]$hist.author.displayName; When = $when; Text = ($parts -join '; '); IsComment = $false }
                }
                break
            }
        }
    }
    catch { Write-Log "Briefing: could not read changes for ${Key}: $($_.Exception.Message)" }
    @{ Last = $best; LastComment = $lastComment }
}

# 1.4.0 (2026-12-21): the requests are made by $BackgroundScript ('brief'), all tickets at once instead of three calls
# per ticket in a row; the app usually runs it in the background (Start-BriefingFetch). This waits for it (-Once -Briefing).
function Get-BriefingArg { @{ Jql = [string]$script:S.BriefingJql; Fields = @('summary', 'status', 'priority', 'duedate', 'assignee', 'reporter') } }

function Get-BriefingData {
    $h = Get-JiraHeaders
    if (-not $h) { throw 'No Jira token is set up (run Set-JiraToken.ps1).' }
    ConvertTo-BriefingRows (& $BackgroundScript 'brief' ([string]$script:S.JiraSite) $h (Get-BriefingArg))
}

# what Get-LastActivity finds, from comments (newest first) and changes already fetched (1.4.0)
function Get-LastActivityFromRaw($comments, $histories) {
    $best = $null; $lastComment = $null
    $c = @($comments | Where-Object { $_ -and -not (Test-BotAuthor $_.author) })[0]
    if ($c) {
        $text = ((ConvertFrom-Adf $c.body) -replace '\s+', ' ').Trim()
        $lastComment = [pscustomobject]@{ Who = [string]$c.author.displayName; When = (ConvertFrom-JiraTime $c.created); Text = $text; IsComment = $true }
        $best = $lastComment
    }
    foreach ($hist in @($histories | Where-Object { $_ } | Sort-Object { ConvertFrom-JiraTime $_.created } -Descending)) {
        if (Test-BotAuthor $hist.author) { continue }
        $parts = @(foreach ($it in $hist.items) { Format-BriefingChange $it })
        if (-not $parts.Count) { continue }
        $when = ConvertFrom-JiraTime $hist.created
        if (-not $best -or $when -gt $best.When) { $best = [pscustomobject]@{ Who = [string]$hist.author.displayName; When = $when; Text = ($parts -join '; '); IsComment = $false } }
        break
    }
    @{ Last = $best; LastComment = $lastComment }
}

# the briefing rows from what $BackgroundScript 'brief' brought back
function ConvertTo-BriefingRows($raw) {
    if ($raw.Me) { $script:MyAccountId = [string]$raw.Me }
    foreach ($e in @($raw.Errors)) { Write-Log "Briefing: $e" }
    $rows = foreach ($i in @($raw.Issues | Where-Object { $_ })) {
        $f = $i.fields
        $roles = @()
        if ($f.assignee.accountId -eq $script:MyAccountId) { $roles += 'Assigned to you' }
        if ($f.reporter.accountId -eq $script:MyAccountId) { $roles += $(if ($roles.Count) { 'you reported it' } else { 'You reported it' }) }
        $act = Get-LastActivityFromRaw $raw.Comments[[string]$i.key] $raw.Changes[[string]$i.key]
        $due = if ($f.duedate) { [datetime]::ParseExact([string]$f.duedate, 'yyyy-MM-dd', $null) } else { $null }
        $pri = [string]$f.priority.name
        $last = $act.Last
        [pscustomobject]@{
            Key = [string]$i.key; Summary = [string]$f.summary; Status = [string]$f.status.name
            Priority = $pri; PriorityRank = (Get-PriorityStyle $pri).Rank; Due = $due
            Role = ($roles -join ', ')
            LastWho  = if ($last) { $(if ($last.Who -eq $script:S.MyName) { 'You' } else { $last.Who }) } else { '' }
            LastWhen = if ($last) { $last.When } else { $null }
            LastText = if ($last) { $last.Text } else { 'No comments or changes yet' }
            WaitingOnYou = [bool]($act.LastComment -and $act.LastComment.Who -ne $script:S.MyName)
            WaitingFrom  = if ($act.LastComment) { $act.LastComment.Who } else { '' }
            Url = "https://$($script:S.JiraSite)/browse/$($i.key)"
        }
    }
    @($rows | Sort-Object @{ e = { if ($_.Due) { $_.Due } else { [datetime]::MaxValue } } }, PriorityRank, Key)
}

<# before 2026-12-21 (1.4.0): Get-BriefingData asked Jira here, one ticket after another, on the app's main thread
function Get-BriefingData {
    $h = Get-JiraHeaders
    if (-not $h) { throw 'No Jira token is set up (run Set-JiraToken.ps1).' }
    $base = "https://$($script:S.JiraSite)/rest/api/3"
    if (-not $script:MyAccountId) { $script:MyAccountId = (Invoke-RestMethod -Uri "$base/myself" -Headers $h -TimeoutSec 20).accountId }
    $issues = @(); $next = $null
    do {
        $body = @{ jql = $script:S.BriefingJql; fields = @('summary', 'status', 'priority', 'duedate', 'assignee', 'reporter'); maxResults = 100 }
        if ($next) { $body.nextPageToken = $next }
        $res = Invoke-RestMethod -Method Post -Uri "$base/search/jql" -Headers $h -ContentType 'application/json' -Body (ConvertTo-Json $body -Depth 4) -TimeoutSec 30
        $issues += @($res.issues)
        $next = $res.nextPageToken
    } while ($next)

    $rows = foreach ($i in $issues) {
        $f = $i.fields
        $roles = @()
        if ($f.assignee.accountId -eq $script:MyAccountId) { $roles += 'Assigned to you' }
        if ($f.reporter.accountId -eq $script:MyAccountId) { $roles += $(if ($roles.Count) { 'you reported it' } else { 'You reported it' }) }
        $act = Get-LastActivity $i.key $h $base
        $due = if ($f.duedate) { [datetime]::ParseExact([string]$f.duedate, 'yyyy-MM-dd', $null) } else { $null }
        $pri = [string]$f.priority.name
        $last = $act.Last
        [pscustomobject]@{
            Key = [string]$i.key; Summary = [string]$f.summary; Status = [string]$f.status.name
            Priority = $pri; PriorityRank = (Get-PriorityStyle $pri).Rank; Due = $due
            Role = ($roles -join ', ')
            LastWho  = if ($last) { $(if ($last.Who -eq $script:S.MyName) { 'You' } else { $last.Who }) } else { '' }
            LastWhen = if ($last) { $last.When } else { $null }
            LastText = if ($last) { $last.Text } else { 'No comments or changes yet' }
            # the newest comment is someone else's, so the next reply is probably yours
            WaitingOnYou = [bool]($act.LastComment -and $act.LastComment.Who -ne $script:S.MyName)
            WaitingFrom  = if ($act.LastComment) { $act.LastComment.Who } else { '' }
            Url = "https://$($script:S.JiraSite)/browse/$($i.key)"
        }
    }
    # overdue first, then soonest due, then highest priority; no due date last
    @($rows | Sort-Object @{ e = { if ($_.Due) { $_.Due } else { [datetime]::MaxValue } } }, PriorityRank, Key)
}
#>

# 2027-01-01 (after 1.6.1): how the line about tickets with no activity starts. The Daily brief tab picks that one line
# out by it (Write-BriefTab), so the words are kept in one place.
$BriefQuietLead = 'No activity for a week or more: '

function Get-BriefingSummary($rows) {
    $today = (Get-Date).Date
    $overdue = @($rows | Where-Object { $_.Due -and $_.Due -lt $today })
    $soon    = @($rows | Where-Object { $_.Due -and $_.Due -ge $today -and ($_.Due - $today).Days -le 6 })
    $waiting = @($rows | Where-Object { $_.WaitingOnYou })
    $quiet   = @($rows | Where-Object { $_.LastWhen -and ($today - $_.LastWhen.Date).Days -ge 7 })
    $lines = @("$($rows.Count) open $Dot $($overdue.Count) overdue $Dot $($soon.Count) due in the next 7 days $Dot $($waiting.Count) waiting on you")
    if ($overdue.Count) { $lines += 'Overdue: ' + (($overdue | ForEach-Object { "$($_.Key) ($((Get-DueStyle $_.Due).Text -replace '^Overdue ', ''))" }) -join ', ') }
    $upcoming = @($rows | Where-Object { $_.Due -and $_.Due -ge $today })
    if ($upcoming.Count) {
        $first = ($upcoming | Sort-Object Due | Select-Object -First 1).Due
        $label = if ($first -eq $today) { 'today' } elseif ($first -eq $today.AddDays(1)) { 'tomorrow' } else { $first.ToString('ddd MMM d') }
        $lines += "Due next, $label`: " + ((@($upcoming | Where-Object { $_.Due -eq $first }) | ForEach-Object Key) -join ', ')
    }
    if ($waiting.Count) { $lines += 'Waiting on you: ' + (($waiting | ForEach-Object { "$($_.Key) ($($_.WaitingFrom))" }) -join ', ') }
    # if ($quiet.Count) { $lines += 'No activity for a week or more: ' + (($quiet | ForEach-Object Key) -join ', ') }   # before 2027-01-01 (after 1.6.1): the words were written here
    if ($quiet.Count) { $lines += $BriefQuietLead + (($quiet | ForEach-Object Key) -join ', ') }
    $lines
}

# shortens text to fit one line, ending in an ellipsis
function Get-FitText([string]$text, [Drawing.Font]$font, [int]$width) {
    $text = ($text -replace '\s+', ' ').Trim()
    $width -= 8   # the label draws with a little padding of its own
    $flags = [Windows.Forms.TextFormatFlags]'NoPrefix, SingleLine, NoPadding'
    $big = New-Object Drawing.Size 10000, 100
    if ([Windows.Forms.TextRenderer]::MeasureText($text, $font, $big, $flags).Width -le $width) { return $text }
    $lo = 0; $hi = $text.Length
    while ($lo -lt $hi) {
        $mid = [int][Math]::Ceiling(($lo + $hi) / 2)
        $try = $text.Substring(0, $mid).TrimEnd() + $Ellipsis
        if ([Windows.Forms.TextRenderer]::MeasureText($try, $font, $big, $flags).Width -le $width) { $lo = $mid } else { $hi = $mid - 1 }
    }
    $text.Substring(0, $lo).TrimEnd().TrimEnd('.', ',', ';', ':', '(', '-').TrimEnd() + $Ellipsis
}

function Add-BriefingClick($c, [string]$url) {
    $c.Tag = $url; $c.Cursor = 'Hand'
    $c.add_Click({ Open-Url $this.Tag })
    # $c.add_MouseWheel({ param($sender, $evt) Move-BriefingScroll $evt.Delta })   # before 2026-12-21
    $c.add_MouseWheel({ param($sender, $evt) Move-BriefingScroll $evt.Delta $sender })   # 1.4.0: the list it sits in (popup or Daily brief tab)
}

# function Move-BriefingScroll([int]$delta) {   # before 2026-12-21
#     $p = $script:BriefingList
function Move-BriefingScroll([int]$delta, $from) {
    $p = $from; while ($p -and -not ($p -is [Windows.Forms.Panel] -and $p.AutoScroll)) { $p = $p.Parent }
    if (-not $p) { $p = $script:BriefingList }
    if ($p -and -not $p.IsDisposed -and $p.AutoScroll) { $p.AutoScrollPosition = New-Object Drawing.Point 0, ([Math]::Max(0, - $p.AutoScrollPosition.Y - $delta)) }
}

# 1.4.0 (2026-12-21): the ticket rows, used by the briefing popup and the Daily brief tab. $W is the width of the
# window (the list is 2 px narrower, inside the border); it scrolls past $maxList. Returns @{ Panel; Height; Tip }.
function New-BriefingList($rows, [int]$W, [int]$maxList) {
    $pad = 20; $dark = $script:P.Text; $gray = $script:P.Muted
    $list = New-Object Windows.Forms.Panel
    $list.BackColor = $script:P.Back
    $rowH = 76
    $tip = New-Object Windows.Forms.ToolTip; $tip.ShowAlways = $true; $tip.AutoPopDelay = 30000; $tip.InitialDelay = 400
    $ry = 0
    $innerW = $W - 2
    $scrollW = [Windows.Forms.SystemInformation]::VerticalScrollBarWidth
    $baseRowH = $rowH
    $needScroll = (($rows | ForEach-Object { if (Get-NextStep $_.Key) { $baseRowH + 20 } else { $baseRowH } } | Measure-Object -Sum).Sum) -gt $maxList
    $rw = if ($needScroll) { $innerW - $scrollW } else { $innerW }
    foreach ($r in $rows) {
        $nextStep = Get-NextStep $r.Key
        $rowH = if ($nextStep) { $baseRowH + 20 } else { $baseRowH }
        $row = New-Object Windows.Forms.Panel; $row.SetBounds(0, $ry, $rw, $rowH); $row.BackColor = $script:P.Back
        Add-BriefingClick $row $r.Url
        $bar = New-Object Windows.Forms.Panel; $bar.BackColor = (Get-PriorityStyle $r.Priority).Color; $bar.SetBounds(0, 0, 6, $rowH - 1)
        Add-BriefingClick $bar $r.Url
        $tip.SetToolTip($bar, "Priority: $($r.Priority)")
        $ds = Get-DueStyle $r.Due
        $badgeFont = Get-UiFont Semibold 8.5
        $bw = [Windows.Forms.TextRenderer]::MeasureText($ds.Text, $badgeFont).Width + 16
        $badge = New-PillButton $ds.Text $ds.Back $ds.Fore $badgeFont ($rw - $bw - 16) 10 $bw 20
        $badge.Tag.Url = $r.Url; $badge.add_Click({ Open-Url $this.Tag.Url })
        if ($r.Due) { $tip.SetToolTip($badge, 'Due ' + $r.Due.ToString('dddd, MMMM d')) }
        $key = New-CardLabel $r.Key (Get-UiFont Semibold 10) $dark
        $kw = [Windows.Forms.TextRenderer]::MeasureText($r.Key, $key.Font).Width + 2
        $key.SetBounds(18, 9, $kw, 22); Add-BriefingClick $key $r.Url
        $sumW = $rw - $bw - 16 - (18 + $kw + 4) - 10; $sumFont = Get-UiFont Text 10; $sum = New-CardLabel (Get-FitText $r.Summary $sumFont $sumW) $sumFont $dark
        $sum.SetBounds(18 + $kw + 4, 9, $sumW, 22); $sum.AutoSize = $true
        $tip.SetToolTip($sum, $r.Summary)
        $metaText = "$($r.Status) $Dot $($r.Priority) priority $Dot $($r.Role)"
        $metaFont = Get-UiFont Text 8.5; $meta = New-CardLabel (Get-FitText $metaText $metaFont ($rw - 200)) $metaFont $gray
        $meta.SetBounds(18, 32, $rw - 200, 18); $meta.AutoSize = $true; Add-BriefingClick $meta $r.Url
        $row.Controls.AddRange(@($bar, $badge, $key, $sum, $meta))
        if ($r.WaitingOnYou) {
            $wait = New-CardLabel "Waiting on you" (Get-UiFont Semibold 8.5) $script:P.Link
            $wait.TextAlign = 'MiddleRight'; $wait.SetBounds($rw - 196, 32, 180, 18); Add-BriefingClick $wait $r.Url
            $tip.SetToolTip($wait, "The newest comment is from $($r.WaitingFrom)")
            $row.Controls.Add($wait)
        }
        $lastText = if ($r.LastWhen) { "$($r.LastWho), $(Format-WhenShort $r.LastWhen): $($r.LastText)" } else { $r.LastText }
        $lastFont = Get-UiFont Text 9; $last = New-CardLabel (Get-FitText $lastText $lastFont ($rw - 34)) $lastFont ($script:P.Last)
        $last.SetBounds(18, 51, $rw - 34, 20); $last.AutoSize = $true; Add-BriefingClick $last $r.Url
        $full = if ($lastText.Length -gt 600) { $lastText.Substring(0, 597) + '...' } else { $lastText }
        $tip.SetToolTip($last, ($full -replace '(.{1,90})(\s|$)', "`$1`n").Trim())
        $row.Controls.Add($last)
        if ($nextStep) {
            $ns = New-CardLabel (Get-FitText "Next step: $nextStep" (Get-UiFont Semibold 9) ($rw - 34)) (Get-UiFont Semibold 9) ($script:P.Link)
            $ns.SetBounds(18, 71, $rw - 34, 20); $ns.Cursor = 'Hand'; $ns.Tag = $r.Key
            $ns.add_Click({ Show-NextStepWindow $this.Tag })
            $tip.SetToolTip($ns, "Next step: $nextStep (click to change it)")
            $row.Controls.Add($ns)
        }
        else {
            $last.Width = [Math]::Min($last.Width, $rw - 34 - 100)
            $last.Text = Get-FitText $lastText $lastFont ($rw - 34 - 100); $last.AutoSize = $false; $last.Width = $rw - 34 - 100
            $ns = New-CardLabel '+ Next step' (Get-UiFont Text 8.5) ($script:P.Link)
            $ns.TextAlign = 'MiddleRight'; $ns.SetBounds($rw - 16 - 96, 51, 96, 20); $ns.Cursor = 'Hand'; $ns.Tag = $r.Key
            $ns.add_Click({ Show-NextStepWindow $this.Tag })
            $row.Controls.Add($ns)
        }
        $line = New-Object Windows.Forms.Panel; $line.BackColor = $script:P.RowLine; $line.SetBounds(18, $rowH - 1, $rw - 18, 1)
        $row.Controls.Add($line)
        $list.Controls.Add($row)
        $ry += $rowH
    }
    if (-not @($rows).Count) {
        $none = New-CardLabel 'No open tickets. Enjoy the day!' (Get-UiFont Text 10) $gray
        $none.SetBounds($pad, 14, $W - 2 * $pad, 24); $list.Controls.Add($none); $ry = 50
    }
    $listH = [Math]::Min($ry, $maxList)
    $list.AutoScroll = $needScroll
    $list.Size = New-Object Drawing.Size $innerW, $listH
    @{ Panel = $list; Height = $listH; Tip = $tip }
}

function New-BriefingForm($rows) {
    $W = $BriefingWidth; $pad = 20
    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $dark = $script:P.Text; $gray = $script:P.Muted
    $f = New-Object JMW.CardForm
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.StartPosition = 'Manual'; $f.TopMost = $true
    $f.BackColor = $script:P.Back; $f.Width = $W; $f.Text = "$AppName - today's briefing"
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })

    $hello = if ((Get-Date).Hour -lt 12) { 'Good morning' } elseif ((Get-Date).Hour -lt 17) { 'Good afternoon' } else { 'Good evening' }
    $title = New-CardLabel "$hello $Dot your open tickets for $((Get-Date).ToString('dddd, MMMM d'))" (Get-UiFont Semibold 12) $dark
    $title.SetBounds($pad, 14, $W - $pad - 50, 26)
    # macOS-style round x; on the briefing it always shows, top right, so it never covers the title
    $close = New-CloseCircle { $f = $this.FindForm(); $f.Hide(); [void]$script:CardTrash.Add($f); $script:BriefingForm = $null; Update-CardStack }
    $close.Visible = $true; $close.SetBounds($W - 34, 14, 20, 20)
    $f.Controls.AddRange(@($title, $close))

    # summary
    $y = 46
    $sumLines = @(Get-BriefingSummary $rows)
    $bold = Get-UiFont Semibold 9.5; $norm = Get-UiFont Text 9.5
    for ($i = 0; $i -lt $sumLines.Count; $i++) {
        $font = if ($i -eq 0) { $bold } else { $norm }
        $h = Measure-TextHeight $sumLines[$i] $font ($W - 2 * $pad)
        $l = New-CardLabel $sumLines[$i] $font $(if ($i -eq 0) { $dark } else { $script:P.Sum2 })
        $l.SetBounds($pad, $y, $W - 2 * $pad, $h)
        $f.Controls.Add($l); $y += $h + 2
    }
    $y += 10
    $sep = New-Object Windows.Forms.Panel; $sep.BackColor = $script:P.Sep; $sep.SetBounds(0, $y, $W, 1); $f.Controls.Add($sep)
    $y += 1

    # 1.5.0 (2026-12-23): who has unread Output Messenger messages for you, between the summary and the tickets
    $omp = New-OmBriefPanel ($W - 2)
    if ($omp) {
        $omp.Panel.Location = New-Object Drawing.Point 1, $y
        $f.Controls.Add($omp.Panel); $y += $omp.Height
        $sepOm = New-Object Windows.Forms.Panel; $sepOm.BackColor = $script:P.Sep; $sepOm.SetBounds(0, $y, $W, 1); $f.Controls.Add($sepOm)
        $y += 1
    }

    # one row per ticket (1.4.0: built by New-BriefingList, shared with the Daily brief tab)
    $maxList = [int]($wa.Height * 0.85) - $y - 50
    $bl = New-BriefingList $rows $W $maxList
    $list = $bl.Panel; $script:BriefingTip = $bl.Tip; $listH = $bl.Height
    $list.Location = New-Object Drawing.Point 1, $y
    <# before 2026-12-21 (1.4.0): the rows were built here
    $list = New-Object Windows.Forms.Panel
    $list.BackColor = $script:P.Back
    $rowH = 76
    $tip = New-Object Windows.Forms.ToolTip; $tip.ShowAlways = $true; $tip.AutoPopDelay = 30000; $tip.InitialDelay = 400
    $script:BriefingTip = $tip
    $ry = 0
    $innerW = $W - 2   # leave the border visible
    $scrollW = [Windows.Forms.SystemInformation]::VerticalScrollBarWidth
    $maxList = [int]($wa.Height * 0.85) - $y - 50
    # $needScroll = ($rows.Count * $rowH) -gt $maxList   # before 2026-12-17
    # 2026-12-17: a ticket with a next-step note gets one more line for it
    $baseRowH = $rowH
    $needScroll = (($rows | ForEach-Object { if (Get-NextStep $_.Key) { $baseRowH + 20 } else { $baseRowH } } | Measure-Object -Sum).Sum) -gt $maxList
    $rw = if ($needScroll) { $innerW - $scrollW } else { $innerW }
    foreach ($r in $rows) {
        $nextStep = Get-NextStep $r.Key
        $rowH = if ($nextStep) { $baseRowH + 20 } else { $baseRowH }
        $row = New-Object Windows.Forms.Panel; $row.SetBounds(0, $ry, $rw, $rowH); $row.BackColor = $script:P.Back
        Add-BriefingClick $row $r.Url
        $bar = New-Object Windows.Forms.Panel; $bar.BackColor = (Get-PriorityStyle $r.Priority).Color; $bar.SetBounds(0, 0, 6, $rowH - 1)
        Add-BriefingClick $bar $r.Url
        $tip.SetToolTip($bar, "Priority: $($r.Priority)")

        $ds = Get-DueStyle $r.Due
        $badgeFont = Get-UiFont Semibold 8.5
        $bw = [Windows.Forms.TextRenderer]::MeasureText($ds.Text, $badgeFont).Width + 16
        $badge = New-PillButton $ds.Text $ds.Back $ds.Fore $badgeFont ($rw - $bw - 16) 10 $bw 20   # due date as a rounded pill
        $badge.Tag.Url = $r.Url; $badge.add_Click({ Open-Url $this.Tag.Url })   # not Add-BriefingClick: the pill keeps its colors in Tag
        if ($r.Due) { $tip.SetToolTip($badge, 'Due ' + $r.Due.ToString('dddd, MMMM d')) }

        $key = New-CardLabel $r.Key (Get-UiFont Semibold 10) $dark
        $kw = [Windows.Forms.TextRenderer]::MeasureText($r.Key, $key.Font).Width + 2
        $key.SetBounds(18, 9, $kw, 22); Add-BriefingClick $key $r.Url
        $sumW = $rw - $bw - 16 - (18 + $kw + 4) - 10; $sumFont = Get-UiFont Text 10; $sum = New-CardLabel (Get-FitText $r.Summary $sumFont $sumW) $sumFont $dark
        $sum.SetBounds(18 + $kw + 4, 9, $sumW, 22); $sum.AutoSize = $true   # text is already cut to fit; one line, never wrapped; Add-BriefingClick $sum $r.Url
        $tip.SetToolTip($sum, $r.Summary)

        $metaText = "$($r.Status) $Dot $($r.Priority) priority $Dot $($r.Role)"
        $metaFont = Get-UiFont Text 8.5; $meta = New-CardLabel (Get-FitText $metaText $metaFont ($rw - 200)) $metaFont $gray
        $meta.SetBounds(18, 32, $rw - 200, 18); $meta.AutoSize = $true; Add-BriefingClick $meta $r.Url
        $row.Controls.AddRange(@($bar, $badge, $key, $sum, $meta))
        if ($r.WaitingOnYou) {
            $wait = New-CardLabel "Waiting on you" (Get-UiFont Semibold 8.5) $script:P.Link
            $wait.TextAlign = 'MiddleRight'; $wait.SetBounds($rw - 196, 32, 180, 18); Add-BriefingClick $wait $r.Url
            $tip.SetToolTip($wait, "The newest comment is from $($r.WaitingFrom)")
            $row.Controls.Add($wait)
        }
        $lastText = if ($r.LastWhen) { "$($r.LastWho), $(Format-WhenShort $r.LastWhen): $($r.LastText)" } else { $r.LastText }
        $lastFont = Get-UiFont Text 9; $last = New-CardLabel (Get-FitText $lastText $lastFont ($rw - 34)) $lastFont ($script:P.Last)
        $last.SetBounds(18, 51, $rw - 34, 20); $last.AutoSize = $true; Add-BriefingClick $last $r.Url
        $full = if ($lastText.Length -gt 600) { $lastText.Substring(0, 597) + '...' } else { $lastText }
        $tip.SetToolTip($last, ($full -replace '(.{1,90})(\s|$)', "`$1`n").Trim())
        $row.Controls.Add($last)
        # 2026-12-17: your next step (click to change it), or a small link to add one
        if ($nextStep) {
            $ns = New-CardLabel (Get-FitText "Next step: $nextStep" (Get-UiFont Semibold 9) ($rw - 34)) (Get-UiFont Semibold 9) ($script:P.Link)
            $ns.SetBounds(18, 71, $rw - 34, 20); $ns.Cursor = 'Hand'; $ns.Tag = $r.Key
            $ns.add_Click({ Show-NextStepWindow $this.Tag })
            $tip.SetToolTip($ns, "Next step: $nextStep (click to change it)")
            $row.Controls.Add($ns)
        }
        else {
            $last.Width = [Math]::Min($last.Width, $rw - 34 - 100)
            $last.Text = Get-FitText $lastText $lastFont ($rw - 34 - 100); $last.AutoSize = $false; $last.Width = $rw - 34 - 100
            $ns = New-CardLabel '+ Next step' (Get-UiFont Text 8.5) ($script:P.Link)
            $ns.TextAlign = 'MiddleRight'; $ns.SetBounds($rw - 16 - 96, 51, 96, 20); $ns.Cursor = 'Hand'; $ns.Tag = $r.Key
            $ns.add_Click({ Show-NextStepWindow $this.Tag })
            $row.Controls.Add($ns)
        }
        $line = New-Object Windows.Forms.Panel; $line.BackColor = $script:P.RowLine; $line.SetBounds(18, $rowH - 1, $rw - 18, 1)
        $row.Controls.Add($line)
        $list.Controls.Add($row)
        $ry += $rowH
    }
    if (-not $rows.Count) {
        $none = New-CardLabel 'No open tickets. Enjoy the day!' (Get-UiFont Text 10) $gray
        $none.SetBounds($pad, 14, $W - 2 * $pad, 24); $list.Controls.Add($none); $ry = 50
    }
    $listH = [Math]::Min($ry, $maxList)
    $list.AutoScroll = $needScroll
    $list.SetBounds(1, $y, $innerW, $listH)
    #>
    $f.Controls.Add($list)
    $script:BriefingList = $list
    $y += $listH

    # footer
    $sep2 = New-Object Windows.Forms.Panel; $sep2.BackColor = $script:P.Sep; $sep2.SetBounds(0, $y, $W, 1); $f.Controls.Add($sep2)
    $y += 1
    $legend = New-CardLabel "Left bar = priority $Dot label = due date $Dot click a ticket to open it" (Get-UiFont Text 8.5) $gray
    $legend.TextAlign = 'MiddleLeft'; $legend.SetBounds($pad, $y + 6, 380, 26)
    $jql = "https://$($script:S.JiraSite)/issues/?jql=" + [uri]::EscapeDataString($script:S.BriefingJql + ' ORDER BY duedate ASC, priority DESC')
    $all = New-CardLabel 'Open list in Jira' (Get-UiFont Semibold 9) $script:P.Link
    $all.TextAlign = 'MiddleRight'; $all.SetBounds($W - 150 - $pad, $y + 6, 150, 26); $all.Cursor = 'Hand'; $all.Tag = $jql
    $all.add_Click({ Open-Url $this.Tag })
    $ref = New-CardLabel 'Refresh' (Get-UiFont Semibold 9) $script:P.Link
    $ref.TextAlign = 'MiddleRight'; $ref.SetBounds($W - 150 - $pad - 80, $y + 6, 70, 26); $ref.Cursor = 'Hand'
    # $ref.add_Click({ [void](Show-Briefing -Manual) })   # before 2026-12-21
    $ref.add_Click({ [void](Start-BriefingFetch 'manual') })
    $f.Controls.AddRange(@($legend, $all, $ref))
    $f.Height = $y + 38
    $bo = 0.97; try { $bo = [double]$script:S.BriefingOpacity } catch { }
    Set-CardShape $f
    $f.Opacity = [Math]::Min(1.0, [Math]::Max(0.5, $bo))   # the briefing is a list to read, so almost solid
    $f.Location = New-Object Drawing.Point ($wa.Right - $W - 14), ($wa.Bottom - $f.Height - 14)   # bottom-right; Update-CardStack keeps it there
    $f
}

# ---- the short morning briefing (2026-12-30, after 1.5.8)
# Earl: "for the daily brief, no need to show the daily brief. just a button for the daily brief to see it, along
# with weekly progress and monthly progress ... it feels overwhelming to see all tickets details, so I'd rather just
# see a summary and a see more if I want to see all the tickets pending."
# So the morning briefing is now a small card: four numbers (open, overdue, due in 7 days, waiting on you), one line
# for unread Output Messenger messages, and three buttons that open the window on the Daily brief (every ticket, as
# the briefing listed them before), My weekly progress or My monthly progress. Opening the window closes the card.
# With BriefingFull = true in the settings the briefing lists every ticket, as before (New-BriefingForm, above).
$BriefingSummaryWidth = 440

function Test-BriefingFull { [bool](ConvertTo-SettingFlag $script:S.BriefingFull $false) }

# the four numbers; counted the same way as the first line of Get-BriefingSummary
function Get-BriefingCounts($rows) {
    $today = (Get-Date).Date
    $rows = @($rows | Where-Object { $_ })
    [pscustomobject]@{
        Open    = $rows.Count
        Overdue = @($rows | Where-Object { $_.Due -and $_.Due -lt $today }).Count
        Soon    = @($rows | Where-Object { $_.Due -and $_.Due -ge $today -and ($_.Due - $today).Days -le 6 }).Count
        Waiting = @($rows | Where-Object { $_.WaitingOnYou }).Count
    }
}

# 1.6.0 (2027-01-01): the filter chips of the Daily brief; each one's rows are counted as in Get-BriefingCounts
function Get-BriefingGroups($rows) {
    $today = (Get-Date).Date
    $rows = @($rows | Where-Object { $_ })
    $g = [ordered]@{}
    $g['all']     = @{ Label = 'All';            Tip = 'Every open ticket';                       Rows = $rows }
    $g['overdue'] = @{ Label = 'Overdue';        Tip = 'Past their due date';                     Rows = @($rows | Where-Object { $_.Due -and $_.Due -lt $today }) }
    $g['soon']    = @{ Label = 'Due in 7 days';  Tip = 'Due today or in the next 6 days';         Rows = @($rows | Where-Object { $_.Due -and $_.Due -ge $today -and ($_.Due - $today).Days -le 6 }) }
    $g['waiting'] = @{ Label = 'Waiting on you'; Tip = 'The newest comment is from someone else'; Rows = @($rows | Where-Object { $_.WaitingOnYou }) }
    $g
}

# a chip or "Show all" in the Daily brief: same data, drawn again with the other filter
function Set-BriefFilter([string]$Id) {
    $script:BriefFilter = $Id
    Update-HubTab 'brief'
}

function Close-BriefingPopup {
    if (-not (Test-BriefingOpen)) { return }
    $f = $script:BriefingForm
    $f.Hide(); [void]$script:CardTrash.Add($f); $script:BriefingForm = $null
    Update-CardStack
}

# a button or a number on the short briefing: the window opens on that tab, and the briefing has done its job
# function Open-BriefingWindow([string]$Tab) {   # before 1.6.0
# 1.6.0 (2027-01-01): -Filter, so a number opens the Daily brief with only those tickets (all, overdue, soon, waiting)
function Open-BriefingWindow([string]$Tab, [string]$Filter = 'all') {
    Close-BriefingPopup
    $script:BriefFilter = $Filter
    Show-Hub $Tab
}

function New-BriefingSummaryForm($rows) {
    $W = $BriefingSummaryWidth; $pad = 18
    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $f = New-Object JMW.CardForm
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.StartPosition = 'Manual'; $f.TopMost = $true
    $f.BackColor = $script:P.Back; $f.Width = $W; $f.Text = "$AppName - today's briefing"
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $n = Get-BriefingCounts $rows

    $hello = if ((Get-Date).Hour -lt 12) { 'Good morning' } elseif ((Get-Date).Hour -lt 17) { 'Good afternoon' } else { 'Good evening' }
    $title = New-CardLabel $hello (Get-UiFont Semibold 12) ($script:P.Text)
    $title.SetBounds($pad, 14, $W - $pad - 50, 26)
    $subText = if ($n.Open) { "$((Get-Date).ToString('dddd, MMMM d')) $Dot your open tickets" } else { "$((Get-Date).ToString('dddd, MMMM d')) $Dot no open tickets, enjoy the day" }
    $sub = New-CardLabel $subText (Get-UiFont Text 9) ($script:P.Muted)
    $sub.SetBounds($pad + 1, 40, $W - 2 * $pad, 18)
    $close = New-CloseCircle { Close-BriefingPopup }
    $close.Visible = $true; $close.SetBounds($W - 34, 14, 20, 20)
    $f.Controls.AddRange(@($title, $sub, $close))

    # the four numbers; a click on one opens the Daily brief
    $y = 68
    $red = if ($script:ThemeApplied -eq 'dark') { [Drawing.Color]::FromArgb(255, 105, 97) } else { [Drawing.Color]::FromArgb(196, 36, 36) }
    # 1.6.0: each number opens the Daily brief filtered to its own tickets (a 0 opens the whole list)
    $tiles = @(
        @{ N = $n.Open; Text = 'Open'; Color = $script:P.Text; Filter = 'all' }
        @{ N = $n.Overdue; Text = 'Overdue'; Color = $(if ($n.Overdue) { $red } else { $script:P.Text }); Filter = 'overdue' }
        @{ N = $n.Soon; Text = 'Due in 7 days'; Color = $script:P.Text; Filter = 'soon' }
        @{ N = $n.Waiting; Text = 'Waiting on you'; Color = $(if ($n.Waiting) { $script:P.Link } else { $script:P.Text }); Filter = 'waiting' }
    )
    $gap = 8; $tw = [int](($W - 2 * $pad - 3 * $gap) / 4); $th = 62; $tx = $pad
    $tip = New-Object Windows.Forms.ToolTip; $tip.ShowAlways = $true; $tip.InitialDelay = 400
    $open = { Open-BriefingWindow 'brief' }
    foreach ($t in $tiles) {
        $tile = New-Object Windows.Forms.Panel
        $tile.BackColor = $script:P.Hover; $tile.SetBounds($tx, $y, $tw, $th); $tile.Cursor = 'Hand'
        $tile.Region = New-Object Drawing.Region (Get-RoundPath $tw $th $CardRadius)
        $num = New-CardLabel ([string]$t.N) (Get-UiFont Semibold 17) $t.Color
        $num.TextAlign = 'MiddleCenter'; $num.SetBounds(0, 6, $tw, 32); $num.Cursor = 'Hand'
        $cap = New-CardLabel $t.Text (Get-UiFont Text 8.5) ($script:P.Muted)
        $cap.TextAlign = 'MiddleCenter'; $cap.SetBounds(0, 38, $tw, 18); $cap.Cursor = 'Hand'
        # foreach ($c in @($tile, $num, $cap)) { $c.add_Click($open); $tip.SetToolTip($c, 'Open the Daily brief') }   # before 1.6.0
        $flt = if ($t.N -and $t.Filter -ne 'all') { $t.Filter } else { 'all' }
        $tipText = if ($flt -eq 'all') { 'Open the Daily brief' } else { "Show only the $($t.N) $($t.Text.ToLower()) ticket$(if ($t.N -ne 1) { 's' })" }
        foreach ($c in @($tile, $num, $cap)) { $c.Tag = $flt; $c.add_Click({ Open-BriefingWindow 'brief' $this.Tag }); $tip.SetToolTip($c, $tipText) }
        $tile.Controls.AddRange(@($num, $cap))
        $f.Controls.Add($tile)
        $tx += $tw + $gap
    }
    $y += $th + 12

    # Output Messenger, when it is on: one line, a click opens the chat
    if (Test-OmOn) {
        $omText = if (Test-OmHidden) { 'sign in to see your messages' } elseif ($null -ne $script:OmConvs) { Get-OmSummaryLine @($script:OmConvs) $Dot } else { '' }
        if ($omText) {
            $omColor = if (-not (Test-OmHidden) -and @($script:OmConvs).Count) { $script:P.OmLink } else { $script:P.Muted }
            $om = New-CardLabel "Output Messenger $Dot $omText" (Get-UiFont Semibold 9) $omColor
            $om.AutoEllipsis = $true; $om.Cursor = 'Hand'; $om.SetBounds($pad + 1, $y - 2, $W - 2 * $pad, 20)
            $om.add_Click({ Open-OutputMessenger })
            $f.Controls.Add($om); $y += 26
        }
    }

    # what to open: every ticket (the Daily brief), or how the week or the month is going
    $bx = $pad
    foreach ($b in @(@('Daily brief', 'brief', 116), @('Weekly progress', 'week', 132), @('Monthly progress', 'month', 140))) {
        $main = $b[1] -eq 'brief'
        $btn = New-PillButton $b[0] $(if ($main) { $script:P.Accent } else { $script:P.Pill }) $(if ($main) { [Drawing.Color]::White } else { $script:P.ButtonText }) $(if ($main) { Get-UiFont Semibold 9 } else { Get-UiFont Text 9 }) $bx $y $b[2] 30
        $btn.Tag.Tab = $b[1]
        $btn.add_Click({ Open-BriefingWindow $this.Tag.Tab })
        $f.Controls.Add($btn); $bx += $b[2] + 8
    }
    $f.Height = $y + 30 + 16
    $f.Tag = @{ Tip = $tip; Summary = $true }   # keeps the tooltips alive with the card
    $bo = 0.97; try { $bo = [double]$script:S.BriefingOpacity } catch { }
    Set-CardShape $f
    $f.Opacity = [Math]::Min(1.0, [Math]::Max(0.5, $bo))
    $f.Location = New-Object Drawing.Point ($wa.Right - $W - 14), ($wa.Bottom - $f.Height - 14)   # bottom-right; Update-CardStack keeps it there
    $f
}

# the morning briefing as the settings ask for it: the short summary, or every ticket (BriefingFull)
function New-BriefingPopup($rows) {
    if (Test-BriefingFull) { New-BriefingForm $rows } else { New-BriefingSummaryForm $rows }
}

# 1.4.0 (2026-12-21): the briefing loads in the background and shows when it arrives (Complete-BriefingFetch).
# $Show: 'auto' = the morning briefing (sound, counts as today's), 'manual' = asked for (no sound), '' = only for the
# Daily brief tab. Returns $false when it can't start (not signed in).
function Start-BriefingFetch([string]$Show) {
    if (-not (Test-JiraToken)) { if ($Show -eq 'manual') { Show-SignInWindow 'The briefing needs your Jira sign-in.' }; return $false }
    $running = @($script:BgJobs | Where-Object { $_.Kind -eq 'brief' })[0]
    if ($running) {
        # already loading: show it when it arrives if this call wants that ('auto' wins, it marks the day)
        if ($Show -and ($running.Ctx.Show -ne 'auto')) { $running.Ctx.Show = $Show }
        return $true
    }
    Start-Background 'brief' 'brief' (Get-BriefingArg) @{ Show = $Show }
}

function Complete-BriefingFetch($raw, [string]$err, $ctx) {
    $show = [string]$ctx.Show
    if ($err -or -not $raw) {
        Write-Log "Briefing failed: $err"
        $script:BriefError = if ($err) { $err } else { 'no answer from Jira' }
        if ($show -eq 'auto') { $script:BriefingRetry = (Get-Date).AddMinutes(5) }   # Jira or the network not ready yet
        elseif ($show -eq 'manual') { [Windows.Forms.MessageBox]::Show("The briefing could not be loaded from Jira:`n$err", $AppName) | Out-Null }
        Update-HubTab 'brief'
        return
    }
    $rows = @(ConvertTo-BriefingRows $raw)
    $script:BriefingRows = $rows; $script:BriefingAt = Get-Date; $script:BriefError = ''
    if ($show) {
        # $f = New-BriefingForm $rows   # before 2026-12-30 (after 1.5.8): always the full list
        $f = New-BriefingPopup $rows
        if (Test-BriefingOpen) { $script:BriefingForm.Hide(); [void]$script:CardTrash.Add($script:BriefingForm) }
        $script:BriefingForm = $f
        Update-CardStack     # bottom-right, with any notification cards above it
        if ($script:S.CardSound -and $show -eq 'auto') {
            try { $wav = Join-Path $env:WINDIR 'Media\Windows Notify System Generic.wav'; if (Test-Path $wav) { (New-Object Media.SoundPlayer $wav).Play() } } catch { }
        }
        if ($show -eq 'auto') { $script:LastBriefing = (Get-Date).ToString('yyyy-MM-dd'); Save-State }
        Write-Log "Briefing shown: $($rows.Count) open tickets"
    }
    elseif (Test-BriefingOpen) {
        # the popup is open: it shows the newer rows too
        # $old = $script:BriefingForm; $script:BriefingForm = New-BriefingForm $rows; $old.Hide(); [void]$script:CardTrash.Add($old); Update-CardStack   # before 2026-12-30 (after 1.5.8): always the full list
        $old = $script:BriefingForm; $script:BriefingForm = New-BriefingPopup $rows; $old.Hide(); [void]$script:CardTrash.Add($old); Update-CardStack
    }
    Update-HubTab 'brief'
}

# 1.4.0: kept for anything that still calls it; the briefing now arrives a moment later, in the background
function Show-Briefing([switch]$Manual) { Start-BriefingFetch $(if ($Manual) { 'manual' } else { 'auto' }) }

<# before 2026-12-21 (1.4.0): asked Jira and showed it right away, on the app's main thread
# returns $true when the briefing was shown
function Show-Briefing([switch]$Manual) {
    if (-not (Test-JiraToken)) {
        # if ($Manual) { [Windows.Forms.MessageBox]::Show("The briefing needs the Jira API token.`n`nRun Set-JiraToken.ps1 in the app folder once.", $AppName) | Out-Null }   # before 2026-12-17
        if ($Manual) { Show-SignInWindow 'The briefing needs your Jira sign-in.' }
        return $false
    }
    try {
        $old = [Windows.Forms.Cursor]::Current; [Windows.Forms.Cursor]::Current = [Windows.Forms.Cursors]::WaitCursor
        $rows = Get-BriefingData
        $script:BriefingRows = $rows      # kept so a theme change can redraw it without asking Jira again
        [Windows.Forms.Cursor]::Current = $old
        $f = New-BriefingForm $rows
        if ($script:BriefingForm -and -not $script:BriefingForm.IsDisposed) { $script:BriefingForm.Hide(); [void]$script:CardTrash.Add($script:BriefingForm) }
        $script:BriefingForm = $f
        Update-CardStack     # shows it in the bottom-right corner, with any notification cards above it
        if ($script:S.CardSound -and -not $Manual) {
            try { $wav = Join-Path $env:WINDIR 'Media\Windows Notify System Generic.wav'; if (Test-Path $wav) { (New-Object Media.SoundPlayer $wav).Play() } } catch { }
        }
        Write-Log "Briefing shown: $(@($rows).Count) open tickets"
        return $true
    }
    catch {
        Write-Log "Briefing failed: $($_.Exception.Message)"
        if ($Manual) { [Windows.Forms.MessageBox]::Show("The briefing could not be loaded from Jira:`n$($_.Exception.Message)", $AppName) | Out-Null }
        return $false
    }
}
#>

function Test-BriefingDue {
    if (-not $script:S.Briefing) { return $false }
    $now = Get-Date
    if ($script:S.BriefingWeekdaysOnly -and @('Saturday', 'Sunday') -contains $now.DayOfWeek.ToString()) { return $false }
    $at = [TimeSpan]::Zero
    if (-not [TimeSpan]::TryParse([string]$script:S.BriefingTime, [ref]$at)) { $at = New-Object TimeSpan 8, 0, 0 }
    if ($now.TimeOfDay -lt $at) { return $false }
    if ($script:LastBriefing -eq $now.ToString('yyyy-MM-dd')) { return $false }
    if ($now -lt $script:BriefingRetry) { return $false }
    $true
}

function Invoke-BriefingTick {
    if ($script:SetupPending) { return }   # 2026-12-24 (after 1.5.6): no briefing until the first-time setup is finished
    $req = Join-Path $InboxDir 'briefing.request'
    # if (Test-Path $req) { Remove-Item $req -ErrorAction SilentlyContinue; [void](Show-Briefing -Manual) }   # before 2026-12-21
    if (Test-Path $req) { Remove-Item $req -ErrorAction SilentlyContinue; [void](Start-BriefingFetch 'manual') }
    # if ((Test-BriefingDue) -and -not (Test-QuietTime)) {   # before 2026-12-17
    if ((Test-BriefingDue) -and -not (Test-QuietTime) -and -not (Test-FocusActive)) {   # during Focus mode it waits for the end
        # if (Show-Briefing) { $script:LastBriefing = (Get-Date).ToString('yyyy-MM-dd'); Save-State }   # before 2026-12-21
        # else { $script:BriefingRetry = (Get-Date).AddMinutes(5) }   # Jira or the network not ready yet
        # 1.4.0: loads in the background; Complete-BriefingFetch shows it and marks the day done. Until then (or if it
        # fails) this waits 5 minutes before trying again.
        $script:BriefingRetry = (Get-Date).AddMinutes(5)
        [void](Start-BriefingFetch 'auto')
    }
}

# ---------------------------------------------------------------- Your progress (added 2026-12-17, 1.3.0)
# Week to date and month to date, each next to the same stretch of the period before; < and > step back through
# past weeks and months (a past period is compared with the whole period before it).
#   Tickets created    you reported them              Tickets assigned  assigned to you (or created already yours)
#   Tickets resolved   resolved while assigned to you  Documentation     tickets matching DocumentationJql + Confluence pages you created
#   On time            resolved on or before the due date (of those with one)    Avg. days to resolve: created to resolved
#   Focus time         from focus-log.csv              Right now: open tickets, overdue, the oldest three
# Jira and Confluence are asked in the background (a separate PowerShell runspace), so cards keep working.
$Up = [string][char]0x2191; $Down = [string][char]0x2193; $Prev = [string][char]0x2039; $Next = [string][char]0x203A; $EnDash = [string][char]0x2013
$script:Progress = $null

# Kind 'week' (Monday to Sunday) or 'month'; Offset 0 = the current one, -1 = the one before, ...
function Get-PeriodRange([string]$Kind, [int]$Offset) {
    $now = Get-Date
    if ($Kind -eq 'week') {
        $monday = $now.Date.AddDays(- (([int]$now.DayOfWeek + 6) % 7))
        $start = $monday.AddDays(7 * $Offset); $full = $start.AddDays(7)
        $label = switch ($Offset) { 0 { 'This week' } -1 { 'Last week' } default { "Week of $($start.ToString('MMM d'))" } }
        $prevStart = $start.AddDays(-7); $prevWord = 'last week'; if ($Offset -lt 0) { $prevWord = 'the week before' }
    }
    else {
        $first = New-Object DateTime $now.Year, $now.Month, 1
        $start = $first.AddMonths($Offset); $full = $start.AddMonths(1)
        $label = if ($Offset -eq 0) { "$($start.ToString('MMMM')) so far" } else { $start.ToString('MMMM yyyy') }
        $prevStart = $start.AddMonths(-1); $prevWord = $prevStart.ToString('MMMM')
    }
    if ($Offset -eq 0) { $end = $now; $prevEnd = if ($Kind -eq 'week') { $now.AddDays(-7) } else { $now.AddMonths(-1) } }
    else { $end = $full; $prevEnd = $start }
    $lastDay = $end.AddSeconds(-1); $prevLast = $prevEnd.AddSeconds(-1)
    $dates = "$($start.ToString('MMM d')) $EnDash $($lastDay.ToString('MMM d'))"
    $prevDates = "$($prevStart.ToString('MMM d')) $EnDash $($prevLast.ToString('MMM d'))"
    [pscustomobject]@{ Kind = $Kind; Offset = $Offset; Start = $start; End = $end; Label = $label; Dates = $dates; PrevStart = $prevStart; PrevEnd = $prevEnd; PrevWord = $prevWord; PrevDates = $prevDates; IsCurrent = ($Offset -eq 0) }
}

function Get-RangeKey([datetime]$a, [datetime]$b) { "$($a.ToString('yyyy-MM-dd HH:mm'))|$($b.ToString('yyyy-MM-dd HH:mm'))" }

<# before 2026-12-21 (1.4.0): 1.3.0 searched each stretch of time apart; see "progress data" below
# the searches for one stretch of time; Id = range key + measure
function Get-ProgressJobs([datetime]$a, [datetime]$b) {
    $rk = Get-RangeKey $a $b
    $j = "`"$($a.ToString('yyyy/MM/dd HH:mm'))`""; $k = "`"$($b.ToString('yyyy/MM/dd HH:mm'))`""
    $doc = [string]$script:S.DocumentationJql; if (-not $doc) { $doc = 'summary ~ "documentation"' }
    @(
        @{ Id = "$rk|created"; Kind = 'jql'; Fields = @('created'); Query = "reporter = currentUser() AND created >= $j AND created < $k" }
        @{ Id = "$rk|assigned"; Kind = 'jql'; Fields = @('created'); Query = "(assignee CHANGED TO currentUser() DURING ($j, $k)) OR (assignee = currentUser() AND created >= $j AND created < $k)" }
        @{ Id = "$rk|resolved"; Kind = 'jql'; Fields = @('created', 'resolutiondate', 'duedate'); Query = "assignee = currentUser() AND resolved >= $j AND resolved < $k" }
        @{ Id = "$rk|doccreated"; Kind = 'jql'; Fields = @('created'); Query = "reporter = currentUser() AND ($doc) AND created >= $j AND created < $k" }
        @{ Id = "$rk|docdone"; Kind = 'jql'; Fields = @('created'); Query = "assignee = currentUser() AND ($doc) AND resolved >= $j AND resolved < $k" }
        @{ Id = "$rk|pages"; Kind = 'cql'; Query = "type = page AND creator = currentUser() AND created >= $j AND created < $k" }
    )
}

# runs in the background runspace: Jira searches (counted, with the fields asked for) and Confluence searches (counted)
$ProgressFetchScript = {
    param($Site, $Headers, $Jobs)
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $out = @{}
    foreach ($j in $Jobs) {
        try {
            if ($j.Kind -eq 'cql') {
                $u = "https://$Site/wiki/rest/api/search?limit=1&cql=" + [uri]::EscapeDataString($j.Query)
                $r = Invoke-RestMethod -Uri $u -Headers $Headers -TimeoutSec 30
                $out[$j.Id] = @{ Count = [int]$r.totalSize; Issues = @() }
            }
            else {
                $issues = @(); $next = $null
                do {
                    $body = @{ jql = $j.Query; fields = @($j.Fields); maxResults = 100 }
                    if ($next) { $body.nextPageToken = $next }
                    $r = Invoke-RestMethod -Method Post -Uri "https://$Site/rest/api/3/search/jql" -Headers $Headers -ContentType 'application/json' -Body (ConvertTo-Json $body -Depth 4) -TimeoutSec 30
                    $issues += @($r.issues | Where-Object { $_ })
                    $next = $r.nextPageToken
                } while ($next -and -not $r.isLast -and $issues.Count -lt 2000)
                $out[$j.Id] = @{ Count = $issues.Count; Issues = $issues }
            }
        }
        catch {
            $code = 0; try { $code = [int]$_.Exception.Response.StatusCode } catch { }
            $out[$j.Id] = @{ Count = $null; Issues = @(); Error = "$code $($_.Exception.Message)" }
        }
    }
    $out
}

function Get-ProgressNeeded {
    $p = $script:Progress
    $jobs = @()
    foreach ($r in @($p.Week, $p.Month)) {
        foreach ($pair in @(@($r.Start, $r.End), @($r.PrevStart, $r.PrevEnd))) {
            $rk = Get-RangeKey $pair[0] $pair[1]
            if (-not $p.Results.ContainsKey("$rk|created") -and -not $p.Asked.ContainsKey($rk)) { $jobs += Get-ProgressJobs $pair[0] $pair[1] }
        }
    }
    if (-not $p.Results.ContainsKey('open|open') -and -not $p.Asked.ContainsKey('open')) {
        $jobs += @{ Id = 'open|open'; Kind = 'jql'; Fields = @('summary', 'created', 'duedate', 'status'); Query = 'assignee = currentUser() AND statusCategory != Done ORDER BY created ASC' }
    }
    $jobs   # Request-ProgressData marks them as asked once they are on their way
}

# starts the background searches for whatever the window shows and isn't known yet; -Wait does them here (tests)
function Request-ProgressData([switch]$Wait) {
    $p = $script:Progress
    if ($p.Job) { return }   # one at a time; the tick asks again when it is done
    $jobs = @(Get-ProgressNeeded)
    if (-not $jobs.Count) { return }
    $h = Get-JiraHeaders
    if (-not $h) { $p.Error = 'Not signed in to Jira'; return }
    $p.Error = ''
    foreach ($j in $jobs) { $p.Asked[($j.Id -replace '\|[^|]+$', '')] = $true }   # "<range>|created" -> "<range>", "open|open" -> "open"
    if ($Wait) { $res = & $ProgressFetchScript $script:S.JiraSite $h $jobs; foreach ($k in $res.Keys) { $p.Results[$k] = $res[$k] }; return }
    $ps = [powershell]::Create()
    [void]$ps.AddScript($ProgressFetchScript).AddArgument([string]$script:S.JiraSite).AddArgument($h).AddArgument($jobs)
    $p.Job = @{ PS = $ps; Async = $ps.BeginInvoke() }
}

# every second (from the card tick): collects finished searches and redraws the window
function Invoke-ProgressTick {
    $p = $script:Progress
    if (-not $p -or -not $p.Job) { return }
    if (-not $p.Job.Async.IsCompleted) { return }
    try {
        $res = $p.Job.PS.EndInvoke($p.Job.Async)
        foreach ($r in $res) { foreach ($k in $r.Keys) { $p.Results[$k] = $r[$k] } }
    }
    catch { $p.Error = $_.Exception.Message; Write-Log "Progress search failed: $($_.Exception.Message)" }
    finally { $p.Job.PS.Dispose(); $p.Job = $null }
    if (Test-ProgressOpen) { Update-ProgressWindow; Request-ProgressData }
}

#>
function Get-FocusMinutes([datetime]$a, [datetime]$b) {
    $m = 0; $n = 0
    if (Test-Path $FocusLogPath) {
        foreach ($r in @(Import-Csv $FocusLogPath)) {
            $t = [datetime]::MinValue
            if ([datetime]::TryParse($r.Start, [ref]$t) -and $t -ge $a -and $t -lt $b) { $m += [int]$r.Minutes; $n++ }
        }
    }
    @{ Minutes = $m; Sessions = $n }
}

<# before 2026-12-21 (1.4.0): replaced by Get-PeriodStats
# the numbers for one stretch of time, from the search results ($null while still loading)
function Get-ProgressStats([datetime]$a, [datetime]$b) {
    $R = $script:Progress.Results; $rk = Get-RangeKey $a $b
    if (-not $R.ContainsKey("$rk|created")) { return $null }
    $res = @($R["$rk|resolved"].Issues)
    $withDue = @($res | Where-Object { $_.fields.duedate -and $_.fields.resolutiondate })
    $onTime = @($withDue | Where-Object { (ConvertFrom-JiraTime $_.fields.resolutiondate).Date -le ([datetime]$_.fields.duedate).Date })
    $days = @($res | Where-Object { $_.fields.resolutiondate -and $_.fields.created } | ForEach-Object { ((ConvertFrom-JiraTime $_.fields.resolutiondate) - (ConvertFrom-JiraTime $_.fields.created)).TotalDays })
    $byDay = @{}
    foreach ($i in $res) { if ($i.fields.resolutiondate) { $d = (ConvertFrom-JiraTime $i.fields.resolutiondate).Date; $byDay[$d] = 1 + [int]$byDay[$d] } }
    $pages = $R["$rk|pages"].Count; $docT = $R["$rk|doccreated"].Count
    $focus = Get-FocusMinutes $a $b
    [pscustomobject]@{
        Created = $R["$rk|created"].Count; Assigned = $R["$rk|assigned"].Count; Resolved = $R["$rk|resolved"].Count
        DocTickets = $docT; Pages = $pages; DocsCreated = $(if ($null -ne $docT) { [int]$docT + [int]$pages } else { $null }); DocsDone = $R["$rk|docdone"].Count
        OnTimeOf = $withDue.Count; OnTime = $onTime.Count; OnTimePct = $(if ($withDue.Count) { [int][Math]::Round(100.0 * $onTime.Count / $withDue.Count) } else { $null })
        AvgDays = $(if ($days.Count) { [Math]::Round(($days | Measure-Object -Average).Average, 1) } else { $null })
        ByDay = $byDay; FocusMinutes = $focus.Minutes; FocusSessions = $focus.Sessions
        PagesError = [bool]$R["$rk|pages"].Error
    }
}

#>
function Format-Minutes([int]$m) { if ($m -lt 60) { "${m}m" } else { '{0}h {1:00}m' -f [Math]::Floor($m / 60), ($m % 60) } }

<# before 2026-12-21 (1.4.0): the 1.3.0 Your progress window, replaced by the tabbed window below
function Test-ProgressOpen { [bool]($script:ProgressForm -and -not $script:ProgressForm.IsDisposed) }

function Show-ProgressWindow {
    if (Test-ProgressOpen) { $script:ProgressForm.Activate(); return }
    if (-not (Test-JiraToken)) { Show-SignInWindow 'Your progress needs your Jira sign-in.'; return }
    if (-not $script:Progress) { $script:Progress = @{ Results = @{}; Asked = @{}; Job = $null; Error = '' } }
    $p = $script:Progress
    $p.Week = Get-PeriodRange 'week' 0; $p.Month = Get-PeriodRange 'month' 0
    # "to date" ranges end now, so they are new searches each time; open tickets are asked again too
    $p.Results.Remove('open|open'); $p.Asked.Remove('open')
    $W = 660
    $f = New-Object Windows.Forms.Form
    $f.FormBorderStyle = 'None'; $f.StartPosition = 'CenterScreen'; $f.ShowInTaskbar = $true; $f.Icon = $script:AppIcon; $f.KeyPreview = $true
    $f.Text = "$AppName - your progress"; $f.BackColor = $script:P.Back; $f.Width = $W; $f.Height = 300; $f.Font = Get-UiFont Text 9.5
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $f.add_KeyDown({ param($sender, $evt) if ($evt.KeyCode -eq 'Escape') { $sender.Close() } })
    $script:ProgressForm = $f
    Update-ProgressWindow
    $f.Show(); $f.Activate()
    Request-ProgressData
}

# step a column back (-1) or forward (+1)
function Move-ProgressPeriod([string]$Kind, [int]$By) {
    $p = $script:Progress
    if ($Kind -eq 'week') { $o = [Math]::Min(0, $p.Week.Offset + $By); $p.Week = Get-PeriodRange 'week' $o }
    else { $o = [Math]::Min(0, $p.Month.Offset + $By); $p.Month = Get-PeriodRange 'month' $o }
    Update-ProgressWindow
    Request-ProgressData
}

# draws the whole window from what is known so far ("..." where a number is still loading)
function Update-ProgressWindow {
    if (-not (Test-ProgressOpen)) { return }
    $f = $script:ProgressForm; $p = $script:Progress; $W = $f.Width
    $f.SuspendLayout()
    foreach ($c in @($f.Controls)) { $f.Controls.Remove($c); $c.Dispose() }
    $green = if ($script:ThemeApplied -eq 'dark') { [Drawing.Color]::FromArgb(48, 209, 88) } else { [Drawing.Color]::FromArgb(36, 138, 61) }
    $red = if ($script:ThemeApplied -eq 'dark') { [Drawing.Color]::FromArgb(255, 105, 97) } else { [Drawing.Color]::FromArgb(215, 0, 21) }

    $title = New-CardLabel 'Your progress' (Get-UiFont Semibold 13) ($script:P.Title); $title.SetBounds(24, 16, 300, 30)
    $subText = if ($p.Error) { "Couldn't load everything: $($p.Error)" } elseif ($p.Job) { 'Loading from Jira and Confluence...' } else { "Updated $((Get-Date).ToString('h:mm tt')) $Dot click a number to see those tickets in Jira" }
    $sub = New-CardLabel $subText (Get-UiFont Text 9) ($script:P.Muted); $sub.SetBounds(25, 46, $W - 60, 18)
    $close = New-CloseCircle { $this.FindForm().Close() }; $close.SetBounds($W - 34, 12, 20, 20); $close.Visible = $true
    Register-WindowDrag $f @($title, $sub)
    $f.Controls.AddRange(@($close, $title, $sub))

    # column headers: < label > and the dates
    $colX = @{ week = 250; month = 456 }; $colW = 190
    $ranges = @{ week = $p.Week; month = $p.Month }
    $y = 78
    foreach ($kind in 'week', 'month') {
        $r = $ranges[$kind]; $x = $colX[$kind]
        $back = New-PillButton $Prev $script:P.Pill $script:P.ButtonText (Get-UiFont Semibold 11) $x ($y + 4) 26 26
        $back.Tag.Kind = $kind; $back.add_Click({ Move-ProgressPeriod $this.Tag.Kind -1 })
        $lab = New-CardLabel $r.Label (Get-UiFont Semibold 10) ($script:P.Title); $lab.TextAlign = 'MiddleCenter'; $lab.SetBounds($x + 28, $y, $colW - 56, 20)
        $dl = New-CardLabel $r.Dates (Get-UiFont Text 8.5) ($script:P.Muted); $dl.TextAlign = 'MiddleCenter'; $dl.SetBounds($x + 28, $y + 19, $colW - 56, 16)
        # what the arrows below compare with, said once here so each change can stay short
        $vs = New-CardLabel "changes vs $($r.PrevDates)" (Get-UiFont Text 8) ($script:P.Muted); $vs.TextAlign = 'MiddleCenter'; $vs.SetBounds($x, $y + 36, $colW, 15)
        $f.Controls.AddRange(@($back, $lab, $dl, $vs))
        if ($r.Offset -lt 0) {
            $fwd = New-PillButton $Next $script:P.Pill $script:P.ButtonText (Get-UiFont Semibold 11) ($x + $colW - 26) ($y + 4) 26 26
            $fwd.Tag.Kind = $kind; $fwd.add_Click({ Move-ProgressPeriod $this.Tag.Kind 1 })
            $f.Controls.Add($fwd)
        }
    }
    $y += 58
    $line = New-Object Windows.Forms.Label; $line.BackColor = $script:P.Sep; $line.SetBounds(24, $y, $W - 48, 1); $f.Controls.Add($line)
    $y += 10

    $st = @{}; $pv = @{}
    foreach ($kind in 'week', 'month') { $r = $ranges[$kind]; $st[$kind] = Get-ProgressStats $r.Start $r.End; $pv[$kind] = Get-ProgressStats $r.PrevStart $r.PrevEnd }
    $doc = [string]$script:S.DocumentationJql; if (-not $doc) { $doc = 'summary ~ "documentation"' }
    # name, hint, value from stats, how to show it, which way is good (1 up, -1 down, 0 neither), Jira search for a click
    $rows = @(
        @{ Name = 'Tickets created'; Hint = 'you reported'; Get = { param($s) $s.Created }; Good = 0; Jql = { param($j, $k) "reporter = currentUser() AND created >= $j AND created < $k" } }
        @{ Name = 'Tickets assigned'; Hint = 'to you'; Get = { param($s) $s.Assigned }; Good = 0; Jql = { param($j, $k) "(assignee CHANGED TO currentUser() DURING ($j, $k)) OR (assignee = currentUser() AND created >= $j AND created < $k)" } }
        @{ Name = 'Tickets resolved'; Hint = 'by you'; Get = { param($s) $s.Resolved }; Good = 1; Jql = { param($j, $k) "assignee = currentUser() AND resolved >= $j AND resolved < $k" } }
        @{ Name = 'Documentation created'; Hint = 'tickets you opened + Confluence pages'; Get = { param($s) $s.DocsCreated }; Good = 1; Sub = { param($s) "$($s.DocTickets) ticket$(if ($s.DocTickets -ne 1) { 's' }) $Dot $(if ($s.PagesError) { 'pages n/a' } else { "$($s.Pages) page$(if ($s.Pages -ne 1) { 's' })" })" }; Jql = { param($j, $k) "reporter = currentUser() AND ($doc) AND created >= $j AND created < $k" } }
        @{ Name = 'Documentation completed'; Hint = 'documentation tickets resolved'; Get = { param($s) $s.DocsDone }; Good = 1; Jql = { param($j, $k) "assignee = currentUser() AND ($doc) AND resolved >= $j AND resolved < $k" } }
        @{ Name = 'On time'; Hint = 'resolved by the due date'; Get = { param($s) $s.OnTimePct }; Fmt = { param($v) "$v%" }; Good = 1; Sub = { param($s) if ($s.OnTimeOf) { "$($s.OnTime) of $($s.OnTimeOf) with a due date" } else { 'no due dates' } } }
        @{ Name = 'Avg. days to resolve'; Hint = 'created to resolved'; Get = { param($s) $s.AvgDays }; Good = -1 }
        @{ Name = 'Focus time'; Hint = 'Focus mode sessions'; Get = { param($s) $s.FocusMinutes }; Fmt = { param($v) Format-Minutes $v }; Good = 1; Sub = { param($s) "$($s.FocusSessions) session$(if ($s.FocusSessions -ne 1) { 's' })" } }
    )
    foreach ($row in $rows) {
        $nl = New-CardLabel $row.Name (Get-UiFont Semibold 9.5) ($script:P.Text); $nl.SetBounds(24, $y + 4, 220, 20)
        $hl = New-CardLabel $row.Hint (Get-UiFont Text 8.5) ($script:P.Muted); $hl.SetBounds(24, $y + 24, 220, 16)
        $f.Controls.AddRange(@($nl, $hl))
        foreach ($kind in 'week', 'month') {
            $x = $colX[$kind]; $s = $st[$kind]; $ps = $pv[$kind]; $r = $ranges[$kind]
            $v = if ($s) { & $row.Get $s } else { $null }
            $txt = if (-not $s) { '...' } elseif ($null -eq $v) { $EnDash } elseif ($row.Fmt) { & $row.Fmt $v } else { "$v" }
            $vl = New-CardLabel $txt (Get-UiFont Semibold 15) ($script:P.Title); $vl.SetBounds($x + 8, $y, 80, 28)
            $f.Controls.Add($vl)
            if ($s -and $row.Jql) {
                $q = & $row.Jql "`"$($r.Start.ToString('yyyy/MM/dd HH:mm'))`"" "`"$($r.End.ToString('yyyy/MM/dd HH:mm'))`""
                $vl.Cursor = 'Hand'; $vl.Tag = "https://$($script:S.JiraSite)/issues/?jql=" + [uri]::EscapeDataString($q)
                $vl.add_Click({ Open-Url $this.Tag })
            }
            # the change from the period before, green when it went the good way, red when not
            $pvv = if ($ps) { & $row.Get $ps } else { $null }
            $dText = ''; $dColor = $script:P.Muted
            if ($s -and $ps -and $null -ne $v -and $null -ne $pvv) {
                $d = [double]$v - [double]$pvv
                if ($d -eq 0) { $dText = 'same' }
                else {
                    $mag = switch ($row.Name) {
                        'Focus time' { Format-Minutes ([Math]::Abs($d)) }
                        'On time' { "$([Math]::Abs($d)) pts" }
                        default { "$([Math]::Abs([Math]::Round($d, 1)))" }
                    }
                    $dText = "$(if ($d -gt 0) { $Up } else { $Down }) $mag"
                    if ($row.Good -ne 0) { $dColor = if ([Math]::Sign($d) -eq $row.Good) { $green } else { $red } }
                }
            }
            elseif ($s -and -not $ps) { $dText = '...' }
            $sub2 = if ($s -and $row.Sub) { & $row.Sub $s } else { '' }
            $dl = New-CardLabel $dText (Get-UiFont Text 8.5) $dColor; $dl.SetBounds($x + 90, $y + 7, $colW - 90, 16)
            $f.Controls.Add($dl)
            if ($sub2) { $sl = New-CardLabel $sub2 (Get-UiFont Text 8.5) ($script:P.Muted); $sl.SetBounds($x + 8, $y + 27, $colW - 8, 16); $f.Controls.Add($sl) }
        }
        $y += 48
    }

    # resolved each day of the week shown in the left column
    $line2 = New-Object Windows.Forms.Label; $line2.BackColor = $script:P.Sep; $line2.SetBounds(24, $y + 2, $W - 48, 1); $f.Controls.Add($line2)
    $y += 14
    $ch = New-CardLabel "Resolved each day $Dot $($p.Week.Label.ToLower())" (Get-UiFont Semibold 10) ($script:P.Title); $ch.SetBounds(24, $y, 300, 20); $f.Controls.Add($ch)
    $y += 26
    $chart = New-Object Windows.Forms.Panel; $chart.SetBounds(24, $y, 290, 96); $chart.BackColor = $script:P.Back
    $chart.Tag = @{ Stats = $st.week; Start = $p.Week.Start; Accent = $script:P.Accent; Muted = $script:P.Muted; Faint = $script:P.Sep; Text = $script:P.Text }
    $chart.add_Paint({ param($sender, $evt)
            $t = $sender.Tag; $g = $evt.Graphics; $g.SmoothingMode = 'AntiAlias'
            $font = Get-UiFont Text 8; $bw = 26; $gapX = 14; $base = 74
            $vals = @(for ($i = 0; $i -lt 7; $i++) { if ($t.Stats) { [int]$t.Stats.ByDay[$t.Start.AddDays($i)] } else { 0 } })
            $max = [Math]::Max(1, ($vals | Measure-Object -Maximum).Maximum)
            for ($i = 0; $i -lt 7; $i++) {
                $x = 4 + $i * ($bw + $gapX); $h = [int](56 * $vals[$i] / $max)
                if ($vals[$i] -gt 0) {
                    # a rounded bar standing on the baseline
                    $hh = [Math]::Max(6, $h); $path = Get-RoundPath $bw $hh 3
                    $mx = New-Object Drawing.Drawing2D.Matrix; $mx.Translate($x, $base - $hh); $path.Transform($mx)
                    $g.FillPath((New-Object Drawing.SolidBrush $t.Accent), $path)
                }
                $day = $t.Start.AddDays($i).ToString('ddd').Substring(0, 2)
                [Windows.Forms.TextRenderer]::DrawText($g, $day, $font, (New-Object Drawing.Rectangle ($x - 6), ($base + 4), ($bw + 12), 16), $t.Muted, [Windows.Forms.TextFormatFlags]'HorizontalCenter')
                if ($vals[$i] -gt 0) { [Windows.Forms.TextRenderer]::DrawText($g, "$($vals[$i])", $font, (New-Object Drawing.Rectangle ($x - 6), ($base - [Math]::Max(6, $h) - 16), ($bw + 12), 14), $t.Text, [Windows.Forms.TextFormatFlags]'HorizontalCenter') }
            }
            $g.DrawLine((New-Object Drawing.Pen $t.Faint), 0, $base, $sender.Width, $base) })
    $f.Controls.Add($chart)

    # right now: open tickets and the oldest three
    $open = $p.Results['open|open']
    $rx = 340
    $rn = New-CardLabel 'Right now' (Get-UiFont Semibold 10) ($script:P.Title); $rn.SetBounds($rx, $y - 26, 200, 20); $f.Controls.Add($rn)
    if ($open -and $null -ne $open.Count) {
        $today = (Get-Date).Date
        $overdue = @($open.Issues | Where-Object { $_.fields.duedate -and ([datetime]$_.fields.duedate).Date -lt $today }).Count
        $ol = New-CardLabel "$($open.Count) open" (Get-UiFont Semibold 15) ($script:P.Title); $ol.SetBounds($rx, $y - 4, 110, 28)
        $ol.Cursor = 'Hand'; $ol.Tag = "https://$($script:S.JiraSite)/issues/?jql=" + [uri]::EscapeDataString('assignee = currentUser() AND statusCategory != Done ORDER BY duedate ASC')
        $ol.add_Click({ Open-Url $this.Tag })
        $od = New-CardLabel $(if ($overdue) { "$overdue overdue" } else { 'none overdue' }) (Get-UiFont Text 9) $(if ($overdue) { $red } else { $green }); $od.SetBounds($rx + 112, $y + 3, 160, 18)
        $f.Controls.AddRange(@($ol, $od))
        $oy = $y + 30
        $old = New-CardLabel 'Oldest open:' (Get-UiFont Text 8.5) ($script:P.Muted); $old.SetBounds($rx, $oy, 200, 16); $f.Controls.Add($old); $oy += 17
        foreach ($i in @($open.Issues | Select-Object -First 3)) {
            $age = [int]((Get-Date) - (ConvertFrom-JiraTime $i.fields.created)).TotalDays
            $t = Get-FitText "$($i.key) $Dot $($i.fields.summary)" (Get-UiFont Text 9) ($W - $rx - 24 - 70)
            $il = New-CardLabel $t (Get-UiFont Text 9) ($script:P.Link); $il.SetBounds($rx, $oy, $W - $rx - 24 - 66, 17); $il.Cursor = 'Hand'
            $il.Tag = "https://$($script:S.JiraSite)/browse/$($i.key)"; $il.add_Click({ Open-Url $this.Tag })
            $al = New-CardLabel "$age days" (Get-UiFont Text 8.5) ($script:P.Muted); $al.TextAlign = 'MiddleRight'; $al.SetBounds($W - 24 - 64, $oy, 64, 17)
            $f.Controls.AddRange(@($il, $al)); $oy += 18
        }
    }
    else {
        $ol = New-CardLabel '...' (Get-UiFont Semibold 15) ($script:P.Title); $ol.SetBounds($rx, $y - 4, 110, 28); $f.Controls.Add($ol)
    }
    $y += 104

    # footer
    $ref = New-PillButton 'Refresh' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 24 - 96) $y 96 30
    $ref.add_Click({ $script:Progress.Results.Clear(); $script:Progress.Asked.Clear(); $script:Progress.Error = ''; Update-ProgressWindow; Request-ProgressData })
    $note = New-CardLabel "Weeks run Monday to Sunday. The current week and month are compared with the same days of the one before." (Get-UiFont Text 8.5) ($script:P.Muted)
    $note.SetBounds(24, $y, $W - 48 - 110, 32)
    $f.Controls.AddRange(@($ref, $note))
    $f.Height = $y + 30 + 20
    $f.Region = New-Object Drawing.Region (Get-RoundPath $f.Width $f.Height $CardRadius)
    $f.ResumeLayout()
    $f.Invalidate()
}

#>
# ---------------------------------------------------------------- background loading (added 2026-12-21, 1.4.0)
# Jira and Confluence requests for the Daily brief and the progress tabs run in a separate runspace, so cards keep
# working. Inside it the requests go out together (HttpClient), not one after another: a progress tab is 8 searches
# sent at once, and the brief is 2 rounds for all tickets instead of 3 calls per ticket in a row.
#   'search': $Arg = @( @{ Id; Kind 'jql'|'cql'; Query; Fields } ) -> @{ Id = @{ Count; Issues; Error } }
#   'brief' : $Arg = @{ Jql; Fields } -> @{ Me; Issues; Comments = @{ key = comments }; Changes = @{ key = histories }; Errors }
$BackgroundScript = {
    param([string]$Mode, [string]$Site, $Headers, $Arg)
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    if ([Net.ServicePointManager]::DefaultConnectionLimit -lt 12) { [Net.ServicePointManager]::DefaultConnectionLimit = 12 }   # .NET Framework allows 2 at a time per site otherwise
    Add-Type -AssemblyName System.Net.Http
    $client = New-Object Net.Http.HttpClient
    $client.Timeout = [TimeSpan]::FromSeconds(40)
    $client.DefaultRequestHeaders.Authorization = New-Object Net.Http.Headers.AuthenticationHeaderValue 'Basic', ([string]$Headers.Authorization -replace '^Basic\s+', '')
    $client.DefaultRequestHeaders.Accept.Add((New-Object Net.Http.Headers.MediaTypeWithQualityHeaderValue 'application/json'))

    # sends every request at once; one result per request, in order: @{ Ok; Code; Json; Error }
    function Send-All($reqs) {
        $tasks = @(foreach ($r in @($reqs | Where-Object { $_ })) {
                if ($r.Body) { $client.PostAsync([string]$r.Url, (New-Object Net.Http.StringContent ([string]$r.Body, [Text.Encoding]::UTF8, 'application/json'))) }
                else { $client.GetAsync([string]$r.Url) }
            })
        foreach ($t in $tasks) {
            try {
                $resp = $t.GetAwaiter().GetResult()
                $text = $resp.Content.ReadAsStringAsync().GetAwaiter().GetResult()
                if ($resp.IsSuccessStatusCode) { @{ Ok = $true; Code = [int]$resp.StatusCode; Json = (ConvertFrom-Json $text) } }
                else { @{ Ok = $false; Code = [int]$resp.StatusCode; Error = "$([int]$resp.StatusCode) $($resp.ReasonPhrase)" } }
            }
            catch { $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; @{ Ok = $false; Code = 0; Error = $e.Message } }
        }
    }
    $jqlUrl = "https://$Site/rest/api/3/search/jql"
    function New-JqlRequest($q, $fields, $next) {
        $b = @{ jql = [string]$q; fields = @($fields); maxResults = 100 }
        if ($next) { $b.nextPageToken = $next }
        @{ Url = $jqlUrl; Body = (ConvertTo-Json $b -Depth 4) }
    }
    # a search's issues: its first page, plus any further pages (rare here), one after another
    function Get-AllPages($q, $fields, $r) {
        $issues = @($r.Json.issues | Where-Object { $_ })
        while ($r.Ok -and $r.Json.nextPageToken -and -not $r.Json.isLast -and $issues.Count -lt 2000) {
            $r = @(Send-All @(New-JqlRequest $q $fields $r.Json.nextPageToken))[0]
            if ($r.Ok) { $issues += @($r.Json.issues | Where-Object { $_ }) }
        }
        $issues
    }

    if ($Mode -eq 'search') {
        $jobs = @($Arg)
        $reqs = @(foreach ($j in $jobs) {
                if ($j.Kind -eq 'cql') { @{ Url = "https://$Site/wiki/rest/api/search?limit=1&cql=" + [uri]::EscapeDataString([string]$j.Query) } }
                else { New-JqlRequest $j.Query $j.Fields $null }
            })
        $res = @(Send-All $reqs)
        $out = @{}
        for ($i = 0; $i -lt $jobs.Count; $i++) {
            $j = $jobs[$i]; $r = $res[$i]
            if (-not $r.Ok) { $out[$j.Id] = @{ Count = $null; Issues = @(); Error = $r.Error }; continue }
            if ($j.Kind -eq 'cql') { $out[$j.Id] = @{ Count = [int]$r.Json.totalSize; Issues = @() } }
            else { $iss = @(Get-AllPages $j.Query $j.Fields $r); $out[$j.Id] = @{ Count = $iss.Count; Issues = $iss } }
        }
        return $out
    }

    if ($Mode -eq 'brief') {
        $base = "https://$Site/rest/api/3"
        $first = @(Send-All @((New-JqlRequest $Arg.Jql $Arg.Fields $null), @{ Url = "$base/myself" }))
        if (-not $first[0].Ok) { throw "Jira search failed: $($first[0].Error)" }
        $issues = @(Get-AllPages $Arg.Jql $Arg.Fields $first[0])
        $me = if ($first[1].Ok) { [string]$first[1].Json.accountId } else { '' }
        $comments = @{}; $changes = @{}; $totals = @{}; $errors = @()
        if ($issues.Count) {
            # round 1, every ticket at once: its newest comments, and how long its history is
            $reqs = @(foreach ($i in $issues) { @{ Url = "$base/issue/$($i.key)/comment?orderBy=-created&maxResults=10" }; @{ Url = "$base/issue/$($i.key)/changelog?maxResults=1" } })
            $r1 = @(Send-All $reqs)
            for ($n = 0; $n -lt $issues.Count; $n++) {
                $k = [string]$issues[$n].key; $c = $r1[2 * $n]; $h = $r1[2 * $n + 1]
                if ($c.Ok) { $comments[$k] = @($c.Json.comments) } else { $errors += "could not read comments for ${k}: $($c.Error)" }
                if ($h.Ok) { $totals[$k] = [int]$h.Json.total } else { $errors += "could not read changes for ${k}: $($h.Error)" }
            }
            # round 2, every ticket that has a history: its last 10 changes
            $keys = @($totals.Keys | Where-Object { $totals[$_] -gt 0 })
            if ($keys.Count) {
                $r2 = @(Send-All @(foreach ($k in $keys) { @{ Url = "$base/issue/$k/changelog?startAt=$([Math]::Max(0, $totals[$k] - 10))&maxResults=10" } }))
                for ($n = 0; $n -lt $keys.Count; $n++) {
                    if ($r2[$n].Ok) { $changes[$keys[$n]] = @($r2[$n].Json.values) } else { $errors += "could not read changes for $($keys[$n]): $($r2[$n].Error)" }
                }
            }
        }
        return @{ Me = $me; Issues = $issues; Comments = $comments; Changes = $changes; Errors = $errors }
    }
}

$script:BgJobs = New-Object Collections.ArrayList

# runs $BackgroundScript in its own runspace; $Kind and $Ctx tell Invoke-BackgroundTick what to do with the answer
function Start-Background([string]$Kind, [string]$Mode, $Arg, [hashtable]$Ctx) {
    $h = Get-JiraHeaders
    if (-not $h) { return $false }
    $ps = [powershell]::Create()
    [void]$ps.AddScript($BackgroundScript).AddArgument($Mode).AddArgument([string]$script:S.JiraSite).AddArgument($h).AddArgument($Arg)
    [void]$script:BgJobs.Add(@{ Kind = $Kind; Ctx = $Ctx; PS = $ps; Async = $ps.BeginInvoke(); Started = Get-Date })
    $true
}

function Test-BackgroundBusy([string]$Kind, [string]$Key) {
    @($script:BgJobs | Where-Object { $_.Kind -eq $Kind -and (-not $Key -or $_.Ctx.Key -eq $Key) }).Count -gt 0
}

# every second (from the card tick): hands finished answers on
function Invoke-BackgroundTick {
    foreach ($j in @($script:BgJobs)) {
        if (-not $j.Async.IsCompleted) { continue }
        $script:BgJobs.Remove($j)
        $res = $null; $err = ''
        try { $res = @($j.PS.EndInvoke($j.Async))[0] }
        catch { $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; $err = $e.Message }
        finally { $j.PS.Dispose() }
        try {
            switch ($j.Kind) {
                'brief' { Complete-BriefingFetch $res $err $j.Ctx }
                'period' { Complete-PeriodFetch $res $err $j.Ctx }
                'open' { Complete-OpenFetch $res $err }
            }
        }
        catch { Write-Log "Handling $($j.Kind) data failed: $($_.Exception.Message)" }
    }
}

# ---------------------------------------------------------------- progress data (added 2026-12-21, 1.4.0)
# One entry per week or month shown, in $script:PeriodCache, key "week|2026-12-14". Four searches cover the whole
# stretch from the start of the period before to the end of this one and are split by date here; assigned and
# Confluence pages are counted for each part. Dates are kept as ISO text so entries can go into a file.
#   - a past (closed) period hardly changes: kept in progress-cache.json, used even after a restart
#   - the current week or month: used for $CurrentPeriodMinutes, then asked again in the background
#   - Refresh always asks again
$ProgressCachePath = Join-Path $StateDir 'progress-cache.json'
$CurrentPeriodMinutes = 5
$script:PeriodCache = $null
$script:PeriodErrors = @{}
$script:OpenCache = $null

function Get-PeriodKey($r) { "$($r.Kind)|$($r.Start.ToString('yyyy-MM-dd'))" }
function Get-DocJql { $d = [string]$script:S.DocumentationJql; if (-not $d) { $d = 'summary ~ "documentation"' }; $d }
function ConvertFrom-IsoTime([string]$s) { [datetime]::Parse($s, $null, [Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime() }
function Format-JqlTime([datetime]$t) { "`"$($t.ToString('yyyy/MM/dd HH:mm'))`"" }

function Restore-PeriodCache {
    $script:PeriodCache = @{}
    if (-not (Test-Path $ProgressCachePath)) { return }
    try {
        foreach ($e in @(Get-Content -Raw -Encoding UTF8 $ProgressCachePath | ConvertFrom-Json | ForEach-Object { $_ } | Where-Object { $_ })) {
            if ($e.Closed -and [string]$e.DocJql -eq (Get-DocJql)) { $script:PeriodCache[[string]$e.Key] = $e }
        }
    }
    catch { Write-Log "Could not read the progress cache: $($_.Exception.Message)" }
}

function Save-PeriodCache {
    try {
        $keep = @($script:PeriodCache.Values | Where-Object { $_.Closed -and -not @($_.Failed).Count } | Sort-Object { [string]$_.At } -Descending | Select-Object -First 80)
        ConvertTo-Json -InputObject $keep -Depth 6 -Compress | Set-Content -Encoding UTF8 $ProgressCachePath
    }
    catch { Write-Log "Could not save the progress cache: $($_.Exception.Message)" }
}

# the searches for one tab's period and the period before it
function Get-PeriodJobs($r) {
    $a = Format-JqlTime $r.PrevStart; $pe = Format-JqlTime $r.PrevEnd; $s = Format-JqlTime $r.Start; $b = Format-JqlTime $r.End
    $doc = Get-DocJql
    @(
        @{ Id = 'created'; Kind = 'jql'; Fields = @('created'); Query = "reporter = currentUser() AND created >= $a AND created < $b" }
        @{ Id = 'resolved'; Kind = 'jql'; Fields = @('created', 'resolutiondate', 'duedate'); Query = "assignee = currentUser() AND resolved >= $a AND resolved < $b" }
        @{ Id = 'doccreated'; Kind = 'jql'; Fields = @('created'); Query = "reporter = currentUser() AND ($doc) AND created >= $a AND created < $b" }
        @{ Id = 'docdone'; Kind = 'jql'; Fields = @('resolutiondate'); Query = "assignee = currentUser() AND ($doc) AND resolved >= $a AND resolved < $b" }
        @{ Id = 'assignedCur'; Kind = 'jql'; Fields = @('created'); Query = "(assignee CHANGED TO currentUser() DURING ($s, $b)) OR (assignee = currentUser() AND created >= $s AND created < $b)" }
        @{ Id = 'assignedPrev'; Kind = 'jql'; Fields = @('created'); Query = "(assignee CHANGED TO currentUser() DURING ($a, $pe)) OR (assignee = currentUser() AND created >= $a AND created < $pe)" }
        @{ Id = 'pagesCur'; Kind = 'cql'; Query = "type = page AND creator = currentUser() AND created >= $s AND created < $b" }
        @{ Id = 'pagesPrev'; Kind = 'cql'; Query = "type = page AND creator = currentUser() AND created >= $a AND created < $pe" }
    )
}

# keeps only what the numbers need from the answers, as text
function ConvertTo-PeriodData($res, $r) {
    $iso = { param($s) if ($s) { (ConvertFrom-JiraTime ([string]$s)).ToString('o') } else { '' } }
    $failed = @($res.Keys | Where-Object { $res[$_].Error })
    foreach ($k in $failed) { Write-Log "Progress search '$k' failed: $($res[$k].Error)" }
    [ordered]@{
        Key = Get-PeriodKey $r; Kind = $r.Kind; Closed = (-not $r.IsCurrent); At = (Get-Date).ToString('o'); DocJql = Get-DocJql
        Start = $r.Start.ToString('o'); End = $r.End.ToString('o'); PrevStart = $r.PrevStart.ToString('o'); PrevEnd = $r.PrevEnd.ToString('o')
        Created    = @($res['created'].Issues | ForEach-Object { & $iso $_.fields.created })
        Resolved   = @($res['resolved'].Issues | ForEach-Object { [ordered]@{ Key = [string]$_.key; Created = (& $iso $_.fields.created); Resolved = (& $iso $_.fields.resolutiondate); Due = [string]$_.fields.duedate } })
        DocCreated = @($res['doccreated'].Issues | ForEach-Object { & $iso $_.fields.created })
        DocDone    = @($res['docdone'].Issues | ForEach-Object { & $iso $_.fields.resolutiondate })
        AssignedCur = $res['assignedCur'].Count; AssignedPrev = $res['assignedPrev'].Count
        PagesCur = $res['pagesCur'].Count; PagesPrev = $res['pagesPrev'].Count
        Failed = $failed
    }
}

# asks for a period unless what we have is still good
function Request-PeriodData($r, [switch]$Force) {
    if ($null -eq $script:PeriodCache) { Restore-PeriodCache }
    $key = Get-PeriodKey $r
    $e = $script:PeriodCache[$key]
    $fresh = $e -and -not $Force -and [string]$e.DocJql -eq (Get-DocJql) -and ($e.Closed -or ((Get-Date) - (ConvertFrom-IsoTime $e.At)).TotalMinutes -lt $CurrentPeriodMinutes)
    if ($fresh -or (Test-BackgroundBusy 'period' $key)) { return }
    $script:PeriodErrors.Remove($key)
    [void](Start-Background 'period' 'search' @(Get-PeriodJobs $r) @{ Key = $key; Range = $r })
}

function Complete-PeriodFetch($res, [string]$err, $ctx) {
    if ($err -or -not $res) { $script:PeriodErrors[$ctx.Key] = $(if ($err) { $err } else { 'no answer' }); Write-Log "Progress failed: $err" }
    else {
        if ($null -eq $script:PeriodCache) { Restore-PeriodCache }
        $d = ConvertTo-PeriodData $res $ctx.Range
        $script:PeriodCache[$ctx.Key] = $d
        if ($d.Closed -and -not @($d.Failed).Count) { Save-PeriodCache }
    }
    Update-HubTab $ctx.Range.Kind
}

# open tickets right now (shared by both progress tabs)
function Request-OpenData([switch]$Force) {
    if ($script:OpenCache -and -not $Force -and ((Get-Date) - $script:OpenCache.At).TotalMinutes -lt $CurrentPeriodMinutes) { return }
    if (Test-BackgroundBusy 'open') { return }
    [void](Start-Background 'open' 'search' @(@{ Id = 'open'; Kind = 'jql'; Fields = @('summary', 'created', 'duedate'); Query = 'assignee = currentUser() AND statusCategory != Done ORDER BY created ASC' }) @{ Key = 'open' })
}

function Complete-OpenFetch($res, [string]$err) {
    $o = if ($res) { $res['open'] } else { $null }
    if ($err -or -not $o -or $null -eq $o.Count) { Write-Log "Open tickets search failed: $err $($o.Error)" }
    else {
        $today = (Get-Date).Date
        $iss = @($o.Issues)
        $script:OpenCache = @{
            At = Get-Date; Count = $iss.Count
            Overdue = @($iss | Where-Object { $_.fields.duedate -and ([datetime][string]$_.fields.duedate).Date -lt $today }).Count
            Oldest = @($iss | Select-Object -First 3 | ForEach-Object { @{ Key = [string]$_.key; Summary = [string]$_.fields.summary; Days = [int]((Get-Date) - (ConvertFrom-JiraTime ([string]$_.fields.created))).TotalDays } })
        }
    }
    Update-HubTab 'week'; Update-HubTab 'month'
}

# the numbers for this period ('Cur') or the one before ('Prev')
function Get-PeriodStats($d, [string]$Which) {
    $a = ConvertFrom-IsoTime $(if ($Which -eq 'Cur') { $d.Start } else { $d.PrevStart })
    $b = ConvertFrom-IsoTime $(if ($Which -eq 'Cur') { $d.End } else { $d.PrevEnd })
    $in = { param($s) if ($s) { $t = ConvertFrom-IsoTime $s; ($t -ge $a) -and ($t -lt $b) } else { $false } }
    $failed = @($d.Failed)
    $res = @($d.Resolved | Where-Object { $_ -and (& $in $_.Resolved) })
    $withDue = @($res | Where-Object { $_.Due })
    $onTime = @($withDue | Where-Object { (ConvertFrom-IsoTime $_.Resolved).Date -le ([datetime]$_.Due).Date })
    $days = @($res | Where-Object { $_.Created } | ForEach-Object { ((ConvertFrom-IsoTime $_.Resolved) - (ConvertFrom-IsoTime $_.Created)).TotalDays })
    $byDay = @{}
    foreach ($i in $res) { $dd = (ConvertFrom-IsoTime $i.Resolved).Date; $byDay[$dd] = 1 + [int]$byDay[$dd] }
    $docT = if ($failed -contains 'doccreated') { $null } else { @($d.DocCreated | Where-Object { & $in $_ }).Count }
    $pages = if ($Which -eq 'Cur') { $d.PagesCur } else { $d.PagesPrev }
    $focus = Get-FocusMinutes $a $b
    [pscustomobject]@{
        Start = $a; End = $b
        Created  = $(if ($failed -contains 'created') { $null } else { @($d.Created | Where-Object { & $in $_ }).Count })
        Assigned = $(if ($Which -eq 'Cur') { $d.AssignedCur } else { $d.AssignedPrev })
        Resolved = $(if ($failed -contains 'resolved') { $null } else { $res.Count })
        DocTickets = $docT; Pages = $pages; PagesError = ($null -eq $pages)
        DocsCreated = $(if ($null -ne $docT) { [int]$docT + [int]$pages } else { $null })
        DocsDone = $(if ($failed -contains 'docdone') { $null } else { @($d.DocDone | Where-Object { & $in $_ }).Count })
        OnTimeOf = $withDue.Count; OnTime = $onTime.Count
        OnTimePct = $(if ($withDue.Count) { [int][Math]::Round(100.0 * $onTime.Count / $withDue.Count) } else { $null })
        AvgDays = $(if ($days.Count) { [Math]::Round(($days | Measure-Object -Average).Average, 1) } else { $null })
        ByDay = $byDay; FocusMinutes = $focus.Minutes; FocusSessions = $focus.Sessions
    }
}

# ---------------------------------------------------------------- the tabbed window (added 2026-12-21, 1.4.0)
# Daily brief | My weekly progress | My monthly progress. Only the tab in view is drawn and loads its data; a tab is
# drawn again only when what it shows has changed (Get-HubSignature).
$HubTabs = @(@{ Id = 'brief'; Text = 'Daily brief' }, @{ Id = 'week'; Text = 'My weekly progress' }, @{ Id = 'month'; Text = 'My monthly progress' })
$HubW = 680; $HubH = 730
$BriefFreshMinutes = 10
$script:Hub = $null
$script:BriefFilter = 'all'   # 1.6.0: the Daily brief's filter chip (all, overdue, soon, waiting)

function Test-HubOpen { [bool]($script:Hub -and $script:Hub.Form -and -not $script:Hub.Form.IsDisposed) }

# opens the window (or brings it forward) on a tab
function Show-Hub([string]$Tab = 'brief') {
    if (-not (Test-JiraToken)) { Show-SignInWindow 'This window needs your Jira sign-in.'; return }
    if (-not (Test-HubOpen)) { New-HubForm }
    Select-HubTab $Tab
    $f = $script:Hub.Form
    if ($f.WindowState -eq 'Minimized') { $f.WindowState = 'Normal' }
    $f.Show(); $f.Activate()
}

# the part of the screen a new window can use: the screen the mouse is on, without the taskbar
# (2026-12-23: one function for it, so the windows can be tried at a laptop's size)
function Get-CursorWorkArea { [Windows.Forms.Screen]::FromPoint([Windows.Forms.Cursor]::Position).WorkingArea }

function New-HubForm {
    # $wa = [Windows.Forms.Screen]::FromPoint([Windows.Forms.Cursor]::Position).WorkingArea   # before 2026-12-23
    $wa = Get-CursorWorkArea
    $W = $HubW; $H = [Math]::Min($HubH, $wa.Height - 40)
    $f = New-Object Windows.Forms.Form
    # $f.FormBorderStyle = 'None'; $f.StartPosition = 'CenterScreen'; $f.ShowInTaskbar = $true; $f.Icon = $script:AppIcon; $f.KeyPreview = $true   # before 1.6.0
    # 1.6.0 (2027-01-01): opens at the right of the screen, where the briefing and the cards are, not in the middle
    $f.FormBorderStyle = 'None'; $f.StartPosition = 'Manual'; $f.ShowInTaskbar = $true; $f.Icon = $script:AppIcon; $f.KeyPreview = $true
    $f.Location = New-Object Drawing.Point ($wa.Right - $W - 14), ($wa.Bottom - $H - 14)
    $f.Text = $AppName; $f.BackColor = $script:P.Back; $f.Size = New-Object Drawing.Size $W, $H; $f.Font = Get-UiFont Text 9.5
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $f.add_KeyDown({ param($sender, $evt)
            if ($evt.KeyCode -eq 'Escape') { $sender.Close() }
            elseif ($evt.Control -and $evt.KeyCode -eq 'Tab') {
                $ids = @($HubTabs | ForEach-Object { $_.Id }); $i = [array]::IndexOf($ids, $script:Hub.Tab)
                Select-HubTab $ids[($i + $(if ($evt.Shift) { 2 } else { 1 })) % $ids.Count]; $evt.SuppressKeyPress = $true
            } })
    $hub = @{ Form = $f; Tab = ''; Panels = @{}; Heads = @{}; Drawn = @{}; Offset = @{ week = 0; month = 0 }; W = $W; H = $H }
    $script:Hub = $hub
    # the tabs: the one in view is bright with a line under it
    $x = 20
    foreach ($t in $HubTabs) {
        $l = New-CardLabel $t.Text (Get-UiFont Semibold 10) ($script:P.Muted)
        $tw = [Windows.Forms.TextRenderer]::MeasureText($t.Text, $l.Font).Width + 10
        $l.SetBounds($x, 14, $tw, 28); $l.TextAlign = 'MiddleCenter'; $l.Cursor = 'Hand'; $l.Tag = $t.Id
        $l.add_Click({ Select-HubTab $this.Tag })
        $u = New-Object Windows.Forms.Panel; $u.SetBounds($x, 43, $tw, 3); $u.BackColor = $script:P.Accent; $u.Visible = $false
        $hub.Heads[$t.Id] = @{ Label = $l; Line = $u }
        $f.Controls.AddRange(@($l, $u))
        $x += $tw + 14
    }
    $close = New-CloseCircle { $this.FindForm().Close() }; $close.SetBounds($W - 34, 18, 20, 20); $close.Visible = $true
    $sep = New-Object Windows.Forms.Panel; $sep.BackColor = $script:P.Sep; $sep.SetBounds(0, 46, $W, 1)
    $f.Controls.AddRange(@($close, $sep))
    foreach ($t in $HubTabs) {
        $p = New-Object Windows.Forms.Panel; $p.SetBounds(1, 47, $W - 2, $H - 48); $p.BackColor = $script:P.Back; $p.Visible = $false
        $hub.Panels[$t.Id] = $p; $f.Controls.Add($p)
    }
    Register-WindowDrag $f @()   # drag by the empty strip at the top
    $f.Region = New-Object Drawing.Region (Get-RoundPath $W $H $CardRadius)
    $f.add_FormClosed({ $script:Hub = $null; $script:BriefFilter = 'all' })   # 1.6.0: the next open starts on All
}

function Select-HubTab([string]$Id) {
    if (-not (Test-HubOpen)) { return }
    $hub = $script:Hub; $hub.Tab = $Id
    foreach ($t in $HubTabs) {
        $on = $t.Id -eq $Id; $hd = $hub.Heads[$t.Id]
        $hd.Label.ForeColor = $(if ($on) { $script:P.Title } else { $script:P.Muted }); $hd.Line.Visible = $on
        $hub.Panels[$t.Id].Visible = $on
    }
    Update-HubTab $Id -Load
}

# what a tab shows; when it hasn't changed, the tab isn't drawn again
function Get-HubSignature([string]$Id) {
    # if ($Id -eq 'brief') { return "$($script:BriefingAt)|$($script:BriefError)|$(Test-BackgroundBusy 'brief')|$(($script:Notes.Keys | Sort-Object | ForEach-Object { "$_=$($script:Notes[$_])" }) -join ';')" }   # before 2026-12-23
    # 1.5.0: also drawn again when the unread Output Messenger messages change
    # if ($Id -eq 'brief') { return "$($script:BriefingAt)|$($script:BriefError)|$(Test-BackgroundBusy 'brief')|$(($script:Notes.Keys | Sort-Object | ForEach-Object { "$_=$($script:Notes[$_])" }) -join ';')|$($script:OmSig)" }   # before 1.6.0
    # 1.6.0: also drawn again when the filter chip changes
    if ($Id -eq 'brief') { return "$($script:BriefingAt)|$($script:BriefError)|$(Test-BackgroundBusy 'brief')|$(($script:Notes.Keys | Sort-Object | ForEach-Object { "$_=$($script:Notes[$_])" }) -join ';')|$($script:OmSig)|$($script:BriefFilter)" }
    $r = Get-PeriodRange $Id $script:Hub.Offset[$Id]; $key = Get-PeriodKey $r
    $e = if ($script:PeriodCache) { $script:PeriodCache[$key] } else { $null }
    "$key|$(if ($e) { $e.At })|$($script:PeriodErrors[$key])|$(Test-BackgroundBusy 'period' $key)|$(if ($script:OpenCache) { $script:OpenCache.At })|$(Test-BackgroundBusy 'open')"
}

# draws a tab if it is the one in view; -Load also asks for its data when it is missing or old
function Update-HubTab([string]$Id, [switch]$Load, [switch]$Force) {
    if (-not (Test-HubOpen) -or $script:Hub.Tab -ne $Id) { return }
    $hub = $script:Hub
    if ($Load -or $Force) {
        if ($Id -eq 'brief') {
            if ($Force -or -not $script:BriefingAt -or ((Get-Date) - $script:BriefingAt).TotalMinutes -ge $BriefFreshMinutes) { [void](Start-BriefingFetch '') }
        }
        else { Request-PeriodData (Get-PeriodRange $Id $hub.Offset[$Id]) -Force:$Force; Request-OpenData -Force:$Force }
    }
    $sig = Get-HubSignature $Id
    if ($hub.Drawn[$Id] -eq $sig) { return }
    $hub.Drawn[$Id] = $sig
    $p = $hub.Panels[$Id]
    $p.SuspendLayout()
    foreach ($c in @($p.Controls)) { $p.Controls.Remove($c); $c.Dispose() }
    try { if ($Id -eq 'brief') { Write-BriefTab $p } else { Write-ProgressTab $p $Id } }
    catch { Write-Log "Drawing the $Id tab failed: $($_.Exception.Message)" }
    $p.ResumeLayout()
    $p.Invalidate()
}

function Move-HubPeriod([string]$Id, [int]$By) {
    $script:Hub.Offset[$Id] = [Math]::Min(0, $script:Hub.Offset[$Id] + $By)
    Update-HubTab $Id -Load
}

# a theme change or a new next step: draw the window again, same tab and periods
function Reset-Hub {
    if (-not (Test-HubOpen)) { return }
    $tab = $script:Hub.Tab; $off = $script:Hub.Offset; $loc = $script:Hub.Form.Location
    $flt = $script:BriefFilter   # 1.6.0: closing resets the filter; a redraw keeps it
    $script:Hub.Form.Close()
    $script:BriefFilter = $flt
    New-HubForm
    $script:Hub.Offset = $off; $script:Hub.Form.StartPosition = 'Manual'; $script:Hub.Form.Location = $loc
    Select-HubTab $tab
    $script:Hub.Form.Show()
}

# function New-HubFooter($p, [string]$status, [scriptblock]$OnRefresh, [int]$y, [int]$StatusW = 0) {   # before 2026-12-23
#     $W = $p.Width
# 2026-12-23: -Width, for a tab that leaves room for its up-down scrollbar
function New-HubFooter($p, [string]$status, [scriptblock]$OnRefresh, [int]$y, [int]$StatusW = 0, [int]$Width = 0) {
    $W = if ($Width) { $Width } else { $p.Width }
    $line = New-Object Windows.Forms.Label; $line.BackColor = $script:P.Sep; $line.SetBounds(0, $y, $W, 1)
    if (-not $StatusW) { $StatusW = $W - 160 }
    $st = New-CardLabel $status (Get-UiFont Text 8.5) ($script:P.Muted); $st.SetBounds(20, $y + 10, $StatusW, 32)
    $ref = New-PillButton 'Refresh' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 20 - 96) ($y + 10) 96 30
    $ref.Tag.OnRefresh = $OnRefresh
    $ref.add_Click({ & $this.Tag.OnRefresh })
    $p.Controls.AddRange(@($line, $st, $ref))
}

# ---- Daily brief tab: the morning briefing, in the window
function Write-BriefTab($p) {
    $W = $p.Width; $pad = 20
    $rows = $script:BriefingRows
    $busy = Test-BackgroundBusy 'brief'
    $hello = if ((Get-Date).Hour -lt 12) { 'Good morning' } elseif ((Get-Date).Hour -lt 17) { 'Good afternoon' } else { 'Good evening' }
    $title = New-CardLabel "$hello $Dot your open tickets for $((Get-Date).ToString('dddd, MMMM d'))" (Get-UiFont Semibold 12) ($script:P.Text)
    $title.SetBounds($pad, 14, $W - 2 * $pad, 26)
    $p.Controls.Add($title)
    $y = 46
    $footY = $p.Height - 52
    if ($null -eq $rows) {
        $msg = if ($busy) { 'Loading your open tickets from Jira...' } elseif ($script:BriefError) { "Couldn't load your tickets: $($script:BriefError)" } else { 'Not loaded yet.' }
        $l = New-CardLabel $msg (Get-UiFont Text 10) ($script:P.Muted); $l.SetBounds($pad, $y + 10, $W - 2 * $pad, 44); $p.Controls.Add($l)
    }
    else {
        # 1.6.0 (2027-01-01): the counts are filter chips; a click shows only those tickets, "Show all" brings the rest
        # back. Before, the first summary line gave the counts as text and the list always held every ticket.
        $groups = Get-BriefingGroups $rows
        $flt = [string]$script:BriefFilter
        if (-not $groups.Contains($flt) -or -not $groups[$flt].Rows.Count) { $flt = 'all' }
        $chipTip = New-Object Windows.Forms.ToolTip; $chipTip.ShowAlways = $true; $chipTip.InitialDelay = 400
        $red = if ($script:ThemeApplied -eq 'dark') { [Drawing.Color]::FromArgb(255, 105, 97) } else { [Drawing.Color]::FromArgb(196, 36, 36) }
        $chipFont = Get-UiFont Semibold 9
        $cx = $pad
        foreach ($id in $groups.Keys) {
            $gr = $groups[$id]; $cnt = $gr.Rows.Count
            $text = "$($gr.Label)  $cnt"
            $cw = [Windows.Forms.TextRenderer]::MeasureText($text, $chipFont).Width + 24
            if ($id -eq $flt) { $back = $script:P.Accent; $fore = [Drawing.Color]::White; $tt = "$($gr.Tip) (showing)" }
            elseif (-not $cnt) { $back = $script:P.Pill; $fore = $script:P.Muted; $tt = "$($gr.Tip): none" }
            else { $back = $script:P.Pill; $fore = $(if ($id -eq 'overdue') { $red } else { $script:P.ButtonText }); $tt = "$($gr.Tip). Click to show only these." }
            $chip = New-PillButton $text $back $fore $chipFont $cx $y $cw 28
            $chip.Tag.Filter = $id
            if ($id -ne $flt -and $cnt) { $chip.add_Click({ Set-BriefFilter $this.Tag.Filter }) }
            else { $chip.Cursor = 'Default' }
            $chipTip.SetToolTip($chip, $tt)
            $p.Controls.Add($chip)
            $cx += $cw + 8
        }
        $y += 28 + 10
        # the detail lines (which tickets are overdue, due next, quiet) only with All; a filtered list is its own answer   # before 2027-01-01 (after 1.6.1)
        # 2027-01-01 (after 1.6.1), Earl: "Remove them". The lines naming the overdue, due next and waiting tickets said
        # again what the chips above them say (and a click on a chip lists those tickets), so they are gone from this
        # tab. The line about tickets with no activity stays, with All only: no chip covers it. The full-list briefing
        # (New-BriefingForm) has no chips and keeps all of its lines.
        if ($flt -eq 'all') {
            # $sumLines = @(Get-BriefingSummary $rows | Select-Object -Skip 1)   # before 2027-01-01 (after 1.6.1): every line but the counts
            $sumLines = @(Get-BriefingSummary $rows | Where-Object { ([string]$_).StartsWith($BriefQuietLead) })
            $norm = Get-UiFont Text 9.5
            foreach ($sl in $sumLines) {
                $h = Measure-TextHeight $sl $norm ($W - 2 * $pad)
                $l = New-CardLabel $sl $norm $script:P.Sum2
                $l.SetBounds($pad, $y, $W - 2 * $pad, $h); $p.Controls.Add($l); $y += $h + 2
            }
        }
        $y += 8
        $sep = New-Object Windows.Forms.Label; $sep.BackColor = $script:P.Sep; $sep.SetBounds(0, $y, $W, 1); $p.Controls.Add($sep); $y += 1
        # 1.5.0 (2026-12-23): unread Output Messenger messages, as in the morning briefing
        $omp = New-OmBriefPanel $W
        if ($omp) {
            $omp.Panel.Location = New-Object Drawing.Point 0, $y
            $p.Controls.Add($omp.Panel); $y += $omp.Height
            $sepOm = New-Object Windows.Forms.Label; $sepOm.BackColor = $script:P.Sep; $sepOm.SetBounds(0, $y, $W, 1); $p.Controls.Add($sepOm); $y += 1
        }
        $shown = @($groups[$flt].Rows)
        $hidden = @($rows | Where-Object { $_ }).Count - $shown.Count
        $moreH = if ($flt -ne 'all' -and $hidden -gt 0) { 40 } else { 0 }
        $bl = New-BriefingList $shown ($W + 2) ($footY - $y - $moreH)
        $bl.Panel.Location = New-Object Drawing.Point 0, $y
        $p.Controls.Add($bl.Panel)
        $p.Tag = @($bl.Tip, $chipTip)   # keeps the tooltips alive with the tab
        if ($moreH) {
            # the rest of the list is one click away, not gone
            $more = New-CardLabel "Show all $($shown.Count + $hidden) tickets ($hidden more)" (Get-UiFont Semibold 9.5) $script:P.Link
            $more.TextAlign = 'MiddleCenter'; $more.Cursor = 'Hand'; $more.SetBounds(0, $y + $bl.Height, $W, $moreH)
            $more.add_Click({ Set-BriefFilter 'all' })
            $more.add_MouseEnter({ $this.BackColor = $script:P.Hover })
            $more.add_MouseLeave({ $this.BackColor = [Drawing.Color]::Transparent })
            $p.Controls.Add($more)
        }
    }
    $status = if ($busy -and $null -ne $rows) { 'Updating from Jira...' }
    elseif ($script:BriefError) { "Last try failed: $($script:BriefError)" }
    elseif ($script:BriefingAt) { "Updated $($script:BriefingAt.ToString('h:mm tt')) $Dot left bar = priority $Dot label = due date $Dot click a ticket to open it" }
    else { '' }
    New-HubFooter $p $status { $script:Hub.Drawn['brief'] = ''; [void](Start-BriefingFetch ''); Update-HubTab 'brief' } $footY ($W - 20 - 96 - 150 - 30)
    # 1.6.0: with a filter chip on, the link opens just those tickets
    $q = $script:S.BriefingJql; $allText = 'Open list in Jira'
    if ($null -ne $rows -and $script:BriefFilter -and $script:BriefFilter -ne 'all') {
        $fr = @((Get-BriefingGroups $rows)[$script:BriefFilter].Rows)
        if ($fr.Count) { $q = 'key in (' + (($fr | ForEach-Object { $_.Key }) -join ', ') + ')'; $allText = 'Open these in Jira' }
    }
    $jql = "https://$($script:S.JiraSite)/issues/?jql=" + [uri]::EscapeDataString($q + ' ORDER BY duedate ASC, priority DESC')
    $all = New-CardLabel $allText (Get-UiFont Semibold 9) $script:P.Link
    $all.TextAlign = 'MiddleRight'; $all.SetBounds($W - 20 - 96 - 150, $footY + 10, 140, 30); $all.Cursor = 'Hand'; $all.Tag = $jql
    $all.add_Click({ Open-Url $this.Tag })
    $p.Controls.Add($all)
}

# ---- My weekly / monthly progress tab
# function Write-ProgressTab($p, [string]$Kind) {   # before 2026-12-23
#     $W = $p.Width; $hub = $script:Hub
# 2026-12-23: on a screen under about 710 px high the tab is taller than the window, so it scrolls up and down. That
# scrollbar takes 17 px of the width; drawn to the full width, the tab then needed a sideways scrollbar too. It is
# now drawn again, narrower by the scrollbar (-Narrow), when it turns out not to fit.
function Write-ProgressTab($p, [string]$Kind, [switch]$Narrow) {
    $W = $p.Width; $hub = $script:Hub
    if ($Narrow) { $W -= [Windows.Forms.SystemInformation]::VerticalScrollBarWidth }
    $r = Get-PeriodRange $Kind $hub.Offset[$Kind]; $key = Get-PeriodKey $r
    $d = if ($script:PeriodCache) { $script:PeriodCache[$key] } else { $null }
    $busy = Test-BackgroundBusy 'period' $key
    $green = if ($script:ThemeApplied -eq 'dark') { [Drawing.Color]::FromArgb(48, 209, 88) } else { [Drawing.Color]::FromArgb(36, 138, 61) }
    $red = if ($script:ThemeApplied -eq 'dark') { [Drawing.Color]::FromArgb(255, 105, 97) } else { [Drawing.Color]::FromArgb(215, 0, 21) }

    # < period >
    $y = 12
    $back = New-PillButton $Prev $script:P.Pill $script:P.ButtonText (Get-UiFont Semibold 12) 20 ($y + 8) 30 30
    $back.Tag.Kind = $Kind; $back.add_Click({ Move-HubPeriod $this.Tag.Kind -1 })
    $lab = New-CardLabel $r.Label (Get-UiFont Semibold 13) ($script:P.Title); $lab.TextAlign = 'MiddleCenter'; $lab.SetBounds(60, $y, $W - 120, 26)
    $dl = New-CardLabel "$($r.Dates) $Dot arrows compare with $($r.PrevDates)" (Get-UiFont Text 9) ($script:P.Muted); $dl.TextAlign = 'MiddleCenter'; $dl.SetBounds(60, $y + 26, $W - 120, 18)
    $p.Controls.AddRange(@($back, $lab, $dl))
    if ($r.Offset -lt 0) {
        $fwd = New-PillButton $Next $script:P.Pill $script:P.ButtonText (Get-UiFont Semibold 12) ($W - 50) ($y + 8) 30 30
        $fwd.Tag.Kind = $Kind; $fwd.add_Click({ Move-HubPeriod $this.Tag.Kind 1 })
        $p.Controls.Add($fwd)
    }
    $y = 60
    $line = New-Object Windows.Forms.Label; $line.BackColor = $script:P.Sep; $line.SetBounds(20, $y, $W - 40, 1); $p.Controls.Add($line)
    $y += 8

    $st = if ($d) { Get-PeriodStats $d 'Cur' } else { $null }
    $pv = if ($d) { Get-PeriodStats $d 'Prev' } else { $null }
    $doc = Get-DocJql
    $rows = @(
        @{ Name = 'Tickets created'; Hint = 'you reported'; Get = { param($s) $s.Created }; Good = 0; Jql = { param($j, $k) "reporter = currentUser() AND created >= $j AND created < $k" } }
        @{ Name = 'Tickets assigned'; Hint = 'to you'; Get = { param($s) $s.Assigned }; Good = 0; Jql = { param($j, $k) "(assignee CHANGED TO currentUser() DURING ($j, $k)) OR (assignee = currentUser() AND created >= $j AND created < $k)" } }
        @{ Name = 'Tickets resolved'; Hint = 'by you'; Get = { param($s) $s.Resolved }; Good = 1; Jql = { param($j, $k) "assignee = currentUser() AND resolved >= $j AND resolved < $k" } }
        @{ Name = 'Documentation created'; Hint = 'tickets you opened + Confluence pages'; Get = { param($s) $s.DocsCreated }; Good = 1; Sub = { param($s) "$($s.DocTickets) ticket$(if ($s.DocTickets -ne 1) { 's' }) $Dot $(if ($s.PagesError) { 'pages n/a' } else { "$($s.Pages) page$(if ($s.Pages -ne 1) { 's' })" })" }; Jql = { param($j, $k) "reporter = currentUser() AND ($doc) AND created >= $j AND created < $k" } }
        @{ Name = 'Documentation completed'; Hint = 'documentation tickets resolved'; Get = { param($s) $s.DocsDone }; Good = 1; Jql = { param($j, $k) "assignee = currentUser() AND ($doc) AND resolved >= $j AND resolved < $k" } }
        @{ Name = 'On time'; Hint = 'resolved by the due date'; Get = { param($s) $s.OnTimePct }; Fmt = { param($v) "$v%" }; Good = 1; Sub = { param($s) if ($s.OnTimeOf) { "$($s.OnTime) of $($s.OnTimeOf) with a due date" } else { 'no due dates' } } }
        @{ Name = 'Avg. days to resolve'; Hint = 'created to resolved'; Get = { param($s) $s.AvgDays }; Good = -1 }
        @{ Name = 'Focus time'; Hint = 'Focus mode sessions'; Get = { param($s) $s.FocusMinutes }; Fmt = { param($v) Format-Minutes $v }; Good = 1; Sub = { param($s) "$($s.FocusSessions) session$(if ($s.FocusSessions -ne 1) { 's' })" } }
    )
    $vx = 290; $cx = 400
    foreach ($row in $rows) {
        $nl = New-CardLabel $row.Name (Get-UiFont Semibold 10) ($script:P.Text); $nl.SetBounds(20, $y + 3, 260, 20)
        $hl = New-CardLabel $row.Hint (Get-UiFont Text 8.5) ($script:P.Muted); $hl.SetBounds(20, $y + 23, 260, 16)
        $p.Controls.AddRange(@($nl, $hl))
        $v = if ($st) { & $row.Get $st } else { $null }
        $txt = if (-not $st) { '...' } elseif ($null -eq $v) { $EnDash } elseif ($row.Fmt) { & $row.Fmt $v } else { "$v" }
        $vl = New-CardLabel $txt (Get-UiFont Semibold 16) ($script:P.Title); $vl.SetBounds($vx, $y - 1, 105, 30)
        $p.Controls.Add($vl)
        if ($st -and $row.Jql) {
            $q = & $row.Jql (Format-JqlTime $st.Start) (Format-JqlTime $st.End)
            $vl.Cursor = 'Hand'; $vl.Tag = "https://$($script:S.JiraSite)/issues/?jql=" + [uri]::EscapeDataString($q)
            $vl.add_Click({ Open-Url $this.Tag })
        }
        # the change from the period before, with what it was; green or red where up or down is good or bad
        $pvv = if ($pv) { & $row.Get $pv } else { $null }
        $dText = ''; $dColor = $script:P.Muted
        if ($st -and $null -ne $v -and $null -ne $pvv) {
            $was = if ($row.Fmt) { & $row.Fmt $pvv } else { "$pvv" }
            $dlt = [double]$v - [double]$pvv
            if ($dlt -eq 0) { $dText = "same as before ($was)" }
            else {
                $mag = switch ($row.Name) { 'Focus time' { Format-Minutes ([Math]::Abs($dlt)) } 'On time' { "$([Math]::Abs($dlt)) pts" } default { "$([Math]::Abs([Math]::Round($dlt, 1)))" } }
                $dText = "$(if ($dlt -gt 0) { $Up } else { $Down }) $mag from $was"
                if ($row.Good -ne 0) { $dColor = if ([Math]::Sign($dlt) -eq $row.Good) { $green } else { $red } }
            }
        }
        $cl = New-CardLabel $dText (Get-UiFont Text 9) $dColor; $cl.SetBounds($cx, $y + 5, $W - $cx - 20, 18); $p.Controls.Add($cl)
        $sub = if ($st -and $row.Sub) { & $row.Sub $st } else { '' }
        if ($sub) { $sl = New-CardLabel $sub (Get-UiFont Text 8.5) ($script:P.Muted); $sl.SetBounds($cx, $y + 23, $W - $cx - 20, 16); $p.Controls.Add($sl) }
        $y += 46
    }

    # resolved each day, and right now
    $line2 = New-Object Windows.Forms.Label; $line2.BackColor = $script:P.Sep; $line2.SetBounds(20, $y + 2, $W - 40, 1); $p.Controls.Add($line2)
    $y += 14
    $ch = New-CardLabel 'Resolved each day' (Get-UiFont Semibold 10) ($script:P.Title); $ch.SetBounds(20, $y, 300, 20); $p.Controls.Add($ch)
    $rn = New-CardLabel 'Right now' (Get-UiFont Semibold 10) ($script:P.Title); $rn.SetBounds(380, $y, 200, 20); $p.Controls.Add($rn)
    $y += 26
    $nDays = if ($Kind -eq 'week') { 7 } else { [DateTime]::DaysInMonth($r.Start.Year, $r.Start.Month) }
    $chart = New-Object Windows.Forms.Panel; $chart.SetBounds(20, $y, 340, 100); $chart.BackColor = $script:P.Back
    $chart.Tag = @{ Stats = $st; Start = $r.Start; Days = $nDays; Accent = $script:P.Accent; Muted = $script:P.Muted; Faint = $script:P.Sep; Text = $script:P.Text }
    $chart.add_Paint({ param($sender, $evt)
            $t = $sender.Tag; $g = $evt.Graphics; $g.SmoothingMode = 'AntiAlias'
            $font = Get-UiFont Text 8; $n = $t.Days; $base = 76
            $slot = [Math]::Floor(($sender.Width - 8) / $n); $bw = [Math]::Max(4, [int]($slot * $(if ($n -le 7) { 0.62 } else { 0.72 })))
            $vals = @(for ($i = 0; $i -lt $n; $i++) { if ($t.Stats) { [int]$t.Stats.ByDay[$t.Start.AddDays($i)] } else { 0 } })
            $max = [Math]::Max(1, ($vals | Measure-Object -Maximum).Maximum)
            for ($i = 0; $i -lt $n; $i++) {
                $x = 4 + $i * $slot + [int](($slot - $bw) / 2); $h = [int](54 * $vals[$i] / $max)
                if ($vals[$i] -gt 0) {
                    $hh = [Math]::Max(6, $h); $path = Get-RoundPath $bw $hh ([Math]::Min(3, [int]($bw / 2)))
                    $mx = New-Object Drawing.Drawing2D.Matrix; $mx.Translate($x, $base - $hh); $path.Transform($mx)
                    $g.FillPath((New-Object Drawing.SolidBrush $t.Accent), $path)
                    if ($n -le 7 -or $vals[$i] -eq $max) { [Windows.Forms.TextRenderer]::DrawText($g, "$($vals[$i])", $font, (New-Object Drawing.Rectangle ($x - 8), ($base - $hh - 16), ($bw + 16), 14), $t.Text, [Windows.Forms.TextFormatFlags]'HorizontalCenter') }
                }
                $day = $t.Start.AddDays($i)
                $lbl = if ($n -le 7) { $day.ToString('ddd').Substring(0, 2) } elseif ($day.Day -eq 1 -or $day.Day % 5 -eq 0) { "$($day.Day)" } else { '' }
                if ($lbl) { [Windows.Forms.TextRenderer]::DrawText($g, $lbl, $font, (New-Object Drawing.Rectangle ($x - 10), ($base + 4), ($bw + 20), 16), $t.Muted, [Windows.Forms.TextFormatFlags]'HorizontalCenter') }
            }
            $g.DrawLine((New-Object Drawing.Pen $t.Faint), 0, $base, $sender.Width, $base) })
    $p.Controls.Add($chart)

    $rx = 380; $o = $script:OpenCache
    if ($o) {
        $ol = New-CardLabel "$($o.Count) open" (Get-UiFont Semibold 16) ($script:P.Title); $ol.SetBounds($rx, $y - 4, 110, 30)
        $ol.Cursor = 'Hand'; $ol.Tag = "https://$($script:S.JiraSite)/issues/?jql=" + [uri]::EscapeDataString('assignee = currentUser() AND statusCategory != Done ORDER BY duedate ASC')
        $ol.add_Click({ Open-Url $this.Tag })
        $od = New-CardLabel $(if ($o.Overdue) { "$($o.Overdue) overdue" } else { 'none overdue' }) (Get-UiFont Text 9) $(if ($o.Overdue) { $red } else { $green }); $od.SetBounds($rx + 112, $y + 4, 150, 18)
        $p.Controls.AddRange(@($ol, $od))
        $oy = $y + 30
        $old = New-CardLabel 'Oldest open:' (Get-UiFont Text 8.5) ($script:P.Muted); $old.SetBounds($rx, $oy, 200, 16); $p.Controls.Add($old); $oy += 17
        foreach ($i in @($o.Oldest)) {
            $t = Get-FitText "$($i.Key) $Dot $($i.Summary)" (Get-UiFont Text 9) ($W - $rx - 20 - 66)
            $il = New-CardLabel $t (Get-UiFont Text 9) ($script:P.Link); $il.SetBounds($rx, $oy, $W - $rx - 20 - 62, 17); $il.Cursor = 'Hand'
            $il.Tag = "https://$($script:S.JiraSite)/browse/$($i.Key)"; $il.add_Click({ Open-Url $this.Tag })
            $al = New-CardLabel "$($i.Days) days" (Get-UiFont Text 8.5) ($script:P.Muted); $al.TextAlign = 'MiddleRight'; $al.SetBounds($W - 20 - 60, $oy, 60, 17)
            $p.Controls.AddRange(@($il, $al)); $oy += 18
        }
    }
    else { $ol = New-CardLabel '...' (Get-UiFont Semibold 16) ($script:P.Title); $ol.SetBounds($rx, $y - 4, 110, 30); $p.Controls.Add($ol) }
    $y += 108

    $err = $script:PeriodErrors[$key]
    $status = if ($busy -and $d) { 'Updating from Jira and Confluence...' }
    elseif ($busy) { 'Loading from Jira and Confluence...' }
    elseif ($err) { "Couldn't load: $err" }
    elseif ($d) {
        $when = ConvertFrom-IsoTime $d.At
        $whenText = if ($when.Date -eq (Get-Date).Date) { $when.ToString('h:mm tt') } else { $when.ToString('MMM d, h:mm tt') }
        $kept = if ($d.Closed) { ' (a past period: kept until you Refresh)' } else { '' }
        "Updated $whenText$kept $Dot click a number to see those tickets in Jira"
    }
    else { '' }
    # 2026-12-23: the footer ends 42 px under $y; when that is past the bottom of the tab, an up-down scrollbar is coming
    if (-not $Narrow -and ($y + 42) -gt $p.Height) {
        foreach ($c in @($p.Controls)) { $p.Controls.Remove($c); $c.Dispose() }
        Write-ProgressTab $p $Kind -Narrow
        return
    }
    $p.AutoScroll = $true
    # New-HubFooter $p $status { $id = $script:Hub.Tab; Update-HubTab $id -Force } ([Math]::Max($y, $p.Height - 52))   # before 2026-12-23
    New-HubFooter $p $status { $id = $script:Hub.Tab; Update-HubTab $id -Force } ([Math]::Max($y, $p.Height - 52)) -Width $W
}


# ---------------------------------------------------------------- windows
# function Open-Url([string]$u) { if ($u) { Start-Process $u } }   # before 2026-12-17
function Open-Url([string]$u) {
    # 2026-12-17: with no Jira site set yet, links come out as https:/// ; say what to do instead
    # if ($u -match '^https?:///') { [Windows.Forms.MessageBox]::Show("Your Jira site isn't set up yet.`n`nRun Set-JiraToken.ps1 in the app folder once.", $AppName) | Out-Null; return }   # before 2026-12-17
    if ($u -match '^https?:///') { Show-SignInWindow "Your Jira site isn't set up yet."; return }
    if ($u) { Start-Process $u }
}


# 2026-12-22 (1.4.1): brings an open window to the front, also when it is minimized or behind others.
# Returns $false when it isn't open, so the caller makes it.
function Show-OpenWindow($f) {
    if (-not $f -or $f.IsDisposed) { return $false }
    if ($f.WindowState -eq 'Minimized') { $f.WindowState = 'Normal' }
    if (-not $f.Visible) { $f.Show() }
    $f.BringToFront(); $f.Activate()
    $true
}

function New-ListForm([string]$Title, [string[]]$Columns) {
    $f  = New-Object Windows.Forms.Form
    # $f.Text = $Title; $f.Width = 1000; $f.Height = 520; $f.StartPosition = 'CenterScreen'; $f.Icon = $script:AppIcon   # before 1.6.0
    # 1.6.0 (2027-01-01): opens at the right of the screen (the width is set after this, so it is placed when it loads)
    $f.Text = $Title; $f.Width = 1000; $f.Height = 520; $f.StartPosition = 'Manual'; $f.Icon = $script:AppIcon
    $f.add_Load({
            $wa = Get-CursorWorkArea
            $this.Width = [Math]::Min($this.Width, $wa.Width - 28); $this.Height = [Math]::Min($this.Height, $wa.Height - 28)
            $this.Location = New-Object Drawing.Point ($wa.Right - $this.Width - 14), ($wa.Bottom - $this.Height - 14)
        })
    $f.Font = Get-UiFont Text 9
    $lv = New-Object Windows.Forms.ListView
    $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.Dock = 'Fill'; $lv.HideSelection = $false; $lv.MultiSelect = $false
    foreach ($c in $Columns) { $n, $w = $c -split ':'; [void]$lv.Columns.Add($n, [int]$w) }
    $f.Controls.Add($lv)
    @{ Form = $f; List = $lv }
}

# fills the list again if there are newer updates than it shows (2026-12-22, was part of Show-RecentWindow)
# 2026-12-23 (after 1.5.1): also when a chat row was cleared or, with OutputMessengerClearViewed on, has been viewed.
# The history file is read again only when it has changed; an open window is looked at after every check.
$script:RecentRows = @(); $script:RecentRowsStamp = -1
function Update-RecentList {
    $lv = $script:RecentList
    if (-not $lv -or $lv.IsDisposed) { return }
    $stamp = if (Test-Path $HistoryPath) { (Get-Item $HistoryPath).LastWriteTimeUtc.Ticks } else { 0 }
    if ($script:RecentRowsStamp -ne $stamp) {
        $all = @(); if ($stamp) { $all = @(Import-Csv -Encoding UTF8 $HistoryPath) }
        [array]::Reverse($all)
        $script:RecentRows = @($all | Select-Object -First 600); $script:RecentRowsStamp = $stamp
    }
    $rows = @($script:RecentRows)
    $out = Test-OmHidden
    $hide = if ($out) { @{} } else { Get-OmHiddenRows $rows }
    $sig = "$stamp|$out|$((@($hide.Keys) | Sort-Object) -join ',')"
    if ($lv.Tag -eq $sig) { return }   # nothing new: keep your place in the list
    $lv.Tag = $sig
    # signed out of Output Messenger, its rows are left out (they are back when you sign in)
    if ($out) { $rows = @($rows | Where-Object { -not ([string]$_.EntryId).StartsWith('om:') }) }
    elseif ($hide.Count) { $rows = @($rows | Where-Object { -not $hide[[string]$_.EntryId] }) }
    $lv.BeginUpdate()
    $lv.Items.Clear()
    foreach ($r in ($rows | Select-Object -First 300)) {
        $it = New-Object Windows.Forms.ListViewItem ([string]$r.Time)
        $oneLine = ([string]$r.Comment) -replace '\s*\r?\n\s*', ' / '
        foreach ($v in @($r.Key, $r.From, $r.What, $oneLine, $r.Changes, $r.Summary)) { [void]$it.SubItems.Add([string]$v) }
        # hover a row to read the whole comment
        $tip = if ($r.Comment) { "$($r.Why)`n`n$($r.Comment)" } else { $r.Why }
        $it.Tag = $r; $it.ToolTipText = $tip
        if (([string]$r.EntryId).StartsWith('om:')) { $it.ForeColor = $OmListColor }   # 1.5.0: Output Messenger rows are purple
        [void]$lv.Items.Add($it)
    }
    $lv.EndUpdate()
}

<# before 2026-12-23 (after 1.5.1): the history file's time alone said whether the list was up to date
function Update-RecentList {
    $lv = $script:RecentList
    if (-not $lv -or $lv.IsDisposed) { return }
    $stamp = if (Test-Path $HistoryPath) { (Get-Item $HistoryPath).LastWriteTimeUtc.Ticks } else { 0 }
    if ($lv.Tag -eq $stamp) { return }   # nothing new: keep your place in the list
    $lv.Tag = $stamp
    $lv.BeginUpdate()
    $lv.Items.Clear()
    if (Test-Path $HistoryPath) {
        $rows = @(Import-Csv -Encoding UTF8 $HistoryPath)
        [array]::Reverse($rows)
        # 2026-12-23: signed out of Output Messenger, its rows are left out (they are back when you sign in)
        if (Test-OmHidden) { $rows = @($rows | Where-Object { -not ([string]$_.EntryId).StartsWith('om:') }) }
        foreach ($r in ($rows | Select-Object -First 300)) {
            $it = New-Object Windows.Forms.ListViewItem ([string]$r.Time)
            $oneLine = ([string]$r.Comment) -replace '\s*\r?\n\s*', ' / '
            foreach ($v in @($r.Key, $r.From, $r.What, $oneLine, $r.Changes, $r.Summary)) { [void]$it.SubItems.Add([string]$v) }
            # hover a row to read the whole comment
            $tip = if ($r.Comment) { "$($r.Why)`n`n$($r.Comment)" } else { $r.Why }
            $it.Tag = $r; $it.ToolTipText = $tip
            if (([string]$r.EntryId).StartsWith('om:')) { $it.ForeColor = $OmListColor }   # 1.5.0: Output Messenger rows are purple
            [void]$lv.Items.Add($it)
        }
    }
    $lv.EndUpdate()
}
#>

# 1.5.0 (2026-12-23): a row opens its ticket in Jira, or Output Messenger for a chat message
function Open-RecentRow($r) {
    if (([string]$r.EntryId).StartsWith('om:')) { Open-OutputMessenger } else { Open-Url $r.Url }
}

function Show-RecentWindow {
    # 2026-12-22: one window only; before, every double-click opened another one
    if ($script:RecentForm -and -not $script:RecentForm.IsDisposed) { Update-RecentList; [void](Show-OpenWindow $script:RecentForm); return }
    $ui = New-ListForm "$AppName - recent updates" @('Time:115', 'Ticket:95', 'From:120', 'What happened:250', 'Comment:380', 'Changes:200', 'Summary:240')
    $ui.Form.Width = 1300
    $lv = $ui.List
    <# before 2026-12-22: the rows were added here; now Update-RecentList does it, so an open window can be filled again
    if (Test-Path $HistoryPath) {
        $rows = @(Import-Csv -Encoding UTF8 $HistoryPath)
        [array]::Reverse($rows)
        foreach ($r in ($rows | Select-Object -First 300)) {
            $it = New-Object Windows.Forms.ListViewItem ([string]$r.Time)
            $oneLine = ([string]$r.Comment) -replace '\s*\r?\n\s*', ' / '
            foreach ($v in @($r.Key, $r.From, $r.What, $oneLine, $r.Changes, $r.Summary)) { [void]$it.SubItems.Add([string]$v) }
            # hover a row to read the whole comment
            $tip = if ($r.Comment) { "$($r.Why)`n`n$($r.Comment)" } else { $r.Why }
            $it.Tag = $r; $it.ToolTipText = $tip
            [void]$lv.Items.Add($it)
        }
    }
    #>
    $lv.ShowItemToolTips = $true
    # $lv.add_DoubleClick({ param($sender, $evt) if ($sender.SelectedItems.Count) { Open-Url $sender.SelectedItems[0].Tag.Url } })   # before 2026-12-23
    $lv.add_DoubleClick({ param($sender, $evt) if ($sender.SelectedItems.Count) { Open-RecentRow $sender.SelectedItems[0].Tag } })
    $script:RecentList = $lv
    $menu = New-Object Windows.Forms.ContextMenuStrip
    # [void]$menu.Items.Add('Open ticket', $null, { $l = $script:RecentList; if ($l.SelectedItems.Count) { Open-Url $l.SelectedItems[0].Tag.Url } })   # before 2026-12-23
    [void]$menu.Items.Add('Open', $null, { $l = $script:RecentList; if ($l.SelectedItems.Count) { Open-RecentRow $l.SelectedItems[0].Tag } })
    $lv.ContextMenuStrip = $menu
    # 2026-12-23 (after 1.5.1): Clear viewed chats, shown when Output Messenger is turned on in Settings. It takes the
    # purple rows you have already viewed in Output Messenger out of this list; the line next to it says what it did.
    if (Test-OmOn) {
        $bar = New-Object Windows.Forms.Panel
        $bar.Dock = 'Bottom'; $bar.Height = 40
        $clear = New-Object Windows.Forms.Button
        $clear.Text = 'Clear viewed chats'; $clear.SetBounds(8, 7, 150, 26)
        $note = New-Object Windows.Forms.Label
        $note.AutoSize = $true; $note.Left = 168; $note.Top = 12; $note.ForeColor = [Drawing.SystemColors]::GrayText
        $note.Text = 'Takes the purple rows you have already viewed in Output Messenger out of this list.'
        $tip = New-Object Windows.Forms.ToolTip
        $tip.SetToolTip($clear, 'Chats you have not viewed yet stay. Nothing is deleted in Output Messenger.')
        $clear.add_Click({ $t = Clear-OmViewedChats; if ($script:RecentNote -and -not $script:RecentNote.IsDisposed) { $script:RecentNote.Text = $t } })
        $bar.Controls.Add($clear); $bar.Controls.Add($note)
        $ui.Form.Controls.Add($bar)   # added after the list, so it takes the bottom edge and the list fills the rest
        $script:RecentNote = $note
        [void]$menu.Items.Add('Clear viewed chats', $null, { $t = Clear-OmViewedChats; if ($script:RecentNote -and -not $script:RecentNote.IsDisposed) { $script:RecentNote.Text = $t } })
    }
    $script:RecentForm = $ui.Form   # 2026-12-22
    Update-RecentList
    $ui.Form.Show(); $ui.Form.Activate()
}

function Update-TicketsList {
    $lv = $script:TicketsList
    if (-not $lv -or $lv.IsDisposed) { return }
    $lv.Items.Clear()
    foreach ($t in ($script:Tickets.Values | Sort-Object Key)) {
        $it = New-Object Windows.Forms.ListViewItem $t.Key
        $why = if ($t.Source -eq 'manual' -and $t.Roles.Count -eq 0) { 'Added by you' } else { Get-RoleText $t }
        foreach ($v in @($why, $t.Status, $t.Summary)) { [void]$it.SubItems.Add([string]$v) }
        $it.Tag = $t.Key
        [void]$lv.Items.Add($it)
    }
    $lv.FindForm().Text = "$AppName - your tickets ($($script:Tickets.Count))"
}

function Show-TicketsWindow {
    # 2026-12-22: one window only, as with Recent updates
    if ($script:TicketsForm -and -not $script:TicketsForm.IsDisposed) { Update-TicketsList; [void](Show-OpenWindow $script:TicketsForm); return }
    $ui = New-ListForm "$AppName - your tickets" @('Ticket:95', 'Why it is yours:190', 'Status:160', 'Summary:500')
    $script:TicketsList = $ui.List
    $script:TicketsForm = $ui.Form   # 2026-12-22
    Update-TicketsList

    $bar = New-Object Windows.Forms.FlowLayoutPanel
    $bar.Dock = 'Bottom'; $bar.Height = 38; $bar.Padding = New-Object Windows.Forms.Padding 4
    $add = New-Object Windows.Forms.Button; $add.Text = 'Add ticket...'; $add.AutoSize = $true
    $rem = New-Object Windows.Forms.Button; $rem.Text = 'Remove'; $rem.AutoSize = $true
    $syn = New-Object Windows.Forms.Button; $syn.Text = 'Sync from Jira'; $syn.AutoSize = $true; $syn.Enabled = (Test-JiraToken)
    $add.add_Click({
        $k = [Microsoft.VisualBasic.Interaction]::InputBox('Ticket key to watch (for example REP-2170):', $AppName, '')
        $k = $k.Trim().ToUpper()
        if ($k -match '^[A-Z][A-Z0-9]+-\d+$') {
            if (-not $script:Tickets[$k]) { $script:Tickets[$k] = [pscustomobject]@{ Key = $k; Roles = @(); Summary = ''; Status = ''; Source = 'manual' } }
            else { $script:Tickets[$k].Source = 'manual' }
            Save-Tickets; Update-TicketsList
        }
        elseif ($k) { [Windows.Forms.MessageBox]::Show("'$k' does not look like a ticket key.", $AppName) | Out-Null }
    })
    $rem.add_Click({
        $lv = $script:TicketsList
        if (-not $lv.SelectedItems.Count) { return }
        $k = $lv.SelectedItems[0].Tag
        if ([Windows.Forms.MessageBox]::Show("Stop watching $k?", $AppName, 'YesNo') -eq 'Yes') { $script:Tickets.Remove($k); Save-Tickets; Update-TicketsList }
    })
    $syn.add_Click({ Update-TicketsFromJira; Update-TicketsList })
    $ui.List.add_DoubleClick({ param($sender, $evt) if ($sender.SelectedItems.Count) { Open-Url "https://$($script:S.JiraSite)/browse/$($sender.SelectedItems[0].Tag)" } })
    $bar.Controls.AddRange(@($add, $rem, $syn))
    $ui.Form.Controls.Add($bar)
    $ui.Form.Show(); $ui.Form.Activate()
}

# ---------------------------------------------------------------- settings window (added 2026-12-17)
# Settings... used to open settings.json in Notepad. This window covers the everyday settings in the cards' look
# (light or dark, 4 px corners). The sign-in (Jira site, email, token) is changed with Set-JiraToken.ps1, which checks
# it with Jira before saving it. "Edit the settings file" still opens the raw file for everything else.
function Test-SettingsOpen { [bool]($script:SettingsForm -and -not $script:SettingsForm.IsDisposed) }

function Format-TimeChoice([string]$hhmm) {
    try { [datetime]::ParseExact($hhmm, 'HH:mm', [Globalization.CultureInfo]::InvariantCulture).ToString('h:mm tt', [Globalization.CultureInfo]::InvariantCulture) } catch { $hhmm }
}

function Set-InputStyle($c) {
    $c.BackColor = if ($script:ThemeApplied -eq 'dark') { [Drawing.Color]::FromArgb(58, 58, 60) } else { [Drawing.Color]::White }
    $c.ForeColor = $script:P.Text
    $c.Font = Get-UiFont Text 9.5
    $c
}

function New-SettingsCheck([string]$Text, [bool]$On, [int]$Width) {
    $c = New-Object Windows.Forms.CheckBox
    $c.Text = $Text; $c.Checked = $On; $c.UseMnemonic = $false; $c.AutoSize = $false; $c.Size = New-Object Drawing.Size $Width, 24
    $c.Font = Get-UiFont Text 9.5; $c.ForeColor = $script:P.Text; $c.BackColor = $script:P.Back
    $c.FlatStyle = 'Flat'; $c.FlatAppearance.BorderColor = $script:P.Muted
    $c
}

function New-SettingsNumber([int]$Min, [int]$Max, $Value, [int]$Width) {
    $n = Set-InputStyle (New-Object Windows.Forms.NumericUpDown)
    $n.Minimum = $Min; $n.Maximum = $Max; $n.BorderStyle = 'FixedSingle'; $n.Width = $Width; $n.TextAlign = 'Right'
    $v = $Min; try { $v = [int]$Value } catch { }
    $n.Value = [Math]::Min($Max, [Math]::Max($Min, $v))
    $n
}

function New-SettingsCombo([string[]]$Items, [int]$Selected, [int]$Width) {
    $c = Set-InputStyle (New-Object Windows.Forms.ComboBox)
    $c.DropDownStyle = 'DropDownList'; $c.FlatStyle = 'Flat'; $c.Width = $Width; $c.MaxDropDownItems = 12
    foreach ($i in $Items) { [void]$c.Items.Add($i) }
    $c.SelectedIndex = [Math]::Max(0, [Math]::Min($Items.Count - 1, $Selected))
    $c
}

function Add-SettingsHeading($f, [string]$Text, [int]$y) {
    $h = New-CardLabel $Text (Get-UiFont Semibold 10.5) ($script:P.Title); $h.SetBounds(24, $y, 300, 22)
    $line = New-Object Windows.Forms.Label; $line.BackColor = $script:P.Sep; $line.SetBounds(24, $y + 25, $f.Width - 48, 1)
    $f.Controls.AddRange(@($h, $line))
    $y + 36
}

# a row: label on the left, the control on the right, an optional gray hint under the control; returns the next row's y
function Add-SettingsRow($f, [string]$Label, $Ctl, [int]$y, [string]$Hint) {
    if ($Label) { $l = New-CardLabel $Label (Get-UiFont Text 9.5) ($script:P.Text); $l.SetBounds(24, $y + 3, 190, 22); $f.Controls.Add($l) }
    $Ctl.Location = New-Object Drawing.Point 224, $y
    $f.Controls.Add($Ctl)
    $next = $y + [Math]::Max(32, $Ctl.Height + 8)
    if ($Hint) { $h = New-CardLabel $Hint (Get-UiFont Text 8.5) ($script:P.Muted); $h.SetBounds(225, $next - 6, $f.Width - 249, 18); $f.Controls.Add($h); $next += 16 }
    $next
}

<# before 2026-12-23: Settings as one tall page. It needed 1,194 px, so on a laptop it scrolled, both ways (see the note under this comment).
function Show-SettingsWindow {
    # if (Test-SettingsOpen) { $script:SettingsForm.Activate(); return }   # before 2026-12-22
    if (Test-SettingsOpen) { [void](Show-OpenWindow $script:SettingsForm); return }
    $script:S = Get-Settings
    $S0 = $script:S
    $W = 560; $cw = $W - 224 - 24
    $f = New-Object Windows.Forms.Form
    $f.FormBorderStyle = 'None'; $f.StartPosition = 'CenterScreen'; $f.ShowInTaskbar = $true; $f.Icon = $script:AppIcon
    $f.Text = "$AppName - settings"; $f.BackColor = $script:P.Back; $f.Width = $W; $f.KeyPreview = $true; $f.Font = Get-UiFont Text 9.5
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $ui = @{}

    # title bar: drag anywhere on it to move the window; the round x closes without saving
    $title = New-CardLabel 'Settings' (Get-UiFont Semibold 13) ($script:P.Title); $title.SetBounds(24, 16, 300, 30)
    $sub = New-CardLabel $AppName (Get-UiFont Text 9) ($script:P.Muted); $sub.SetBounds(25, 44, 300, 18)
    $close = New-CloseCircle { $this.FindForm().Close() }
    $close.SetBounds($W - 34, 12, 20, 20); $close.Visible = $true
    $startDrag = { param($sender, $evt) if ($evt.Button -eq 'Left') { $script:SettingsDrag = @{ Mouse = [Windows.Forms.Cursor]::Position; Form = $sender.FindForm().Location } } }
    $doDrag = { param($sender, $evt)
        if ($evt.Button -eq 'Left' -and $script:SettingsDrag) {
            $p = [Windows.Forms.Cursor]::Position; $d = $script:SettingsDrag
            $sender.FindForm().Location = New-Object Drawing.Point ($d.Form.X + $p.X - $d.Mouse.X), ($d.Form.Y + $p.Y - $d.Mouse.Y)
        } }
    foreach ($c in @($f, $title, $sub)) { $c.add_MouseDown($startDrag); $c.add_MouseMove($doDrag) }
    $f.Controls.AddRange(@($close, $title, $sub))
    $y = 76

    # Jira
    $y = Add-SettingsHeading $f 'Jira' $y
    $who = if (Test-JiraToken) { $n = if ($S0.MyName) { $S0.MyName } else { $S0.JiraEmail }; "$n ($($S0.JiraEmail))`non $($S0.JiraSite)" } else { 'Not set up yet: the app needs your Jira site, email and an API token.' }
    $signed = New-CardLabel $who (Get-UiFont Text 9.5) ($script:P.Text); $signed.Size = New-Object Drawing.Size $cw, 40
    $y = Add-SettingsRow $f 'Signed in as' $signed $y ''
    $signin = New-PillButton $(if (Test-JiraToken) { 'Change sign-in...' } else { 'Set up sign-in...' }) $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 0 0 140 28
    # $signin.add_Click({   # before 2026-12-17 (later the same day): opened Set-JiraToken.ps1 in a PowerShell window
    #         Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $AppDir 'Set-JiraToken.ps1')`""
    #         $this.FindForm().Close() })
    $signin.add_Click({ $this.FindForm().Close(); Show-SignInWindow })
    $y = Add-SettingsRow $f '' $signin $y 'Checks your Jira site, email and API token with Jira'
    $ui.Projects = Set-InputStyle (New-Object Windows.Forms.TextBox); $ui.Projects.BorderStyle = 'FixedSingle'; $ui.Projects.Width = $cw
    $ui.Projects.Text = (@($S0.AlwaysIncludeProjects) -join ', ')
    $y = Add-SettingsRow $f 'Always include projects' $ui.Projects $y 'Project keys, comma-separated, for example HELPDESK'
    $ui.Ignore = Set-InputStyle (New-Object Windows.Forms.TextBox); $ui.Ignore.BorderStyle = 'FixedSingle'; $ui.Ignore.Width = $cw
    $ui.Ignore.Text = (@($S0.IgnoreActors) -join ', ')
    $y = Add-SettingsRow $f 'Ignore updates from' $ui.Ignore $y 'Names, comma-separated, for example Automation for Jira'
    $ui.Mentions = New-SettingsCheck 'Alert when someone @mentions me' ([bool]$S0.IncludeMentionsOnOtherTickets) $cw
    $y = Add-SettingsRow $f '' $ui.Mentions $y 'On tickets you watch, as well as your own'

    # Notifications
    $y = Add-SettingsHeading $f 'Notifications' ($y + 6)
    $ui.Every = New-SettingsNumber 15 600 $S0.CheckEverySeconds 70
    $sec = New-CardLabel 'seconds' (Get-UiFont Text 9.5) ($script:P.Muted); $sec.SetBounds(224 + 78, $y + 3, 100, 22); $f.Controls.Add($sec)
    $y = Add-SettingsRow $f 'Check Jira every' $ui.Every $y ''
    $ui.MaxCards = New-SettingsNumber 1 10 $S0.MaxVisibleCards 70
    $y = Add-SettingsRow $f 'Cards shown at once' $ui.MaxCards $y 'More than this collapse into "+N more"'
    $ui.Opacity = New-Object Windows.Forms.TrackBar
    $ui.Opacity.Minimum = 50; $ui.Opacity.Maximum = 100; $ui.Opacity.TickStyle = 'None'; $ui.Opacity.AutoSize = $false
    $ui.Opacity.Size = New-Object Drawing.Size ($cw - 60), 28; $ui.Opacity.BackColor = $script:P.Back; $ui.Opacity.SmallChange = 5; $ui.Opacity.LargeChange = 5
    $op = 85; try { $op = [int]([double]$S0.CardOpacity * 100) } catch { }
    $ui.Opacity.Value = [Math]::Min(100, [Math]::Max(50, $op))
    $ui.OpacityText = New-CardLabel "$($ui.Opacity.Value)%" (Get-UiFont Text 9.5) ($script:P.Text)
    $ui.OpacityText.TextAlign = 'MiddleRight'; $ui.OpacityText.SetBounds(224 + $cw - 52, $y + 2, 52, 22); $f.Controls.Add($ui.OpacityText)
    # $ui.Opacity.add_ValueChanged({ $this.FindForm().Tag.OpacityText.Text = "$($this.Value)%" })   # before 2026-12-17: took effect on Save only
    # 2026-12-17: the cards change as you drag (a sample card shows if none are open); Cancel puts them back
    $ui.Opacity.add_ValueChanged({ $this.FindForm().Tag.OpacityText.Text = "$($this.Value)%"; Set-CardOpacityPreview $this.Value })
    $y = Add-SettingsRow $f 'Card solidity' $ui.Opacity $y 'Drag to see it on the cards; 100% is solid'
    $ui.Sound = New-SettingsCheck 'Play a sound when a card appears' ([bool]$S0.CardSound) $cw
    $y = Add-SettingsRow $f '' $ui.Sound $y ''

    # Morning briefing
    $y = Add-SettingsHeading $f 'Morning briefing' ($y + 6)
    $ui.Briefing = New-SettingsCheck 'Show a briefing of my open tickets' ([bool]$S0.Briefing) $cw
    $y = Add-SettingsRow $f '' $ui.Briefing $y ''
    $times = New-Object Collections.ArrayList
    for ($m = 0; $m -lt 1440; $m += 30) { [void]$times.Add(('{0:00}:{1:00}' -f [Math]::Floor($m / 60), ($m % 60))) }
    $cur = [string]$S0.BriefingTime
    if ($cur -match '^\d:\d\d$') { $cur = "0$cur" }
    if ($cur -match '^\d\d:\d\d$' -and -not $times.Contains($cur)) { [void]$times.Add($cur); $times.Sort() }
    $ui.Times = @($times)
    $ti = $times.IndexOf($cur); if ($ti -lt 0) { $ti = $times.IndexOf('08:00') }
    $ui.Time = New-SettingsCombo @($ui.Times | ForEach-Object { Format-TimeChoice $_ }) $ti 120
    $y = Add-SettingsRow $f 'Time' $ui.Time $y 'If your PC is off then, it shows the next time the app runs'
    $ui.Weekdays = New-SettingsCheck 'Weekdays only (Monday to Friday)' ([bool]$S0.BriefingWeekdaysOnly) $cw
    $y = Add-SettingsRow $f '' $ui.Weekdays $y ''

    # Output Messenger (1.5.0, 2026-12-23): off until you tick it
    $y = Add-SettingsHeading $f 'Output Messenger' ($y + 6)
    $ui.Om = New-SettingsCheck 'Show my unread Output Messenger messages' ([bool]$S0.OutputMessenger) $cw
    $omHint = if ($script:OmLoaded -and (Get-OmProgramDir)) { 'Shown only while you are signed in to Output Messenger.' } else { 'Output Messenger was not found on this PC.' }
    $y = Add-SettingsRow $f '' $ui.Om $y $omHint

    # Appearance
    $y = Add-SettingsHeading $f 'Appearance' ($y + 6)
    $themeIndex = switch (([string]$S0.Theme).ToLower()) { 'light' { 0 } 'dark' { 1 } default { 2 } }
    $ui.Theme = New-SettingsCombo @('Light', 'Dark', 'Match Windows') $themeIndex 160
    $y = Add-SettingsRow $f 'Theme' $ui.Theme $y ''

    # Start at sign-in (2026-12-21): the Startup-folder shortcut and the Task Scheduler task, on or off together
    $y = Add-SettingsHeading $f 'Windows' ($y + 6)
    $ui.AutostartWas = Test-AutostartOn
    $ui.Autostart = New-SettingsCheck 'Start when I sign in to Windows' $ui.AutostartWas $cw
    $y = Add-SettingsRow $f '' $ui.Autostart $y 'After about 1 minute. Also restarts it if it stops.'

    # Updates (2026-12-17)
    $y = Add-SettingsHeading $f 'Updates' ($y + 6)
    $ui.AutoUpdate = New-SettingsCheck 'Install updates automatically' ([bool]$S0.AutoUpdate) $cw
    $y = Add-SettingsRow $f '' $ui.AutoUpdate $y 'The app restarts by itself to finish; open cards come back'
    $check = New-PillButton 'Check for updates now' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 0 0 170 28
    $check.add_Click({ $this.FindForm().Close(); Invoke-UpdateCheck -Manual })
    $verHint = if (Test-DevCopy) { "Version $AppVersion (development copy, not updated)" } else { "You have version $AppVersion" }
    $y = Add-SettingsRow $f 'Version' $check $y $verHint

    # footer: a line for problems, the raw file for everything else, Cancel and Save
    $ui.Error = New-CardLabel '' (Get-UiFont Text 9) ([Drawing.Color]::FromArgb(255, 69, 58)); $ui.Error.SetBounds(24, $y + 2, $W - 48, 20)
    $y += 28
    $raw = New-CardLabel 'Edit the settings file...' (Get-UiFont Text 9) ($script:P.Link); $raw.Cursor = 'Hand'; $raw.SetBounds(24, $y + 5, 180, 20)
    $raw.add_Click({ Start-Process notepad.exe -ArgumentList "`"$SettingsPath`""; $this.FindForm().Close() })
    $cancel = New-PillButton 'Cancel' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 24 - 96 - 8 - 96) $y 96 30
    $cancel.add_Click({ $this.FindForm().Close() })
    $save = New-PillButton 'Save' $script:P.Accent ([Drawing.Color]::White) (Get-UiFont Semibold 9) ($W - 24 - 96) $y 96 30
    $save.add_Click({ Save-SettingsWindow $this.FindForm() })
    $f.Controls.AddRange(@($ui.Error, $raw, $cancel, $save))
    $f.Height = $y + 30 + 22
    # 2026-12-17: on a short screen (a laptop with scaling), the window fits the screen and scrolls
    # $maxH = [Windows.Forms.Screen]::FromPoint([Windows.Forms.Cursor]::Position).WorkingArea.Height - 40   # before 2026-12-23
    $maxH = (Get-CursorWorkArea).Height - 40
    if ($f.Height -gt $maxH) { $f.AutoScroll = $true; $f.Height = $maxH }

    # Esc closes without saving; Enter saves (except while a list is open)
    $f.add_KeyDown({ param($sender, $evt)
            if ($evt.KeyCode -eq 'Escape') { $sender.Close() }
            elseif ($evt.KeyCode -eq 'Enter' -and -not ($sender.ActiveControl -is [Windows.Forms.ComboBox] -and $sender.ActiveControl.DroppedDown)) { $evt.SuppressKeyPress = $true; Save-SettingsWindow $sender } })
    $f.Tag = $ui
    $f.add_Shown({ $this.ActiveControl = $null })   # open with nothing selected, so no text is highlighted
    $f.add_FormClosed({ Stop-CardOpacityPreview })    # saved or not: the cards go back to the saved solidity
    $f.Region = New-Object Drawing.Region (Get-RoundPath $f.Width $f.Height $CardRadius)
    $script:SettingsForm = $f
    $f.Show(); $f.Activate()
}
#>

# ---- Settings window, with tabs down the left (2026-12-23, Earl's idea)
# Before, every section sat in one tall window (1,194 px). On a laptop that did not fit, so the window scrolled up
# and down, and because that scrollbar took 17 px of the width, the x at the top right no longer fitted and a sideways
# scrollbar came up as well. Now each section is a tab, the window is as tall as its tallest section (about 440 px),
# and Cancel and Save are always in view. The old one-page function is kept in the comment above.
$SettingsTabs = @(
    @{ Id = 'jira'; Text = 'Jira' }
    @{ Id = 'cards'; Text = 'Notifications' }
    @{ Id = 'brief'; Text = 'Morning briefing' }
    @{ Id = 'om'; Text = 'Output Messenger' }
    @{ Id = 'look'; Text = 'Appearance' }
    @{ Id = 'windows'; Text = 'Windows' }
    @{ Id = 'updates'; Text = 'Updates' }
    @{ Id = 'care'; Text = 'Maintenance' }   # 2026-12-24 (after 1.5.3): Clear cache and Clear memory, moved here from the tray menu
    @{ Id = 'about'; Text = 'About' }        # 2026-12-29 (after 1.5.7): version, who made it, where to download it
)

# one tab's page: a panel to the right of the tab names; only the page of the tab in view is shown
function New-SettingsPage($f, [string]$Id, [int]$x, [int]$y, [int]$w) {
    $pg = New-Object Windows.Forms.Panel
    $pg.BackColor = $script:P.Back; $pg.SetBounds($x, $y, $w, 10); $pg.Visible = $false
    $f.Tag.Pages[$Id] = $pg; $f.Controls.Add($pg)
    $pg
}

function Select-SettingsTab($f, [string]$Id) {
    $ui = $f.Tag
    if (-not $ui -or -not $ui.Pages -or -not $ui.Pages.Contains($Id)) { return }
    $ui.Tab = $Id
    foreach ($k in @($ui.Pages.Keys)) {
        $on = $k -eq $Id; $tl = $ui.TabLabels[$k]
        $tl.BackColor = $(if ($on) { $script:P.Pill } else { $script:P.Back })
        $tl.ForeColor = $(if ($on) { $script:P.ButtonText } else { $script:P.Text })
        $tl.Font = $(if ($on) { Get-UiFont Semibold 9.5 } else { Get-UiFont Text 9.5 })
        $ui.Pages[$k].Visible = $on
    }
}

function Show-SettingsWindow {
    if (Test-SettingsOpen) { [void](Show-OpenWindow $script:SettingsForm); return }
    $script:S = Get-Settings
    $S0 = $script:S
    # $W is the width of a page (as the whole window was before); the tab names take $navW to its left
    $navW = 170; $px = $navW + 1; $W = 560; $cw = $W - 224 - 24; $top = 76
    $f = New-Object Windows.Forms.Form
    $f.FormBorderStyle = 'None'; $f.StartPosition = 'CenterScreen'; $f.ShowInTaskbar = $true; $f.Icon = $script:AppIcon
    $f.Text = "$AppName - settings"; $f.BackColor = $script:P.Back; $f.Width = $px + $W; $f.KeyPreview = $true; $f.Font = Get-UiFont Text 9.5
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $ui = @{ Pages = [ordered]@{}; TabLabels = @{}; Tab = '' }
    $f.Tag = $ui

    # title bar: drag anywhere on it to move the window; the round x closes without saving
    $title = New-CardLabel 'Settings' (Get-UiFont Semibold 13) ($script:P.Title); $title.SetBounds(24, 16, 300, 30)
    $sub = New-CardLabel $AppName (Get-UiFont Text 9) ($script:P.Muted); $sub.SetBounds(25, 44, 300, 18)
    $close = New-CloseCircle { $this.FindForm().Close() }
    $close.Visible = $true   # placed below, once the window's width is known
    $startDrag = { param($sender, $evt) if ($evt.Button -eq 'Left') { $script:SettingsDrag = @{ Mouse = [Windows.Forms.Cursor]::Position; Form = $sender.FindForm().Location } } }
    $doDrag = { param($sender, $evt)
        if ($evt.Button -eq 'Left' -and $script:SettingsDrag) {
            $p = [Windows.Forms.Cursor]::Position; $d = $script:SettingsDrag
            $sender.FindForm().Location = New-Object Drawing.Point ($d.Form.X + $p.X - $d.Mouse.X), ($d.Form.Y + $p.Y - $d.Mouse.Y)
        } }
    foreach ($c in @($f, $title, $sub)) { $c.add_MouseDown($startDrag); $c.add_MouseMove($doDrag) }
    $f.Controls.AddRange(@($close, $title, $sub))

    # the tab names, down the left
    $ny = $top
    foreach ($t in $SettingsTabs) {
        $tl = New-CardLabel $t.Text (Get-UiFont Text 9.5) ($script:P.Text)
        $tl.SetBounds(12, $ny, $navW - 24, 30); $tl.TextAlign = 'MiddleLeft'; $tl.Padding = New-Object Windows.Forms.Padding 10, 0, 0, 0
        $tl.Cursor = 'Hand'; $tl.Tag = $t.Id
        $tl.Region = New-Object Drawing.Region (Get-RoundPath $tl.Width $tl.Height $CardRadius)
        $tl.add_Click({ Select-SettingsTab $this.FindForm() $this.Tag })
        $tl.add_MouseEnter({ if ($this.FindForm().Tag.Tab -ne $this.Tag) { $this.BackColor = $script:P.Hover } })
        $tl.add_MouseLeave({ if ($this.FindForm().Tag.Tab -ne $this.Tag) { $this.BackColor = $script:P.Back } })
        $ui.TabLabels[$t.Id] = $tl; $f.Controls.Add($tl); $ny += 34
    }
    $navH = $ny - $top

    # Jira
    $pn = New-SettingsPage $f 'jira' $px $top $W
    $y = Add-SettingsHeading $pn 'Jira' 0
    $who = if (Test-JiraToken) { $n = if ($S0.MyName) { $S0.MyName } else { $S0.JiraEmail }; "$n ($($S0.JiraEmail))`non $($S0.JiraSite)" } else { 'Not set up yet: the app needs your Jira site, email and an API token.' }
    $signed = New-CardLabel $who (Get-UiFont Text 9.5) ($script:P.Text); $signed.Size = New-Object Drawing.Size $cw, 40
    $y = Add-SettingsRow $pn 'Signed in as' $signed $y ''
    $signin = New-PillButton $(if (Test-JiraToken) { 'Change sign-in...' } else { 'Set up sign-in...' }) $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 0 0 140 28
    $signin.add_Click({ $this.FindForm().Close(); Show-SignInWindow })
    $y = Add-SettingsRow $pn '' $signin $y 'Checks your Jira site, email and API token with Jira'
    $ui.Projects = Set-InputStyle (New-Object Windows.Forms.TextBox); $ui.Projects.BorderStyle = 'FixedSingle'; $ui.Projects.Width = $cw
    $ui.Projects.Text = (@($S0.AlwaysIncludeProjects) -join ', ')
    $y = Add-SettingsRow $pn 'Always include projects' $ui.Projects $y 'Project keys, comma-separated, for example HELPDESK'
    $ui.Ignore = Set-InputStyle (New-Object Windows.Forms.TextBox); $ui.Ignore.BorderStyle = 'FixedSingle'; $ui.Ignore.Width = $cw
    $ui.Ignore.Text = (@($S0.IgnoreActors) -join ', ')
    $y = Add-SettingsRow $pn 'Ignore updates from' $ui.Ignore $y 'Names, comma-separated, for example Automation for Jira'
    $ui.Mentions = New-SettingsCheck 'Alert when someone @mentions me' ([bool]$S0.IncludeMentionsOnOtherTickets) $cw
    $y = Add-SettingsRow $pn '' $ui.Mentions $y 'On tickets you watch, as well as your own'
    $pn.Tag = $y

    # Notifications
    $pn = New-SettingsPage $f 'cards' $px $top $W
    $y = Add-SettingsHeading $pn 'Notifications' 0
    $ui.Every = New-SettingsNumber 15 600 $S0.CheckEverySeconds 70
    $sec = New-CardLabel 'seconds' (Get-UiFont Text 9.5) ($script:P.Muted); $sec.SetBounds(224 + 78, $y + 3, 100, 22); $pn.Controls.Add($sec)
    $y = Add-SettingsRow $pn 'Check Jira every' $ui.Every $y ''
    $ui.MaxCards = New-SettingsNumber 1 10 $S0.MaxVisibleCards 70
    $y = Add-SettingsRow $pn 'Cards shown at once' $ui.MaxCards $y 'More than this collapse into "+N more"'
    $ui.Opacity = New-Object Windows.Forms.TrackBar
    $ui.Opacity.Minimum = 50; $ui.Opacity.Maximum = 100; $ui.Opacity.TickStyle = 'None'; $ui.Opacity.AutoSize = $false
    $ui.Opacity.Size = New-Object Drawing.Size ($cw - 60), 28; $ui.Opacity.BackColor = $script:P.Back; $ui.Opacity.SmallChange = 5; $ui.Opacity.LargeChange = 5
    $op = 85; try { $op = [int]([double]$S0.CardOpacity * 100) } catch { }
    $ui.Opacity.Value = [Math]::Min(100, [Math]::Max(50, $op))
    $ui.OpacityText = New-CardLabel "$($ui.Opacity.Value)%" (Get-UiFont Text 9.5) ($script:P.Text)
    $ui.OpacityText.TextAlign = 'MiddleRight'; $ui.OpacityText.SetBounds(224 + $cw - 52, $y + 2, 52, 22); $pn.Controls.Add($ui.OpacityText)
    # the cards change as you drag (a sample card shows if none are open); Cancel puts them back
    $ui.Opacity.add_ValueChanged({ $this.FindForm().Tag.OpacityText.Text = "$($this.Value)%"; Set-CardOpacityPreview $this.Value })
    $y = Add-SettingsRow $pn 'Card solidity' $ui.Opacity $y 'Drag to see it on the cards; 100% is solid'
    $ui.Sound = New-SettingsCheck 'Play a sound when a card appears' ([bool]$S0.CardSound) $cw
    $y = Add-SettingsRow $pn '' $ui.Sound $y ''
    # 2026-12-24 (after 1.5.4): how long the note stays that a click on the tray icon shows
    $ui.NoteSecs = New-SettingsNumber 2 60 (Get-CheckNoteSeconds) 70
    $sec2 = New-CardLabel 'seconds' (Get-UiFont Text 9.5) ($script:P.Muted); $sec2.SetBounds(224 + 78, $y + 3, 100, 22); $pn.Controls.Add($sec2)
    $y = Add-SettingsRow $pn 'Check note stays for' $ui.NoteSecs $y 'The note shown when you click the tray icon'
    $pn.Tag = $y

    # Morning briefing
    $pn = New-SettingsPage $f 'brief' $px $top $W
    $y = Add-SettingsHeading $pn 'Morning briefing' 0
    $ui.Briefing = New-SettingsCheck 'Show a briefing of my open tickets' ([bool]$S0.Briefing) $cw
    $y = Add-SettingsRow $pn '' $ui.Briefing $y ''
    $times = New-Object Collections.ArrayList
    for ($m = 0; $m -lt 1440; $m += 30) { [void]$times.Add(('{0:00}:{1:00}' -f [Math]::Floor($m / 60), ($m % 60))) }
    $cur = [string]$S0.BriefingTime
    if ($cur -match '^\d:\d\d$') { $cur = "0$cur" }
    if ($cur -match '^\d\d:\d\d$' -and -not $times.Contains($cur)) { [void]$times.Add($cur); $times.Sort() }
    $ui.Times = @($times)
    $ti = $times.IndexOf($cur); if ($ti -lt 0) { $ti = $times.IndexOf('08:00') }
    $ui.Time = New-SettingsCombo @($ui.Times | ForEach-Object { Format-TimeChoice $_ }) $ti 120
    $y = Add-SettingsRow $pn 'Time' $ui.Time $y 'If your PC is off then, it shows the next time the app runs'
    $ui.Weekdays = New-SettingsCheck 'Weekdays only (Monday to Friday)' ([bool]$S0.BriefingWeekdaysOnly) $cw
    $y = Add-SettingsRow $pn '' $ui.Weekdays $y ''
    # 2026-12-30 (after 1.5.8): the briefing is a short summary unless this is ticked
    $ui.BriefFull = New-SettingsCheck 'List every ticket in the briefing' ([bool](ConvertTo-SettingFlag $S0.BriefingFull $false)) $cw
    $y = Add-SettingsRow $pn '' $ui.BriefFull $y 'Off: a short summary, with buttons to see more'
    $pn.Tag = $y

    # Output Messenger (1.5.0, 2026-12-23): off until you tick it
    $pn = New-SettingsPage $f 'om' $px $top $W
    $y = Add-SettingsHeading $pn 'Output Messenger' 0
    $ui.Om = New-SettingsCheck 'Show my unread Output Messenger messages' ([bool]$S0.OutputMessenger) $cw
    $omHint = if ($script:OmLoaded -and (Get-OmProgramDir)) { 'Shown only while you are signed in to Output Messenger.' } else { 'Output Messenger was not found on this PC.' }
    $y = Add-SettingsRow $pn '' $ui.Om $y $omHint
    # 2026-12-23 (after 1.5.1): viewed chats leave Recent updates by themselves, or wait for Clear viewed chats
    $ui.OmClear = New-SettingsCheck 'Clear viewed chats from Recent updates' ([bool]$S0.OutputMessengerClearViewed) $cw
    $y = Add-SettingsRow $pn '' $ui.OmClear $y 'Off: they stay until you press Clear viewed chats.'
    # 2026-12-24 (after 1.5.5): a card also for a message you read as it arrived (you were in that chat)
    $ui.OmCardAll = New-SettingsCheck 'Show a card for every message I receive' ([bool]$S0.OutputMessengerCardAll) $cw
    $y = Add-SettingsRow $pn '' $ui.OmCardAll $y 'Also ones you read right away; those stay until closed.'
    $pn.Tag = $y

    # Appearance
    $pn = New-SettingsPage $f 'look' $px $top $W
    $y = Add-SettingsHeading $pn 'Appearance' 0
    $themeIndex = switch (([string]$S0.Theme).ToLower()) { 'light' { 0 } 'dark' { 1 } default { 2 } }
    $ui.Theme = New-SettingsCombo @('Light', 'Dark', 'Match Windows') $themeIndex 160
    $y = Add-SettingsRow $pn 'Theme' $ui.Theme $y ''
    $pn.Tag = $y

    # Start at sign-in (2026-12-21): the Startup-folder shortcut and the Task Scheduler task, on or off together
    $pn = New-SettingsPage $f 'windows' $px $top $W
    $y = Add-SettingsHeading $pn 'Windows' 0
    $ui.AutostartWas = Test-AutostartOn
    $ui.Autostart = New-SettingsCheck 'Start when I sign in to Windows' $ui.AutostartWas $cw
    $y = Add-SettingsRow $pn '' $ui.Autostart $y 'After about 1 minute. Also restarts it if it stops.'
    $pn.Tag = $y

    # Updates (2026-12-17)
    $pn = New-SettingsPage $f 'updates' $px $top $W
    $y = Add-SettingsHeading $pn 'Updates' 0
    $ui.AutoUpdate = New-SettingsCheck 'Install updates automatically' ([bool]$S0.AutoUpdate) $cw
    $y = Add-SettingsRow $pn '' $ui.AutoUpdate $y 'The app restarts by itself to finish; open cards come back'
    $check = New-PillButton 'Check for updates now' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 0 0 170 28
    $check.add_Click({ $this.FindForm().Close(); Invoke-UpdateCheck -Manual })
    $verHint = if (Test-DevCopy) { "Version $AppVersion (development copy, not updated)" } else { "You have version $AppVersion" }
    $y = Add-SettingsRow $pn 'Version' $check $y $verHint
    $pn.Tag = $y

    # Maintenance (2026-12-24, after 1.5.3): Clear cache and Clear memory, moved here from the tray menu. Each works
    # at once (no Save needed) and says what it did next to its button.
    $pn = New-SettingsPage $f 'care' $px $top $W
    $y = Add-SettingsHeading $pn 'Maintenance' 0
    $cc = New-PillButton 'Clear cache' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 0 0 120 28
    $ui.CacheNote = New-CardLabel '' (Get-UiFont Text 9) ($script:P.Muted); $ui.CacheNote.SetBounds(224 + 130, $y + 5, $cw - 130, 20); $pn.Controls.Add($ui.CacheNote)
    $cc.add_Click({ $u = $this.FindForm().Tag; $u.CacheNote.Text = 'Clearing...'; $u.CacheNote.Refresh(); $u.CacheNote.Text = [string]@(Clear-AppCache -Return)[-1] })
    $y = Add-SettingsRow $pn 'Cache' $cc $y 'Loads your tickets and progress again from Jira'
    $cm = New-PillButton 'Clear memory' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 0 0 120 28
    $ui.MemoryNote = New-CardLabel "Using $(Get-AppMemoryMB) MB now" (Get-UiFont Text 9) ($script:P.Muted); $ui.MemoryNote.SetBounds(224 + 130, $y + 5, $cw - 130, 20); $pn.Controls.Add($ui.MemoryNote)
    $cm.add_Click({ $u = $this.FindForm().Tag; $u.MemoryNote.Text = [string]@(Clear-AppMemory -Return)[-1] })
    $y = Add-SettingsRow $pn 'Memory' $cm $y 'Gives memory the app is not using back to Windows'
    $keep = New-CardLabel 'Your settings, sign-in, cards, reminders and Recent updates stay as they are.' (Get-UiFont Text 8.5) ($script:P.Muted)
    $keep.SetBounds(24, $y + 8, $W - 48, 18); $pn.Controls.Add($keep)
    $y += 30
    # 2026-12-24 (after 1.5.6): the first-time setup, again
    $y += 6
    $rs = New-PillButton 'Run setup again' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 0 0 140 28
    $rs.add_Click({ $this.FindForm().Close(); Show-SetupWindow -Again })
    $y = Add-SettingsRow $pn 'Setup' $rs $y 'The first-time questions, step by step'
    $pn.Tag = $y

    # About (2026-12-29, after 1.5.7): the version, who made the app, and the page it can be downloaded from. The link
    # opens in the browser; Copy link puts it on the clipboard, for passing the app on. Nothing here is saved.
    $pn = New-SettingsPage $f 'about' $px $top $W
    $y = Add-SettingsHeading $pn 'About' 0
    $an = New-CardLabel $AppName (Get-UiFont Semibold 13) ($script:P.Title); $an.SetBounds(24, $y, $W - 48, 28); $pn.Controls.Add($an)
    $ad = New-CardLabel 'Shows your Jira updates as they happen.' (Get-UiFont Text 9) ($script:P.Muted); $ad.SetBounds(25, $y + 28, $W - 48, 18); $pn.Controls.Add($ad)
    $y += 60
    $aboutVer = if (Test-DevCopy) { "$AppVersion (development copy)" } else { [string]$AppVersion }
    $av = New-CardLabel $aboutVer (Get-UiFont Text 9.5) ($script:P.Text); $av.SetBounds(0, 0, $cw, 22)
    $y = Add-SettingsRow $pn 'Version' $av $y ''; $av.Top += 3
    $ab = New-CardLabel $AppAuthor (Get-UiFont Semibold 9.5) ($script:P.Text); $ab.SetBounds(0, 0, $cw, 22)
    $y = Add-SettingsRow $pn 'Made by' $ab $y ''; $ab.Top += 3
    $ui.AboutLink = New-CardLabel ($AppHome -replace '^https?://', '') (Get-UiFont Text 9.5) ($script:P.Link); $ui.AboutLink.SetBounds(0, 0, $cw, 22); $ui.AboutLink.Cursor = 'Hand'
    $ui.AboutLink.add_Click({ Open-Url $AppHome })
    $y = Add-SettingsRow $pn 'Download' $ui.AboutLink $y 'The page with the app and how to set it up'; $ui.AboutLink.Top += 3
    $ac = New-PillButton 'Copy link' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) 0 0 110 28
    $ui.AboutNote = New-CardLabel '' (Get-UiFont Text 9) ($script:P.Muted); $ui.AboutNote.SetBounds(224 + 120, $y + 11, $cw - 120, 20); $pn.Controls.Add($ui.AboutNote)
    $ac.add_Click({
            $u = $this.FindForm().Tag
            try { Set-ClipboardText $AppHome; $u.AboutNote.Text = 'Copied. Paste it to share the app.' }
            catch { $u.AboutNote.Text = 'Could not copy it.'; Write-Log "Could not copy the download link: $($_.Exception.Message)" }
        })
    $y = Add-SettingsRow $pn '' $ac ($y + 6) ''
    $pn.Tag = $y

    # every page is as tall as the tallest one (or the tab names), so the window keeps its size from tab to tab
    $foot = 32 + 30 + 20
    $pageH = [Math]::Max($navH, [int](($ui.Pages.Values | ForEach-Object { [int]$_.Tag } | Measure-Object -Maximum).Maximum)) + 8
    # a screen too short even for that: the pages scroll up and down, and the window is wider by the scrollbar, so the
    # scrollbar never covers anything and no sideways scrollbar comes up
    $maxH = (Get-CursorWorkArea).Height - 40
    $sb = 0
    if ($top + $pageH + $foot -gt $maxH) {
        $pageH = [Math]::Max(120, $maxH - $top - $foot)
        $sb = [Windows.Forms.SystemInformation]::VerticalScrollBarWidth
    }
    foreach ($pg in $ui.Pages.Values) { $pg.Size = New-Object Drawing.Size ($W + $sb), $pageH; if ($sb) { $pg.AutoScroll = $true } }
    $f.Width = $px + $W + $sb
    $close.SetBounds($f.Width - 34, 12, 20, 20)
    $navLine = New-Object Windows.Forms.Label; $navLine.BackColor = $script:P.Sep; $navLine.SetBounds($navW, $top, 1, $pageH)
    $y = $top + $pageH
    $footLine = New-Object Windows.Forms.Label; $footLine.BackColor = $script:P.Sep; $footLine.SetBounds(1, $y, $f.Width - 2, 1)

    # footer, always in view: a line for problems, the raw file for everything else, Cancel and Save
    $ui.Error = New-CardLabel '' (Get-UiFont Text 9) ([Drawing.Color]::FromArgb(255, 69, 58)); $ui.Error.SetBounds($px + 24, $y + 7, $W - 48, 20)
    $y += 32
    $raw = New-CardLabel 'Edit the settings file...' (Get-UiFont Text 9) ($script:P.Link); $raw.Cursor = 'Hand'; $raw.SetBounds(24, $y + 5, 150, 20)
    $raw.add_Click({ Start-Process notepad.exe -ArgumentList "`"$SettingsPath`""; $this.FindForm().Close() })
    $cancel = New-PillButton 'Cancel' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($f.Width - 24 - 96 - 8 - 96) $y 96 30
    $cancel.add_Click({ $this.FindForm().Close() })
    $save = New-PillButton 'Save' $script:P.Accent ([Drawing.Color]::White) (Get-UiFont Semibold 9) ($f.Width - 24 - 96) $y 96 30
    $save.add_Click({ Save-SettingsWindow $this.FindForm() })
    $f.Controls.AddRange(@($navLine, $footLine, $ui.Error, $raw, $cancel, $save))
    $f.Height = $y + 30 + 20
    Select-SettingsTab $f $SettingsTabs[0].Id

    # Esc closes without saving; Enter saves (except while a list is open); Ctrl+Tab goes to the next tab
    $f.add_KeyDown({ param($sender, $evt)
            if ($evt.KeyCode -eq 'Escape') { $sender.Close() }
            elseif ($evt.Control -and $evt.KeyCode -eq 'Tab') {
                $ids = @($sender.Tag.Pages.Keys); $i = [array]::IndexOf($ids, [string]$sender.Tag.Tab)
                Select-SettingsTab $sender $ids[($i + $(if ($evt.Shift) { $ids.Count - 1 } else { 1 })) % $ids.Count]; $evt.SuppressKeyPress = $true
            }
            elseif ($evt.KeyCode -eq 'Enter' -and -not ($sender.ActiveControl -is [Windows.Forms.ComboBox] -and $sender.ActiveControl.DroppedDown)) { $evt.SuppressKeyPress = $true; Save-SettingsWindow $sender } })
    $f.add_Shown({ $this.ActiveControl = $null })   # open with nothing selected, so no text is highlighted
    $f.add_FormClosed({ Stop-CardOpacityPreview })    # saved or not: the cards go back to the saved solidity
    $f.Region = New-Object Drawing.Region (Get-RoundPath $f.Width $f.Height $CardRadius)
    $script:SettingsForm = $f
    $f.Show(); $f.Activate()
}

# live card solidity while the slider moves (2026-12-17). With no cards open, a sample card shows so there is
# something to look at; it goes away when Settings closes.
function Set-CardOpacityPreview([int]$Percent) {
    if (-not $script:IsMainApp -or -not $script:CardsAvailable -or -not $script:CardMap) { return }
    $open = @($script:CardMap.Values | Where-Object { $_.Form -and -not $_.Form.IsDisposed -and $_.Form.Visible })
    if (-not $open.Count -and -not $script:OpacityPreviewKey) {
        $script:OpacityPreviewKey = 'PREVIEW'
        Add-Cards @([pscustomobject]@{
                Time = Get-Date; Key = 'PREVIEW'; Actor = $AppName; What = 'Preview of the card solidity'
                Changes = @(); Comments = @([pscustomobject]@{ Author = $AppName; Internal = $false; Text = "Drag the Card solidity slider in Settings to see this card change.`nIt goes away when Settings closes." })
                Summary = 'Sample card'; Reason = 'Preview'; Subject = ''; EntryId = ''; Url = ''
            }) -Quiet
    }
    foreach ($c in @($script:CardMap.Values)) { if ($c.Form -and -not $c.Form.IsDisposed) { $c.Form.Opacity = [Math]::Min(1.0, [Math]::Max(0.5, $Percent / 100.0)) } }
}

function Stop-CardOpacityPreview {
    if (-not $script:IsMainApp -or -not $script:CardMap) { return }
    if ($script:OpacityPreviewKey) { Remove-Card $script:OpacityPreviewKey; $script:OpacityPreviewKey = $null }
    $o = 0.85; try { $o = [double]$script:S.CardOpacity } catch { }
    foreach ($c in @($script:CardMap.Values)) { if ($c.Form -and -not $c.Form.IsDisposed) { $c.Form.Opacity = [Math]::Min(1.0, [Math]::Max(0.5, $o)) } }
}

# ---------------------------------------------------------------- start at sign-in (added 2026-12-21)
# On = this copy's Startup-folder shortcut or its Task Scheduler task exists. Install-Autostart.ps1 (next to the app)
# makes both, or removes both with -Remove, so Settings and the script always agree.
function Test-AutostartOn {
    $me = Join-Path $AppDir 'JiraTicketWatch.ps1'
    $lnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'Jira Ticket Watch.lnk'
    try { if ((Test-Path $lnk) -and ((New-Object -ComObject WScript.Shell).CreateShortcut($lnk).Arguments -like "*$me*")) { return $true } } catch { }
    $t = Get-ScheduledTask -TaskName 'Jira Ticket Watch' -ErrorAction SilentlyContinue
    [bool]($t -and @($t.Actions | Where-Object { $_.Arguments -like "*$me*" }).Count)
}

# turns it on or off; returns what went wrong, or nothing
function Set-Autostart([bool]$On) {
    $installer = Join-Path $AppDir 'Install-Autostart.ps1'
    if (-not (Test-Path $installer)) { return "Install-Autostart.ps1 is missing from $AppDir" }
    try {
        $out = if ($On) { & $installer | Out-String } else { & $installer -Remove | Out-String }
        Write-Log "Start at sign-in turned $(if ($On) { 'on' } else { 'off' })"
        if ($On -and $out -match 'Could not add the Task Scheduler task') { Write-Log "Sign-in task not added; the Startup shortcut is on: $($out.Trim())" }
        if ((Test-AutostartOn) -ne $On) { return "Windows didn't take the change to start at sign-in" }
    }
    catch { return "Could not change start at sign-in: $($_.Exception.Message)" }
}

function Save-SettingsWindow($f) {
    $ui = $f.Tag
    $projects = @(($ui.Projects.Text -split '[,;\s]+') | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ })
    $bad = @($projects | Where-Object { $_ -notmatch '^[A-Z][A-Z0-9_]+$' })
    # if ($bad.Count) { $ui.Error.Text = "'$($bad[0])' doesn't look like a project key (letters and numbers, like HELPDESK)."; [void]$ui.Projects.Focus(); return }   # before 2026-12-23
    # 2026-12-23: the project box is on the Jira tab, so that tab is shown before the box is pointed at
    if ($bad.Count) { $ui.Error.Text = "'$($bad[0])' doesn't look like a project key (letters and numbers, like HELPDESK)."; Select-SettingsTab $f 'jira'; [void]$ui.Projects.Focus(); return }
    $ignore = @(($ui.Ignore.Text -split '[,;]') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $values = [ordered]@{
        AlwaysIncludeProjects         = $projects
        IgnoreActors                  = $ignore
        IncludeMentionsOnOtherTickets = [bool]$ui.Mentions.Checked
        CheckEverySeconds             = [int]$ui.Every.Value
        MaxVisibleCards               = [int]$ui.MaxCards.Value
        CardOpacity                   = [Math]::Round($ui.Opacity.Value / 100.0, 2)
        CardSound                     = [bool]$ui.Sound.Checked
        Briefing                      = [bool]$ui.Briefing.Checked
        BriefingTime                  = [string]$ui.Times[$ui.Time.SelectedIndex]
        BriefingWeekdaysOnly          = [bool]$ui.Weekdays.Checked
        Theme                         = @('light', 'dark', 'system')[$ui.Theme.SelectedIndex]
        AutoUpdate                    = [bool]$ui.AutoUpdate.Checked
        OutputMessenger               = [bool]$ui.Om.Checked   # 1.5.0
        OutputMessengerClearViewed    = [bool]$ui.OmClear.Checked   # 2026-12-23 (after 1.5.1)
        CheckNoteSeconds              = [int]$ui.NoteSecs.Value     # 2026-12-24 (after 1.5.4)
        OutputMessengerCardAll        = [bool]$ui.OmCardAll.Checked # 2026-12-24 (after 1.5.5)
        BriefingFull                  = [bool]$ui.BriefFull.Checked # 2026-12-30 (after 1.5.8)
    }
    # 2026-12-21: start at sign-in is not in settings.json: it is the shortcut and task themselves
    if ([bool]$ui.Autostart.Checked -ne [bool]$ui.AutostartWas) {
        $problem = Set-Autostart ([bool]$ui.Autostart.Checked)
        if ($problem) { $ui.Error.Text = $problem; return }
        $ui.AutostartWas = [bool]$ui.Autostart.Checked
    }
    try {
        # only the settings on this form change; the rest of the file (sign-in, names, JQL) is kept as it is
        $o = if (Test-Path $SettingsPath) { Get-Content -Raw -Encoding UTF8 $SettingsPath | ConvertFrom-Json } else { New-Object psobject }
        foreach ($k in $values.Keys) { if ($o.PSObject.Properties[$k]) { $o.$k = $values[$k] } else { $o | Add-Member NoteProperty $k $values[$k] } }
        ConvertTo-Json -InputObject $o -Depth 4 | Set-Content -Encoding UTF8 $SettingsPath
    }
    catch { $ui.Error.Text = "Could not save the settings: $($_.Exception.Message)"; return }
    Write-Log 'Settings saved'
    $script:S = Get-Settings
    if ($script:Timer) { $script:Timer.Interval = [Math]::Max(5, [int]$script:S.CheckEverySeconds) * 1000 }
    $f.Close()
    # 1.5.0: Output Messenger just turned on or off takes effect now, not at the next 10-minute look for its log
    $script:OmPathsAt = [datetime]::MinValue
    Invoke-OmCheck
    Update-Theme   # redraws open cards and the briefing with the new theme, solidity and card count
}

# ---------------------------------------------------------------- sign-in window (added 2026-12-17)
# Replaces typing the site, email and token into a PowerShell window (Set-JiraToken.ps1, which still works).
# Connect checks them with Jira (/myself) before anything is saved; the token is saved encrypted for this Windows
# login only (DPAPI), in %LOCALAPPDATA%\JiraTicketWatch\jira-token.bin, as Set-JiraToken.ps1 does.
function Test-SignInOpen { [bool]($script:SignInForm -and -not $script:SignInForm.IsDisposed) }

# "https://Example.atlassian.net/jira/your-work" or "example" -> "example.atlassian.net"
function ConvertTo-JiraSite([string]$t) {
    $t = ($t.Trim() -replace '^[a-zA-Z]+://', '' -split '[/?#]')[0].Trim().ToLower()
    if ($t -and $t -notmatch '\.') { $t = "$t.atlassian.net" }
    $t
}

# what to say when Jira turns the sign-in down, by HTTP status (0 = Jira could not be reached)
function Get-SignInAdvice([int]$Code, [string]$Site) {
    switch ($Code) {
        401 { "Jira didn't accept this email and token together. Check that:`n- the token was made while signed in to your work Atlassian account`n- the email is the one you use for $Site, not a personal one`n- you clicked Create API token, not ""with scopes""`n- the whole token was pasted" }
        403 { "Jira knows you, but refused access to $Site. Your company may allow tokens only from its network, or your account has no Jira access there. Ask your Atlassian admin." }
        404 { "There's no Jira at $Site. Open Jira in your browser and copy the address up to the first /, for example yourcompany.atlassian.net." }
        0   { "Couldn't reach $Site. Check the internet connection (and VPN, if you use one) and the site address." }
        default { "Jira answered with an error ($Code). Try again in a minute." }
    }
}

function Register-WindowDrag($f, $controls) {
    $start = { param($sender, $evt) if ($evt.Button -eq 'Left') { $script:WindowDrag = @{ Mouse = [Windows.Forms.Cursor]::Position; Form = $sender.FindForm().Location } } }
    $move = { param($sender, $evt)
        if ($evt.Button -eq 'Left' -and $script:WindowDrag) {
            $p = [Windows.Forms.Cursor]::Position; $d = $script:WindowDrag
            $sender.FindForm().Location = New-Object Drawing.Point ($d.Form.X + $p.X - $d.Mouse.X), ($d.Form.Y + $p.Y - $d.Mouse.Y)
        } }
    foreach ($c in @($f) + @($controls)) { $c.add_MouseDown($start); $c.add_MouseMove($move) }
}

# $Reason: one line on why it opened (for example "The briefing needs your Jira sign-in.")
function Show-SignInWindow([string]$Reason) {
    # if (Test-SignInOpen) { $script:SignInForm.Activate(); return }   # before 2026-12-22
    if (Test-SignInOpen) { [void](Show-OpenWindow $script:SignInForm); return }
    if (Test-SettingsOpen) { $script:SettingsForm.Close() }
    $S0 = $script:S
    $W = 480; $cw = $W - 48
    $f = New-Object Windows.Forms.Form
    $f.FormBorderStyle = 'None'; $f.StartPosition = 'CenterScreen'; $f.ShowInTaskbar = $true; $f.Icon = $script:AppIcon
    $f.Text = "$AppName - Jira sign-in"; $f.BackColor = $script:P.Back; $f.Width = $W; $f.KeyPreview = $true; $f.Font = Get-UiFont Text 9.5
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $ui = @{}

    $title = New-CardLabel 'Sign in to Jira' (Get-UiFont Semibold 13) ($script:P.Title); $title.SetBounds(24, 16, 340, 30)
    $subText = if ($Reason) { $Reason } else { "$AppName gets your tickets and updates straight from Jira." }
    $sub = New-CardLabel $subText (Get-UiFont Text 9) ($script:P.Muted); $sub.SetBounds(25, 46, $cw, 34)
    $close = New-CloseCircle { $this.FindForm().Close() }
    $close.SetBounds($W - 34, 12, 20, 20); $close.Visible = $true
    Register-WindowDrag $f @($title, $sub)
    $f.Controls.AddRange(@($close, $title, $sub))
    $y = 88

    # each field: label, box, gray hint underneath
    $fields = @(
        @('Site', 'Jira site', $(if ($S0.JiraSite) { $S0.JiraSite } else { '' }), "As in your browser's address bar, for example yourcompany.atlassian.net"),
        @('Email', 'Work email', [string]$S0.JiraEmail, 'The email you sign in to Jira with'),
        @('Token', 'API token', '', 'Get a token: check the page shows your work account (top right), click Create API token (not "with scopes"), name it Jira Ticket Watch, copy it and paste it here.')
    )
    foreach ($fd in $fields) {
        $l = New-CardLabel $fd[1] (Get-UiFont Semibold 9.5) ($script:P.Text); $l.SetBounds(24, $y, 200, 20)
        $box = Set-InputStyle (New-Object Windows.Forms.TextBox); $box.BorderStyle = 'FixedSingle'; $box.Text = $fd[2]
        $boxW = if ($fd[0] -eq 'Token') { $cw - 118 } else { $cw }
        $box.SetBounds(24, $y + 22, $boxW, 26)
        if ($fd[0] -eq 'Token') { $box.UseSystemPasswordChar = $true }
        $hintH = if ($fd[0] -eq 'Token') { 34 } else { 18 }
        $hint = New-CardLabel $fd[3] (Get-UiFont Text 8.5) ($script:P.Muted); $hint.SetBounds(25, $y + 52, $cw, $hintH)
        $f.Controls.AddRange(@($l, $box, $hint))
        $ui[$fd[0]] = $box
        if ($fd[0] -eq 'Token') {
            $get = New-PillButton 'Get a token' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 24 - 110) ($y + 21) 110 27
            $get.add_Click({ Start-Process 'https://id.atlassian.com/manage-profile/security/api-tokens' })
            $f.Controls.Add($get)
        }
        $y += 52 + $hintH + 12
    }

    # what Jira said, in red (or "Checking..." while it asks)
    $ui.Message = New-CardLabel '' (Get-UiFont Text 9) ([Drawing.Color]::FromArgb(255, 69, 58)); $ui.Message.SetBounds(24, $y, $cw, 104)
    $f.Controls.Add($ui.Message)
    $y += 110
    $note = New-CardLabel 'Your token is saved encrypted, for your Windows login on this PC only.' (Get-UiFont Text 8.5) ($script:P.Muted)
    $note.SetBounds(24, $y + 1, $W - 48 - 216, 32)
    $cancel = New-PillButton 'Cancel' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 24 - 100 - 8 - 96) $y 96 30
    $cancel.add_Click({ $this.FindForm().Close() })
    $ui.Connect = New-PillButton 'Connect' $script:P.Accent ([Drawing.Color]::White) (Get-UiFont Semibold 9) ($W - 24 - 100) $y 100 30
    $ui.Connect.add_Click({ Connect-JiraFromWindow $this.FindForm() })
    $f.Controls.AddRange(@($note, $cancel, $ui.Connect))
    $f.Height = $y + 30 + 22

    $f.add_KeyDown({ param($sender, $evt)
            if ($evt.KeyCode -eq 'Escape') { $sender.Close() }
            elseif ($evt.KeyCode -eq 'Enter') { $evt.SuppressKeyPress = $true; Connect-JiraFromWindow $sender } })
    $f.Tag = $ui
    # start in the first empty box
    $f.add_Shown({ $u = $this.Tag; foreach ($b in @($u.Site, $u.Email, $u.Token)) { if (-not $b.Text) { [void]$b.Focus(); break } } })
    $f.Region = New-Object Drawing.Region (Get-RoundPath $f.Width $f.Height $CardRadius)
    $script:SignInForm = $f
    $f.Show(); $f.Activate()
}

function Connect-JiraFromWindow($f) {
    $ui = $f.Tag
    $site  = ConvertTo-JiraSite $ui.Site.Text
    $email = $ui.Email.Text.Trim()
    $token = $ui.Token.Text.Trim()
    if (-not $site)  { $ui.Message.Text = 'Enter your Jira site, for example yourcompany.atlassian.net.'; [void]$ui.Site.Focus(); return }
    if ($email -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $ui.Message.Text = 'Enter the email you sign in to Jira with.'; [void]$ui.Email.Focus(); return }
    if (-not $token) { $ui.Message.Text = 'Paste your API token. "Get a token" opens the page where you make one.'; [void]$ui.Token.Focus(); return }
    $ui.Site.Text = $site
    $ui.Message.ForeColor = $script:P.Muted; $ui.Message.Text = "Checking with $site..."
    $f.Cursor = 'WaitCursor'; $f.Refresh()
    $auth = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("${email}:$token"))
    $me = $null; $code = -1
    try {
        $me = Invoke-RestMethod -Uri "https://$site/rest/api/3/myself" -Headers @{ Authorization = "Basic $auth"; Accept = 'application/json' } -TimeoutSec 20
    }
    catch {
        $code = 0; if ($_.Exception.Response) { $code = [int]$_.Exception.Response.StatusCode }
    }
    $auth = $null
    $f.Cursor = 'Default'
    if (-not $me -or -not $me.accountId) {
        if ($code -lt 0) { $code = 404 }   # an answer that is not Jira's (a login page, say): treat as a wrong address
        $ui.Message.ForeColor = [Drawing.Color]::FromArgb(255, 69, 58)
        $ui.Message.Text = Get-SignInAdvice $code $site
        Write-Log "Jira sign-in failed for $site (HTTP $code)"
        return
    }
    try {
        # the token, encrypted for this Windows login only; then the site, email and who you are, in your settings
        ConvertTo-SecureString $token -AsPlainText -Force | ConvertFrom-SecureString | Set-Content $TokenPath
        $o = if (Test-Path $SettingsPath) { Get-Content -Raw -Encoding UTF8 $SettingsPath | ConvertFrom-Json } else { New-Object psobject }
        foreach ($pair in @(@('JiraSite', $site), @('JiraEmail', $email), @('MyName', [string]$me.displayName), @('MyAccountId', [string]$me.accountId))) {
            if ($o.PSObject.Properties[$pair[0]]) { $o.($pair[0]) = $pair[1] } else { $o | Add-Member NoteProperty $pair[0] $pair[1] }
        }
        ConvertTo-Json -InputObject $o -Depth 4 | Set-Content -Encoding UTF8 $SettingsPath
    }
    catch { $ui.Message.ForeColor = [Drawing.Color]::FromArgb(255, 69, 58); $ui.Message.Text = "Signed in, but couldn't save it: $($_.Exception.Message)"; return }
    $ui.Token.Text = ''
    Write-Log "Signed in to Jira as $($me.displayName) on $site"
    $script:S = Get-Settings
    $script:SignInPrompted = $false
    # 2026-12-24 (after 1.5.6): in the first-time setup the window goes on to its next step instead of closing, and
    # nothing is checked yet
    if ($ui.Setup) { Set-SetupStep $f 'choices'; return }
    $f.Close()
    if ($script:IsMainApp) {
        $script:LastRefresh = [datetime]::MinValue   # sync your ticket list now
        Invoke-Check
        if ($script:Tray) { $script:Tray.ShowBalloonTip(5000, "Signed in to Jira as $($me.displayName)", "Your tickets are syncing from $site.", 'Info') }
    }
}

# ---------------------------------------------------------------- first-time setup (added 2026-12-24, after 1.5.6)
# Earl: "when installed the first time, can you have a first time setup before starting to use the app".
# On the first start of a new install the app opens this window, and checks nothing (no Jira, no cards, no briefing)
# until it is finished:  1. sign in to Jira   2. a few choices (briefing, sound, mentions, Output Messenger, start at
# sign-in)   3. where to find the app. Closing it early leaves the tray icon, which opens it again at a click.
# Finished = the SetupDone setting. Someone who was signed in before this version is set up already and is not asked.
# setup.started (in the data folder) marks a setup that was begun, so signing in at step 1 and then closing the
# window does not count as finished.
# Settings > Maintenance > Run setup again opens it at any time (-Again); the app keeps watching meanwhile.
$script:SetupPending = $false

function Test-SetupOpen { [bool]($script:SetupForm -and -not $script:SetupForm.IsDisposed) }

# at start: 'done' (nothing to do), 'mark' (signed in before the setup existed: note that they are set up), 'ask'
function Get-SetupState([bool]$Done, [bool]$SignedIn, [bool]$Started) {
    if ($Done) { return 'done' }
    if ($SignedIn -and -not $Started) { return 'mark' }
    'ask'
}

# writes these settings into settings.json and leaves the rest of the file as it is; returns what went wrong, or ''
function Save-SettingValues([hashtable]$Values) {
    try {
        $o = if (Test-Path $SettingsPath) { Get-Content -Raw -Encoding UTF8 $SettingsPath | ConvertFrom-Json } else { New-Object psobject }
        foreach ($k in $Values.Keys) { if ($o.PSObject.Properties[$k]) { $o.$k = $Values[$k] } else { $o | Add-Member NoteProperty $k $Values[$k] } }
        ConvertTo-Json -InputObject $o -Depth 4 | Set-Content -Encoding UTF8 $SettingsPath
        ''
    }
    catch { "Could not save the settings: $($_.Exception.Message)" }
}

# the times the briefing can be set to (every half hour, and the time set now if it is another one)
function Get-BriefingTimeChoices([string]$Current) {
    $times = New-Object Collections.ArrayList
    for ($m = 0; $m -lt 1440; $m += 30) { [void]$times.Add(('{0:00}:{1:00}' -f [Math]::Floor($m / 60), ($m % 60))) }
    if ($Current -match '^\d:\d\d$') { $Current = "0$Current" }
    if ($Current -match '^\d\d:\d\d$' -and -not $times.Contains($Current)) { [void]$times.Add($Current); $times.Sort() }
    $i = $times.IndexOf($Current); if ($i -lt 0) { $i = $times.IndexOf('08:00') }
    @{ Times = @($times); Index = $i }
}

# step 1 shows either who you are signed in as ('summary') or the boxes to sign in with ('fields')
function Set-SetupSignMode($f, [string]$Mode) {
    $ui = $f.Tag; $ui.SignMode = $Mode
    $ui.SignedPanel.Visible = ($Mode -eq 'summary'); $ui.FieldsPanel.Visible = ($Mode -ne 'summary')
    $ui.Message.Text = ''; $ui.Message.ForeColor = [Drawing.Color]::FromArgb(255, 69, 58)
    if ($Mode -eq 'summary') {
        $n = if ($script:S.MyName) { $script:S.MyName } else { $script:S.JiraEmail }
        $ui.SignedText.Text = "$n ($($script:S.JiraEmail))`non $($script:S.JiraSite)"
        $ui.Next.Text = 'Next'; $ui.Note.Text = ''
    }
    else {
        $ui.Keep.Visible = [bool](Test-JiraToken)
        $ui.Next.Text = 'Connect'; $ui.Note.Text = 'Your token is saved encrypted, for your Windows login on this PC only.'
        foreach ($b in @($ui.Site, $ui.Email, $ui.Token)) { if (-not $b.Text) { [void]$b.Focus(); break } }
    }
    $ui.Next.Invalidate()
}

function Set-SetupStep($f, [string]$Step) {
    $ui = $f.Tag; $ui.Step = $Step
    foreach ($k in @($ui.Pages.Keys)) { $ui.Pages[$k].Visible = ($k -eq $Step) }
    $ui.Message.Text = ''; $ui.Problem.Text = ''
    $f.ActiveControl = $null
    switch ($Step) {
        'signin'  { $ui.Sub.Text = "Step 1 of 3 $Dot Sign in to Jira"; $ui.Back.Visible = $false; Set-SetupSignMode $f $(if (Test-JiraToken) { 'summary' } else { 'fields' }) }
        'choices' { $ui.Sub.Text = "Step 2 of 3 $Dot Choose how it works"; $ui.Back.Visible = $true; $ui.Next.Text = 'Finish'; $ui.Note.Text = 'You can change all of these later in Settings.' }
        'done'    { $ui.Sub.Text = "Step 3 of 3 $Dot Ready"; $ui.Back.Visible = $false; $ui.Next.Text = 'Done'; $ui.Note.Text = '' }
    }
    $ui.Next.Invalidate()
}

# the button on the right: Connect or Next, Finish, Done
function Invoke-SetupNext($f) {
    $ui = $f.Tag
    switch ($ui.Step) {
        'signin'  { if ($ui.SignMode -eq 'summary') { Set-SetupStep $f 'choices' } else { Connect-JiraFromWindow $f } }
        'choices' { Complete-Setup $f }
        'done'    { $f.Close() }
    }
}

# Finish: saves the choices, marks the setup finished and starts watching
function Complete-Setup($f) {
    $ui = $f.Tag
    if (-not (Test-JiraToken)) { Set-SetupStep $f 'signin'; return }
    $values = @{
        Briefing                      = [bool]$ui.Briefing.Checked
        BriefingTime                  = [string]$ui.Times[$ui.Time.SelectedIndex]
        CardSound                     = [bool]$ui.Sound.Checked
        IncludeMentionsOnOtherTickets = [bool]$ui.Mentions.Checked
        SetupDone                     = $true
    }
    if ($ui.Om) { $values.OutputMessenger = [bool]$ui.Om.Checked }
    $problem = Save-SettingValues $values
    if ($problem) { $ui.Problem.Text = $problem; return }
    # start at sign-in is the shortcut and task themselves, not a setting. If Windows refuses, the setup still
    # finishes and the last step says so.
    $autoNote = ''
    $want = [bool]$ui.Autostart.Checked
    if ($want -ne [bool](Test-AutostartOn)) {
        $ap = [string](Set-Autostart $want)
        if ($ap) { $autoNote = "$ap. You can try again under Settings > Windows."; Write-Log "Setup: $ap" }
    }
    Remove-Item $SetupMarkPath -Force -ErrorAction SilentlyContinue
    $wasPending = [bool]$script:SetupPending
    $script:SetupPending = $false
    Write-Log $(if ($wasPending) { 'First-time setup finished' } else { 'Setup run again and saved' })
    $script:S = Get-Settings
    Set-SetupStep $f 'done'
    $ui.DoneNote.Text = $autoNote
    $f.Refresh()
    if ($script:IsMainApp) {
        if ($script:Timer) { $script:Timer.Interval = [Math]::Max(5, [int]$script:S.CheckEverySeconds) * 1000 }
        $script:OmPathsAt = [datetime]::MinValue          # Output Messenger just turned on or off counts now
        if ($wasPending) { $script:LastRefresh = [datetime]::MinValue }   # sync your ticket list now
        $f.Cursor = 'WaitCursor'
        try { Invoke-Check } finally { $f.Cursor = 'Default' }
    }
}

function Show-SetupWindow([switch]$Again) {
    if (Test-SetupOpen) { [void](Show-OpenWindow $script:SetupForm); return }
    if (Test-SettingsOpen) { $script:SettingsForm.Close() }
    if (Test-SignInOpen) { $script:SignInForm.Close() }
    $script:S = Get-Settings
    $S0 = $script:S
    if ($script:SetupPending) { try { Set-Content -Path $SetupMarkPath -Value (Get-Date -Format s) -Encoding ASCII } catch { } }
    $W = 520; $cw = $W - 48; $top = 86
    $f = New-Object Windows.Forms.Form
    $f.FormBorderStyle = 'None'; $f.StartPosition = 'CenterScreen'; $f.ShowInTaskbar = $true; $f.Icon = $script:AppIcon
    $f.Text = "$AppName - setup"; $f.BackColor = $script:P.Back; $f.Width = $W; $f.KeyPreview = $true; $f.Font = Get-UiFont Text 9.5
    $f.add_Paint({ param($sender, $evt) Write-CardBorder $sender $evt.Graphics })
    $ui = @{ Setup = $true; Again = [bool]$Again; Pages = [ordered]@{}; Step = ''; SignMode = '' }
    $f.Tag = $ui

    $title = New-CardLabel $(if ($Again) { "Set up $AppName" } else { "Welcome to $AppName" }) (Get-UiFont Semibold 13) ($script:P.Title); $title.SetBounds(24, 16, $cw - 30, 30)
    $ui.Sub = New-CardLabel '' (Get-UiFont Text 9) ($script:P.Muted); $ui.Sub.SetBounds(25, 46, $cw, 18)
    $close = New-CloseCircle { $this.FindForm().Close() }
    $close.SetBounds($W - 34, 12, 20, 20); $close.Visible = $true
    $headLine = New-Object Windows.Forms.Label; $headLine.BackColor = $script:P.Sep; $headLine.SetBounds(24, 74, $cw, 1)
    Register-WindowDrag $f @($title, $ui.Sub)
    $f.Controls.AddRange(@($close, $title, $ui.Sub, $headLine))
    $red = [Drawing.Color]::FromArgb(255, 69, 58)

    # ---- step 1: sign in to Jira
    $pg = New-Object Windows.Forms.Panel; $pg.BackColor = $script:P.Back; $pg.Location = New-Object Drawing.Point 0, $top
    $ui.Pages['signin'] = $pg; $f.Controls.Add($pg)
    # already signed in (the setup run again, or closed after this step the last time)
    $sp = New-Object Windows.Forms.Panel; $sp.BackColor = $script:P.Back; $sp.SetBounds(0, 0, $W, 150); $ui.SignedPanel = $sp
    $sh = New-CardLabel "You're signed in to Jira" (Get-UiFont Semibold 10.5) ($script:P.Title); $sh.SetBounds(24, 6, $cw, 24)
    $ui.SignedText = New-CardLabel '' (Get-UiFont Text 9.5) ($script:P.Text); $ui.SignedText.SetBounds(24, 36, $cw, 40)
    $other = New-CardLabel 'Use a different account' (Get-UiFont Text 9) ($script:P.Link); $other.Cursor = 'Hand'; $other.SetBounds(24, 86, 200, 20)
    $other.add_Click({ Set-SetupSignMode $this.FindForm() 'fields' })
    $sp.Controls.AddRange(@($sh, $ui.SignedText, $other))
    # the same three boxes as the Jira sign-in window, checked with Jira by the same code (Connect-JiraFromWindow)
    $fp = New-Object Windows.Forms.Panel; $fp.BackColor = $script:P.Back; $ui.FieldsPanel = $fp
    $y = 4
    $fields = @(
        @('Site', 'Jira site', [string]$S0.JiraSite, "As in your browser's address bar, for example yourcompany.atlassian.net"),
        @('Email', 'Work email', [string]$S0.JiraEmail, 'The email you sign in to Jira with'),
        @('Token', 'API token', '', 'Get a token: check the page shows your work account (top right), click Create API token (not "with scopes"), name it Jira Ticket Watch, copy it and paste it here.')
    )
    foreach ($fd in $fields) {
        $l = New-CardLabel $fd[1] (Get-UiFont Semibold 9.5) ($script:P.Text); $l.SetBounds(24, $y, 200, 20)
        $box = Set-InputStyle (New-Object Windows.Forms.TextBox); $box.BorderStyle = 'FixedSingle'; $box.Text = $fd[2]
        $boxW = if ($fd[0] -eq 'Token') { $cw - 118 } else { $cw }
        $box.SetBounds(24, $y + 22, $boxW, 26)
        if ($fd[0] -eq 'Token') { $box.UseSystemPasswordChar = $true }
        $hintH = if ($fd[0] -eq 'Token') { 34 } else { 18 }
        $hint = New-CardLabel $fd[3] (Get-UiFont Text 8.5) ($script:P.Muted); $hint.SetBounds(25, $y + 52, $cw, $hintH)
        $fp.Controls.AddRange(@($l, $box, $hint))
        $ui[$fd[0]] = $box
        if ($fd[0] -eq 'Token') {
            $get = New-PillButton 'Get a token' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 24 - 110) ($y + 21) 110 27
            $get.add_Click({ Start-Process 'https://id.atlassian.com/manage-profile/security/api-tokens' })
            $fp.Controls.Add($get)
        }
        $y += 52 + $hintH + 12
    }
    # what Jira said, in red (or "Checking..." while it asks)
    $ui.Message = New-CardLabel '' (Get-UiFont Text 9) $red; $ui.Message.SetBounds(24, $y, $cw, 96)
    $y += 100
    $ui.Keep = New-CardLabel 'Keep the account I am signed in with' (Get-UiFont Text 9) ($script:P.Link); $ui.Keep.Cursor = 'Hand'; $ui.Keep.SetBounds(24, $y, 260, 20)
    $ui.Keep.add_Click({ Set-SetupSignMode $this.FindForm() 'summary' })
    $y += 24
    $fp.Controls.AddRange(@($ui.Message, $ui.Keep))
    $fp.SetBounds(0, 0, $W, $y)
    $pg.Controls.AddRange(@($sp, $fp))
    $pageH = $y

    # ---- step 2: a few choices; everything else has a sensible start and is in Settings
    $pg = New-Object Windows.Forms.Panel; $pg.BackColor = $script:P.Back; $pg.Location = New-Object Drawing.Point 0, $top
    $ui.Pages['choices'] = $pg; $f.Controls.Add($pg)
    $hx = 43   # hints line up with the text of the tick boxes
    $y = 6
    $ui.Briefing = New-SettingsCheck 'Show a morning briefing of my open tickets' ([bool]$S0.Briefing) $cw; $ui.Briefing.Location = New-Object Drawing.Point 24, $y
    $y += 30
    $at = New-CardLabel 'at' (Get-UiFont Text 9.5) ($script:P.Text); $at.SetBounds($hx, $y + 3, 22, 22)
    $tc = Get-BriefingTimeChoices ([string]$S0.BriefingTime)
    $ui.Times = $tc.Times
    $ui.Time = New-SettingsCombo @($ui.Times | ForEach-Object { Format-TimeChoice $_ }) $tc.Index 120; $ui.Time.Location = New-Object Drawing.Point ($hx + 26), $y
    $days = New-CardLabel $(if ($S0.BriefingWeekdaysOnly) { 'Monday to Friday' } else { 'every day' }) (Get-UiFont Text 9.5) ($script:P.Muted); $days.SetBounds($hx + 156, $y + 3, 200, 22)
    $pg.Controls.AddRange(@($ui.Briefing, $at, $ui.Time, $days))
    $y += 44
    $ui.Sound = New-SettingsCheck 'Play a sound when a card appears' ([bool]$S0.CardSound) $cw; $ui.Sound.Location = New-Object Drawing.Point 24, $y
    $pg.Controls.Add($ui.Sound)
    $y += 38
    $ui.Mentions = New-SettingsCheck 'Alert me when someone @mentions me' ([bool]$S0.IncludeMentionsOnOtherTickets) $cw; $ui.Mentions.Location = New-Object Drawing.Point 24, $y
    $mh = New-CardLabel 'On tickets you watch, as well as your own' (Get-UiFont Text 8.5) ($script:P.Muted); $mh.SetBounds($hx, $y + 24, $cw - 20, 18)
    $pg.Controls.AddRange(@($ui.Mentions, $mh))
    $y += 54
    # Output Messenger is asked about only on a PC that has it
    if ($script:OmLoaded -and (Get-OmProgramDir)) {
        $ui.Om = New-SettingsCheck 'Show my unread Output Messenger messages' ([bool]$S0.OutputMessenger) $cw; $ui.Om.Location = New-Object Drawing.Point 24, $y
        $oh = New-CardLabel 'Read from Output Messenger on this PC, while you are signed in to it' (Get-UiFont Text 8.5) ($script:P.Muted); $oh.SetBounds($hx, $y + 24, $cw - 20, 18)
        $pg.Controls.AddRange(@($ui.Om, $oh))
        $y += 54
    }
    # start at sign-in: ticked for a first setup, as it is now when the setup is run again
    $autoNow = [bool](Test-AutostartOn)
    $ui.Autostart = New-SettingsCheck 'Start when I sign in to Windows' ($autoNow -or -not $Again) $cw; $ui.Autostart.Location = New-Object Drawing.Point 24, $y
    $ah = New-CardLabel 'After about 1 minute. Also restarts it if it stops.' (Get-UiFont Text 8.5) ($script:P.Muted); $ah.SetBounds($hx, $y + 24, $cw - 20, 18)
    $pg.Controls.AddRange(@($ui.Autostart, $ah))
    $y += 54
    $ui.Problem = New-CardLabel '' (Get-UiFont Text 9) $red; $ui.Problem.SetBounds(24, $y, $cw, 36)
    $pg.Controls.Add($ui.Problem)
    $pageH = [Math]::Max($pageH, $y + 36)

    # ---- step 3: where to find the app
    $pg = New-Object Windows.Forms.Panel; $pg.BackColor = $script:P.Back; $pg.Location = New-Object Drawing.Point 0, $top
    $ui.Pages['done'] = $pg; $f.Controls.Add($pg)
    $dh = New-CardLabel "You're all set" (Get-UiFont Semibold 12) ($script:P.Title); $dh.SetBounds(24, 6, $cw, 28)
    $d1 = New-CardLabel "$AppName is watching your tickets. It lives in the system tray, next to the clock (it may be under the ^ arrow)." (Get-UiFont Text 9.5) ($script:P.Text); $d1.SetBounds(24, 42, $cw, 40)
    $pg.Controls.AddRange(@($dh, $d1))
    $y = 94
    foreach ($line in @(
            'A card appears in the corner of the screen when someone comments on or changes one of your tickets. It stays until you close it.',
            'Click the tray icon to check for updates right away.',
            'Right-click it for Recent updates, the Daily brief, My progress and Settings.')) {
        $h = if ($line.Length -gt 70) { 38 } else { 20 }
        $bl = New-CardLabel ([string][char]0x2022) (Get-UiFont Text 9.5) ($script:P.Muted); $bl.SetBounds(26, $y, 14, 20)
        $tx = New-CardLabel $line (Get-UiFont Text 9.5) ($script:P.Text); $tx.SetBounds($hx, $y, $cw - 20, $h)
        $pg.Controls.AddRange(@($bl, $tx))
        $y += $h + 10
    }
    $ui.DoneNote = New-CardLabel '' (Get-UiFont Text 9) $red; $ui.DoneNote.SetBounds(24, $y + 6, $cw, 52)
    $pg.Controls.Add($ui.DoneNote)
    $pageH = [Math]::Max($pageH, $y + 60)

    foreach ($p in $ui.Pages.Values) { $p.Size = New-Object Drawing.Size $W, $pageH }

    # footer: a gray note on the left, Back and the main button on the right
    $y = $top + $pageH
    $footLine = New-Object Windows.Forms.Label; $footLine.BackColor = $script:P.Sep; $footLine.SetBounds(1, $y, $W - 2, 1)
    $y += 14
    $ui.Note = New-CardLabel '' (Get-UiFont Text 8.5) ($script:P.Muted); $ui.Note.SetBounds(24, $y + 1, $W - 48 - 216, 32)
    $ui.Back = New-PillButton 'Back' $script:P.Pill $script:P.ButtonText (Get-UiFont Text 9) ($W - 24 - 100 - 8 - 96) $y 96 30
    $ui.Back.add_Click({ Set-SetupStep $this.FindForm() 'signin' })
    $ui.Next = New-PillButton 'Next' $script:P.Accent ([Drawing.Color]::White) (Get-UiFont Semibold 9) ($W - 24 - 100) $y 100 30
    $ui.Next.add_Click({ Invoke-SetupNext $this.FindForm() })
    $f.Controls.AddRange(@($footLine, $ui.Note, $ui.Back, $ui.Next))
    $f.Height = $y + 30 + 20

    # Esc closes; Enter is the main button (except while the list of times is open)
    $f.add_KeyDown({ param($sender, $evt)
            if ($evt.KeyCode -eq 'Escape') { $sender.Close() }
            elseif ($evt.KeyCode -eq 'Enter' -and -not ($sender.ActiveControl -is [Windows.Forms.ComboBox] -and $sender.ActiveControl.DroppedDown)) { $evt.SuppressKeyPress = $true; Invoke-SetupNext $sender } })
    # closed before it was finished: the tray icon says how to get back to it
    $f.add_FormClosed({ if ($script:SetupPending -and $script:IsMainApp) { Show-TrayMessage "Setup isn't finished" "$AppName starts watching once it is. Click this icon to go on." } })
    $f.Region = New-Object Drawing.Region (Get-RoundPath $f.Width $f.Height $CardRadius)
    $script:SetupForm = $f
    Set-SetupStep $f 'signin'
    $f.Show(); $f.Activate()
    if ($ui.SignMode -eq 'fields') { foreach ($b in @($ui.Site, $ui.Email, $ui.Token)) { if (-not $b.Text) { [void]$b.Focus(); break } } }
}

# ---------------------------------------------------------------- updates (added 2026-12-17)
# New versions are the vX.Y.Z tags of the GitHub repo in UpdateRepo. When one is higher than $AppVersion, the app
# downloads that tag's files, checks them (the main script parses and says the same version), hands them to
# Update-App.ps1 and exits; Update-App waits for it to close, swaps the files (keeping a copy of the old ones,
# put back if anything fails) and starts the app again. Settings, token, tickets and history are not touched:
# they live in %LOCALAPPDATA%\JiraTicketWatch, not in the app folder.
# A copy that is a git checkout (Earl's working folder) is never written over; it only reports what is on GitHub.
function Test-DevCopy { Test-Path (Join-Path $AppDir '.git') }

function Get-LatestVersion {
    $repo = [string]$script:S.UpdateRepo
    if ($repo -notmatch '^[\w.-]+/[\w.-]+$') { throw "UpdateRepo '$repo' isn't owner/name" }
    $tags = Invoke-RestMethod -Uri "https://api.github.com/repos/$repo/tags?per_page=100" -Headers @{ 'User-Agent' = 'JiraTicketWatch'; Accept = 'application/vnd.github+json' } -TimeoutSec 20
    $best = $null
    foreach ($t in @($tags)) {
        if ($t.name -match '^v?(\d+\.\d+\.\d+)$') {
            $v = [version]$Matches[1]
            if (-not $best -or $v -gt $best.Version) { $best = [pscustomobject]@{ Version = $v; Tag = $t.name; ZipUrl = "https://codeload.github.com/$repo/zip/refs/tags/$($t.name)" } }
        }
    }
    $best
}

function Show-TrayMessage([string]$Title, [string]$Text) {
    if ($script:Tray) { $script:BalloonUrl = ''; $script:Tray.ShowBalloonTip(8000, $Title, $Text, 'Info') }
}

# ---------------------------------------------------------------- Clear cache, Clear memory (added 2026-12-23)
# Two items in the tray menu (and -ClearCache / -ClearMemory from a PowerShell window, for the running app).
# 2026-12-24 (after 1.5.3): the two are now buttons under Settings > Maintenance, no longer in the tray menu.
#
# Clear cache: throws away what the app keeps only to save time, and has it fetched or worked out again:
#   the progress numbers of past weeks and months (progress-cache.json and the copy in memory), this week's and the
#   open-ticket numbers, the briefing rows, your ticket list (synced from Jira again at once), what was looked up
#   about Output Messenger (where its log is, room names, table layout), and leftovers of update downloads and of
#   state.json repairs.
# It does NOT touch anything you made or that cannot be got back: settings, your Jira sign-in, Recent updates
# (history.csv), open cards, reminders, next-step notes, the focus log, what has already been shown (state.json),
# the previous version kept by the updater, or the log.
#
# Clear memory: closed windows are released, unused memory is collected, and Windows is handed back the memory the
# app is not using right now. The app takes some of it back as it works; nothing is lost and nothing is fetched again.

function Get-AppMemoryMB {
    $p = [Diagnostics.Process]::GetCurrentProcess()
    try { $p.Refresh(); [int][Math]::Round($p.WorkingSet64 / 1MB) } finally { $p.Dispose() }
}

# function Clear-AppCache {   # before 2026-12-24 (after 1.5.3)
# -Return (2026-12-24): give the result back as one short line, for Settings > Maintenance, instead of a tray message
function Clear-AppCache([switch]$Return) {
    $bytes = 0L; $files = 0
    try {
        # files that are only copies of something that can be had again
        $gone = @($ProgressCachePath, "$StatePath.bad", "$StatePath.tmp")
        $upd = Join-Path $StateDir 'update'
        if (Test-Path $upd) {
            $gone += @(Get-ChildItem $upd -Directory -Filter 'v*' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
            $gone += @(Get-ChildItem $upd -File -Filter '*.zip' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        }
        foreach ($path in $gone) {
            if (-not $path -or -not (Test-Path $path)) { continue }
            try {
                $size = (Get-ChildItem $path -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum
                Remove-Item $path -Recurse -Force -ErrorAction Stop
                $bytes += [long]$size; $files++
            }
            catch { Write-Log "Clear cache: could not remove $(Split-Path $path -Leaf): $($_.Exception.Message)" }
        }
        # the same in memory
        $script:PeriodCache = @{}; $script:PeriodErrors = @{}; $script:OpenCache = $null
        $script:BriefingAt = $null
        $script:OmPathsAt = [datetime]::MinValue; $script:OmRooms = @{}; $script:OmRoomsAt = [datetime]::MinValue
        if ($script:OmLoaded) { $script:OmColumnCache = @{} }
        $script:LastRefresh = [datetime]::MinValue   # the ticket list is synced from Jira again at the next check
        Write-Log "Cache cleared ($files files, $([Math]::Round($bytes / 1KB)) KB)"
        if ($script:IsMainApp) {
            # an open Daily brief / My progress window loads its numbers again; then a check, which syncs the tickets
            if ((Test-HubOpen) -and $script:Hub.Tab) { $script:Hub.Drawn[$script:Hub.Tab] = ''; Update-HubTab $script:Hub.Tab -Force }
            Invoke-Check
        }
        if ($Return) { return 'Cleared. Loading again.' }
        Show-TrayMessage 'Cache cleared' "Your ticket list and progress numbers are being loaded again from Jira.$(if ($files) { " Removed $files saved file$(if ($files -ne 1) { 's' }) ($([Math]::Max(1, [Math]::Round($bytes / 1KB))) KB)." })"
    }
    catch {
        Write-Log "Clear cache failed: $($_.Exception.Message)"
        if ($Return) { return "Couldn't. See watcher.log." }
        Show-TrayMessage "Couldn't clear the cache" 'Details are in watcher.log.'
    }
}

# function Clear-AppMemory {   # before 2026-12-24 (after 1.5.3)
function Clear-AppMemory([switch]$Return) {
    try {
        $before = Get-AppMemoryMB
        foreach ($f in @($script:CardTrash)) { try { $f.Dispose() } catch { } }
        $script:CardTrash.Clear()
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
        # hand the memory that is not in use right now back to Windows
        if (-not ('JMW.Mem' -as [type])) {
            Add-Type -Namespace JMW -Name Mem -MemberDefinition '[DllImport("psapi.dll")] public static extern bool EmptyWorkingSet(IntPtr hProcess);'
        }
        $proc = [Diagnostics.Process]::GetCurrentProcess()
        try { [void][JMW.Mem]::EmptyWorkingSet($proc.Handle) } finally { $proc.Dispose() }
        Start-Sleep -Milliseconds 150
        $after = Get-AppMemoryMB
        Write-Log "Memory cleared: $before MB before, $after MB after"
        if ($Return) { return "$before MB before, $after MB now" }
        Show-TrayMessage 'Memory cleared' "The app was using $before MB and now uses $after MB. It takes some back as it works."
    }
    catch {
        Write-Log "Clear memory failed: $($_.Exception.Message)"
        if ($Return) { return "Couldn't. See watcher.log." }
        Show-TrayMessage "Couldn't clear memory" 'Details are in watcher.log.'
    }
}

function Invoke-UpdateCheck([switch]$Manual) {
    try { $latest = Get-LatestVersion }
    catch {
        Write-Log "Update check failed: $($_.Exception.Message)"
        if ($Manual) { Show-TrayMessage "Couldn't check for updates" 'GitHub could not be reached. The app tries again later by itself.' }
        return
    }
    if (-not $latest -or $latest.Version -le [version]$AppVersion) {
        if ($Manual) { Show-TrayMessage "$AppName is up to date" "You have the latest version ($AppVersion)." }
        return
    }
    if (Test-DevCopy) {
        if ($Manual) { Show-TrayMessage "Version $($latest.Version) is on GitHub" "This is your development copy (version $AppVersion), so it isn't replaced. Pull or edit it in place." }
        return
    }
    Install-AppUpdate $latest
}

function Install-AppUpdate($latest) {
    $dir = Join-Path $StateDir 'update'
    $zip = Join-Path $dir "$($latest.Tag).zip"
    $out = Join-Path $dir $latest.Tag
    try {
        New-Item -ItemType Directory -Force $dir | Out-Null
        if (Test-Path $out) { Remove-Item $out -Recurse -Force }
        Invoke-WebRequest -Uri $latest.ZipUrl -OutFile $zip -UseBasicParsing -TimeoutSec 60 -Headers @{ 'User-Agent' = 'JiraTicketWatch' }
        Expand-Archive -Path $zip -DestinationPath $out -Force
        Remove-Item $zip -Force
        # the new main script: not in tests\, it parses, and it says the version the tag says
        $main = Get-ChildItem $out -Recurse -Filter 'JiraTicketWatch.ps1' | Where-Object { $_.FullName -notmatch '\\tests\\' } | Select-Object -First 1
        if (-not $main) { throw 'the download has no JiraTicketWatch.ps1' }
        $src = $main.DirectoryName
        $errs = $null; [void][Management.Automation.Language.Parser]::ParseFile($main.FullName, [ref]$null, [ref]$errs)
        if ($errs.Count) { throw "the new JiraTicketWatch.ps1 has $($errs.Count) errors" }
        if ((Get-Content -Raw $main.FullName) -notmatch ('\$AppVersion\s*=\s*''' + [regex]::Escape([string]$latest.Version) + '''')) { throw "the new JiraTicketWatch.ps1 isn't version $($latest.Version)" }
        foreach ($need in 'JiraEvents.ps1', 'Update-App.ps1') { if (-not (Test-Path (Join-Path $src $need))) { throw "the download has no $need" } }
        # the updater runs from outside the app folder, so it can replace every file in it
        $runner = Join-Path $dir 'Update-App.ps1'
        Copy-Item (Join-Path $src 'Update-App.ps1') $runner -Force
    }
    catch {
        Write-Log "Update to $($latest.Version) not installed: $($_.Exception.Message)"
        Show-TrayMessage "Couldn't install version $($latest.Version)" "You're still on $AppVersion. Details are in watcher.log."
        return
    }
    Write-Log "Updating from $AppVersion to $($latest.Version)"
    Show-TrayMessage "Updating to version $($latest.Version)" "$AppName restarts in a few seconds. Your cards and settings stay."
    $a = "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$runner`" -Source `"$src`" -Target `"$AppDir`" -WaitPid $PID -Version $($latest.Version) -StateDir `"$StateDir`""
    Set-Content -Path (Join-Path $dir 'updating.txt') -Value $latest.Version -Encoding ASCII   # 2026-12-22: no auto-restart while files are copied; Update-App.ps1 removes it
    Start-Process -FilePath "$env:WINDIR\System32\conhost.exe" -ArgumentList $a -WorkingDirectory $dir
    Stop-App
}

# ---------------------------------------------------------------- the check loop
function Invoke-Check {
    # 2026-12-24 (after 1.5.6): nothing is checked until the first-time setup is finished
    if ($script:SetupPending) {
        $script:Status = 'Waiting for setup'
        if ($script:Tray) { $script:Tray.Text = "$AppName`nFinish the setup to start" }
        return
    }
    try {
        $script:S = Get-Settings
        if ((Get-ThemeName) -ne $script:ThemeApplied) { Update-Theme }   # Theme edited in Settings, or Windows switched modes
        Initialize-MyName
        $now = (Get-Date).ToUniversalTime()
        # look back a few minutes past the last check, as Jira's search can lag a little; Shown stops repeats
        $since = $script:LastScanUtc.AddMinutes(-3)
        $script:CheckNew = 0   # 2026-12-24 (after 1.5.3): counted for the note a click on the tray icon shows
        $events = Invoke-JiraScan $since
        $script:CheckNew = @($events | Where-Object { $_ }).Count
        if ($script:ScanOk) { $script:LastScanUtc = $now }   # offline: the next good check covers the gap
        Send-Notifications $events
        Invoke-OmCheck   # 1.5.0 (2026-12-23): unread Output Messenger messages, when turned on in Settings
        Save-State
        if ((Test-JiraToken) -and (((Get-Date) - $script:LastRefresh).TotalMinutes -ge $script:S.RefreshTicketsEveryMinutes)) {
            $script:LastRefresh = Get-Date      # set first so a failing sync does not retry every check
            Update-TicketsFromJira -Quiet
        }
    }
    catch {
        Write-Log "Check failed: $($_.Exception.Message)"
        $script:Status = Get-ScanProblem $_
    }
    # 2026-12-17: Jira turned the saved token down (expired or revoked): open the sign-in window, once per run
    if ($script:IsMainApp -and $script:Status -eq 'Jira sign-in failed' -and -not $script:SignInPrompted) {
        $script:SignInPrompted = $true
        Show-SignInWindow "Jira didn't accept your saved token. It may have expired: make a new one and paste it here."
    }
    if ($script:Tray) {
        # $p = if ($script:Paused) { 'Paused' } else { $script:Status }   # before 2026-12-17
        $p = if ($script:Paused) { 'Paused' } elseif ($script:Focus) { "Focus until $($script:Focus.Until.ToString('h:mm tt'))" } else { $script:Status }
        $tip = "$AppName`n$p $Dot $($script:Tickets.Count) tickets`nLast check {0:HH:mm:ss}" -f (Get-Date)
        $script:Tray.Text = $tip.Substring(0, [Math]::Min(63, $tip.Length))
    }
    if ($script:Timer) { $script:Timer.Interval = [Math]::Max(5, [int]$script:S.CheckEverySeconds) * 1000 }
    # 2026-12-17: look for a new version a minute after start, then every few hours (not while a window is being filled in)
    # if ($script:IsMainApp -and $script:S.AutoUpdate -and (Get-Date) -ge $script:NextUpdateCheck -and -not (Test-SettingsOpen) -and -not (Test-SignInOpen) -and -not (Test-FocusActive) -and -not (Test-NextStepOpen)) {   # before 2026-12-24 (after 1.5.6)
    if ($script:IsMainApp -and $script:S.AutoUpdate -and (Get-Date) -ge $script:NextUpdateCheck -and -not (Test-SettingsOpen) -and -not (Test-SignInOpen) -and -not (Test-SetupOpen) -and -not (Test-FocusActive) -and -not (Test-NextStepOpen)) {
        $script:NextUpdateCheck = (Get-Date).AddHours([Math]::Max(1, [double]$script:S.UpdateCheckHours))
        Invoke-UpdateCheck
    }
    [GC]::Collect()
}

# closes the tray app (Exit in the menu, and before an update)
function Stop-App {
    if ($script:Timer) { $script:Timer.Stop() }
    if ($script:CardTimer) { $script:CardTimer.Stop() }
    if ($script:Tray) { $script:Tray.Visible = $false; $script:Tray.Dispose() }
    [Windows.Forms.Application]::Exit()
}

# Exit in the tray menu (2026-12-22): also remembers that you closed it, so the 5-minute check leaves it closed
# until you start it yourself or sign in to Windows again
function Exit-App {
    try { Set-Content -Path $ClosedPath -Value (Get-SignInId) -Encoding ASCII } catch { Write-Log "Could not save that you chose Exit: $($_.Exception.Message)" }
    Write-Log 'Closed with Exit'
    Stop-App
}

# ---------------------------------------------------------------- the tray icon: click to check, a short menu (2026-12-24, after 1.5.3)
# Earl: the menu had grown to 17 lines. It now holds only what you reach for during the day. What you set once is in
# Settings: the Jira sign-in (Jira), the theme (Appearance), Check for updates (Updates), and Clear cache and Clear
# memory (Maintenance). Reminders and Dismiss all notifications show only while there is something for them to do.
# A click on the icon checks now, and a small note in the corner says what was found; it goes away by itself after
# 5 seconds (or at a click). Check now in the menu does the same. Before, a double-click opened Recent updates.
# $CheckNoteSeconds = 5   # before 2026-12-24 (after 1.5.4): fixed at 5 seconds
# 2026-12-24 (after 1.5.4), Earl: the time is a setting now (CheckNoteSeconds; Settings > Notifications), 2 to 60 seconds
function Get-CheckNoteSeconds { [int][Math]::Min(60, [Math]::Max(2, [Math]::Round([double](ConvertTo-SettingNumber $script:S.CheckNoteSeconds 5)))) }
$script:CheckNew = 0                            # new updates found by the check that just ran (Jira and unread chats)
$script:CheckNote = $null                       # the note: its form, labels and timer
$script:ManualCheckBusy = $false
$script:ManualCheckAt = [datetime]::MinValue

# what the note says after a check: @{ Title; Text; Kind } (Kind: ok, new or problem)
function Get-CheckNoteText([int]$New, [bool]$Ok, [string]$Status, [int]$Tickets, [bool]$Paused, [bool]$Focus, [datetime]$At = (Get-Date)) {
    $when = "Checked $($At.ToString('h:mm tt'))"
    if (-not $Ok) {
        $why = switch ($Status) {
            'Not signed in to Jira' { 'Sign in under Settings, on the Jira tab' }
            'Jira sign-in failed' { 'Jira did not take your sign-in; see Settings, Jira' }
            'Reading your name from Jira' { 'Still reading your name from Jira; try again' }
            default { if ($Status -and $Status -ne 'Watching' -and $Status -ne 'Starting') { "$Status. It tries again by itself." } else { 'It tries again by itself.' } }
        }
        return @{ Title = "Couldn't check Jira"; Text = $why; Kind = 'problem' }
    }
    if ($New -le 0) {
        return @{ Title = 'No new updates'; Text = "$when $Dot watching $Tickets ticket$(if ($Tickets -ne 1) { 's' })"; Kind = 'ok' }
    }
    $text = if ($Paused) { 'Notifications are paused; see Recent updates' } elseif ($Focus) { 'Shown when your focus ends, unless urgent' } else { $when }
    @{ Title = "$New new update$(if ($New -ne 1) { 's' })"; Text = $text; Kind = 'new' }
}

function Get-CheckNoteColor([string]$Kind) {
    switch ($Kind) {
        'ok' { [Drawing.Color]::FromArgb(52, 199, 89) }
        'new' { $script:P.Accent }
        'problem' { [Drawing.Color]::FromArgb(255, 69, 58) }
        default { $script:P.Muted }
    }
}

function Test-CheckNoteOpen { [bool]($script:CheckNote -and $script:CheckNote.Form -and -not $script:CheckNote.Form.IsDisposed) }

function Close-CheckNote {
    $n = $script:CheckNote
    if (-not $n) { return }
    $script:CheckNote = $null
    try { $n.Timer.Stop(); $n.Timer.Dispose() } catch { }
    if ($n.Form -and -not $n.Form.IsDisposed) { $n.Form.Hide(); [void]$script:CardTrash.Add($n.Form) }
}

# where it sits: the bottom-right corner, or just to the left of what is already there (cards, the briefing, the
# focus bar), so it never covers them and they do not have to move for it
function Set-CheckNotePlace {
    if (-not (Test-CheckNoteOpen)) { return }
    $f = $script:CheckNote.Form
    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $margin = 14; $gap = 8; $left = $null
    $corner = @($script:FocusBar, $script:BriefingForm, $script:CardStrip) + @($script:CardMap.Values | ForEach-Object { $_.Form })
    foreach ($c in $corner) { if ($c -and -not $c.IsDisposed -and $c.Visible -and ($null -eq $left -or $c.Left -lt $left)) { $left = $c.Left } }
    $x = if ($null -ne $left) { $left - $gap - $f.Width } else { $wa.Right - $margin - $f.Width }
    $f.Location = New-Object Drawing.Point ([Math]::Max($wa.Left + $margin, $x)), ($wa.Bottom - $margin - $f.Height)
}

# -Stay: no countdown yet (the "Checking" line, replaced by the result a moment later)
function Show-CheckNote([string]$Title, [string]$Text = '', [string]$Kind = 'ok', [switch]$Stay) {
    if (-not $script:IsMainApp) { return }
    if (-not $script:CardsAvailable) { if (-not $Stay) { Show-TrayMessage $Title $Text }; return }
    if (-not (Test-CheckNoteOpen)) {
        $f = New-Object JMW.CardForm
        $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.StartPosition = 'Manual'; $f.TopMost = $true
        $f.BackColor = $script:P.Back; $f.Width = 300; $f.Height = 50; $f.Text = "$AppName - check"
        $f.add_Paint({ param($sender, $evt)
                Write-CardBorder $sender $evt.Graphics
                $dotY = if ($script:CheckNote -and $script:CheckNote.Big) { $script:CheckNote.Big.Top + 5 } else { 12 }
                $brush = New-Object Drawing.SolidBrush (Get-CheckNoteColor ([string]$sender.Tag))
                try { $evt.Graphics.FillEllipse($brush, 16, $dotY, 10, 10) } finally { $brush.Dispose() } })
        $big = New-CardLabel '' (Get-UiFont Semibold 10) ($script:P.Title); $big.SetBounds(36, 7, 252, 20)
        $small = New-CardLabel '' (Get-UiFont Text 8.5) ($script:P.Muted); $small.SetBounds(36, 26, 252, 17)
        $f.Controls.AddRange(@($big, $small))
        foreach ($c in @($f, $big, $small)) { $c.Cursor = 'Hand'; $c.add_Click({ Close-CheckNote }) }
        Set-CardShape $f
        $f.Opacity = [Math]::Max($f.Opacity, 0.95)   # a line to glance at: almost solid
        $timer = New-Object Windows.Forms.Timer
        $timer.add_Tick({ Invoke-CheckNoteTick })
        $script:CheckNote = @{ Form = $f; Big = $big; Small = $small; Timer = $timer; Fading = $false; Solid = $f.Opacity }
    }
    $n = $script:CheckNote
    $n.Timer.Stop(); $n.Fading = $false; $n.Form.Opacity = $n.Solid
    $n.Form.Tag = $Kind; $n.Big.Text = $Title; $n.Small.Text = $Text
    $n.Small.Visible = [bool]$Text
    $n.Big.Top = $(if ($Text) { 7 } else { 15 })   # one line only: in the middle
    Set-CheckNotePlace
    if (-not $n.Form.Visible) { $n.Form.Show() }
    $n.Form.TopMost = $true
    $n.Form.Invalidate(); $n.Form.Refresh()   # drawn now: the check that follows keeps the app busy for a moment
    # if (-not $Stay) { $n.Timer.Interval = [Math]::Max(1, $CheckNoteSeconds) * 1000; $n.Timer.Start() }   # before 2026-12-24 (after 1.5.4)
    if (-not $Stay) { $n.Timer.Interval = (Get-CheckNoteSeconds) * 1000; $n.Timer.Start() }
}

# the first tick comes when the seconds set in Settings are over; from then on it fades out, quickly, and closes
function Invoke-CheckNoteTick {
    $n = $script:CheckNote
    if (-not $n -or -not (Test-CheckNoteOpen)) { Close-CheckNote; return }
    if (-not $n.Fading) { $n.Fading = $true; $n.Timer.Interval = 40; return }
    $o = $n.Form.Opacity - 0.12
    if ($o -le 0.08) { Close-CheckNote } else { $n.Form.Opacity = $o }
}

# a click on the tray icon, and Check now in its menu
function Invoke-ManualCheck {
    if ($script:SetupPending) { Show-SetupWindow; return }   # 2026-12-24 (after 1.5.6): the first-time setup comes first
    if ($script:ManualCheckBusy) { return }
    if (((Get-Date) - $script:ManualCheckAt).TotalSeconds -lt 2) { return }   # the second click of a double-click
    $script:ManualCheckBusy = $true
    try {
        Show-CheckNote 'Checking for updates...' '' 'busy' -Stay
        Invoke-Check
        $r = Get-CheckNoteText ([int]$script:CheckNew) ([bool]$script:ScanOk) ([string]$script:Status) ([int]$script:Tickets.Count) ([bool]$script:Paused) ([bool]$script:Focus)
        Show-CheckNote $r.Title $r.Text $r.Kind
    }
    catch { Write-Log "Check from the tray icon failed: $($_.Exception.Message)"; Close-CheckNote }
    finally { $script:ManualCheckBusy = $false; $script:ManualCheckAt = Get-Date }
}

# shown each time the menu opens: lines with nothing to do stay out of it
function Update-TrayMenu($menu) {
    # 2026-12-24 (after 1.5.6): until the first-time setup is finished the menu is Finish setup and Exit
    $pending = [bool]$script:SetupPending
    foreach ($it in $menu.Items) { $it.Visible = if ($it.Name -eq 'Setup') { $pending } elseif ($it.Name -eq 'Exit') { $true } else { -not $pending } }
    if ($pending) { return }
    $menu.Items['Reminders'].Visible = [bool]$script:Snoozed.Count
    $menu.Items['Dismiss'].Visible = [bool]$script:CardOrder.Count
    $menu.Items['Pause'].Checked = [bool]$script:Paused
}

function New-TrayMenu {
    $menu = New-Object Windows.Forms.ContextMenuStrip
    # 2026-12-24 (after 1.5.6): shown only until the first-time setup is finished (Update-TrayMenu)
    $miSetup = $menu.Items.Add('Finish setup...', $null, { Show-SetupWindow }); $miSetup.Name = 'Setup'; $miSetup.Visible = $false
    $miSetup.Font = New-Object Drawing.Font($miSetup.Font, [Drawing.FontStyle]::Bold)
    # bold = what a click on the icon does
    $miCheck = $menu.Items.Add('Check now', $null, { Invoke-ManualCheck }); $miCheck.Font = New-Object Drawing.Font($miCheck.Font, [Drawing.FontStyle]::Bold)
    [void]$menu.Items.Add('Recent updates...', $null, { Show-RecentWindow })
    [void]$menu.Items.Add('Daily brief...', $null, { Show-Hub 'brief' })
    [void]$menu.Items.Add('My progress...', $null, { Show-Hub 'week' })
    [void]$menu.Items.Add('Your tickets...', $null, { Show-TicketsWindow })
    [void]$menu.Items.Add('Open Jira', $null, { Open-Url "https://$($script:S.JiraSite)/jira/your-work" })
    [void]$menu.Items.Add('-')
    $miFocus = New-Object Windows.Forms.ToolStripMenuItem 'Focus'
    foreach ($mins in 25, 45, 90) { $it = $miFocus.DropDownItems.Add("$mins minutes", $null, { Start-Focus $this.Tag }); $it.Tag = $mins }
    [void]$miFocus.DropDownItems.Add('-')
    $miFocusEnd = $miFocus.DropDownItems.Add('End focus now', $null, { Stop-Focus }); $miFocusEnd.Name = 'End'
    $miFocus.add_DropDownOpening({ $this.DropDownItems['End'].Enabled = [bool]$script:Focus })
    [void]$menu.Items.Add($miFocus)
    $miRem = New-Object Windows.Forms.ToolStripMenuItem 'Reminders'; $miRem.Name = 'Reminders'
    [void]$miRem.DropDownItems.Add('(none)')
    $miRem.add_DropDownOpening({
            $this.DropDownItems.Clear()
            if (-not $script:Snoozed.Count) { $none = $this.DropDownItems.Add('No reminders set (use Later on a card)'); $none.Enabled = $false; return }
            foreach ($k in @($script:Snoozed.Keys | Sort-Object { $script:Snoozed[$_].Until })) {
                $s = $script:Snoozed[$k]; $sum = [string]@($s.Events)[-1].Summary
                if ($sum.Length -gt 40) { $sum = $sum.Substring(0, 39) + $Ellipsis }
                $when = if ($s.Until.Date -eq (Get-Date).Date) { $s.Until.ToString('h:mm tt') } else { $s.Until.ToString('ddd h:mm tt') }
                $it = $this.DropDownItems.Add("$when $Dot $k $Dot $sum (show now)", $null, { Resume-Card $this.Tag -Quiet }); $it.Tag = $k
            } })
    [void]$menu.Items.Add($miRem)
    $miPause = $menu.Items.Add('Pause notifications', $null, {
            $script:Paused = -not $script:Paused
            $this.Checked = $script:Paused
            Invoke-Check
        }); $miPause.Name = 'Pause'
    $miDismiss = $menu.Items.Add('Dismiss all notifications', $null, { Clear-Cards }); $miDismiss.Name = 'Dismiss'
    [void]$menu.Items.Add('-')
    [void]$menu.Items.Add('Settings...', $null, { Show-SettingsWindow })
    [void]$menu.Items.Add('Check for updates', $null, { Invoke-UpdateCheck -Manual })   # 1.6.1 (2027-01-01): back in the menu, also still under Settings > Updates
    # [void]$menu.Items.Add('Exit', $null, { Exit-App })   # before 2026-12-24 (after 1.5.6): it has a name now, so it stays during the setup
    $miExit = $menu.Items.Add('Exit', $null, { Exit-App }); $miExit.Name = 'Exit'
    $menu.add_Opening({ param($sender, $evt) Update-TrayMenu $sender })
    $menu
}

# ================================================================ main
Copy-FromMailWatcher
$script:S       = Get-Settings
$script:Tickets = Get-Tickets
$script:DryRun  = [bool]$Once
$script:Status  = 'Starting'
$script:Paused  = $false
$script:LastRefresh = [datetime]::MinValue
$script:IsMainApp = $false
Set-Palette
Initialize-MyName
$script:AppIcon = New-AppIcon
try { Register-ToastApp } catch { Write-Log "Could not register notification name: $($_.Exception.Message)" }

if ($TestToast) {
    $sample = [pscustomobject]@{
        # 2026-12-17: sample now uses made-up names and ticket (was a real ticket and coworker), so the code can be shared
        Time = Get-Date; Key = 'DEMO-101'; Actor = 'Sam Sample'; What = 'Sam Sample added a new comment.'
        Changes = @("Status: In Progress $Arrow Waiting for Team Support")
        Comments = @([pscustomobject]@{ Author = 'Sam Sample'; Internal = $false; Text = "Hi, this is a test of the notification card, not a real comment.`nThe start of the comment shows here, followed by any field changes.`n`nLonger notes are cut off after a few lines. Click Show more to read the whole note in the card, and Show less to fold it back up.`n`nThe card stays on screen until you close it with the X, click Open ticket, or use Dismiss all.`n`nThanks,`nSam" })
        Summary = 'Sample ticket for the notification card'
        Reason = 'Assigned to you (test notification)'; Subject = ''; EntryId = ''; Url = "https://$($S.JiraSite)/browse/DEMO-101"
    }
    $script:DryRun = $true
    Send-Notifications @($sample)
    Start-Sleep -Seconds 2
    return
}

# 1.5.0 (2026-12-23): a made-up Output Messenger message, to see the purple card. It has no real message behind it,
# so it stays until you close it.
if ($TestChat) {
    $sample = [pscustomobject]@{
        Time = Get-Date; Key = 'OM:Sam Sample'; Actor = 'Sam Sample'; What = 'Sent you 2 messages'
        Changes = @()
        Comments = @([pscustomobject]@{ Author = 'Sam Sample'; Internal = $false; Text = 'Hi, this is a test of the Output Messenger card, not a real message.' },
            # [pscustomobject]@{ Author = 'Sam Sample'; Internal = $false; Text = 'Real ones close by themselves once you read the message in Output Messenger. Open chat brings Output Messenger to the front.' })   # before the suggested replies (2026-12-23)
            [pscustomobject]@{ Author = 'Sam Sample'; Internal = $false; Text = 'Real ones close by themselves once you read the message in Output Messenger. Do you have a minute for a quick call?' })
        Summary = 'Output Messenger'; Reason = 'Output Messenger (test)'; Subject = ''; EntryId = 'om:test'; Url = ''; Priority = ''; Due = ''
        Source = 'om'; Title = 'Sam Sample'
    }
    if (Test-AppRunning) { Send-ToRunningApp @($sample) }
    else { 'The tray app is not running. Start it first (Start Jira Ticket Watch.cmd).' }
    return
}

if ($Briefing) {
    if ($Once) {
        Get-OmBriefText   # 1.5.0
        $rows = @(Get-BriefingData)
        Get-BriefingSummary $rows
        $rows | Format-Table -AutoSize -Wrap Key, Priority, @{ n = 'Due'; e = { (Get-DueStyle $_.Due).Text } }, Status, Role, WaitingOnYou, LastWho, @{ n = 'When'; e = { if ($_.LastWhen) { Format-WhenShort $_.LastWhen } } }, @{ n = 'Last'; e = { if ($_.LastText.Length -gt 90) { $_.LastText.Substring(0, 87) + '...' } else { $_.LastText } } } | Out-String -Width 300
        return
    }
    if (Test-AppRunning) {
        New-Item -ItemType Directory -Force $InboxDir | Out-Null
        Set-Content -Path (Join-Path $InboxDir 'briefing.request') -Value '' -Encoding ASCII
        'Asked the running app to show the briefing.'
    }
    else { 'The tray app is not running. Start it first (Start Jira Ticket Watch.cmd).' }
    return
}

# 2026-12-23: Clear cache / Clear memory in the running app, from a PowerShell window
if ($ClearCache -or $ClearMemory) {
    if (Test-AppRunning) {
        New-Item -ItemType Directory -Force $InboxDir | Out-Null
        if ($ClearCache) { Set-Content -Path (Join-Path $InboxDir 'clearcache.request') -Value '' -Encoding ASCII; 'Asked the running app to clear its cache.' }
        if ($ClearMemory) { Set-Content -Path (Join-Path $InboxDir 'clearmemory.request') -Value '' -Encoding ASCII; 'Asked the running app to clear its memory.' }
    }
    else { 'The tray app is not running. Start it first (Start Jira Ticket Watch.cmd).' }
    return
}

if ($ShowSettings) {
    if (Test-AppRunning) {
        New-Item -ItemType Directory -Force $InboxDir | Out-Null
        Set-Content -Path (Join-Path $InboxDir 'settings.request') -Value '' -Encoding ASCII
        'Asked the running app to open its settings.'
    }
    else { 'The tray app is not running. Start it first (Start Jira Ticket Watch.cmd).' }
    return
}

if ($Once) {
    $script:Shown = @{}
    $since = (Get-Date).ToUniversalTime().AddHours(-$LookbackHours)
    $events = @(Invoke-JiraScan $since)
    if ($OnlyKey) { $events = @($events | Where-Object { $_.Key -eq $OnlyKey }) }
    "Status: $script:Status. Checked Jira since $($since.ToLocalTime()). Would notify $($events.Count):"
    "Jira token set up: $(Test-JiraToken)"
    Get-OmBriefText   # 1.5.0: what the briefing would say about Output Messenger
    $events | Format-Table -AutoSize -Wrap @{n = 'Time'; e = { $_.Time.ToString('MM-dd HH:mm') } }, Key, Actor, What, @{n = 'Comment'; e = { Get-CommentText $_ 200 } }, @{n = 'Changes'; e = { $_.Changes -join '; ' } }, Reason | Out-String -Width 300
    # only a single ticket is re-sent (since 2026-12-16), so a test scan cannot flood the screen
    if ($OnlyKey -and -not $NoToast) { Send-Notifications $events; Start-Sleep -Seconds 2 }
    return
}

# one copy at a time
$created = $false
$mutex = New-Object Threading.Mutex($true, "Local\$AppId", [ref]$created)
if (-not $created -and $Auto) { return }   # 2026-12-22: the sign-in task and the Startup shortcut at the same moment: no message
if (-not $created) { [Windows.Forms.MessageBox]::Show("$AppName is already running (look for its icon in the system tray).", $AppName) | Out-Null; return }
$script:IsMainApp = $true

Get-State
# 2026-12-22: did the last run stop without Exit, an update or signing out? Note it, with the time of its last check
$signInId = Get-SignInId
if ((Test-Path $RunningPath) -and $signInId -and ([string](Get-Content $RunningPath -TotalCount 1) -eq $signInId)) {
    Write-Log "The app had stopped unexpectedly$(if ($script:LastScanUtc) { " (last check $($script:LastScanUtc.ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss')))" }); $(if ($Auto) { 'restarted by the 5-minute check' } else { 'started again by hand' })"
}
if (Test-Path $ClosedPath) { Remove-Item $ClosedPath -Force -ErrorAction SilentlyContinue }
try { Set-Content -Path $RunningPath -Value $signInId -Encoding ASCII } catch { }
$nowUtc = (Get-Date).ToUniversalTime()
if (-not $script:LastScanUtc) { $script:LastScanUtc = $nowUtc }                       # first run: start from now
elseif (($nowUtc - $script:LastScanUtc).TotalHours -gt $S.CatchUpHours) { $script:LastScanUtc = $nowUtc.AddHours(-$S.CatchUpHours) }
if (-not (Test-Path $TicketsPath)) { Save-Tickets }

# 2026-12-24 (after 1.5.6): a new install starts with the first-time setup and checks nothing until it is finished.
# Someone who was signed in before the setup existed is noted as set up. With a settings file that cannot be read
# the question is left for a later start.
$setupState = if ($script:SettingsProblem) { 'done' } else { Get-SetupState ([bool](ConvertTo-SettingFlag $S.SetupDone $false)) ([bool](Test-JiraToken)) (Test-Path $SetupMarkPath) }
if ($setupState -eq 'mark') {
    $setupProblem = Save-SettingValues @{ SetupDone = $true }
    if ($setupProblem) { Write-Log "Could not note that the setup is done: $setupProblem" } else { $script:S = Get-Settings }
}
elseif ($setupState -eq 'ask') { $script:SetupPending = $true; Write-Log 'First start: waiting for the first-time setup' }

$script:Tray = New-Object Windows.Forms.NotifyIcon
$script:Tray.Icon = $script:AppIcon
$script:Tray.Text = $AppName
$script:Tray.Visible = $true
$script:Tray.add_BalloonTipClicked({ Open-Url $script:BalloonUrl })
# $script:Tray.add_MouseDoubleClick({ Show-RecentWindow })   # before 2026-12-24 (after 1.5.3)
# 2026-12-24 (after 1.5.3): a click on the icon checks now and says what it found; the menu is shorter (New-TrayMenu)
$script:Tray.add_MouseClick({ param($sender, $evt) if ($evt.Button -eq 'Left') { Invoke-ManualCheck } })
$script:Tray.ContextMenuStrip = New-TrayMenu

<# before 2026-12-24 (after 1.5.3): the menu with 17 lines, built here
$menu = New-Object Windows.Forms.ContextMenuStrip
$miRecent = $menu.Items.Add('Recent updates...', $null, { Show-RecentWindow }); $miRecent.Font = New-Object Drawing.Font($miRecent.Font, [Drawing.FontStyle]::Bold)
# [void]$menu.Items.Add("Today's briefing...", $null, { [void](Show-Briefing -Manual) })   # before 2026-12-21
# [void]$menu.Items.Add('Your progress...', $null, { Show-ProgressWindow })   # 1.3.0, before 2026-12-21
# 1.4.0: one window with tabs (Daily brief, My weekly progress, My monthly progress)
[void]$menu.Items.Add('Daily brief...', $null, { Show-Hub 'brief' })
[void]$menu.Items.Add('My progress...', $null, { Show-Hub 'week' })
[void]$menu.Items.Add('Your tickets...', $null, { Show-TicketsWindow })
[void]$menu.Items.Add('Check now', $null, { Invoke-Check })
[void]$menu.Items.Add('Dismiss all notifications', $null, { Clear-Cards })
[void]$menu.Items.Add('-')
# 2026-12-17: Focus mode and the reminders you set with Later
$miFocus = New-Object Windows.Forms.ToolStripMenuItem 'Focus'
foreach ($mins in 25, 45, 90) { $it = $miFocus.DropDownItems.Add("$mins minutes", $null, { Start-Focus $this.Tag }); $it.Tag = $mins }
[void]$miFocus.DropDownItems.Add('-')
$miFocusEnd = $miFocus.DropDownItems.Add('End focus now', $null, { Stop-Focus })
$miFocus.add_DropDownOpening({ $miFocusEnd.Enabled = [bool]$script:Focus; $this.Text = 'Focus' })
[void]$menu.Items.Add($miFocus)
$miRem = New-Object Windows.Forms.ToolStripMenuItem 'Reminders'
[void]$miRem.DropDownItems.Add('(none)')
$miRem.add_DropDownOpening({
        $this.DropDownItems.Clear()
        if (-not $script:Snoozed.Count) { $none = $this.DropDownItems.Add('No reminders set (use Later on a card)'); $none.Enabled = $false; return }
        foreach ($k in @($script:Snoozed.Keys | Sort-Object { $script:Snoozed[$_].Until })) {
            $s = $script:Snoozed[$k]; $sum = [string]@($s.Events)[-1].Summary
            if ($sum.Length -gt 40) { $sum = $sum.Substring(0, 39) + $Ellipsis }
            $when = if ($s.Until.Date -eq (Get-Date).Date) { $s.Until.ToString('h:mm tt') } else { $s.Until.ToString('ddd h:mm tt') }
            $it = $this.DropDownItems.Add("$when $Dot $k $Dot $sum (show now)", $null, { Resume-Card $this.Tag -Quiet }); $it.Tag = $k
        } })
[void]$menu.Items.Add($miRem)
[void]$menu.Items.Add('-')
$miPause = $menu.Items.Add('Pause notifications', $null, {
        $script:Paused = -not $script:Paused
        $this.Checked = $script:Paused
        Invoke-Check
    })
$miTheme = New-Object Windows.Forms.ToolStripMenuItem 'Theme'
foreach ($opt in @(@('Light', 'light'), @('Dark', 'dark'), @('Match Windows', 'system'))) {
    $it = $miTheme.DropDownItems.Add($opt[0], $null, { Set-ThemeSetting $this.Tag })
    $it.Tag = $opt[1]
}
$miTheme.add_DropDownOpening({ foreach ($it in $this.DropDownItems) { $it.Checked = ($it.Tag -eq ([string]$script:S.Theme).ToLower()) } })
[void]$menu.Items.Add($miTheme)
# [void]$menu.Items.Add('Settings...', $null, { Start-Process notepad.exe -ArgumentList "`"$SettingsPath`"" })   # before 2026-12-17: the raw file
[void]$menu.Items.Add('Settings...', $null, { Show-SettingsWindow })
[void]$menu.Items.Add('Jira sign-in...', $null, { Show-SignInWindow })   # 2026-12-17
[void]$menu.Items.Add('Open Jira', $null, { Open-Url "https://$($script:S.JiraSite)/jira/your-work" })
[void]$menu.Items.Add('Check for updates', $null, { Invoke-UpdateCheck -Manual })   # 2026-12-17
# 2026-12-23: Clear cache (load everything again from Jira) and Clear memory (give unused memory back to Windows)
$miClearCache = $menu.Items.Add('Clear cache', $null, { Clear-AppCache })
$miClearCache.ToolTipText = 'Loads your ticket list and progress numbers again from Jira. Settings, Recent updates, cards and reminders stay.'
$miClearMemory = $menu.Items.Add('Clear memory', $null, { Clear-AppMemory })
$miClearMemory.ToolTipText = 'Gives the memory the app is not using back to Windows. Nothing is lost.'
[void]$menu.Items.Add('-')
# [void]$menu.Items.Add('Exit', $null, {   # before 2026-12-17; the same steps are now Stop-App, which updates use too
#         $script:Timer.Stop(); if ($script:CardTimer) { $script:CardTimer.Stop() }
#         $script:Tray.Visible = $false; $script:Tray.Dispose()
#         [Windows.Forms.Application]::Exit()
#     })
# [void]$menu.Items.Add('Exit', $null, { Stop-App })   # before 2026-12-22
[void]$menu.Items.Add('Exit', $null, { Exit-App })
$script:Tray.ContextMenuStrip = $menu
#>

$script:Timer = New-Object Windows.Forms.Timer
$script:Timer.Interval = [Math]::Max(5, [int]$S.CheckEverySeconds) * 1000
$script:Timer.add_Tick({ Invoke-Check })

if ($script:CardsAvailable) {
    $script:CardTimer = New-Object Windows.Forms.Timer
    $script:CardTimer.Interval = 1000
    $script:CardTimer.add_Tick({ Invoke-CardTick })
    # 2026-12-17: next steps, reminders and a focus session that was running when the app stopped, before the cards come back
    Get-Notes
    Restore-Snoozed
    Restore-Focus; Update-FocusBar
    Restore-Cards          # cards you had not closed before the app stopped
    Update-CardStack
}
else { Write-Log 'Notification cards are unavailable; using Windows notifications' }

# Write-Log "Started; watching $($script:Tickets.Count) tickets"   # before 2026-12-17
Write-Log "Started version $AppVersion; watching $($script:Tickets.Count) tickets"
$script:NextUpdateCheck = (Get-Date).AddMinutes(1)
# just updated (Update-App.ps1 leaves a note): say so
$updated = Join-Path $StateDir 'update\updated.txt'
if (Test-Path $updated) {
    Remove-Item $updated -Force -ErrorAction SilentlyContinue
    Show-TrayMessage "$AppName updated" "You're on version $AppVersion now."
}
# downloaded versions (update\v1.2.0 and so on) are no longer needed once the app runs
Get-ChildItem (Join-Path $StateDir 'update') -Directory -Filter 'v*' -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
# 2026-12-17: not signed in yet (a new install): ask for the sign-in in a window, instead of a PowerShell prompt in Setup
# if (-not (Test-JiraToken)) { Show-SignInWindow "Welcome! Sign in once and $AppName will show your Jira updates as they happen." }   # before 2026-12-24 (after 1.5.6)
# 2026-12-24 (after 1.5.6): a new install gets the first-time setup (the sign-in is its first step)
if ($script:SetupPending) { Show-SetupWindow }
elseif (-not (Test-JiraToken)) { Show-SignInWindow "Sign in and $AppName will show your Jira updates as they happen." }
Invoke-Check
$script:Timer.Start()
if ($script:CardTimer) { $script:CardTimer.Start() }
[Windows.Forms.Application]::Run()

Remove-Item $RunningPath -Force -ErrorAction SilentlyContinue   # 2026-12-22: it closed normally
$mutex.ReleaseMutex()
Write-Log 'Stopped'
