<#
  Output Messenger messages for Jira Ticket Watch
  -----------------------------------------------
  Added 2026-12-23 (version 1.5.0), written by Claude for Earl Alcoseba.

  Output Messenger's desktop app keeps every message you send and receive in a small database of its own:
      %APPDATA%\Output Messenger\<profile>\Log\OMLog.db3     one table per month, named M202612, M202701, ...
      %APPDATA%\Output Messenger\<profile>\OM.db3            the names of your chat rooms
  This file only READS those two files (the connection is opened read-only, for a moment, and closed again).
  It never writes to them, never talks to the Output Messenger server, and needs no password or API key.
  On a PC without Output Messenger everything here quietly finds nothing.

  To read the files it uses the SQLite library that Output Messenger itself ships. The library is copied to
  %LOCALAPPDATA%\JiraTicketWatch\sqlite first, so this app never holds a file inside Output Messenger's own
  folder (which would get in the way of Output Messenger updating itself).

  The app (JiraTicketWatch.ps1) decides what to do with the messages; the functions here find and shape them.
  Tested by tests\OutputMessenger.Tests.ps1.
#>

$OmKeyPrefix = 'OM:'   # a card's key for an Output Messenger conversation is OM:<name>, so it never looks like a ticket key
$OmMaxText   = 4000    # the most of one message that is kept (2026-12-23)
$OmNoSender  = 'Unknown sender'

# ---------------------------------------------------------------- finding Output Messenger on this PC
function Get-OmProgramDir {
    foreach ($root in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if (-not $root) { continue }
        $d = Join-Path $root 'Output Messenger'
        if (Test-Path (Join-Path $d 'System.Data.SQLite.dll')) { return $d }
    }
    $null
}

# the profile that was written to last (one folder per account you have signed in with); $null when there is none
function Find-OmProfile([string]$Root) {
    if (-not $Root) { $Root = Join-Path $env:APPDATA 'Output Messenger' }
    if (-not (Test-Path $Root)) { return $null }
    $logs = @(Get-ChildItem $Root -Directory -ErrorAction SilentlyContinue |
            ForEach-Object { Get-Item (Join-Path $_.FullName 'Log\OMLog.db3') -ErrorAction SilentlyContinue } |
            Where-Object { $_ } | Sort-Object LastWriteTimeUtc -Descending)
    if (-not $logs.Count) { return $null }
    $dir = Split-Path (Split-Path $logs[0].FullName)
    @{ Dir = $dir; Log = $logs[0].FullName; Main = (Join-Path $dir 'OM.db3') }
}

# loads the SQLite library from our own copy of it; $false when Output Messenger isn't installed
function Initialize-OmSqlite([string]$CacheDir) {
    if ('System.Data.SQLite.SQLiteConnection' -as [type]) { return $true }
    $src = Get-OmProgramDir
    if (-not $src) { return $false }
    foreach ($rel in 'System.Data.SQLite.dll', 'x64\SQLite.Interop.dll', 'x86\SQLite.Interop.dll') {
        $from = Join-Path $src $rel; $to = Join-Path $CacheDir $rel
        if (-not (Test-Path $from)) { continue }
        $a = Get-Item $from; $b = Get-Item $to -ErrorAction SilentlyContinue
        if (-not $b -or $b.Length -ne $a.Length -or $b.LastWriteTimeUtc -ne $a.LastWriteTimeUtc) {
            # a newer library came with an Output Messenger update; if our old copy is in use right now, keep using it
            try { New-Item -ItemType Directory -Force (Split-Path $to) | Out-Null; Copy-Item $from $to -Force } catch { }
        }
    }
    $dll = Join-Path $CacheDir 'System.Data.SQLite.dll'
    if (-not (Test-Path $dll)) { return $false }
    Add-Type -Path $dll
    [bool]('System.Data.SQLite.SQLiteConnection' -as [type])
}

# one read-only query; the file is open only while it runs
function Invoke-OmQuery([string]$Db, [string]$Sql, [hashtable]$Params = @{}) {
    $b = New-Object System.Data.SQLite.SQLiteConnectionStringBuilder
    # $b.DataSource = $Db; $b.ReadOnly = $true; $b.Pooling = $false; $b.BusyTimeout = 1000; $b.DefaultTimeout = 3   # before the break tests (2026-12-23)
    # Break tests, 2026-12-23: with the log locked by Output Messenger a check waited 6 seconds, and the app's windows
    # froze for as long. Now a locked log is given up on within about half a second and read at the next check.
    # FailIfMissing: a log that is gone is an error, never a new empty file.
    $b.DataSource = $Db; $b.ReadOnly = $true; $b.Pooling = $false; $b.BusyTimeout = 300; $b.DefaultTimeout = 0; $b.FailIfMissing = $true
    $con = New-Object System.Data.SQLite.SQLiteConnection($b.ConnectionString)
    $rows = New-Object System.Collections.ArrayList
    $cmd = $null; $r = $null
    try {
        $con.Open()
        $cmd = $con.CreateCommand(); $cmd.CommandText = $Sql
        foreach ($k in $Params.Keys) { [void]$cmd.Parameters.AddWithValue("@$k", $Params[$k]) }
        $r = $cmd.ExecuteReader()
        while ($r.Read()) {
            $o = [ordered]@{}
            for ($i = 0; $i -lt $r.FieldCount; $i++) { $v = $r.GetValue($i); if ($v -is [DBNull]) { $v = $null }; $o[$r.GetName($i)] = $v }
            [void]$rows.Add([pscustomobject]$o)
        }
    }
    finally {
        # Break tests, 2026-12-23: the command was never disposed, and until it is the library keeps the file open, so
        # this app sat on Output Messenger's log between checks. Everything is closed here, in this order.
        if ($r) { try { $r.Dispose() } catch { } }
        if ($cmd) { try { $cmd.Dispose() } catch { } }
        $con.Dispose()
    }
    $rows.ToArray()
}

# ---------------------------------------------------------------- shaping (no database needed; these are the tested parts)

# M202612 for December 2026
function Get-OmTableName([datetime]$d) { 'M' + $d.ToString('yyyyMM') }

function Test-OmTableName([string]$n) { $n -match '^M\d{6}$' }

# 'M202612:648' -> its parts; anything else -> $null. Where the app has read up to.
function ConvertFrom-OmMark([string]$Mark) {
    if ($Mark -match '^(M\d{6}):(\d+)$') { return @{ Table = $Matches[1]; Id = [long]$Matches[2] } }
    $null
}

function Test-OmFlag($v) { ($v -is [bool] -and $v) -or ([string]$v -eq '1') -or ([string]$v -eq 'True') }

# A message as the log stores it -> the words to show. A reply is stored as a small JSON document holding the
# message it answers and the reply itself; that becomes: (re: "the start of the other message...") the reply
function ConvertFrom-OmText([string]$m) {
    if (-not $m) { return '' }
    $t = $m
    if ($m.TrimStart().StartsWith('{"UsersMessages"')) {
        try {
            $j = $m | ConvertFrom-Json
            $t = [string]$j.Message
            $q = @($j.UsersMessages | Where-Object { $_ })[0]
            if ($q) {
                $qt = if ((Test-OmFlag $q.IsFile) -and $q.Message) { "file $($q.Message)" } else { ([string]$q.Message -replace '\s+', ' ').Trim() }
                if ($qt.Length -gt 60) { $qt = $qt.Substring(0, 57).TrimEnd() + '...' }
                if ($qt) { $t = "(re: `"$qt`") $t" }
            }
        }
        catch { $t = $m }
    }
    if ($t -match '^\s*<[a-zA-Z!][^>]*>' -and $t -match '</[a-zA-Z]+>') {
        # an HTML message: keep its words
        $t = $t -replace '(?i)<br\s*/?>|</p>|</div>', "`n" -replace '<[^>]+>', ''
        try { $t = [Net.WebUtility]::HtmlDecode($t) } catch { }
    }
    # $t.Trim()   # before the break tests (2026-12-23)
    # Break tests: a pasted document of hundreds of thousands of characters went whole into the card, cards.json and
    # history.csv. The start of it is enough here; the whole message is in Output Messenger.
    $t = $t.Trim()
    if ($t.Length -gt $OmMaxText) { $t = $t.Substring(0, $OmMaxText).TrimEnd() + ' ...' }
    $t
}

# ---------------------------------------------------------------- is it really unread? (2026-12-24, after 1.5.2)
# Output Messenger now and then leaves its unread mark (is_unread = 1) on a message for good: one that came in while
# its chat was open, for one. The app took that mark as it was, so such a message stayed in the briefing whatever you
# did, days later. Two more things in the log tell, and either one is enough to take a message as read:
#   - the log has the time you read it (message_read_date), or
#   - later in the same chat there is a message you wrote, or one with the time you read it.
# A log without those columns (another Output Messenger version) is read the way it was before.

# the time a message was read, as the log has it: nothing, or a 1900 date, means it was not
function Test-OmReadDate($v) {
    $s = ([string]$v).Trim()
    if ($s -match '^(\d{4})-\d\d-\d\d') { return ([int]$Matches[1] -gt 1900) }
    $false
}

# the chat a row belongs to: a room by its key, a person by their number in Output Messenger; '' when the row has neither
function Get-OmChatKey($Row) {
    $gk = ([string]$Row.groupchat_key).Trim()
    if ($gk) { return "room:$gk" }
    $u = ([string]$Row.user_id).Trim()
    if ($u -and $u -ne '0') { return "user:$u" }
    ''
}

# $Seen: chat -> @{ Table; Id } of the last row that shows you were in that chat (Get-OmLastSeen)
function Test-OmReallyUnread([string]$Table, [long]$LogId, [string]$ChatKey, $ReadDate, [hashtable]$Seen) {
    if (Test-OmReadDate $ReadDate) { return $false }
    if ($ChatKey -and $Seen -and $Seen[$ChatKey]) {
        $s = $Seen[$ChatKey]
        if (([string]$s.Table -gt $Table) -or (([string]$s.Table -eq $Table) -and ([long]$s.Id -gt $LogId))) { return $false }
    }
    $true
}

# one row of a month table -> a message. $Rooms: room key -> room name.
function ConvertTo-OmMessage($Row, [string]$Table, [hashtable]$Rooms) {
    $when = Get-Date
    $stamp = "$([string]$Row.d) $([string]$Row.t)".Trim()
    $parsed = [datetime]::MinValue
    if ([datetime]::TryParseExact($stamp, [string[]]@('yyyy-MM-dd HH:mm:ss', 'yyyy-MM-dd H:mm:ss', 'yyyy-MM-dd HH:mm', 'yyyy-MM-dd'), [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)) { $when = $parsed }
    $roomKey = [string]$Row.groupchat_key
    $isRoom = [bool]$roomKey
    # $from = ([string]$Row.from_name).Trim()   # before the break tests (2026-12-23)
    # Break tests: a row without a sender made a card with no name (key 'OM:'); a name is one line, and not endless
    $from = (([string]$Row.from_name) -replace '\s+', ' ').Trim()
    if (-not $from) { $from = $OmNoSender }
    if ($from.Length -gt 80) { $from = $from.Substring(0, 77).TrimEnd() + '...' }
    $room = ''
    if ($isRoom) { $room = if ($Rooms -and $Rooms[$roomKey]) { ([string]$Rooms[$roomKey] -replace '\s+', ' ').Trim() } else { 'Group chat' } }
    if ($room.Length -gt 80) { $room = $room.Substring(0, 77).TrimEnd() + '...' }
    $isFile = Test-OmFlag $Row.is_file
    $fileName = ([string]$Row.file_name -replace '\s+', ' ').Trim()
    if ($fileName.Length -gt 200) { $fileName = $fileName.Substring(0, 197) + '...' }
    # $text = if ($isFile -and $Row.file_name) { "[file] $([string]$Row.file_name)" } else { ConvertFrom-OmText ([string]$Row.message) }   # before 2026-12-23
    $text = if ($isFile -and $fileName) { "[file] $fileName" } else { ConvertFrom-OmText ([string]$Row.message) }
    [pscustomobject]@{
        Id = "$Table`:$($Row.log_id)"; Table = $Table; LogId = [long]$Row.log_id; Time = $when
        # Received = ([string]$Row.type -eq 'R'); Unread = (Test-OmFlag $Row.is_unread)   # before 2026-12-24 (after 1.5.2): the unread mark alone
        Received = ([string]$Row.type -eq 'R'); Unread = ((Test-OmFlag $Row.is_unread) -and -not (Test-OmReadDate $Row.readd))
        ChatKey = (Get-OmChatKey $Row); ReadDate = [string]$Row.readd
        From = $from; IsRoom = $isRoom; RoomKey = $roomKey; Room = $room
        Conversation = $(if ($isRoom) { "room:$roomKey" } else { "user:$from" })
        Name = $(if ($isRoom) { $room } else { $from })
        IsFile = $isFile; Text = $text
    }
}

# messages -> one entry per conversation (a person, or a room), the one with the newest message first
function Group-OmConversation($Messages) {
    $list = @($Messages | Where-Object { $_ })
    if (-not $list.Count) { return @() }
    @($list | Group-Object Conversation | ForEach-Object {
            $m = @($_.Group | Sort-Object Time, LogId)
            $last = $m[-1]
            [pscustomobject]@{
                Conversation = $_.Name; Name = $last.Name; IsRoom = $last.IsRoom; Count = $m.Count
                LastTime = $last.Time; LastFrom = $last.From; LastText = $last.Text; Messages = $m
            }
        } | Sort-Object LastTime -Descending)
}

# one conversation's new messages -> an update, shaped like the Jira ones so cards, Recent updates and the history
# file take it as it is. Source = 'om' is how the app tells them apart.
function ConvertTo-OmEvent($Conv) {
    $n = [int]$Conv.Count
    $what = if ($n -eq 1) { 'Sent you a message' } else { "Sent you $n messages" }
    if ($Conv.IsRoom) { $what = if ($n -eq 1) { 'New message in the room' } else { "$n new messages in the room" } }
    [pscustomobject]@{
        Time = $Conv.LastTime; Key = $OmKeyPrefix + $Conv.Name; Actor = $Conv.LastFrom; What = $what
        Changes = @()
        Comments = @($Conv.Messages | ForEach-Object { [pscustomobject]@{ Author = $_.From; Internal = $false; Text = $_.Text } })
        Summary = $(if ($Conv.IsRoom) { 'Output Messenger room' } else { 'Output Messenger' })
        Reason = $(if ($Conv.IsRoom) { 'Output Messenger room' } else { 'Output Messenger' })
        Url = ''; Subject = ''; Priority = ''; Due = ''
        EntryId = 'om:' + (@($Conv.Messages | ForEach-Object { $_.Id }) -join ',')
        Source = 'om'; Title = [string]$Conv.Name
    }
}

function Test-OmEvent($e) { ([string]$e.Source -eq 'om') -or ([string]$e.EntryId).StartsWith('om:') -or ([string]$e.Key).StartsWith($OmKeyPrefix) }

# the message ids an update holds: 'om:M202612:645,M202612:646' -> M202612:645, M202612:646
function Get-OmEventIds($e) {
    $s = [string]$e.EntryId
    if (-not $s.StartsWith('om:')) { return @() }
    @($s.Substring(3) -split ',' | Where-Object { $_ -match '^M\d{6}:\d+$' })
}

# the briefing's one-line summary of unread messages
function Get-OmSummaryLine($Convs, [string]$Dot = '-') {
    $c = @($Convs | Where-Object { $_ })
    if (-not $c.Count) { return 'No unread messages' }
    $n = ($c | Measure-Object Count -Sum).Sum
    $people = @($c | Where-Object { -not $_.IsRoom }).Count; $rooms = $c.Count - $people
    $from = @()
    if ($people) { $from += $(if ($people -eq 1) { '1 person' } else { "$people people" }) }
    if ($rooms) { $from += $(if ($rooms -eq 1) { '1 room' } else { "$rooms rooms" }) }
    "$n unread $(if ($n -eq 1) { 'message' } else { 'messages' }) $Dot $($from -join ' and ')"
}

# ---------------------------------------------------------------- signed in? (added 2026-12-23)
# The message log stays on the disk after you sign out of Output Messenger, so the app shows messages only while
# Output Messenger is running in your Windows session AND holds a live connection to its server's chat port: that is
# what "signed in" looks like from outside. No password is involved and nothing is sent anywhere.
# 14121 is Output Messenger's standard chat port; change it here if your server was set up with another one.
$OmChatPort = 14121
$OmProcessName = 'OutputMessenger'

# pure: is the chat port among the remote ports a process is connected to?
function Test-OmPorts($Ports, [int]$Port = $OmChatPort) { @($Ports | Where-Object { $null -ne $_ } | ForEach-Object { [int]$_ }) -contains $Port }

# Output Messenger processes in this Windows session (not another person's on a shared PC or server)
function Get-OmProcessIds {
    $session = (Get-Process -Id $PID).SessionId
    @(Get-Process -Name $OmProcessName -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session } | ForEach-Object { $_.Id })
}

# Windows' own list of connections with the process that owns each (iphlpapi), read in a few milliseconds
function Initialize-OmNet {
    if ('JMW.OmNet' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
namespace JMW {
    public static class OmNet {
        [DllImport("iphlpapi.dll", SetLastError = true)]
        static extern uint GetExtendedTcpTable(IntPtr table, ref int size, bool order, int family, int tableClass, uint reserved);

        // remote ports of the established connections one process owns; null when Windows would not say
        static bool Read(int pid, int family, int rowSize, int offState, int offPort, int offPid, List<int> ports) {
            int size = 0;
            GetExtendedTcpTable(IntPtr.Zero, ref size, false, family, 4, 0);   // 4 = connections with their owning process
            for (int attempt = 0; attempt < 4; attempt++) {
                size += 1024;                                                // room for connections opened since
                IntPtr buf = Marshal.AllocHGlobal(size);
                try {
                    uint r = GetExtendedTcpTable(buf, ref size, false, family, 4, 0);
                    if (r == 122) continue;                                  // buffer too small: try again
                    if (r != 0) return false;
                    int n = Marshal.ReadInt32(buf);
                    for (int i = 0; i < n; i++) {
                        int o = 4 + i * rowSize;
                        if (Marshal.ReadInt32(buf, o + offPid) != pid || Marshal.ReadInt32(buf, o + offState) != 5) continue;   // 5 = established
                        int p = Marshal.ReadInt32(buf, o + offPort);
                        ports.Add(((p & 0xFF) << 8) | ((p >> 8) & 0xFF));
                    }
                    return true;
                }
                finally { Marshal.FreeHGlobal(buf); }
            }
            return false;
        }
        public static int[] RemotePorts(int pid) {
            var ports = new List<int>();
            bool v4 = Read(pid, 2, 24, 0, 16, 20, ports);     // IPv4 rows
            bool v6 = Read(pid, 23, 56, 48, 44, 52, ports);   // IPv6 rows
            return (v4 || v6) ? ports.ToArray() : null;
        }
    }
}
'@
}

function Test-OmSignedIn {
    $ids = @(Get-OmProcessIds)
    if (-not $ids.Count) { return $false }
    try {
        Initialize-OmNet
        foreach ($id in $ids) {
            $ports = [JMW.OmNet]::RemotePorts($id)
            if ($null -eq $ports) { throw 'no connection list' }
            if (Test-OmPorts $ports) { return $true }
        }
        return $false
    }
    catch {
        # Windows would not give the per-process list: fall back to "it is running and this PC has a connection to the chat port"
        $all = [Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpConnections()
        return [bool](@($all | Where-Object { [string]$_.State -eq 'Established' -and $_.RemoteEndPoint.Port -eq $OmChatPort }).Count)
    }
}

# ---------------------------------------------------------------- bringing Output Messenger to the front (added 2026-12-23, after 1.5.1)
# "Open chat" used to ask Windows once to put Output Messenger's window in front, and only when .NET could name that
# window. Closed to the tray (its window hidden) it has no such window, so the app started the program a second time
# instead, which shows nothing. Now the window is looked for by its title, also when it is hidden or minimized, shown
# again, and brought to the front; when Windows refuses that (it protects the window you are typing in), the app
# asks once more through the window in front, and says so in the log if that fails too.
# Output Messenger has no way to be told from outside WHICH chat to show (no link type, no command-line switch), so
# this brings its window forward as it is.
function Initialize-OmFront {
    if ('JMW.OmFront' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
namespace JMW {
    public static class OmFront {
        delegate bool EnumProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr h, uint cmd);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int n);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
        [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool attach);
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();

        // The window of process pid whose title has titlePart in it and that belongs to no other window: one you
        // can see first, else a minimized one, else a hidden one (closed to the tray). Zero when there is none.
        public static IntPtr FindMainWindow(int pid, string titlePart) {
            IntPtr shown = IntPtr.Zero, small = IntPtr.Zero, hidden = IntPtr.Zero;
            EnumWindows(delegate(IntPtr h, IntPtr l) {
                uint p; GetWindowThreadProcessId(h, out p);
                if (p != (uint)pid || GetWindow(h, 4) != IntPtr.Zero) return true;   // 4 = the window that owns this one
                StringBuilder t = new StringBuilder(256); GetWindowText(h, t, 256);
                if (t.ToString().IndexOf(titlePart, StringComparison.OrdinalIgnoreCase) < 0) return true;
                StringBuilder c = new StringBuilder(256); GetClassName(h, c, 256);
                string cls = c.ToString();
                if (cls.IndexOf("BroadcastEventWindow") >= 0 || cls.IndexOf("GDI+") >= 0 || cls.IndexOf("tooltips") >= 0 || cls == "IME" || cls.StartsWith("MSCTF")) return true;
                if (!IsWindowVisible(h)) { if (hidden == IntPtr.Zero) hidden = h; }
                else if (IsIconic(h)) { if (small == IntPtr.Zero) small = h; }
                else if (shown == IntPtr.Zero) shown = h;
                return true;
            }, IntPtr.Zero);
            return shown != IntPtr.Zero ? shown : (small != IntPtr.Zero ? small : hidden);
        }

        public static bool IsInFront(IntPtr h) { return GetForegroundWindow() == h; }
        public static bool IsShown(IntPtr h) { return IsWindowVisible(h) && !IsIconic(h); }

        // shows the window if it is hidden or minimized and puts it in front; false when Windows kept it behind
        public static bool BringToFront(IntPtr h) {
            if (!IsWindowVisible(h)) ShowWindow(h, 5);   // 5 = show
            if (IsIconic(h)) ShowWindow(h, 9);           // 9 = restore
            SetForegroundWindow(h);
            if (GetForegroundWindow() == h) return true;
            // Windows said no: ask again as part of the window that is in front now
            IntPtr fg = GetForegroundWindow(); uint p;
            uint other = fg != IntPtr.Zero ? GetWindowThreadProcessId(fg, out p) : 0;
            uint me = GetCurrentThreadId();
            if (other != 0 && other != me && AttachThreadInput(me, other, true)) {
                try { BringWindowToTop(h); SetForegroundWindow(h); }
                finally { AttachThreadInput(me, other, false); }
            }
            for (int i = 0; i < 10; i++) { if (GetForegroundWindow() == h) return true; System.Threading.Thread.Sleep(30); }
            return false;
        }
    }
}
'@
}

# Brings Output Messenger's window to the front: 'front' when it is, 'behind' when Windows kept it behind another
# window (its taskbar button flashes), 'none' when it has no window to show (not running).
function Show-OmWindow([int[]]$ProcessIds = @(Get-OmProcessIds), [string]$Title = 'Output Messenger') {
    Initialize-OmFront
    foreach ($id in @($ProcessIds)) {
        $h = [JMW.OmFront]::FindMainWindow($id, $Title)
        if ($h -eq [IntPtr]::Zero) { continue }
        if ([JMW.OmFront]::BringToFront($h)) { return 'front' }
        return 'behind'
    }
    'none'
}

# ---------------------------------------------------------------- viewed chats (added 2026-12-23, after 1.5.1)
# A chat row in Recent updates holds the ids of its messages (EntryId 'om:M202612:665,M202612:666'). It counts as
# viewed once none of them is unread in Output Messenger any more. $Unread: the ids that are still unread, as keys.
# A row with no message ids (a sample card) is never viewed, so nothing clears it by itself.
function Test-OmEntryViewed([string]$EntryId, [hashtable]$Unread) {
    $ids = @(Get-OmEventIds ([pscustomobject]@{ EntryId = $EntryId }))
    if (-not $ids.Count) { return $false }
    -not @($ids | Where-Object { $Unread -and $Unread[[string]$_] }).Count
}

# the EntryIds, among these, of the chat rows you have viewed (each once, in the order given)
function Get-OmViewedEntryIds([string[]]$EntryIds, [hashtable]$Unread) {
    $seen = @{}
    @($EntryIds | Where-Object { $_ -and -not $seen[$_] -and (Test-OmEntryViewed $_ $Unread) } | ForEach-Object { $seen[$_] = $true; $_ })
}

# ---------------------------------------------------------------- suggested replies (added 2026-12-23)
# Up to three short replies for a message, picked by simple rules from its words: no AI, nothing leaves this PC.
# They are stock replies, so they fit the kind of message (a question, a call, thanks, a file...), not its details.
# The rules read English; anything else gets the general three at the end. The first rule that matches wins.
function Get-OmReplySuggestions([string]$Text) {
    $t = ([string]$Text).Trim() -replace '^\(re: ".*?"\)\s*', ''   # a reply: look at the reply, not at what it quotes
    if (-not $t) { return @() }
    if ($t.Length -gt 1000) { $t = $t.Substring(0, 1000) }   # break tests, 2026-12-23: a 2 MB message took 7 seconds; its start says what kind it is
    $words = @($t -split '\s+' | Where-Object { $_ }).Count
    $q = $t.Contains('?')
    # a file
    if ($t.StartsWith('[file] ')) { return @('Got the file, thanks!', "Thanks, I'll take a look.", "I can't open it. Could you send it again?") }
    # urgent
    if ($t -match '\b(urgent|asap|right away|immediately|emergency)\b') { return @('On it now.', 'Give me 10 minutes.', "I'm in the middle of something. Can it wait an hour?") }
    # a call or a screen share (a meeting only when it is asked about: "I'm in a meeting" is not an invitation)
    if ($t -match '\b(call|huddle|hop on|share (your|my) screen|screen ?share)\b' -or ($q -and $t -match '\b(meet|meeting|zoom|teams)\b')) { return @('Sure, give me 5 minutes.', 'Can we do it in 30 minutes?', "I'm tied up right now. Later today?") }
    # are you there?
    if ($t -match '\b(are you (there|around|free|available|busy)|you there|got a (minute|min|sec|second|moment)|have a (minute|min|sec|second|moment)|quick question)\b') { return @("Yes, I'm here.", 'Give me 5 minutes.', "In the middle of something. I'll ping you after.") }
    # just a greeting
    if ($words -le 6 -and -not $q -and $t -match '^\W*(hi|hello|hey|good (morning|afternoon|evening|day)|gd (am|pm)|morning)\b') { return @('Hi! What can I do for you?', 'Hello, good day!', 'Hi, give me a minute.') }
    # thanks, sorry
    if (-not $q -and $t -match '\b(thanks|thank you|thank u|thx|ty|appreciate it)\b') { return @("You're welcome!", 'Anytime!', 'Glad to help.') }
    if (-not $q -and $t -match '\b(sorry|apolog(y|ies|ize)|my bad)\b') { return @('No worries!', "It's fine.", 'All good.') }
    # how is it going, when will it be done
    if ($t -match '\b(any (update|updates|news|progress)|what.?s the status|what is the status|eta|how.?s it going|how is it going|is it (done|ready|finished)|are you (done|finished)|when (will|can|do) you)\b') { return @("Working on it. I'll update you shortly.", 'Almost done.', "I'll have it by end of day.") }
    # asking you to do something
    if ($t -match '\b(can you|could you|would you|will you|please|pls|plz|kindly|need you to|i need|help me)\b') { return @("Sure, I'll take care of it.", 'On it.', 'I can do that after my current task.') }
    # a yes-or-no question, then any other question
    if ($q -and $t -match '^\W*(do|does|did|is|are|was|were|can|could|will|would|have|has|had|should|shall|may|am)\b') { return @('Yes.', 'No.', 'Let me check and get back to you.') }
    if ($q) { return @('Let me check and get back to you.', 'Give me a few minutes.', "Not sure, I'll find out.") }
    # a short "ok" needs little back
    if ($words -le 4 -and $t -match '^\W*(ok|okay|k|sure|noted|got it|sounds good|great|nice|cool|perfect|alright|all right|yes|yep|yup|no|nope|done|will do)\b') { return @('Thanks!', 'Great!') }
    # anything else
    @('Got it, thanks.', 'Noted.', 'Let me check and get back to you.')
}

# ---------------------------------------------------------------- reading the log
$OmColumns = "log_id, cast(created_date as text) as d, cast(created_time as text) as t, type, from_name, message, is_unread, is_file, file_name, groupchat_key"

# Break tests, 2026-12-23: a month table without one of the columns above (another Output Messenger version) made every
# query fail, and the feature stopped. Now the columns the table has are looked up once: a missing optional one
# (files, rooms) is read as empty, and a missing essential one is reported in plain words.
$script:OmColumnCache = @{}
function Get-OmColumnSql($Paths, [string]$Table) {
    $key = "$($Paths.Log)|$Table"
    if ($script:OmColumnCache[$key]) { return $script:OmColumnCache[$key] }
    $have = @(Invoke-OmQuery $Paths.Log "pragma table_info(`"$Table`")" | ForEach-Object { [string]$_.name })
    $need = @('log_id', 'created_date', 'created_time', 'type', 'from_name', 'message', 'is_unread' | Where-Object { $have -notcontains $_ })
    if ($need.Count) { throw "Output Messenger's log has a layout this app does not know (table $Table has no $($need -join ', '))" }
    # $opt = @('is_file', 'file_name', 'groupchat_key' | ForEach-Object { if ($have -contains $_) { $_ } else { "null as $_" } })   # before 2026-12-24 (after 1.5.2)
    # 2026-12-24: user_id (whose chat) and the time the message was read, for telling a stale unread mark
    $opt = @('is_file', 'file_name', 'groupchat_key', 'user_id' | ForEach-Object { if ($have -contains $_) { $_ } else { "null as $_" } })
    $opt += $(if ($have -contains 'message_read_date') { 'cast(message_read_date as text) as readd' } else { 'null as readd' })
    $sql = "log_id, cast(created_date as text) as d, cast(created_time as text) as t, type, from_name, message, is_unread, $($opt -join ', ')"
    $script:OmColumnCache[$key] = $sql
    $sql
}

# the highest message number in a month table (0 for an empty one)
function Get-OmMaxId($Paths, [string]$Table) {
    $v = @(Invoke-OmQuery $Paths.Log "select coalesce(max(log_id), 0) as m from `"$Table`"")[0].m
    [long]$v
}

# the month tables the log has, oldest first
function Get-OmTables($Paths) {
    @(Invoke-OmQuery $Paths.Log "select name from sqlite_master where type = 'table' and name like 'M______'" | ForEach-Object { [string]$_.name } | Where-Object { Test-OmTableName $_ } | Sort-Object)
}

# room key -> room name (your chat rooms, and group chats that were given a title)
function Get-OmRooms($Paths) {
    $rooms = @{}
    try { if (Test-Path $Paths.Main) { foreach ($r in @(Invoke-OmQuery $Paths.Main 'select chatroom_key, chatroom_name from om_chatroom')) { if ($r.chatroom_key -and $r.chatroom_name) { $rooms[[string]$r.chatroom_key] = [string]$r.chatroom_name } } } } catch { }
    try { foreach ($r in @(Invoke-OmQuery $Paths.Log 'select groupchat_key, title from om_groupchat')) { if ($r.groupchat_key -and $r.title -and -not $rooms[[string]$r.groupchat_key]) { $rooms[[string]$r.groupchat_key] = [string]$r.title } } } catch { }
    $rooms
}

# Everything written after $Mark ('M202612:648'). Returns @{ Mark = where the log ends now; Messages = the ones
# you received }. With no mark yet it only says where the log ends, so the first run starts from now.
# Break tests, 2026-12-23:
# - A mark that no longer fits the log (another account's log, a log that was cleared, a month that is not there) stayed
#   as it was, so no new message was ever seen again. Now reading starts again from the end of the log (Reset = $true).
# - $Since: messages from before that day are passed over without being read (the app shows nothing older than its
#   catch-up time anyway), so a mark that is weeks behind is caught up in one check instead of 500 rows at a time.
function Get-OmNewMessages($Paths, [string]$Mark, [hashtable]$Rooms, [datetime]$Since = [datetime]::MinValue) {
    $tables = @(Get-OmTables $Paths)
    $at = ConvertFrom-OmMark $Mark
    $out = New-Object System.Collections.ArrayList
    if (-not $tables.Count) { return @{ Mark = $Mark; Messages = @(); Reset = $false } }
    $last = $tables[-1]
    $reset = $false
    if ($at) {
        if ($at.Table -gt $last) { $at = $null; $reset = $true }
        elseif (($tables -contains $at.Table) -and $at.Id -gt (Get-OmMaxId $Paths $at.Table)) { $at = $null; $reset = $true }
    }
    if (-not $at) { return @{ Mark = "$last`:$(Get-OmMaxId $Paths $last)"; Messages = @(); Reset = $reset } }
    <# before the break tests (2026-12-23)
    $newMark = $Mark
    foreach ($t in @($tables | Where-Object { $_ -ge $at.Table })) {
        $after = if ($t -eq $at.Table) { $at.Id } else { 0 }
        $rows = @(Invoke-OmQuery $Paths.Log "select $OmColumns from `"$t`" where log_id > @id order by log_id limit 500" @{ id = $after })
        foreach ($r in $rows) {
            $m = ConvertTo-OmMessage $r $t $Rooms
            $newMark = "$t`:$($m.LogId)"
            if ($m.Received -and ($m.Text -or $m.IsFile)) { [void]$out.Add($m) }
        }
    }
    #>
    $newMark = $Mark
    $day = if ($Since -gt [datetime]::MinValue) { $Since.ToString('yyyy-MM-dd') } else { '' }
    foreach ($t in @($tables | Where-Object { $_ -ge $at.Table })) {
        $after = if ($t -eq $at.Table) { $at.Id } else { 0 }
        $max = Get-OmMaxId $Paths $t
        if ($max -le $after) { continue }   # nothing new in this month
        $where = 'log_id > @id'; $p = @{ id = $after }
        if ($day) { $where += ' and created_date >= @d'; $p.d = $day }
        $rows = @(Invoke-OmQuery $Paths.Log "select $(Get-OmColumnSql $Paths $t) from `"$t`" where $where order by log_id limit 500" $p)
        $lastId = $after
        foreach ($r in $rows) {
            $m = ConvertTo-OmMessage $r $t $Rooms
            $lastId = $m.LogId
            if ($m.Received -and ($m.Text -or $m.IsFile)) { [void]$out.Add($m) }
        }
        if ($rows.Count -ge 500) { $newMark = "$t`:$lastId"; break }   # more than one check's worth: the rest next time, in order
        $newMark = "$t`:$max"
    }
    @{ Mark = $newMark; Messages = $out.ToArray(); Reset = $false }
}

# 2026-12-24 (after 1.5.2): chat -> @{ Table; Id }, the last row from month $FromTable on that shows you were in that
# chat: a message you wrote there, or one the log has a read time for. One query per month.
function Get-OmLastSeen($Paths, [string]$FromTable) {
    $seen = @{}
    foreach ($t in @(Get-OmTables $Paths | Where-Object { $_ -ge $FromTable })) {   # oldest month first: a later month takes the place of an earlier one
        $rows = @(Invoke-OmQuery $Paths.Log "select groupchat_key, user_id, max(log_id) as m from (select $(Get-OmColumnSql $Paths $t) from `"$t`") where type = 'S' or (readd is not null and readd <> '' and readd not like '1900%' and readd not like '0001%') group by groupchat_key, user_id")
        foreach ($r in $rows) { $k = Get-OmChatKey $r; if ($k) { $seen[$k] = @{ Table = $t; Id = [long]$r.m } } }
    }
    $seen
}

# the messages you received in the last $Days days and have not read yet
function Get-OmUnread($Paths, [int]$Days, [hashtable]$Rooms) {
    # $since = (Get-Date).Date.AddDays(-[Math]::Max(0, $Days))   # before the break tests (2026-12-23): a huge number of days was an error
    $since = (Get-Date).Date.AddDays(-[Math]::Min(3650, [Math]::Max(0, $Days)))
    $first = Get-OmTableName $since
    $out = New-Object System.Collections.ArrayList
    foreach ($t in @(Get-OmTables $Paths | Where-Object { $_ -ge $first })) {
        $rows = @(Invoke-OmQuery $Paths.Log "select $(Get-OmColumnSql $Paths $t) from `"$t`" where type = 'R' and is_unread = 1 and created_date >= @d order by log_id limit 500" @{ d = $since.ToString('yyyy-MM-dd') })
        # foreach ($r in $rows) { $m = ConvertTo-OmMessage $r $t $Rooms; if ($m.Text -or $m.IsFile) { [void]$out.Add($m) } }   # before 2026-12-24 (after 1.5.2): the unread mark alone
        foreach ($r in $rows) { $m = ConvertTo-OmMessage $r $t $Rooms; if ($m.Unread -and ($m.Text -or $m.IsFile)) { [void]$out.Add($m) } }
    }
    if (-not $out.Count) { return @() }
    # 2026-12-24 (after 1.5.2): not the ones a later row in the same chat shows you have been past
    $seen = Get-OmLastSeen $Paths $first
    @($out.ToArray() | Where-Object { Test-OmReallyUnread $_.Table $_.LogId $_.ChatKey $_.ReadDate $seen })
}

# which of these messages ('M202612:645', ...) are still unread: the ids, in one query per month however many cards
# ask (2026-12-23; before, every open card cost two queries at every check)
function Get-OmUnreadIds($Paths, [string[]]$Ids) {
    $out = New-Object System.Collections.ArrayList
    $byTable = @{}
    foreach ($id in @($Ids)) { if ($id -match '^(M\d{6}):(\d+)$') { if (-not $byTable[$Matches[1]]) { $byTable[$Matches[1]] = New-Object System.Collections.ArrayList }; [void]$byTable[$Matches[1]].Add([long]$Matches[2]) } }
    if (-not $byTable.Count) { return @() }
    $have = @(Get-OmTables $Paths)
    <# before 2026-12-24 (after 1.5.2): the unread mark alone
    foreach ($t in $byTable.Keys) {
        if ($have -notcontains $t) { continue }
        foreach ($r in @(Invoke-OmQuery $Paths.Log "select log_id from `"$t`" where is_unread = 1 and log_id in ($($byTable[$t] -join ','))")) { [void]$out.Add("$t`:$($r.log_id)") }
    }
    $out.ToArray()
    #>
    # 2026-12-24 (after 1.5.2): a message with a stale unread mark is not unread (see "is it really unread?" above)
    $cand = New-Object System.Collections.ArrayList
    foreach ($t in @($byTable.Keys | Sort-Object)) {
        if ($have -notcontains $t) { continue }
        foreach ($r in @(Invoke-OmQuery $Paths.Log "select $(Get-OmColumnSql $Paths $t) from `"$t`" where is_unread = 1 and log_id in ($($byTable[$t] -join ',')) order by log_id")) {
            if (-not (Test-OmReadDate $r.readd)) { [void]$cand.Add(@{ Table = $t; Id = [long]$r.log_id; Key = (Get-OmChatKey $r) }) }
        }
    }
    if (-not $cand.Count) { return @() }
    $seen = Get-OmLastSeen $Paths ([string]$cand[0].Table)
    foreach ($c in $cand) { if (Test-OmReallyUnread $c.Table $c.Id $c.Key $null $seen) { [void]$out.Add("$($c.Table):$($c.Id)") } }
    $out.ToArray()
}

# how many of these messages are still unread
function Get-OmUnreadCount($Paths, [string[]]$Ids) { @(Get-OmUnreadIds $Paths $Ids).Count }
