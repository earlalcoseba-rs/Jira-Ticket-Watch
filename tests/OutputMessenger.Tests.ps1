# Pester 3.4 tests for OutputMessenger.ps1 (run: Invoke-Pester .\tests)
# These cover the shaping of messages; nothing here opens the Output Messenger log. All names are made up.
. (Join-Path $PSScriptRoot '..\OutputMessenger.ps1')

function New-Row([long]$Id, [string]$From, [string]$Message, [string]$Type = 'R', $Unread = 1, [string]$RoomKey = '', $IsFile = 0, [string]$FileName = '', [string]$Date = '2026-12-22', [string]$Time = '10:32:55') {
    [pscustomobject]@{ log_id = $Id; d = $Date; t = $Time; type = $Type; from_name = $From; message = $Message; is_unread = $Unread; is_file = $IsFile; file_name = $FileName; groupchat_key = $RoomKey }
}
$Rooms = @{ 'room1@conference.example' = 'Reports' }

Describe 'Table names and marks' {
    It 'names the month table' {
        Get-OmTableName ([datetime]'2026-12-23') | Should Be 'M202612'
        Get-OmTableName ([datetime]'2027-01-02') | Should Be 'M202701'
    }
    It 'reads a mark' {
        $m = ConvertFrom-OmMark 'M202612:648'
        $m.Table | Should Be 'M202612'
        $m.Id | Should Be 648
    }
    It 'gives nothing for an empty or odd mark' {
        (ConvertFrom-OmMark '') | Should Be $null
        (ConvertFrom-OmMark 'M2026:1') | Should Be $null
        (ConvertFrom-OmMark 'users:5') | Should Be $null
    }
    It 'accepts only month tables as table names' {
        Test-OmTableName 'M202612' | Should Be $true
        Test-OmTableName 'om_groupchat' | Should Be $false
        Test-OmTableName 'M202612; drop' | Should Be $false
    }
}

Describe 'ConvertFrom-OmText' {
    It 'keeps a plain message' {
        ConvertFrom-OmText 'Hello there' | Should Be 'Hello there'
    }
    It 'turns a reply into the quoted start and the reply' {
        $json = '{"UsersMessages":[{"Displayname":"Sam Sample","Message":"how is the report going?","IsFile":"0"}],"Message":"Almost done"}'
        ConvertFrom-OmText $json | Should Be '(re: "how is the report going?") Almost done'
    }
    It 'shortens a long quoted message' {
        $long = 'word ' * 30
        $json = '{"UsersMessages":[{"Displayname":"Sam Sample","Message":"' + $long.Trim() + '","IsFile":"0"}],"Message":"ok"}'
        $t = ConvertFrom-OmText $json
        $t | Should Match '^\(re: ".{1,60}\.\.\."\) ok$'
    }
    It 'names a quoted file' {
        $json = '{"UsersMessages":[{"Displayname":"Sam Sample","Message":"shot.png","IsFile":"1"}],"Message":"Good idea"}'
        ConvertFrom-OmText $json | Should Be '(re: "file shot.png") Good idea'
    }
    It 'keeps text that only looks like a reply' {
        ConvertFrom-OmText '{"UsersMessages" broken' | Should Be '{"UsersMessages" broken'
    }
    It 'keeps the words of an HTML message' {
        ConvertFrom-OmText '<p>Hello <b>there</b></p><p>Bye &amp; thanks</p>' | Should Be "Hello there`nBye & thanks"
    }
    It 'gives an empty string for nothing' {
        ConvertFrom-OmText '' | Should Be ''
    }
}

Describe 'Signed in to Output Messenger' {
    It 'is signed in when the chat port is among the connections' {
        Test-OmPorts @(443, 14121) | Should Be $true
        Test-OmPorts @('14121') | Should Be $true
    }
    It 'is not signed in without a connection to the chat port' {
        Test-OmPorts @(443, 14125) | Should Be $false
        Test-OmPorts @() | Should Be $false
        Test-OmPorts $null | Should Be $false
    }
    It 'takes another chat port' {
        Test-OmPorts @(5000) 5000 | Should Be $true
    }
    It 'can ask Windows which connections a process has' {
        Initialize-OmNet
        $ports = [JMW.OmNet]::RemotePorts($PID)
        ($null -ne $ports) | Should Be $true
        Test-OmPorts $ports | Should Be $false   # this test run is not Output Messenger
    }
    It 'is not signed in when Output Messenger is not running' {
        Mock Get-OmProcessIds { @() }
        Test-OmSignedIn | Should Be $false
    }
}

Describe 'Get-OmReplySuggestions' {
    It 'gives at most three replies, and none for nothing' {
        @(Get-OmReplySuggestions 'The numbers for last week are in.').Count | Should Be 3
        @(Get-OmReplySuggestions '').Count | Should Be 0
    }
    It 'answers a file' {
        (Get-OmReplySuggestions '[file] plan.xlsx')[0] | Should Be 'Got the file, thanks!'
    }
    It 'answers a call' {
        (Get-OmReplySuggestions 'Sam. Call?')[0] | Should Be 'Sure, give me 5 minutes.'
        (Get-OmReplySuggestions 'Can you share your screen?')[0] | Should Be 'Sure, give me 5 minutes.'
    }
    It 'does not take "in a meeting" for an invitation' {
        (Get-OmReplySuggestions "I'm in a meeting until 3.")[0] | Should Be 'Got it, thanks.'
    }
    It 'puts urgent first' {
        (Get-OmReplySuggestions 'Can you call me ASAP?')[0] | Should Be 'On it now.'
    }
    It 'answers "are you there"' {
        (Get-OmReplySuggestions 'Hey, got a minute?')[0] | Should Be "Yes, I'm here."
    }
    It 'answers a greeting, but not a greeting that goes on to ask something' {
        (Get-OmReplySuggestions 'Hello Sam.')[0] | Should Be 'Hi! What can I do for you?'
        (Get-OmReplySuggestions 'Hi, could you send me the March export when you get the chance')[0] | Should Be "Sure, I'll take care of it."
    }
    It 'answers thanks and sorry' {
        (Get-OmReplySuggestions 'Thank you,')[0] | Should Be "You're welcome!"
        (Get-OmReplySuggestions 'Sorry about the mix-up')[0] | Should Be 'No worries!'
    }
    It 'answers a question about progress' {
        (Get-OmReplySuggestions 'Any update on the report?')[0] | Should Be "Working on it. I'll update you shortly."
    }
    It 'answers a request' {
        (Get-OmReplySuggestions 'Please add the three procedures to the weekly job')[0] | Should Be "Sure, I'll take care of it."
    }
    It 'offers yes and no for a yes-or-no question' {
        (Get-OmReplySuggestions 'Is the report live?') -join '|' | Should Be 'Yes.|No.|Let me check and get back to you.'
    }
    It 'offers to check for any other question' {
        (Get-OmReplySuggestions 'Which server do they run on?')[0] | Should Be 'Let me check and get back to you.'
    }
    It 'looks at a reply, not at the message it quotes' {
        (Get-OmReplySuggestions '(re: "can you call me?") Sounds good.')[0] | Should Be 'Thanks!'
    }
    It 'keeps it short after a short ok' {
        @(Get-OmReplySuggestions 'Sounds good.').Count | Should Be 2
    }
}

Describe 'ConvertTo-OmMessage' {
    It 'reads a direct message' {
        $m = ConvertTo-OmMessage (New-Row 12 'Sam Sample' 'Hi') 'M202612' $Rooms
        $m.Id | Should Be 'M202612:12'
        $m.Received | Should Be $true
        $m.Unread | Should Be $true
        $m.IsRoom | Should Be $false
        $m.Name | Should Be 'Sam Sample'
        $m.Conversation | Should Be 'user:Sam Sample'
        $m.Text | Should Be 'Hi'
        $m.Time | Should Be ([datetime]'2026-12-22 10:32:55')
    }
    It 'reads a room message with the room name' {
        $m = ConvertTo-OmMessage (New-Row 13 'Pat Person' 'Morning' -RoomKey 'room1@conference.example') 'M202612' $Rooms
        $m.IsRoom | Should Be $true
        $m.Name | Should Be 'Reports'
        $m.From | Should Be 'Pat Person'
        $m.Conversation | Should Be 'room:room1@conference.example'
    }
    It 'calls a room it has no name for a group chat' {
        (ConvertTo-OmMessage (New-Row 14 'Pat Person' 'Morning' -RoomKey 'other@conference.example') 'M202612' $Rooms).Name | Should Be 'Group chat'
    }
    It 'shows a file by its name' {
        $m = ConvertTo-OmMessage (New-Row 15 'Sam Sample' '' -IsFile 1 -FileName 'plan.xlsx') 'M202612' $Rooms
        $m.IsFile | Should Be $true
        $m.Text | Should Be '[file] plan.xlsx'
    }
    It 'knows sent from received, and read from unread, whatever type the flag comes in' {
        (ConvertTo-OmMessage (New-Row 16 'Me' 'Hi' -Type 'S') 'M202612' $Rooms).Received | Should Be $false
        (ConvertTo-OmMessage (New-Row 17 'Sam Sample' 'Hi' -Unread 0) 'M202612' $Rooms).Unread | Should Be $false
        (ConvertTo-OmMessage (New-Row 18 'Sam Sample' 'Hi' -Unread $true) 'M202612' $Rooms).Unread | Should Be $true
        (ConvertTo-OmMessage (New-Row 19 'Sam Sample' 'Hi' -Unread $false) 'M202612' $Rooms).Unread | Should Be $false
    }
    # 2026-12-24 (after 1.5.2)
    It 'takes the time you read a message over its unread mark' {
        $r = New-Row 20 'Sam Sample' 'Hi' -Unread 1
        $r | Add-Member -NotePropertyName readd -NotePropertyValue '2026-12-22 10:33:01' -Force
        (ConvertTo-OmMessage $r 'M202612' $Rooms).Unread | Should Be $false
        $r.readd = '1900-01-01 00:00:00'
        (ConvertTo-OmMessage $r 'M202612' $Rooms).Unread | Should Be $true
        $r.readd = ''
        (ConvertTo-OmMessage $r 'M202612' $Rooms).Unread | Should Be $true
    }
    It 'tells which chat a row belongs to' {
        Get-OmChatKey ([pscustomobject]@{ user_id = '7'; groupchat_key = '' }) | Should Be 'user:7'
        Get-OmChatKey ([pscustomobject]@{ user_id = ''; groupchat_key = 'room1@conference.example' }) | Should Be 'room:room1@conference.example'
        Get-OmChatKey ([pscustomobject]@{ user_id = '7'; groupchat_key = 'room1@conference.example' }) | Should Be 'room:room1@conference.example'
        Get-OmChatKey ([pscustomobject]@{ user_id = '0'; groupchat_key = $null }) | Should Be ''
        Get-OmChatKey ([pscustomobject]@{ from_name = 'Sam Sample' }) | Should Be ''
    }
}

Describe 'Group-OmConversation and ConvertTo-OmEvent' {
    $msgs = @(
        (ConvertTo-OmMessage (New-Row 1 'Sam Sample' 'First' -Time '09:00:00') 'M202612' $Rooms),
        (ConvertTo-OmMessage (New-Row 2 'Pat Person' 'In the room' -RoomKey 'room1@conference.example' -Time '09:05:00') 'M202612' $Rooms),
        (ConvertTo-OmMessage (New-Row 3 'Sam Sample' 'Second' -Time '09:10:00') 'M202612' $Rooms)
    )
    $convs = @(Group-OmConversation $msgs)

    It 'makes one conversation per person or room, newest first' {
        $convs.Count | Should Be 2
        $convs[0].Name | Should Be 'Sam Sample'
        $convs[0].Count | Should Be 2
        $convs[0].LastText | Should Be 'Second'
        $convs[1].Name | Should Be 'Reports'
        $convs[1].IsRoom | Should Be $true
    }
    It 'gives nothing for no messages' {
        @(Group-OmConversation @()).Count | Should Be 0
    }
    It 'makes an update the cards can show' {
        $e = ConvertTo-OmEvent $convs[0]
        $e.Key | Should Be 'OM:Sam Sample'
        $e.Title | Should Be 'Sam Sample'
        $e.Source | Should Be 'om'
        $e.What | Should Be 'Sent you 2 messages'
        $e.Reason | Should Be 'Output Messenger'
        @($e.Comments).Count | Should Be 2
        $e.Comments[1].Text | Should Be 'Second'
        $e.EntryId | Should Be 'om:M202612:1,M202612:3'
        $e.Url | Should Be ''
    }
    It 'says when the update is from a room' {
        $e = ConvertTo-OmEvent $convs[1]
        $e.Key | Should Be 'OM:Reports'
        $e.Reason | Should Be 'Output Messenger room'
        $e.What | Should Be 'New message in the room'
    }
    It 'tells its own updates from Jira ones' {
        Test-OmEvent (ConvertTo-OmEvent $convs[0]) | Should Be $true
        Test-OmEvent ([pscustomobject]@{ Key = 'OM:Sam Sample'; EntryId = '' }) | Should Be $true
        Test-OmEvent ([pscustomobject]@{ Key = 'REP-1'; EntryId = 'comment-5' }) | Should Be $false
    }
    It 'lists the message ids an update holds' {
        (Get-OmEventIds (ConvertTo-OmEvent $convs[0])) -join ' ' | Should Be 'M202612:1 M202612:3'
        @(Get-OmEventIds ([pscustomobject]@{ EntryId = 'om:test' })).Count | Should Be 0
        @(Get-OmEventIds ([pscustomobject]@{ EntryId = 'comment-5' })).Count | Should Be 0
    }
    It 'sums up unread messages for the briefing' {
        Get-OmSummaryLine $convs '-' | Should Be '3 unread messages - 1 person and 1 room'
        Get-OmSummaryLine @($convs[1]) '-' | Should Be '1 unread message - 1 room'
        Get-OmSummaryLine @() '-' | Should Be 'No unread messages'
    }
}

# ---------------------------------------------------------------- 2026-12-23, after the break tests
Describe 'Messages that are not what was expected' {
    $rooms = @{ r1 = "Made-up`r`nRoom" }
    function New-Row([hashtable]$h) {
        $o = [ordered]@{ log_id = 1; d = '2026-12-23'; t = '09:00:00'; type = 'R'; from_name = 'Sam Sample'; message = 'hi'; is_unread = 1; is_file = 0; file_name = $null; groupchat_key = '' }
        foreach ($k in $h.Keys) { $o[$k] = $h[$k] }
        [pscustomobject]$o
    }
    It 'names a message that has no sender' {
        (ConvertTo-OmMessage (New-Row @{ from_name = $null }) 'M202612' @{}).Name | Should Be 'Unknown sender'
        (ConvertTo-OmMessage (New-Row @{ from_name = '   ' }) 'M202612' @{}).Name | Should Be 'Unknown sender'
        (ConvertTo-OmEvent (Group-OmConversation @(ConvertTo-OmMessage (New-Row @{ from_name = '' }) 'M202612' @{}))[0]).Key | Should Be 'OM:Unknown sender'
    }
    It 'keeps a name on one line and not endless' {
        (ConvertTo-OmMessage (New-Row @{ from_name = "Sam`r`nSample" }) 'M202612' @{}).Name | Should Be 'Sam Sample'
        (ConvertTo-OmMessage (New-Row @{ from_name = ('Name ' * 60) }) 'M202612' @{}).Name.Length | Should Be 80
        (ConvertTo-OmMessage (New-Row @{ groupchat_key = 'r1' }) 'M202612' $rooms).Name | Should Be 'Made-up Room'
    }
    It 'keeps only the start of a huge message' {
        $t = ConvertFrom-OmText ('word ' * 60000)
        ($t.Length -le 4004) | Should Be $true
        $t.EndsWith(' ...') | Should Be $true
    }
    It 'keeps only the start of a huge file name' {
        ((ConvertTo-OmMessage (New-Row @{ is_file = 1; file_name = ('name-' * 100) + '.xlsx' }) 'M202612' @{}).Text.Length -le 210) | Should Be $true
    }
    It 'takes a date it cannot read as now, and does not stop' {
        $m = ConvertTo-OmMessage (New-Row @{ d = 'not a date'; t = '99:99' }) 'M202612' @{}
        ($m.Time -gt (Get-Date).AddMinutes(-1)) | Should Be $true
    }
    It 'survives broken reply JSON' {
        ConvertFrom-OmText '{"UsersMessages":[{"Message":"q"' | Should Be '{"UsersMessages":[{"Message":"q"'
        { ConvertFrom-OmText '{"UsersMessages":"oops","Message":{"a":[1,2]}}' } | Should Not Throw
        { ConvertFrom-OmText '{"UsersMessages":[null,{"Message":null,"IsFile":"maybe"}],"Message":null}' } | Should Not Throw
    }
    It 'suggests replies for a huge message without taking long' {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        @(Get-OmReplySuggestions ('can you call me please? ' * 90000)).Count | Should Be 3
        ($sw.ElapsedMilliseconds -lt 2000) | Should Be $true
    }
}

# These read made-up logs, so they need the SQLite library that comes with Output Messenger; without it they are skipped.
$script:OmTestSqlite = $false
try { $script:OmTestSqlite = [bool](Initialize-OmSqlite (Join-Path $env:TEMP 'JiraTicketWatch-test-sqlite')) } catch { }

Describe 'Reading a log' {
    if (-not $script:OmTestSqlite) {
        It 'needs Output Messenger on this PC' -Skip { }
        return
    }
    $cur = Get-OmTableName (Get-Date)
    $today = (Get-Date).ToString('yyyy-MM-dd')
    $cols = 'created_date TEXT, created_time TEXT, type TEXT, from_name TEXT, message TEXT, is_unread INTEGER, is_file INTEGER, file_name TEXT, groupchat_key TEXT'
    function Invoke-TestSql([string]$Db, [string]$Sql) {
        $con = New-Object System.Data.SQLite.SQLiteConnection("Data Source=$Db;Pooling=False"); $cmd = $null
        try { $con.Open(); $cmd = $con.CreateCommand(); $cmd.CommandText = $Sql; [void]$cmd.ExecuteNonQuery() } finally { if ($cmd) { $cmd.Dispose() }; $con.Dispose() }
    }
    function New-TestLog([string]$Name, [string]$Columns = $cols) {
        $dir = Join-Path $TestDrive $Name; New-Item -ItemType Directory -Force (Join-Path $dir 'Log') | Out-Null
        $p = @{ Dir = $dir; Log = (Join-Path $dir 'Log\OMLog.db3'); Main = (Join-Path $dir 'OM.db3') }
        Invoke-TestSql $p.Log "create table `"$cur`" (log_id INTEGER PRIMARY KEY AUTOINCREMENT, $Columns)"
        $p
    }
    function Add-TestMsg($p, [string]$Text = 'hello', [string]$Day = $today, [int]$Unread = 1, [string]$Table = $cur) {
        Invoke-TestSql $p.Log "insert into `"$Table`" (created_date, created_time, type, from_name, message, is_unread) values ('$Day', '09:00:00', 'R', 'Sam Sample', '$Text', $Unread)"
    }

    It 'starts from the end the first time, then reads what is new' {
        $p = New-TestLog 'first'; Add-TestMsg $p 'old'
        $r0 = Get-OmNewMessages $p '' @{}
        $r0.Mark | Should Be "$cur`:1"
        @($r0.Messages).Count | Should Be 0
        Add-TestMsg $p 'one'; Add-TestMsg $p 'two'
        $r = Get-OmNewMessages $p $r0.Mark @{}
        @($r.Messages).Count | Should Be 2
        $r.Mark | Should Be "$cur`:3"
    }
    It 'starts again from the end when the mark is past the end of the log' {
        $p = New-TestLog 'past'; Add-TestMsg $p 'a'; Add-TestMsg $p 'b'
        $r = Get-OmNewMessages $p "$cur`:9999" @{}
        $r.Reset | Should Be $true
        $r.Mark | Should Be "$cur`:2"
        Add-TestMsg $p 'new'
        @((Get-OmNewMessages $p $r.Mark @{}).Messages).Count | Should Be 1
    }
    It 'starts again from the end when the mark names a month the log does not have yet' {
        $p = New-TestLog 'future'; Add-TestMsg $p 'a'
        $r = Get-OmNewMessages $p 'M209901:5' @{}
        $r.Reset | Should Be $true
        $r.Mark | Should Be "$cur`:1"
    }
    It 'passes over messages from before the day asked for, and still moves the mark to the end' {
        $p = New-TestLog 'since'
        1..5 | ForEach-Object { Add-TestMsg $p 'old' '2020-01-01' }
        Add-TestMsg $p 'new'
        $r = Get-OmNewMessages $p "$cur`:0" @{} (Get-Date).Date
        @($r.Messages).Count | Should Be 1
        $r.Mark | Should Be "$cur`:6"
    }
    It 'reads a log without the columns for files and rooms' {
        $p = New-TestLog 'layout' 'created_date TEXT, created_time TEXT, type TEXT, from_name TEXT, message TEXT, is_unread INTEGER'
        Add-TestMsg $p 'plain'
        $r = Get-OmNewMessages $p "$cur`:0" @{}
        @($r.Messages).Count | Should Be 1
        @($r.Messages)[0].IsRoom | Should Be $false
        @(Get-OmUnread $p 14 @{}).Count | Should Be 1
    }
    It 'says so in plain words when an essential column is missing' {
        $p = New-TestLog 'broken' 'created_date TEXT, created_time TEXT, type TEXT, from_name TEXT, message TEXT'
        Invoke-TestSql $p.Log "insert into `"$cur`" (created_date, created_time, type, from_name, message) values ('$today', '09:00:00', 'R', 'Sam Sample', 'x')"
        $said = ''
        try { [void](Get-OmNewMessages $p "$cur`:0" @{}) } catch { $said = $_.Exception.Message }
        ($said -like '*layout this app does not know*is_unread*') | Should Be $true
    }
    It 'tells which messages are still unread, for many cards at once' {
        $p = New-TestLog 'unread'; Add-TestMsg $p 'a' $today 1; Add-TestMsg $p 'b' $today 0; Add-TestMsg $p 'c' $today 1
        $ids = @(Get-OmUnreadIds $p @("$cur`:1", "$cur`:2", "$cur`:3", 'M199901:1', 'nonsense'))
        ($ids -join ',') | Should Be "$cur`:1,$cur`:3"
        Get-OmUnreadCount $p @("$cur`:2") | Should Be 0
    }
    It 'takes any number of days for the briefing' {
        $p = New-TestLog 'days'; Add-TestMsg $p 'a'
        @(Get-OmUnread $p 99999999 @{}).Count | Should Be 1
        @(Get-OmUnread $p -5 @{}).Count | Should Be 1
    }
    It 'does not keep the log open after reading it' {
        $p = New-TestLog 'handle'; Add-TestMsg $p 'a'
        [void](Get-OmNewMessages $p "$cur`:0" @{}); [void](Get-OmUnread $p 14 @{}); [void](Get-OmRooms $p)
        { $fs = [IO.File]::Open($p.Log, 'Open', 'ReadWrite', 'None'); $fs.Dispose() } | Should Not Throw
    }
    It 'gives up quickly on a log that is locked' {
        $p = New-TestLog 'locked'; Add-TestMsg $p 'a'
        $con = New-Object System.Data.SQLite.SQLiteConnection("Data Source=$($p.Log);Pooling=False"); $con.Open()
        $cmd = $con.CreateCommand(); $cmd.CommandText = 'BEGIN EXCLUSIVE'; [void]$cmd.ExecuteNonQuery()
        $sw = [Diagnostics.Stopwatch]::StartNew(); $threw = $false
        try { [void](Get-OmTables $p) } catch { $threw = $true } finally { $cmd.Dispose(); $con.Dispose() }
        $threw | Should Be $true
        ($sw.ElapsedMilliseconds -lt 1500) | Should Be $true
    }
    It 'does not make a new file when the log is gone' {
        $p = New-TestLog 'gone'; Remove-Item $p.Log -Force
        $threw = $false
        try { [void](Get-OmTables $p) } catch { $threw = $true }
        $threw | Should Be $true
        (Test-Path $p.Log) | Should Be $false
    }

    # 2026-12-24 (after 1.5.2): Output Messenger now and then leaves its unread mark on a message for good. Such a
    # message stayed in the briefing whatever you did. These logs have the two extra columns that tell.
    $cols2 = "$cols, user_id INTEGER, message_read_date TEXT"
    $never = '1900-01-01 00:00:00'
    function Add-TestRow($p, [string]$Type = 'R', [int]$Unread = 1, [string]$User = '7', [string]$Room = '', [string]$ReadDate = $never, [string]$Table = $cur) {
        $u = if ($User) { $User } else { 'null' }
        $g = if ($Room) { "'$Room'" } else { 'null' }
        Invoke-TestSql $p.Log "insert into `"$Table`" (created_date, created_time, type, from_name, message, is_unread, user_id, groupchat_key, message_read_date) values ('$today', '09:00:00', '$Type', 'Sam Sample', 'hello', $Unread, $u, $g, '$ReadDate')"
    }
    It 'keeps a message unread while nothing says otherwise' {
        $p = New-TestLog 'really' $cols2
        Add-TestRow $p 'S' 0; Add-TestRow $p 'R' 0 -ReadDate "$today 08:00:00"; Add-TestRow $p 'R' 1
        @(Get-OmUnread $p 14 @{}).Count | Should Be 1
        (@(Get-OmUnreadIds $p @("$cur`:1", "$cur`:2", "$cur`:3")) -join ',') | Should Be "$cur`:3"
    }
    It 'takes a message as read when the log has the time you read it, whatever its unread mark says' {
        $p = New-TestLog 'readdate' $cols2
        Add-TestRow $p 'R' 1 -ReadDate "$today 09:00:06"
        @(Get-OmUnread $p 14 @{}).Count | Should Be 0
        @(Get-OmUnreadIds $p @("$cur`:1")).Count | Should Be 0
        @((Get-OmNewMessages $p "$cur`:0" @{}).Messages)[0].Unread | Should Be $false
    }
    It 'takes a message as read once you have written in that chat after it' {
        $p = New-TestLog 'wrote' $cols2
        Add-TestRow $p 'R' 1; Add-TestRow $p 'S' 1
        @(Get-OmUnread $p 14 @{}).Count | Should Be 0
        @(Get-OmUnreadIds $p @("$cur`:1")).Count | Should Be 0
    }
    It 'takes a message as read once a later message in that chat has the time you read it' {
        $p = New-TestLog 'later' $cols2
        Add-TestRow $p 'R' 1; Add-TestRow $p 'R' 0 -ReadDate "$today 09:05:00"
        @(Get-OmUnread $p 14 @{}).Count | Should Be 0
        @(Get-OmUnreadIds $p @("$cur`:1")).Count | Should Be 0
    }
    It 'keeps it unread when what came later is in another chat' {
        $p = New-TestLog 'other' $cols2
        Add-TestRow $p 'R' 1 -User '7'
        Add-TestRow $p 'S' 0 -User '8'; Add-TestRow $p 'R' 0 -User '8' -ReadDate "$today 09:05:00"
        Add-TestRow $p 'S' 0 -User '' -Room 'room1@conference.example'
        @(Get-OmUnread $p 14 @{}).Count | Should Be 1
        (@(Get-OmUnreadIds $p @("$cur`:1")) -join ',') | Should Be "$cur`:1"
    }
    It 'does the same for a room' {
        $p = New-TestLog 'room' $cols2
        Add-TestRow $p 'R' 1 -User '' -Room 'room1@conference.example'
        Add-TestRow $p 'R' 1 -User '' -Room 'room2@conference.example'
        Add-TestRow $p 'S' 0 -User '' -Room 'room1@conference.example'
        $left = @(Get-OmUnread $p 14 @{})
        $left.Count | Should Be 1
        $left[0].RoomKey | Should Be 'room2@conference.example'
        (@(Get-OmUnreadIds $p @("$cur`:1", "$cur`:2")) -join ',') | Should Be "$cur`:2"
    }
    It 'sees what you wrote in a later month too' {
        $p = New-TestLog 'months' $cols2
        $next = Get-OmTableName (Get-Date).AddMonths(1)
        Invoke-TestSql $p.Log "create table `"$next`" (log_id INTEGER PRIMARY KEY AUTOINCREMENT, $cols2)"
        Add-TestRow $p 'R' 1; Add-TestRow $p 'S' 0 -Table $next
        @(Get-OmUnread $p 14 @{}).Count | Should Be 0
        @(Get-OmUnreadIds $p @("$cur`:1")).Count | Should Be 0
    }
    It 'does not take your own earlier message for a later one' {
        $p = New-TestLog 'before' $cols2
        Add-TestRow $p 'S' 0; Add-TestRow $p 'R' 0 -ReadDate "$today 08:00:00"; Add-TestRow $p 'R' 1; Add-TestRow $p 'R' 1
        @(Get-OmUnread $p 14 @{}).Count | Should Be 2
    }
}

# 2026-12-23 (after 1.5.1): Clear viewed chats
Describe 'Viewed chats' {
    $unread = @{ 'M202612:12' = $true }
    It 'is viewed when none of its messages is unread any more' {
        Test-OmEntryViewed 'om:M202612:10,M202612:11' $unread | Should Be $true
        Test-OmEntryViewed 'om:M202612:10' @{} | Should Be $true
        Test-OmEntryViewed 'om:M202612:10' $null | Should Be $true
    }
    It 'is not viewed while one of its messages is unread' {
        Test-OmEntryViewed 'om:M202612:11,M202612:12' $unread | Should Be $false
        Test-OmEntryViewed 'om:M202612:12' $unread | Should Be $false
    }
    It 'never takes a row without message ids, or a ticket row, as viewed' {
        Test-OmEntryViewed 'om:sample' @{} | Should Be $false
        Test-OmEntryViewed 'om:' @{} | Should Be $false
        Test-OmEntryViewed '10234' @{} | Should Be $false
        Test-OmEntryViewed '' @{} | Should Be $false
    }
    It 'lists the viewed rows once each, in the order given' {
        $ids = @('om:M202612:10', 'om:M202612:12', 'om:sample', 'om:M202612:13,M202612:14', 'om:M202612:10', '10234')
        $v = @(Get-OmViewedEntryIds $ids $unread)
        ($v -join ' | ') | Should Be 'om:M202612:10 | om:M202612:13,M202612:14'
    }
    It 'gives nothing for no rows' {
        @(Get-OmViewedEntryIds @() @{}).Count | Should Be 0
    }
}
