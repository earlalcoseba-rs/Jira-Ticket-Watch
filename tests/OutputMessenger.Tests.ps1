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
