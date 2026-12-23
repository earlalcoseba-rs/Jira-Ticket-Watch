# Pester 3.4 tests for JiraEvents.ps1 (run: Invoke-Pester .\tests)
. (Join-Path $PSScriptRoot '..\JiraEvents.ps1')

$Arrow = [string][char]0x2192
$Dot   = [string][char]0x00B7
$Adf   = { param($n) 'text' }

function New-JiraTime([int]$MinutesAgo) {
    # Jira style: 2026-12-17T10:00:00.000-0500
    ((Get-Date).AddMinutes(-$MinutesAgo).ToString('yyyy-MM-ddTHH:mm:ss.fffzzz')) -replace ':(\d\d)$', '$1'
}
function New-Person([string]$Name, [string]$Id) { [pscustomobject]@{ displayName = $Name; accountId = $Id } }
function New-Comment($Id, $Name, $AccountId, [int]$MinutesAgo, [string]$MentionId) {
    $para = @([pscustomobject]@{ type = 'text'; text = 'hello' })
    if ($MentionId) { $para += [pscustomobject]@{ type = 'mention'; attrs = [pscustomobject]@{ id = $MentionId; text = '@someone' } } }
    $body = [pscustomobject]@{ type = 'doc'; content = @([pscustomobject]@{ type = 'paragraph'; content = $para }) }
    [pscustomobject]@{ id = "$Id"; author = (New-Person $Name $AccountId); created = (New-JiraTime $MinutesAgo); body = $body; jsdPublic = $true }
}
function New-History($Id, $Name, $AccountId, [int]$MinutesAgo, $Items) {
    [pscustomobject]@{ id = "$Id"; author = (New-Person $Name $AccountId); created = (New-JiraTime $MinutesAgo); items = @($Items) }
}
function New-Item2($Field, $From, $To, $FromId, $ToId) {
    [pscustomobject]@{ field = $Field; fromString = $From; toString = $To; from = $FromId; to = $ToId }
}
function New-Issue([string]$Key = 'REP-1') {
    [pscustomobject]@{ key = $Key; fields = [pscustomobject]@{ summary = 'Fee import'; status = [pscustomobject]@{ name = 'Open' }; project = [pscustomobject]@{ key = $Key.Split('-')[0] } } }
}
function New-Settings([bool]$Mentions = $true, [string[]]$Ignore = @()) {
    [pscustomobject]@{ JiraSite = 'x.atlassian.net'; AlwaysIncludeProjects = @('HELPDESK'); IncludeMentionsOnOtherTickets = $Mentions; IgnoreActors = $Ignore }
}
$Me = @{ Name = 'Earl A'; AccountId = 'acc-me' }
function New-Mine([string]$Key = 'REP-1', [string[]]$Roles = @('assignee')) {
    @{ $Key = [pscustomobject]@{ Key = $Key; Roles = $Roles; Summary = 'Fee import'; Status = 'Open'; Source = 'jira' } }
}
function Invoke-Event($Issue, $Comments = @(), $Histories = @(), $Tickets = @{}, $Settings = (New-Settings), $Shown = @{}, $Since = (Get-Date).AddMinutes(-10)) {
    Get-JiraChangeEvent -Issue $Issue -Comments $Comments -Histories $Histories -Since $Since -Me $Me -Tickets $Tickets -Settings $Settings -Shown $Shown -Arrow $Arrow -Dot $Dot -ConvertAdf $Adf
}

Describe 'Get-WatchJql' {
    It 'builds the query with the always-included projects' {
        Get-WatchJql @('HELPDESK') 7 | Should BeExactly '(assignee = currentUser() OR reporter = currentUser() OR assignee was currentUser() OR watcher = currentUser() OR project in (HELPDESK)) AND updated >= -7m ORDER BY updated ASC'
    }
    It 'leaves out the project clause when there are none' {
        Get-WatchJql @() 7 | Should Not Match 'project in'
    }
}

Describe 'Test-AdfMentions' {
    $c = New-Comment 1 'Sam' 'acc-sam' 1 'acc-1'
    It 'finds a nested mention'        { Test-AdfMentions $c.body 'acc-1' | Should Be $true }
    It 'ignores mentions of others'    { Test-AdfMentions $c.body 'acc-2' | Should Be $false }
    It 'handles an empty body'         { Test-AdfMentions $null 'acc-1' | Should Be $false }
}

Describe 'Format-ChangeItems' {
    It 'skips Rank' { @(Format-ChangeItems @(New-Item2 'Rank' 'a' 'b') $Arrow).Count | Should Be 0 }
    It 'shows a status change' { Format-ChangeItems @(New-Item2 'status' 'To Do' 'Done') $Arrow | Should BeExactly "Status: To Do $Arrow Done" }
    It 'shows who was added to a people list' { Format-ChangeItems @(New-Item2 'Watchers' 'A, B' 'A, B, C') $Arrow | Should BeExactly 'Watchers: added C' }
}

Describe 'Get-JiraChangeEvent' {
    It 'returns nothing for my own comment' {
        Invoke-Event (New-Issue) -Comments @(New-Comment 1 'Earl A' 'acc-me' 1) -Tickets (New-Mine) | Should BeNullOrEmpty
    }
    It "groups a ticket's updates into one event" {
        $cs = @((New-Comment 1 'Sam' 'acc-sam' 5), (New-Comment 2 'Ana' 'acc-ana' 4), (New-Comment 3 'Sam' 'acc-sam' 2))
        $hs = @(New-History 9 'Ana' 'acc-ana' 1 (New-Item2 'status' 'Open' 'Done'))
        $e = Invoke-Event (New-Issue) -Comments $cs -Histories $hs -Tickets (New-Mine)
        @($e).Count | Should Be 1
        @($e.Comments).Count | Should Be 3
        $e.Changes -contains "Status: Open $Arrow Done" | Should Be $true
        $e.Actor | Should Be 'Ana'
        $e.Reason | Should Be 'Assigned to you'
        $e.Url | Should Be 'https://x.atlassian.net/browse/REP-1'
        $e.What | Should Be 'Ana added a comment and made changes'
    }
    It 'shows a comment only once across checks' {
        $shown = @{}; $cs = @(New-Comment 1 'Sam' 'acc-sam' 1)
        Invoke-Event (New-Issue) -Comments $cs -Tickets (New-Mine) -Shown $shown | Should Not BeNullOrEmpty
        Invoke-Event (New-Issue) -Comments $cs -Tickets (New-Mine) -Shown $shown | Should BeNullOrEmpty
    }
    It 'ignores items older than Since' {
        Invoke-Event (New-Issue) -Comments @(New-Comment 1 'Sam' 'acc-sam' 30) -Tickets (New-Mine) | Should BeNullOrEmpty
    }
    It 'assigned to me' {
        $hs = @(New-History 5 'Sam' 'acc-sam' 1 (New-Item2 'assignee' 'Sam' 'Earl A' 'acc-sam' 'acc-me'))
        $e = Invoke-Event (New-Issue 'REP-2') -Histories $hs
        $e.Reason | Should Be 'Assigned to you'
        $e.RoleChange | Should Be 'add-assignee'
    }
    It 'reassigned away' {
        $hs = @(New-History 5 'Sam' 'acc-sam' 1 (New-Item2 'assignee' 'Earl A' 'Sam' 'acc-me' 'acc-sam'))
        $e = Invoke-Event (New-Issue) -Histories $hs -Tickets (New-Mine)
        $e.Reason | Should Be 'Reassigned from you to Sam'
        $e.RoleChange | Should Be 'remove-assignee'
    }
    It 'watched-only ticket needs a mention' {
        Invoke-Event (New-Issue 'REP-3') -Comments @(New-Comment 1 'Sam' 'acc-sam' 1) | Should BeNullOrEmpty
        (Invoke-Event (New-Issue 'REP-3') -Comments @(New-Comment 2 'Sam' 'acc-sam' 1 'acc-me')).Reason | Should Be 'Mentioned you'
        Invoke-Event (New-Issue 'REP-3') -Comments @(New-Comment 3 'Sam' 'acc-sam' 1 'acc-me') -Settings (New-Settings $false) | Should BeNullOrEmpty
    }
    It 'watched-only ticket with a mention of someone else gives nothing' {
        Invoke-Event (New-Issue 'REP-3') -Comments @(New-Comment 1 'Sam' 'acc-sam' 1 'acc-ana') | Should BeNullOrEmpty
    }
    It 'mention on my own ticket prefixes the reason' {
        (Invoke-Event (New-Issue) -Comments @(New-Comment 1 'Sam' 'acc-sam' 1 'acc-me') -Tickets (New-Mine)).Reason | Should BeExactly "Mentioned you $Dot Assigned to you"
    }
    It 'HELPDESK ticket counts' {
        (Invoke-Event (New-Issue 'HELPDESK-7') -Comments @(New-Comment 1 'IT' 'acc-it' 1)).Reason | Should Be 'Your HELPDESK request'
    }
    It 'IgnoreActors drops ordinary updates but not assignment' {
        $s = New-Settings $true @('Automation for Jira')
        Invoke-Event (New-Issue) -Comments @(New-Comment 1 'Automation for Jira' 'acc-bot' 1) -Tickets (New-Mine) -Settings $s | Should BeNullOrEmpty
        $hs = @(New-History 5 'Automation for Jira' 'acc-bot' 1 (New-Item2 'assignee' '' 'Earl A' $null 'acc-me'))
        (Invoke-Event (New-Issue 'REP-4') -Histories $hs -Settings $s).Reason | Should Be 'Assigned to you'
    }
}

Describe 'Get-ScanProblem' {
    It 'explains a sign-in failure' {
        $err = [pscustomobject]@{ Exception = [pscustomobject]@{ Message = '401'; Response = [pscustomobject]@{ StatusCode = 401 } } }
        Get-ScanProblem $err | Should Be 'Jira sign-in failed'   # 2026-12-17: the app opens its sign-in window instead of naming a script
    }
    It 'retries anything else' {
        $err = [pscustomobject]@{ Exception = [pscustomobject]@{ Message = 'The remote name could not be resolved'; Response = $null } }
        Get-ScanProblem $err | Should Be 'Problem reaching Jira (retrying)'
    }
}

# 2026-12-23, after the break tests: settings.json values of the wrong kind
Describe 'ConvertTo-SettingFlag' {
    It 'keeps true and false' {
        ConvertTo-SettingFlag $true | Should Be $true
        ConvertTo-SettingFlag $false $true | Should Be $false
    }
    It 'reads "false" in quotes as false, not as some text' {
        ConvertTo-SettingFlag 'false' $true | Should Be $false
        ConvertTo-SettingFlag ' No ' $true | Should Be $false
        ConvertTo-SettingFlag 'off' $true | Should Be $false
        ConvertTo-SettingFlag '0' $true | Should Be $false
        ConvertTo-SettingFlag 0 $true | Should Be $false
    }
    It 'reads true, yes, on and 1 as true' {
        ConvertTo-SettingFlag 'TRUE' | Should Be $true
        ConvertTo-SettingFlag 'yes' | Should Be $true
        ConvertTo-SettingFlag 'on' | Should Be $true
        ConvertTo-SettingFlag 1 | Should Be $true
    }
    It 'gives the built-in value for anything else' {
        ConvertTo-SettingFlag $null $true | Should Be $true
        ConvertTo-SettingFlag '' $true | Should Be $true
        ConvertTo-SettingFlag 'maybe' $false | Should Be $false
        ConvertTo-SettingFlag 'maybe' $true | Should Be $true
    }
}

Describe 'ConvertTo-SettingNumber' {
    It 'keeps a number' {
        ConvertTo-SettingNumber 30 5 | Should Be 30
        ConvertTo-SettingNumber 0.85 1 | Should Be 0.85
    }
    It 'takes a number in quotes' {
        ConvertTo-SettingNumber '4' 5 | Should Be 4
        ConvertTo-SettingNumber ' 0.5 ' 1 | Should Be 0.5
        ConvertTo-SettingNumber '-3' 5 | Should Be -3
    }
    It 'gives the built-in value for a word, nothing, or a list' {
        ConvertTo-SettingNumber 'fast' 30 | Should Be 30
        ConvertTo-SettingNumber '' 30 | Should Be 30
        ConvertTo-SettingNumber $null 12 | Should Be 12
        ConvertTo-SettingNumber @(1, 2) 12 | Should Be 12
        ConvertTo-SettingNumber 'NaN' 12 | Should Be 12
    }
}
