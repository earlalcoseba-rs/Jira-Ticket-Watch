<#
  Jira Ticket Watch - which Jira updates become notifications, and why.
  Pure functions: no web calls, no files, no windows. JiraTicketWatch.ps1 fetches from Jira and
  passes the results in; tests\JiraEvents.Tests.ps1 checks the rules.
#>

# Jira times look like 2026-12-15T12:22:11.123-0500
function ConvertFrom-JiraTime([string]$s) {
    [datetimeoffset]::Parse(($s -replace '([+-]\d\d)(\d\d)$', '$1:$2')).LocalDateTime
}

# the search that finds tickets changed in the last few minutes which might be yours
function Get-WatchJql([string[]]$AlwaysIncludeProjects, [int]$Minutes) {
    $who = 'assignee = currentUser() OR reporter = currentUser() OR assignee was currentUser() OR watcher = currentUser()'
    $projects = @($AlwaysIncludeProjects | Where-Object { $_ })
    if ($projects.Count) { $who += " OR project in ($($projects -join ', '))" }
    "($who) AND updated >= -${Minutes}m ORDER BY updated ASC"
}

# Jira changelog items as short lines, e.g. "Status: In Progress -> Done"
function Format-ChangeItems($Items, [string]$Arrow) {
    foreach ($it in @($Items)) {
        if (-not $it -or $it.field -in 'Rank', 'RemoteIssueLink', 'WorklogId') { continue }
        $name = (Get-Culture).TextInfo.ToTitleCase([string]$it.field)
        if ($it.field -in 'description', 'Comment', 'environment') { "$name edited"; continue }
        $old = [string]$it.fromString; $new = [string]$it.toString
        # people lists (Request Participants, Watchers...): show only who was added or removed
        if ($old -match ', ' -or $new -match ', ') {
            $o = @($old -split ',\s*' | Where-Object { $_ }); $n = @($new -split ',\s*' | Where-Object { $_ })
            $added = @($n | Where-Object { $o -notcontains $_ }); $gone = @($o | Where-Object { $n -notcontains $_ })
            $parts = @(); if ($added.Count) { $parts += 'added ' + ($added -join ', ') }; if ($gone.Count) { $parts += 'removed ' + ($gone -join ', ') }
            if ($parts.Count) { "${name}: " + ($parts -join '; ') }
            continue
        }
        if ($old.Length -gt 60) { $old = $old.Substring(0, 57) + '...' }
        if ($new.Length -gt 60) { $new = $new.Substring(0, 57) + '...' }
        if (-not $old) { "${name}: $new" } elseif (-not $new) { "${name}: removed $old" } else { "${name}: $old $Arrow $new" }
    }
}

# true when a comment (Atlassian Document Format) @mentions the given Jira account
function Test-AdfMentions($Body, [string]$AccountId) {
    if ($null -eq $Body -or -not $AccountId) { return $false }
    if ([string]$Body.type -eq 'mention' -and [string]$Body.attrs.id -eq $AccountId) { return $true }
    foreach ($c in @($Body.content)) { if ($c -and (Test-AdfMentions $c $AccountId)) { return $true } }
    $false
}

function Get-RoleText($t) {
    if (-not $t) { return '' }
    $r = @($t.Roles)
    if ($r -contains 'assignee' -and $r -contains 'reporter') { return 'Assigned to you, you reported it' }
    if ($r -contains 'assignee') { return 'Assigned to you' }
    if ($r -contains 'reporter') { return 'You reported it' }
    return 'On your list'
}

function Test-IsMe($Person, $Me) {
    if (-not $Person) { return $false }
    if ($Me.AccountId -and $Person.accountId) { return [string]$Person.accountId -eq [string]$Me.AccountId }
    [bool]$Me.Name -and [string]$Person.displayName -eq [string]$Me.Name
}

# One ticket's new comments and changes since $Since (made by others, not shown before) -> one event, or $null.
# Ids it looks at are added to $Shown, so overlapping checks never show the same thing twice.
function Get-JiraChangeEvent($Issue, $Comments, $Histories, [datetime]$Since, $Me, [hashtable]$Tickets, $Settings, [hashtable]$Shown, [string]$Arrow, [string]$Dot, [scriptblock]$ConvertAdf) {
    $key = [string]$Issue.key
    $new = New-Object System.Collections.ArrayList
    foreach ($c in @($Comments)) {
        if (-not $c) { continue }
        $t = ConvertFrom-JiraTime $c.created
        if ($t -lt $Since -or $Shown.ContainsKey("c$($c.id)")) { continue }
        $Shown["c$($c.id)"] = $t.ToString('o')
        if (Test-IsMe $c.author $Me) { continue }
        [void]$new.Add([pscustomobject]@{ Kind = 'comment'; Time = $t; Author = [string]$c.author.displayName; Item = $c })
    }
    foreach ($h in @($Histories)) {
        if (-not $h) { continue }
        $t = ConvertFrom-JiraTime $h.created
        if ($t -lt $Since -or $Shown.ContainsKey("h$($h.id)")) { continue }
        $Shown["h$($h.id)"] = $t.ToString('o')
        if (Test-IsMe $h.author $Me) { continue }
        [void]$new.Add([pscustomobject]@{ Kind = 'change'; Time = $t; Author = [string]$h.author.displayName; Item = $h })
    }
    if ($new.Count -eq 0) { return $null }
    $new = @($new | Sort-Object Time)
    $latest = $new[-1]
    $comments = @($new | Where-Object Kind -eq 'comment')
    $changes  = @($new | Where-Object Kind -eq 'change')

    # why it is yours (same rules and words as Jira Mail Watcher)
    $t = $Tickets[$key]
    $reason = $null; $roleChange = $null
    foreach ($h in $changes) {
        foreach ($it in @($h.Item.items | Where-Object { $_.field -eq 'assignee' })) {
            $toMe   = ($Me.AccountId -and [string]$it.to -eq $Me.AccountId) -or ($Me.Name -and [string]$it.toString -eq $Me.Name)
            $fromMe = ($Me.AccountId -and [string]$it.from -eq $Me.AccountId) -or ($Me.Name -and [string]$it.fromString -eq $Me.Name)
            if ($toMe) { $reason = 'Assigned to you'; $roleChange = 'add-assignee' }
            elseif ($fromMe) {
                $to = if ($it.toString) { [string]$it.toString } else { 'Unassigned' }
                $reason = "Reassigned from you to $to"; $roleChange = 'remove-assignee'
            }
        }
    }
    $project = [string]$Issue.fields.project.key
    if (-not $project) { $project = $key.Split('-')[0] }
    if (-not $reason -and $t) { $reason = Get-RoleText $t }
    if (-not $reason -and @($Settings.AlwaysIncludeProjects) -contains $project) { $reason = "Your $project request" }
    $mentioned = [bool]@($comments | Where-Object { Test-AdfMentions $_.Item.body $Me.AccountId }).Count
    if ($mentioned) {
        if ($reason) { $reason = "Mentioned you $Dot $reason" }
        elseif ($Settings.IncludeMentionsOnOtherTickets) { $reason = 'Mentioned you' }
    }
    if (-not $reason) { return $null }
    if (@($Settings.IgnoreActors) -contains $latest.Author -and -not $roleChange) { return $null }   # (un)assigning you always shows

    $what = if ($comments.Count -and $changes.Count) { 'added a comment and made changes' } elseif ($comments.Count) { 'added a comment' } else { 'made changes' }
    [pscustomobject]@{
        Time       = $latest.Time
        Key        = $key
        Actor      = $latest.Author
        What       = "$($latest.Author) $what"
        Changes    = @(foreach ($h in $changes) { Format-ChangeItems $h.Item.items $Arrow })
        Comments   = @(foreach ($c in $comments) {
                $text = (([string](& $ConvertAdf $c.Item.body)) -replace "[ \t]+\r?\n", "`n" -replace "(\r?\n){3,}", "`n`n").Trim()
                [pscustomobject]@{ Author = $c.Author; Text = $text; Internal = ($c.Item.jsdPublic -eq $false) }
            })
        Summary    = [string]$Issue.fields.summary
        Reason     = $reason
        Subject    = ''
        EntryId    = ''
        Url        = "https://$($Settings.JiraSite)/browse/$key"
        RoleChange = $roleChange
    }
}

# what the tray says when the Jira search fails
function Get-ScanProblem($ErrorRecord) {
    $code = 0
    try { $code = [int]$ErrorRecord.Exception.Response.StatusCode } catch { }
    # if ($code -eq 401 -or $code -eq 403) { return 'Jira sign-in failed. Run Set-JiraToken.ps1' }   # before 2026-12-17
    if ($code -eq 401 -or $code -eq 403) { return 'Jira sign-in failed' }   # the app then opens its sign-in window
    'Problem reaching Jira (retrying)'
}

# ---------------------------------------------------------------- settings values (added 2026-12-23, after the break tests)
# What settings.json holds is whatever was typed into it. These make a value the kind the app expects, and give the
# built-in value back when they cannot tell.

# true/false. "false" in quotes used to count as true (any text does in PowerShell), which turned a setting ON for
# someone who had written it off.
function ConvertTo-SettingFlag($Value, [bool]$Default = $false) {
    if ($Value -is [bool]) { return $Value }
    if ($null -eq $Value) { return $Default }
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal]) { return ($Value -ne 0) }
    $t = ([string]$Value).Trim().ToLowerInvariant()
    if (@('true', 'yes', 'on', '1') -contains $t) { return $true }
    if (@('false', 'no', 'off', '0') -contains $t) { return $false }
    $Default
}

# a number. A number in quotes is taken as that number; a word, nothing at all, or a list gives the built-in value.
function ConvertTo-SettingNumber($Value, $Default) {
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal]) { return $Value }
    if ($Value -isnot [string]) { return $Default }
    $n = 0.0
    if ([double]::TryParse($Value.Trim(), [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n) -and -not [double]::IsNaN($n) -and -not [double]::IsInfinity($n)) {
        if ($n -eq [Math]::Floor($n) -and [Math]::Abs($n) -lt 2000000000) { return [int]$n }
        return $n
    }
    $Default
}
