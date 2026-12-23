# Jira Ticket Watch

A small tray app that checks Jira every 30 seconds and shows a notification card when someone comments on or changes a ticket **assigned to you or reported by you**. It gets everything straight from Jira, so Outlook doesn't need to be open.

**How it differs from Jira Mail Watcher** (`..\Jira Mail Watcher`): that app read Jira's emails in classic Outlook and did nothing while Outlook was closed. This one asks Jira directly, so it also works for teammates on the new Outlook or Outlook on the web. It needs the Jira token (Jira Mail Watcher could run without it). Running both at once gives you two cards for every update.

## Notification cards
- Cards appear in the bottom-right corner and **stay until you close them**: the **×**, **Open ticket** (opens Jira and closes the card), or **Dismiss all**.
- New cards stack **on top** of older ones. Each ticket gets one card; more updates on the same ticket are added to its card ("2 updates · latest 4:50 PM").
- **Show more** opens the whole comment and every field change in the card; long notes scroll. **Show less** folds it back.
- Up to 5 cards show at once (`MaxVisibleCards` in Settings). Older ones wait behind a "+N more" line; clicking it opens Recent updates.
- During **Do not disturb**, a presentation or a full-screen app, cards are held and appear afterwards.
- Cards you haven't closed come back after a restart or sign-in.
- A sound plays when a card appears (`CardSound: false` turns it off). To go back to Windows notifications, set `NotificationStyle` to `toasts`.
- **Light or dark:** tray icon > **Theme** > Light, Dark or Match Windows (or `Theme` in Settings: `light`, `dark`, `system`). Open cards and the briefing switch right away.

## Sharing it with the team
- Share **`Team package\Jira Ticket Watch.zip`**, for example as a OneDrive link or in Teams. Teammates unzip it and double-click **Setup.cmd**. Setup copies the app to their own `%LOCALAPPDATA%\Programs\Jira Ticket Watch`, starts it at sign-in and now, and the app's Sign in to Jira window takes their site, email and own API token. Their name and tickets come from Jira. The zip's README is the guide for them.
- The zip holds none of your files (no settings, ticket list, token or history), and the build checks for that.
- **After you change the app,** rebuild the zip with `Build-TeamPackage.ps1` and share it again. Teammates update by running Setup.cmd from the new zip, and their settings and token are kept.
- The team files (Setup, Uninstall, guide) live in the `team\` folder.
- Don't run the team Setup on your own PC. It would switch your sign-in shortcut to a second installed copy.

## Morning briefing
- **Monday to Friday at 8:00 AM** a briefing appears in the bottom-right corner (notification cards stack above it). If the PC was off or asleep at 8, it appears the first time the app runs after that on a weekday. Once a day.
- It lists every **open ticket assigned to you or reported by you**, overdue first, then by due date, then priority.
- **Top summary:** how many are open, overdue, due in the next 7 days and waiting on you; what's due next; which tickets wait on you; which have had no activity for a week.
- **Each ticket:** key, title, status, priority, whether it's assigned to you or you reported it, and **what was last done**: who, when, and the comment or change. Hover over that line for the whole comment. Click a ticket to open it.
- **Colors:** the **left bar** is the priority (dark red Highest, orange High, amber Medium, blue-gray Low). The **label** is the due date: red when overdue, orange for today or tomorrow, yellow within the week, gray later.
- **Waiting on you** means the newest comment is from someone else (Jira's automation doesn't count).
- Open it any time with **Daily brief…** in the tray menu (before 1.4.0: **Today's briefing…**, which showed the popup); the popup's **Refresh** still loads it again. It needs the Jira token. Settings: `Briefing` (true/false), `BriefingTime`, `BriefingWeekdaysOnly`, `BriefingOpacity`, `BriefingJql`.

## Output Messenger (1.5.0, 2026-12-23)
Off until you turn it on: **Settings… > Output Messenger > Show my unread Output Messenger messages** (`OutputMessenger` in `settings.json`). On a PC without Output Messenger nothing happens.
- **What it does:** a message you received and haven't read yet becomes a **purple card** (purple background, a speech-bubble icon, an **Open chat** button), one card per person or room, so it is never taken for a Jira update. It is also a purple row in **Recent updates**, and the briefing and the Daily brief tab list who has unread messages for you.
- **Cards close by themselves** once you read the message in Output Messenger. **Open chat** brings Output Messenger to the front. **Later** works as on other cards. No sound, since Output Messenger made its own. In Focus mode they wait for the end.
- **Every message is listed, viewed or not (1.5.2, 2026-12-23):** before, a message you had already viewed in Output Messenger by the time of the next check (the chat was open as it arrived) was passed over for good, so a conversation you were in never showed anywhere. Now every message you receive gets its purple row in Recent updates. A card still appears only for messages you have not viewed yet.
- **Clear viewed chats (1.5.2, 2026-12-23):** a button at the bottom of Recent updates (and in its right-click menu) takes out the purple rows whose messages you have all viewed in Output Messenger; rows not viewed yet stay. To have viewed rows leave by themselves, tick **Settings… > Output Messenger > Clear viewed chats from Recent updates** (`OutputMessengerClearViewed`, off by default). Either way the rows are only left out of the list: `history.csv` keeps them, nothing changes in Output Messenger, and the rows you cleared are remembered in `state.json` (`OmCleared`).
- **Open chat (1.5.2, 2026-12-23):** finds Output Messenger's window by its title, also when it is minimized or closed to the tray, shows it and brings it to the front; if Windows keeps it behind the window you are in, the log says so. It cannot open one person's chat: Output Messenger has no link type or command-line switch for that, and its contact list can't be reached from outside.
- **How:** `OutputMessenger.ps1` reads the message log Output Messenger keeps on this PC (`%APPDATA%\Output Messenger\<profile>\Log\OMLog.db3`), read-only, with every check. It never writes to it, doesn't talk to the Output Messenger server, and needs no password or API key. It uses the SQLite library Output Messenger ships, copied to `%LOCALAPPDATA%\JiraTicketWatch\sqlite` so Output Messenger's own folder is never held open.
- **Which messages:** only ones still unread when the app checks (every 30 seconds by default), so a message you read right away makes no card. The first time it is turned on it starts from now. After the app was closed it catches up on unread messages from the last `CatchUpHours`. The briefing looks back `OutputMessengerDays` (14).
- **Only while signed in to Output Messenger:** the log stays on the disk after you sign out, so the app shows messages only while Output Messenger is running in your Windows session and connected to its server's chat port (`Test-OmSignedIn` in `OutputMessenger.ps1`; port 14121, `$OmChatPort`). Signed out or closed: the purple cards are hidden, the briefing says to sign in, Recent updates leaves the chat rows out and the log is not read. Everything comes back when you sign in. One failed check is let pass (a reconnect), so it takes about a minute; when the app starts it is decided at once. A network drop that disconnects Output Messenger counts as signed out. `history.csv` and `cards.json` in `%LOCALAPPDATA%\JiraTicketWatch` still hold the text of messages already shown.
- **Hardened after break tests (2026-12-23):** a log that is locked, damaged, gone, emptied, replaced by another account's, or laid out differently no longer stops or freezes anything (a locked log is given up on within half a second; the file is never held open between checks). A mark that no longer fits the log starts again from the newest message. One message is kept to 4,000 characters. `settings.json` values of the wrong kind are corrected (`"false"` in quotes used to count as on), and an unreadable `settings.json` or `state.json` no longer keeps the app from starting: the log says what was wrong, `settings.json` is left as it is, and the bad state file is kept as `state.json.bad`. Turning the feature off closes the purple cards of real messages.
- **Suggested replies:** each purple card offers up to three short replies for the newest message. Click one and it is copied and Output Messenger comes to the front; paste it in the chat (Ctrl+V) and send. They are stock replies picked by simple rules from the words of the message (a file, a call, "are you there", thanks, a request, a yes-or-no question…), in `Get-OmReplySuggestions` in `OutputMessenger.ps1`: no AI, nothing leaves the PC, English only, so they fit the kind of message and not its details. Turn them off with `OutputMessengerReplies` (false) in `settings.json`.
- **Limits:** it can't send or reply, and it only knows what this PC's Output Messenger has saved, so messages read on your phone can still show as unread here. With `NotificationStyle` `toasts` no card or toast is shown, only the row in Recent updates.
- Try the look: `JiraTicketWatch.ps1 -TestChat` shows a made-up purple card in the running app. Tests: `tests\OutputMessenger.Tests.ps1`.

## Clear cache and Clear memory (2026-12-23)

Two items in the tray menu, under **Check for updates**. From a PowerShell window, for the running app: `JiraTicketWatch.ps1 -ClearCache` and `-ClearMemory`.

- **Clear cache** (`Clear-AppCache`) removes what is kept only to save time and has it loaded again: `progress-cache.json` and the progress numbers in memory, the briefing rows, your ticket list (synced from Jira at once), what was looked up about Output Messenger (where its log is, room names, table layout), leftover update downloads (`update\v*`, `update\*.zip`) and `state.json.bad` / `state.json.tmp`. It does **not** touch settings, the Jira sign-in, Recent updates (`history.csv`), open cards, reminders, next-step notes, the focus log, `state.json`, the previous version the updater keeps (`update\previous`) or the log.
- **Clear memory** (`Clear-AppMemory`) releases closed windows, collects unused memory and hands the memory the app is not using back to Windows (`EmptyWorkingSet`). The tray message gives the megabytes before and after. The app takes some back as it works, so the number climbs again; nothing is lost or loaded again.

Both write a line to `watcher.log`.

## Use it
- **Start:** double-click `Start Jira Ticket Watch.cmd`. An envelope icon appears in the system tray (it may be under the ^ overflow arrow).
- **Tray icon menu:** Recent updates (double-click the icon), Daily brief, My progress, Your tickets, Check now, Dismiss all notifications, Pause notifications, Theme, Settings, Open Jira, Check for updates, Clear cache, Clear memory, Exit.
- **Sign-in window** (since 2026-12-17): tray > **Jira sign-in…**, or the button in Settings. Jira site, email and token, checked with Jira (`/myself`) before the token is saved (DPAPI, as `Set-JiraToken.ps1` does) with the site, email, name and account id. It opens by itself on a first start without a token, when Jira turns the saved token down (once per run), and instead of the old "run Set-JiraToken.ps1" messages. `Set-JiraToken.ps1` still works from a PowerShell window; team Setup no longer runs it.
- **Updates** (since 2026-12-17, version 1.1.0): installed copies check GitHub (`UpdateRepo`, earlalcoseba-rs/Jira-Ticket-Watch) a minute after start and every `UpdateCheckHours` (6). They install the highest `vX.Y.Z` tag above their `$AppVersion` and restart by themselves; tray > **Check for updates** checks now. `Update-App.ps1` swaps the files after the app closes, keeps the old ones in `%LOCALAPPDATA%\JiraTicketWatch\update\previous` and puts them back if a copy fails. Settings, token and history aren't touched. **To release:** raise `$AppVersion`, commit, push, then tag the commit with the same version (`git tag v1.2.0`, `git push origin v1.2.0`). Pushing without a tag updates nobody. This working folder is a git checkout, so it's never written over; Check for updates only says what's on GitHub. Turn updates off with **Install updates automatically** in Settings.
- **Remind me later** (1.2.0): **Later** on a card puts it away for 30 minutes, 1 or 2 hours, this afternoon at 2 PM (before 1 PM), or the next weekday at 9 AM. It comes back marked "Reminder", with a sound. A new update on that ticket brings it back right away. Tray > **Reminders** lists them; click one to show it now. Saved in `%LOCALAPPDATA%\JiraTicketWatch\reminders.json`.
- **Focus mode** (1.2.0): tray > **Focus** > 25, 45 or 90 minutes. Cards on screen step aside, and new updates wait, except urgent ones: @mentions, newly assigned to you, Highest/Blocker/Critical priority, or due today or overdue. A bar in the corner counts down, with a line that fills as time passes; **End now** stops early. When time is up, what waited shows at once and the bar offers another round. Reminders, the morning briefing and app updates that come due wait for the end. The tray tip says "Focus until …". Survives a restart (`focus.json`).
- **Next-step notes** (1.2.0): **+ Add a next step** on a card, or **+ Next step** in the briefing, opens a small window for one line, like "Ask finance for the Q3 file". It shows on that ticket's cards and in the briefing; click it to change it, or **Done, clear it**. Saved in `next-steps.json`.
- **Your progress** (1.3.0): tray > **Your progress…**. Two columns, this week (Monday to Sunday) and this month, with **‹ ›** to step back through past weeks and months. Each number has the change against the period before; for the current week or month that's the same days of the previous one. Green or red where up or down is good or bad.
  - Tickets created (you reported), assigned (changed to you, or created already yours), resolved (resolved while assigned to you).
  - Documentation created: tickets matching `DocumentationJql` (default `summary ~ "documentation"`) that you reported, plus Confluence pages you created. Documentation completed: those tickets resolved by you.
  - On time (resolved by the due date, of those with one), average days from created to resolved, focus time (from `focus-log.csv`, written when a focus session ends).
  - Resolved each day for the week shown, and right now: open tickets, how many are overdue, the oldest three. Click a number to open those tickets in Jira.
  - The searches run in a background runspace, so cards keep working; about 8 seconds the first time.
- **Tabbed window** (1.4.0, 2026-12-21; replaces the 1.3.0 Your progress window, which is commented out in the script): tabs **Daily brief**, **My weekly progress**, **My monthly progress**. Tray **Daily brief…** opens the first, **My progress…** the weekly one; Ctrl+Tab moves between them. The 8 AM briefing still pops up bottom-right.
  - Only the tab in view loads and is drawn; it is drawn again only when what it shows changed. Going back to a tab is instant.
  - A progress tab is 8 searches sent at once (HttpClient in the background runspace): created, resolved and documentation over the whole stretch from the start of the period before to the end of this one, split by date in the app, plus assigned and Confluence pages counted for each part. About 1.5 seconds, against 8 for 1.3.0's 25 searches.
  - Past weeks and months are kept in `%LOCALAPPDATA%\JiraTicketWatch\progress-cache.json` (newest 80), so they show at once, even after a restart, until **Refresh**. The current week or month is reused for 5 minutes, then asked again in the background while the old numbers stay. Open tickets are shared by both progress tabs.
  - The brief's ticket comments and histories are fetched for all tickets at once (2 rounds) instead of 3 calls per ticket in a row: about 1 second instead of 3 for 7 tickets. It loads in the background for the popup too, so the 8 AM briefing no longer freezes cards. The tab reuses the rows for 10 minutes.
- **Card solidity** in Settings changes the open cards as you drag. With no cards open, a sample card shows while Settings is open. Cancel puts it back.
- **Settings window** (since 2026-12-17; before, Settings opened `settings.json` in Notepad): sign-in (opens the sign-in window), projects to always include, names to ignore, @mentions, check interval, cards shown at once, card solidity, sound, briefing on/off, time and weekdays, theme. Save writes only those keys to `settings.json` and applies them at once; "Edit the settings file..." opens the raw file for the rest. `JiraTicketWatch.ps1 -ShowSettings` opens it in the running app. Since 2026-12-23 the sections are tabs down the left (Jira, Notifications, Morning briefing, Output Messenger, Appearance, Windows, Updates; Ctrl+Tab goes to the next one), so the window is 731 x 446 and fits a laptop screen with no scrollbars; Cancel and Save are always in view. Before, it was one page 1,194 px tall, which on a laptop scrolled up and down and, because the scrollbar took 17 px of the width, sideways too. The My progress tabs had the same sideways scrollbar on screens under about 710 px high; they now leave room for the up-down scrollbar.
- **Re-send a missed notification:** `JiraTicketWatch.ps1 -Once -LookbackHours 2 -OnlyKey REP-1941`. **Sample card:** `JiraTicketWatch.ps1 -TestToast`.
- **Start at sign-in:** run `Install-Autostart.ps1` once. Undo it with `Install-Autostart.ps1 -Remove`.
  - Since 1.3.1 (2026-12-21) it makes two things: the Startup-folder shortcut and a Task Scheduler task, "Jira Ticket Watch", that starts the app 1 minute after sign-in. On this PC Windows starts startup programs one every 30 seconds and hadn't reached the Startup folder 10 minutes after sign-in; the task doesn't wait in that line. If both start it, the second copy sees the first and closes. `-Remove` takes away both, and keeps the Start menu entry.
  - **Settings** > **Start when I sign in to Windows** turns both on or off (it runs `Install-Autostart.ps1`). It isn't stored in `settings.json`: the box shows whether this copy's shortcut or task exists.
  - Installed copies that already start at sign-in get the task when they update to 1.3.1 (`Update-App.ps1` adds it if the Startup shortcut points at that copy). Uninstall removes it.
  - **Restarts by itself** (1.4.1, 2026-12-22): the task also runs every 5 minutes with `-Auto`. If the app stopped on its own, it starts again within 5 minutes, shows what it missed (up to `CatchUpHours`), and `watcher.log` says "The app had stopped unexpectedly" with the time of its last check. While the app runs from the task, the check does nothing. **Exit** in the tray menu keeps it closed until you start it or sign in to Windows again (`closed.txt` holds the id of the sign-in). Task Scheduler's own "restart on failure" isn't used: it didn't bring the app back in a test. Tasks from 1.3.1 and 1.4.0 are made again when a copy updates.
- **One window of each kind** (1.4.1): opening Recent updates or Your tickets again brings the open window to the front, also when it's minimized, and adds what's new. Before, each double-click opened another one.

## Which updates count as yours
Every check searches Jira for tickets updated since the last check that:
- are assigned to you, or were reported by you
- were assigned to you until just now (you get one last card, "Reassigned from you to …", and the ticket drops off Your tickets unless you reported it)
- are in a project listed in `AlwaysIncludeProjects` (HELPDESK: your own IT requests)
- you watch. These only give a card when a new comment @mentions you. Set `IncludeMentionsOnOtherTickets` to `false` to turn that off.

For each ticket found, the app reads its newest comments and change history and shows what's new. Your own comments and changes are left out (it matches on your Jira account id). Each comment or change is shown once, even after a restart. The ids already shown are kept for 30 days in `state.json`.

The card shows:
- **Title:** the ticket key and summary.
- **Body:** who commented and what they wrote (the first few lines; **Show more** for all of it), plus field changes such as "Status: In Progress → Waiting for Team Support".

The rules live in `JiraEvents.ps1` and are tested by `tests\JiraEvents.Tests.ps1`. To run the tests: `powershell -ExecutionPolicy Bypass -Command "Invoke-Pester .\tests"`.

## The Jira token (required)
Run `Set-JiraToken.ps1` once. It asks for the Jira site (`JiraSite`), your email and the token. Since 2026-12-17 nothing company-specific is built in (`JiraSite` and `AlwaysIncludeProjects` default to empty; your own site and projects stay in settings.json). The token is stored encrypted for your Windows login in `%LOCALAPPDATA%\JiraTicketWatch`, not in OneDrive. On first start, Jira Ticket Watch copies the settings, token, ticket list and history from Jira Mail Watcher (`%LOCALAPPDATA%\JiraMailWatcher`) if that folder exists. Without a token, the tray says "No Jira token" and nothing is checked.

## Limits
- @mentions on tickets you don't watch (and that aren't yours or in `AlwaysIncludeProjects`) don't alert. Jira has no reliable search for mentions.
- Offline or on a VPN drop, the tray says "Problem reaching Jira (retrying)". The next good check catches up on what you missed (up to `CatchUpHours`, 12).
- An expired token shows "Jira sign-in failed" in the tray tip and opens the sign-in window.
- Cards show on the main screen only.
- With `NotificationStyle: toasts`, more than 3 updates at once become one summary notification.

Data and logs: `%LOCALAPPDATA%\JiraTicketWatch\` (tickets.json, history.csv, cards.json, state.json, watcher.log).
