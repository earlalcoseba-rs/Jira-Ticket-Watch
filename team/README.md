# Jira Ticket Watch

Within about 30 seconds of someone commenting on or changing a Jira ticket **assigned to you or reported by you**, a card pops up in the bottom-right corner of your screen. It shows who did what and the text of the comment. Every weekday morning you also get a briefing of all your open tickets.

It gets everything straight from Jira, so **Outlook doesn't need to be open** (or installed).

## What you need
- Windows 10 or 11.
- A **Jira API token**. You create it yourself during setup; it takes a minute. The app can't work without it.

## Set it up
1. Unzip the folder anywhere, for example in Downloads.
2. Double-click **Setup.cmd**. It installs the app and starts it.
3. A **Welcome** window opens (the first-time setup; the app checks nothing until you finish it). Step 1 is the Jira sign-in. Fill in:
   - **Jira site:** your company's Jira address, as it appears in the address bar when you open Jira (for example `yourcompany.atlassian.net`)
   - **Work email:** the email you sign in to Jira with
   - **API token:** click **Get a token**. On that page, check it's signed in with your **work** Atlassian account (top right), click **Create API token** (not "with scopes"), name it `Jira Ticket Watch`, copy it and paste it in the box.
4. Click **Connect**. The app checks your sign-in with Jira before saving it.
5. Step 2 asks a few things, each already set to a sensible start: the morning briefing and its time, the card sound, alerts when you are @mentioned, Output Messenger messages (asked only on a PC that has it), and starting with Windows. Click **Finish**. You can change all of them later in **Settings**.
6. Step 3 says where to find the app. Click **Done**.

If Jira turns the sign-in down, the window says why and what to check. It's almost always a token made while signed in to a personal Atlassian account, a personal email, or a scoped token.

Closed the Welcome window before the end? Click the tray icon and it opens again where you left off. To go through it again later: **Settings…** > **Maintenance** > **Run setup again**.

That's it. The app runs now and every time you sign in to Windows (about a minute after; turn this off or on in **Settings** > **Start when I sign in to Windows**). Look for the envelope icon in the system tray; it may be under the **^** arrow. After setup you can delete the unzipped folder.

**Your token stays yours.** It's saved encrypted for your Windows login only, in `%LOCALAPPDATA%\JiraTicketWatch`. It's never in a shared or OneDrive folder, and it's never sent anywhere except Jira.

## Notification cards
- Cards **stay until you close them**: the **×** (top left, when you point at the card), **Open ticket** (opens it in Jira and closes the card), or **Dismiss all**.
- Newer cards stack on top. A ticket gets one card, and later updates on it are added to that card.
- **Show more** shows the whole comment and every field change.
- **Copy:** click **Copy** on a card to copy its text: all of it, also what **Show more** would show. Right-click the card for the ticket number or the link to the ticket.
- You get a card for:
  - comments and changes on tickets assigned to you or reported by you
  - a ticket being assigned to you, or reassigned away from you
  - any project you list under **Always include projects** in **Settings…**, for example your IT help desk project
  - @mentions of you on tickets you watch
- Your own comments and changes are left out.
- During **Do not disturb**, a presentation or a full-screen app, cards wait and appear afterwards.

## Morning briefing
Monday to Friday at 8:00 AM a small card shows where you stand, and you pick what to look at. If your PC was off at 8, it appears the first time the app runs after that.
- **Four numbers:** open, overdue, due in 7 days and waiting on you. Click one to see the tickets.
- **Three buttons:** **Daily brief** (every open ticket), **Weekly progress** and **Monthly progress**. Each opens the window on that tab.
- Want the list of every ticket in the briefing itself, as it was up to version 1.5.8? Tray icon > **Settings…** > **Morning briefing** > **List every ticket in the briefing**.

The **Daily brief** lists every open ticket:
- **At the top:** how many are open, overdue, due this week and waiting on you. Click one of them to list only those tickets; **Show all** under the list brings the rest back.
- **Each ticket:** status, priority, and what was last done: who did it, when, and what they wrote. Hover over that line to read all of it. Click a ticket to open it.
- **Colors:** the **left bar** is the priority (red High or Highest, amber Medium, blue-gray Low). The **label** is the due date: red when overdue, orange for today or tomorrow, yellow this week.
- **Waiting on you:** the newest comment is from someone else, so the next move is probably yours.
- Open it any time with **Daily brief…** in the tray menu. It opens in a window with three tabs: **Daily brief**, **My weekly progress** and **My monthly progress**.

## Output Messenger messages (optional)
If you use Output Messenger, the app can also show your unread chat messages. It is off until you turn it on: tray icon > **Settings…** > **Output Messenger** > **Show my unread Output Messenger messages**.
- A message you haven't read yet shows as a **purple card**, so you can tell it from a Jira update at a glance. One card per person or room.
- The card closes by itself once you read the message in Output Messenger. **Open chat** brings Output Messenger to the front.
- While you are chatting, each message is read as it arrives, so it gets a row in Recent updates and no card. To get a card for every message you receive: **Settings…** > **Output Messenger** > **Show a card for every message I receive**. A card for a message you had already read stays until you close it.
- **You need to be signed in to Output Messenger.** If you sign out of it or close it, the purple cards and the chat messages in the briefing and Recent updates are hidden within about a minute, and they come back when you sign in again.
- **Suggested replies:** the card offers a few short replies, like "Sure, give me 5 minutes." Click one and it is copied and Output Messenger opens; paste it in the chat with Ctrl+V and send. They are ready-made replies chosen from the words of the message, so check that one fits before you send it.
- The morning briefing lists who has unread messages for you, and **Recent updates** shows the messages in purple. Every message you receive is listed there, also one you had already read in Output Messenger; a card pops up only for messages you have not read yet.
- **Clear viewed chats:** the button at the bottom of Recent updates takes out the purple rows you have already read in Output Messenger. To have them leave by themselves, tick **Settings…** > **Output Messenger** > **Clear viewed chats from Recent updates**. Nothing is deleted in Output Messenger.
- **Open chat** shows Output Messenger's window, also when it is minimized or closed to the tray. It cannot jump to one person's chat; pick the person there.
- A message counts as unread only while nothing in Output Messenger shows you have read it. An old message that Output Messenger itself left marked unread no longer stays in the briefing (1.5.3).
- It only reads the messages Output Messenger has saved on your own PC. It doesn't send anything, and it needs no password.

## Staying on track
- **Later:** on any card, puts it away and brings it back when you choose: in 30 minutes, 1 or 2 hours, this afternoon, or the next workday at 9 AM. If someone updates that ticket in the meantime, it comes back right away. Tray icon > **Reminders** lists what's waiting.
- **Focus:** tray icon > **Focus** > 25, 45 or 90 minutes. Cards step aside and new updates wait until the time is up, except urgent ones: @mentions, tickets newly assigned to you, top priority, or due today. A bar in the corner shows the time left. When it's done, everything that waited shows at once.
- **Next step:** click **+ Add a next step** on a card (or **+ Next step** in the morning briefing) and write the next small thing to do on that ticket. It shows on the ticket's cards and in the briefing, so you can pick up where you left off.

## Your progress
Tray icon > **My progress…** opens the **My weekly progress** tab; **My monthly progress** is the tab next to it. Each shows the week or month so far next to the same days of the one before:
- tickets you created, were assigned and resolved
- documentation created (documentation tickets you opened, plus Confluence pages you created) and completed (documentation tickets you resolved)
- how many you resolved on time, the average days to resolve, and your Focus time
- a small chart of what you resolved each day, how many tickets are open now and the oldest three

Use **‹** and **›** to look at past weeks and months. Past ones are remembered, so they show right away; **Refresh** asks Jira again. Click a number to see those tickets in Jira. "Documentation" means tickets with "documentation" in the title; to change that, edit `DocumentationJql` with **Edit the settings file…** in Settings.

## Tray icon menu
**Click** the envelope icon to check for updates right away. A small note in the bottom-right corner says what it found, for example "No new updates", and goes away by itself after 5 seconds. To change how long it stays: **Settings** > **Notifications** > **Check note stays for**.

**Right-click** it for the menu:
- **Check now:** the same as a click on the icon.
- **Recent updates…:** everything you were notified about, with the comment text.
- **Daily brief…**, **My progress…:** the window with the Daily brief and progress tabs.
- **Your tickets…:** the tickets the app counts as yours. It syncs with Jira every 10 minutes.
- **Open Jira**.
- **Focus**, **Pause notifications**. **Reminders** shows while you have a reminder set, and **Dismiss all notifications** while cards are open.
- **Settings…:** a window for your sign-in, projects to always include, names to ignore, @mentions, how often to check, cards shown at once, card solidity, sound, the briefing's time and days, the theme and updates. It also has what used to be in this menu: **Jira** > **Change sign-in...**, **Appearance** > Theme (Light, Dark or Match Windows), **Updates** > **Check for updates now** (new versions install by themselves every few hours anyway), and **Maintenance** > **Clear cache** (loads your tickets and progress numbers again from Jira; use it when a number or a ticket looks out of date) and **Clear memory** (gives unused memory back to Windows). Neither removes anything of yours. Changes apply when you click **Save**, except **Card solidity**: the cards change as you drag it (a sample card shows if none are open). **Edit the settings file…** at the bottom opens the raw file for anything else. The sections are tabs down the left side of the window; click one, or press Ctrl+Tab for the next.
- **Exit**. After Exit the app stays closed until you start it or sign in to Windows again. If it ever stops by itself, it starts again within 5 minutes (as long as **Start when I sign in to Windows** is on in Settings).

To see a sample card, run:
```
powershell -ExecutionPolicy Bypass -File "%LOCALAPPDATA%\Programs\Jira Ticket Watch\JiraTicketWatch.ps1" -TestToast
```

## Updating and removing
- **Update:** run **Setup.cmd** from a newer zip. Your settings and token are kept. Answer **Y** when it asks to keep the saved token.
- **Remove:** run **Uninstall.cmd**. It asks before deleting your settings, history and token. You can also revoke the token on the same Atlassian page where you created it.
- **Had Jira Mail Watcher before?** The first time Jira Ticket Watch starts, it copies your Jira Mail Watcher settings, token and ticket list. Uninstall Jira Mail Watcher afterwards, or you'll get two cards for every update.

## Limits
- @mentions only alert on tickets you're assigned to, reported, watch, or that are in a project listed in `AlwaysIncludeProjects`. Jira has no reliable way to search for mentions anywhere else.
- When your PC is offline, the tray says "Problem reaching Jira". Once it's back, you get the updates you missed (up to 12 hours).
- The cards show on your main screen.
- When the API token expires, the **Sign in to Jira** window opens by itself so you can paste a new one. You can also open it any time: tray icon > **Settings…** > **Jira** > **Change sign-in...**.

Problems? Details are in `%LOCALAPPDATA%\JiraTicketWatch\watcher.log`.

Made by **Earl Alcoseba**. The app and its newest version: <https://github.com/earlalcoseba-rs/Jira-Ticket-Watch> (also under tray icon > **Settings…** > **About**, with a **Copy link** button for passing it on).
