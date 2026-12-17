# Jira Ticket Watch

Within about 30 seconds of someone commenting on or changing a Jira ticket **assigned to you or reported by you**, a card pops up in the bottom-right corner of your screen. It shows who did what and the text of the comment. Every weekday morning you also get a briefing of all your open tickets.

It gets everything straight from Jira, so **Outlook doesn't need to be open** (or installed).

## What you need
- Windows 10 or 11.
- A **Jira API token**. You create it yourself during setup; it takes a minute. The app can't work without it.

## Set it up
1. Unzip the folder anywhere, for example in Downloads.
2. Double-click **Setup.cmd**. It installs the app and starts it.
3. A **Sign in to Jira** window opens. Fill in:
   - **Jira site:** your company's Jira address, as it appears in the address bar when you open Jira (for example `yourcompany.atlassian.net`)
   - **Work email:** the email you sign in to Jira with
   - **API token:** click **Get a token**. On that page, check it's signed in with your **work** Atlassian account (top right), click **Create API token** (not "with scopes"), name it `Jira Ticket Watch`, copy it and paste it in the box.
4. Click **Connect**. The app checks your sign-in with Jira before saving it.

If Jira turns the sign-in down, the window says why and what to check. It's almost always a token made while signed in to a personal Atlassian account, a personal email, or a scoped token.

That's it. The app runs now and every time you sign in to Windows. Look for the envelope icon in the system tray; it may be under the **^** arrow. After setup you can delete the unzipped folder.

**Your token stays yours.** It's saved encrypted for your Windows login only, in `%LOCALAPPDATA%\JiraTicketWatch`. It's never in a shared or OneDrive folder, and it's never sent anywhere except Jira.

## Notification cards
- Cards **stay until you close them**: the **×** (top left, when you point at the card), **Open ticket** (opens it in Jira and closes the card), or **Dismiss all**.
- Newer cards stack on top. A ticket gets one card, and later updates on it are added to that card.
- **Show more** shows the whole comment and every field change.
- You get a card for:
  - comments and changes on tickets assigned to you or reported by you
  - a ticket being assigned to you, or reassigned away from you
  - any project you list under **Always include projects** in **Settings…**, for example your IT help desk project
  - @mentions of you on tickets you watch
- Your own comments and changes are left out.
- During **Do not disturb**, a presentation or a full-screen app, cards wait and appear afterwards.

## Morning briefing
Monday to Friday at 8:00 AM you get a list of all your open tickets. If your PC was off at 8, it appears the first time the app runs after that.
- **At the top:** how many are open, overdue, due this week and waiting on you.
- **Each ticket:** status, priority, and what was last done: who did it, when, and what they wrote. Hover over that line to read all of it. Click a ticket to open it.
- **Colors:** the **left bar** is the priority (red High or Highest, amber Medium, blue-gray Low). The **label** is the due date: red when overdue, orange for today or tomorrow, yellow this week.
- **Waiting on you:** the newest comment is from someone else, so the next move is probably yours.
- Open it any time with **Today's briefing…** in the tray menu.

## Tray icon menu
Right-click the envelope icon:
- **Recent updates…:** everything you were notified about, with the comment text.
- **Check for updates:** new versions of the app install by themselves (it checks every few hours), and the app restarts on its own. Your settings, token and cards stay. This checks right away. You can turn automatic updates off in **Settings…**.
- **Today's briefing…**
- **Your tickets…:** the tickets the app counts as yours. It syncs with Jira every 10 minutes.
- **Check now**, **Dismiss all notifications**, **Pause notifications**.
- **Theme:** Light, Dark or Match Windows.
- **Settings…:** a window for your sign-in, projects to always include, names to ignore, @mentions, how often to check, cards shown at once, card solidity, sound, the briefing's time and days, the theme and updates. Changes apply when you click **Save**, except **Card solidity**: the cards change as you drag it (a sample card shows if none are open). **Edit the settings file…** at the bottom opens the raw file for anything else.
- **Open Jira**, **Exit**.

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
- When the API token expires, the **Sign in to Jira** window opens by itself so you can paste a new one. You can also open it any time: tray icon > **Jira sign-in…**.

Problems? Details are in `%LOCALAPPDATA%\JiraTicketWatch\watcher.log`.
