# New Lead Notify

A Windows tray app that checks the default Inbox in classic Outlook every 45 seconds. When a new message from `notify@futurebuildings.com` contains **Open Lead in Vault**, an always-on-top window displays the lead details and a clickable Vault link.

## Set up on Windows

1. Install [AutoHotkey v2](https://www.autohotkey.com/) and open **classic Outlook**. Sign in to the Outlook profile whose default Inbox receives the lead emails. The new Outlook app does not support the desktop automation this tool uses.
2. On GitHub, select **Code → Download ZIP**. Extract the ZIP to a writable folder you plan to keep, such as `Documents\New-Lead-Notify`. Keep both scripts together.
3. Double-click `New_Lead_Notify.ahk`. In the Windows notification area, look for the AutoHotkey icon whose tooltip starts with **New Lead Notify**. The icon may be under the hidden-icons arrow.
4. To start automatically at sign-in, open the Windows Run dialog with **Win+R**, enter `shell:startup`, and choose **OK**. In that folder, right-click and choose **New → Shortcut**, then browse to the extracted `New_Lead_Notify.ahk` and finish creating the shortcut.

## What to expect

- The first successful run creates `email_log.json` beside the scripts and records the current Inbox state. Alerts begin with leads that arrive after that first check. Each check shows one alert for the newest matching email it finds.
- Right-click the tray icon and choose **Check now** to poll immediately or **Exit** to stop. Checks pause while an alert is open.
- The app uses your signed-in classic Outlook profile. It reads messages without marking them read, moving them, or sending email. Its local JSON file stores the latest email timestamp and the most recent lead's details. Git ignores that file.
- If the tray icon is running but you get no alerts, open classic Outlook, confirm the lead emails arrive in its default Inbox, and choose **Check now**. If the Inbox belongs to a different Outlook profile, use the profile whose default Inbox receives those emails.
