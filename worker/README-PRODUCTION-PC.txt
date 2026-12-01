PO TRACKER EMAIL ALERTS - INSTALL ON THE PRODUCTION PC
=======================================================

Install this on ONE always-on PC only. Two PCs running it would send every email twice.
(Each alert in the app shows "by <PC name>" after each run, so you can see which PC sent it.)

Needs: Windows 10/11, internet, Node.js LTS (https://nodejs.org). Nothing else.

1. Copy this folder to the production PC (anywhere, e.g. the Desktop).
2. Open PowerShell in this folder (Shift + right-click in the folder > Open PowerShell window here)
   and run:

     powershell -ExecutionPolicy Bypass -File .\install-alerts-task.ps1

   It installs the sender in  %LOCALAPPDATA%\POTrackerAlerts  and opens local.env in Notepad.
3. Fill in local.env (Entra app ID, tenant ID, client secret, SharePoint site and list,
   sender mailbox), save, and run the same command again.
   It does a test run, then creates the Windows task "PO Tracker email alerts" (every hour).
4. Make sure the PC does not go to sleep (Settings > System > Power > Sleep: Never).
   The task runs while you are signed in to Windows. To run it even when signed out:
   Task Scheduler > "PO Tracker email alerts" > Properties > "Run whether user is logged on or not".

Check it works:
  - In the app, open an alert and tap "Save and send now". Within the hour the email arrives and
    the alert shows "Last sent ... by <this PC's name>".
  - Log file: %LOCALAPPDATA%\POTrackerAlerts\alerts.log
  - Run immediately: node "%LOCALAPPDATA%\POTrackerAlerts\local.mjs"

Update after an app change: copy the new package here and run the install command again
(local.env is kept).

Move to another PC: run the install on the new PC, then on the old PC delete the task in Task Scheduler.

Client secret expiry: renew it in Entra before it expires and paste the new value into local.env.
