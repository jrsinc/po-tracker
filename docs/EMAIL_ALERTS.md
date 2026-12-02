# Email alerts: setup

Alerts send scheduled emails, for example **every Monday at 7 AM, each account manager gets a table of their Active orders** (with an Excel file attached). You set them up in the app under **Alerts**: the conditions, the columns, who gets them (each person in a person column, and/or fixed addresses) and the days and hour.

How it fits together:

| Part | What it does |
| --- | --- |
| **App → Alerts tab** | Create, change, pause and preview alerts. "Save and send now" sends one at the next run. |
| **SharePoint list "PO Tracker Alerts"** | Stores the alerts (one item per alert) and the result of the last run. Your PO list is never changed. |
| **Sender** (`worker/`) | Runs every hour, sends the alerts that are due, and writes "Last sent" back. It runs either as a Cloudflare Worker or on your always-on Windows PC. Both run the same code. |

The emails come from one mailbox you choose (for example a shared mailbox `potracker@yourcompany.com`, which needs no licence).

---

## 1. Create the alerts list (once)

1. Deploy the updated app as usual, sign in, and open the **Alerts** tab.
2. Tap **Create "PO Tracker Alerts" list**. You need permission to create lists on the site (site member or owner).
   - If that fails, a site owner can create it by hand. On the site, choose **New → List → Blank list** and name it `PO Tracker Alerts`. Then add these columns:
     - `AlertConfig`: Multiple lines of text, **plain text**
     - `LastSent`: Single line of text
     - `LastResult`: Multiple lines of text, plain text
     - `SendNow`: Yes/No
3. Create your first alert. Start from **"Monday: my active orders"**, put **your own address** in "These addresses get the full list" for testing, and save.

## 2. Give the sender permission (Microsoft Entra admin, once)

The sender runs with nobody signed in, so it needs its **own** app registration with a secret. Don't reuse the app's registration: that one is a public client and must not have a secret.

1. Go to **entra.microsoft.com → App registrations → New registration**.
   - Name: `PO Tracker Alert Sender`.
   - Supported accounts: this organisation only.
   - No redirect URI.
2. **Certificates & secrets → New client secret**. Choose 24 months.
   - **Copy the secret's Value now**; it is shown only once.
   - Put a reminder in your calendar to renew it before it expires.
3. **API permissions → Add a permission → Microsoft Graph → Application permissions** and add:
   - `Sites.ReadWrite.All`: reads the PO list and people, and writes "Last sent" on the alerts list.
   - `Mail.Send`: sends the emails.
4. Click **Grant admin consent for <your organisation>**.
5. Note the **Application (client) ID** and the **Directory (tenant) ID** from the Overview page.

**Recommended: limit who it can send as.** `Mail.Send` (application) can send as any mailbox. Limit it to the sender mailbox in Exchange Online PowerShell:

```powershell
New-DistributionGroup -Name "PO Tracker Sender" -Type Security -Members potracker@yourcompany.com
New-ApplicationAccessPolicy -AppId <client-id> -PolicyScopeGroupId "PO Tracker Sender" -AccessRight RestrictAccess -Description "PO Tracker alerts"
```

## 3a. Run the sender on Cloudflare

> **Cost:** building the emails for about 1,500 lines takes about 40–65 ms of CPU. The **free** Workers plan allows only 10 ms per run, so runs can be stopped part-way. Use **Workers Paid (US$5/month)**, or the free PC option in 3b.

In a terminal, in the `worker` folder:

1. Edit `wrangler.toml` and fill in every `REPLACE…` value:
   - `TENANT_ID` and `CLIENT_ID`: from step 2.
   - `SP_HOST`, `SP_SITE_PATH`, `SP_LIST_NAME`: the same values as in the app's `.env`.
   - `SITE_TIME_ZONE`: the same as `EXPO_PUBLIC_SP_TIME_ZONE`.
   - `SENDER`: the sender mailbox.
   - `APP_URL`: your app's address, shown as a button in the emails.
2. Run:
   ```bash
   npx wrangler login
   npx wrangler secret put CLIENT_SECRET
   npx wrangler secret put RUN_KEY
   npx wrangler deploy
   ```
   For `RUN_KEY`, type any long random password. It protects the manual "run now" link.
3. Test without waiting for the hour. Open this link in a browser:
   `https://po-tracker-alerts.<your-subdomain>.workers.dev/run?key=<RUN_KEY>`
   - To send one alert regardless of its schedule, add `&alert=<id>`.
   - The id is the item ID in the PO Tracker Alerts list.

## 3b. Or run the sender on your production PC (free)

Run it on **one** always-on PC only. Two PCs would send every email twice. After each run, the alert in the app shows "by <PC name>", so you can see which PC sent it.

1. On the development machine, build the package:
   ```bash
   npm run alerts:package
   ```
   This creates `worker/package/PO-Tracker-Alerts.zip`.
2. Copy the zip to the production PC, unzip it, and follow `README-PRODUCTION-PC.txt` inside. In short:
   - Install Node.js LTS.
   - Run `powershell -ExecutionPolicy Bypass -File .install-alerts-task.ps1`.
   - Fill in `local.env` when Notepad opens. It needs the same settings as above, plus `CLIENT_SECRET`.
   - Run the install command again. It does a test run and creates the hourly Windows task "PO Tracker email alerts".
3. The sender is installed in `%LOCALAPPDATA%POTrackerAlerts` on that PC:
   - log file: `alerts.log`
   - `local.env` holds the secret; never share it.
4. After an app update, build a new package and run the install command again on the production PC. Your `local.env` is kept.

## How sending works

- Each alert is sent **once per scheduled day**, at the first hourly run at or after its hour, in the site time zone.
- **"Save and send now"** sends at the next hourly run, even if the alert is paused.
- **With a person column** (for example Account Manager):
  - Each person with an email address gets only their own lines.
  - Lines with nobody assigned, or with a person without an email, are listed under "Last run" in the app. They are also in the full list if you added addresses.
- **Fixed addresses** get the full list, grouped by the person column.
- If a matching line has no email to go to, the app's preview warns you before you save.
- **When an email can't be sent**, the reason shows on the alert in the app:
  - Other emails in the same run still go out.
  - If none went out, the next hourly run tries again.

## Alerts when a line is assigned

- In the alert editor, under **4. When**, choose **When a line is assigned to someone**, and pick the person column (for example Account Manager) under **3. Who gets it**.
- Every hourly run compares who is on each line with the previous run:
  - A person newly put on a line gets an email listing the lines just assigned to them.
  - A new line created with a person counts as an assignment too.
  - Conditions are optional. Add, for example, Status is "Active" to email only those assignments.
- **The first run only records who is on each line**; emails start with the next change.
- The record is kept in a column called **AlertState** in the "PO Tracker Alerts" list. The app adds this column when you save an assignment alert. Lists created before this version get it the same way.
- **The production PC needs the new sender** for this. Rebuild it with `npm run alerts:package` and run the installer on that PC again.

## Emailing a report by hand (from the app)

- This is separate from the alerts. The **Email** button on a report sends from **your own** mailbox, and a copy stays in your Sent Items.
- **The first time**, the app asks you to allow "Send mail as you" (the Microsoft permission Mail.Send).
  - If your organisation blocks this, an Entra admin approves Mail.Send (delegated) for the PO Tracker app once.
  - Signing in doesn't need this permission, so the rest of the app works either way.
- You choose what the email contains: the table in the email body, the Excel file attached, or both. Over 500 lines, only the Excel file has them.
- **For a report grouped by Account Manager**, you can choose **Each account manager: their own lines**:
  - Each one gets a separate email with only their lines.
  - CC applies to every email.
- **Schedule email** on a report opens a new alert with the same lines and columns: every Monday at 7, each account manager gets their own lines. Change the days and time before saving.
