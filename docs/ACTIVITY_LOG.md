# Activity log

The app records who did what, on which device, and what SharePoint answered. Use it when someone says "I changed it but it did not save".

Open it in the app: **Settings → Activity log**.

## Where it is kept

Everyone's events go into one **shared activity database**: a Cloudflare D1 database next to the website, reached at `/api/activity`. Nothing is written to SharePoint.

- Each device first saves its events locally, then uploads them with each sync (about every 5 minutes) and when the Activity log is opened. Offline devices upload later.
- The server checks every call with Microsoft: only people signed in to the company's Microsoft tenant can write or read. The person's name comes from their sign-in, not from the app, so it can't be faked.
- Until the database is set up, each device shows only its own events (up to 20,000). **Clear this device** deletes the events not uploaded yet on that device.

## Setup (once, on the PC you deploy the website from)

1. Sign in to Cloudflare: `npx wrangler login`
2. Create the database and settings: `npm run activity:setup`. It asks for the website's Cloudflare Pages project name and writes `wrangler.toml` (not committed).
3. Build and deploy as usual: `npm run export:web`, then `npx wrangler pages deploy dist`.
4. Open **Settings → Activity log**. The green line "Shared database: everyone's activity" means it works.

To let only some people read the log, put their emails in `READERS` in `wrangler.toml` (comma-separated) and deploy again. Everyone can still write.

The phone app (not the website) uploads only if `EXPO_PUBLIC_ACTIVITY_URL` is set to the website address in `.env` when it is built.

## What is recorded

| Action | When |
|---|---|
| Edited | Someone saves a change on a line. Details show every column, before → after. |
| Saved to SharePoint | The change reached SharePoint. |
| SharePoint refused the change | SharePoint rejected it. Details show SharePoint's error and the change. |
| Conflict: … | Someone else changed the same columns, or deleted the line, first. |
| Conflict resolved: … / Change discarded | What the person chose on the Sync page. |
| Created PO / New PO saved to SharePoint | A new line, and when it reached SharePoint. |
| Deleted PO / Delete saved to SharePoint | A deleted line, and when the delete reached SharePoint. |
| Document uploaded / Document upload failed | Files added to a PO. |
| Sync failed | Sync stopped with an error (recorded once per new error). |
| Report emailed, Alert created / changed / deleted, Folder renamed | Those actions in the app. |
| Signed in, Signed out, App opened | Includes the device, browser and app version. |

### Reading the log

- An **Edited** with no **Saved to SharePoint** after it means the change is still waiting on that person's device. Usually they are offline, or the app hasn't synced yet.
- Each event shows the time it happened on the device, even if it was uploaded later.

## Using the log

- **Period:** Today, 7, 30 or 90 days.
- **Filters:** one person, **Problems only** (refused changes, conflicts, failures), or a search for a folder #, column name or error text.
- **Export Excel** saves what is shown, for sharing or keeping.

## Shared reports (same database)

The same database also holds reports people share (`/api/reports`). No extra setup is needed.

- Open your report → **Edit report** → **4. Who can see it**: Only me, Everyone in the company, or Chosen people (email addresses).
- They see it under **Reports → Shared with me**. Each person sees the PO lines they can open in SharePoint.
- Only the person who shared a report can change or delete it. Others can use **Copy and change** to make their own version.
- **Default reports** (Data checks) can be changed with **Edit report**. The change is saved on that device only; **Reset to default** brings the original back.

## Notes

- The database grows by about two events per edit. The free Cloudflare D1 plan holds 5 GB, which is millions of events.
- To delete old events: `npx wrangler d1 execute po-tracker-activity --remote --command "DELETE FROM events WHERE at < 1767225600000"` (the number is a date in milliseconds; this one is 1 Jan 2026).
