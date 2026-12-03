# Activity log

The app records who did what, on which device, and what SharePoint answered. Use it when someone says "I changed it but it did not save".

Open it in the app: **Settings → Activity log**.

## Setup (once)

The first time you open the Activity log, tap **Create the list**.

- This adds a separate SharePoint list called **PO Tracker Activity**. Your PO list is not changed.
- You need permission to create lists on the site (site owner).
- Until the list exists, each device keeps its events, up to the 5,000 newest, and uploads them once the list is there.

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

## Notes

- Events are uploaded with each sync, about every 5 minutes, and when the activity log is opened.
- Anyone who can open the list in SharePoint can read it. To limit who sees it, change the list's permissions in SharePoint.
- The list grows by about two items per edit. To keep it small, delete old items in SharePoint from time to time.
