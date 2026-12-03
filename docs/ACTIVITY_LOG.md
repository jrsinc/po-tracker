# Activity log

The app records who did what, on which device, and what SharePoint answered. Use it when someone says "I changed it but it did not save".

Open it in the app: **Settings → Activity log**.

## Testing mode (current)

The log is kept in each device's own local database. Nothing is written to SharePoint and no setup is needed.

- The page shows what was done on that browser or phone. To review someone else's activity, ask them to open the log and tap **Export Excel**.
- Up to 20,000 events are kept; the oldest are dropped first. **Clear log** deletes them from that device.
- Signing out does not delete the log.
- To collect everyone's events in one place later, set `ACTIVITY_UPLOAD` to `true` in `src/services/appServices.ts`. The app then uploads to a separate SharePoint list, **PO Tracker Activity**, which must first be created (site owner).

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

## Notes (when uploading to SharePoint)

- Events are uploaded with each sync, about every 5 minutes.
- Anyone who can open the list in SharePoint can read it. To limit who sees it, change the list's permissions in SharePoint.
- The list grows by about two items per edit. To keep it small, delete old items in SharePoint from time to time.
