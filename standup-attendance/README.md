# Standup attendance tracker (cluster-wise, Google Sheet only)

Checks who joined each cluster's standup on Google Meet and keeps everything in one Google Sheet. It doesn't post to Slack and doesn't send report emails. The only email is an alert to the admin if a check fails.

## Tabs

| Tab | What it's for | Who edits it |
|---|---|---|
| **Clusters** | Each cluster's Meet link and standup time | You, when a time changes or a cluster is added |
| **Roster** | Everyone tracked, and which cluster they're in | You |
| **Leave** | Approved leave (shows as Excused, not Absent) | You |
| **Log** | One row per person per standup | Automatic |
| **This Week** | Monday to today: who missed, per cluster, most missed at the top | Automatic, updated after every check |
| **History** | Every finished week, newest on top | Automatic, every Monday morning |
| **Setup Check** | Result of Standup > Check setup | Automatic |

## How it runs

- **Every hour,** it looks at each cluster. About 60 minutes after that cluster's standup time, it checks attendance once and writes it to Log and This Week. Because it reads the time from the Clusters tab, **changing a time is just editing the cell**. You don't need to touch the code or re-run setup.
- **Every Monday around 6am,** last week's results are saved to History and This Week starts fresh.
- **Red** means the person missed 2 or more standups that week. **Yellow** means they missed one or were late.

## Common changes

- **Change a standup time:** edit the time in the Clusters tab in 24-hour format (for example `10:30`).
- **Add a cluster:** add a row to Clusters (name, Meet link, time, `Y`), then put its people in the Roster with exactly the same cluster name. Run Standup > Check setup to confirm.
- **Pause a cluster:** set Active to `N` in Clusters.
- **Someone's Meet name doesn't match:** they show up as "Unmatched" in the Log. Add that name to their "Meet display name(s)" cell, then use Re-check a past date…

## Install / update

1. Extensions > Apps Script: replace `Code.gs` with this folder's copy, and `appsscript.json` if it changed. Save.
2. Reload the sheet, then click **Standup > Install / reset**. This creates the Clusters and History tabs and switches to the hourly schedule. It doesn't delete any of your data.
3. Fill in the **Clusters** tab, then run **Standup > Check setup**.

The script must be installed by the Google account that organizes the standup meetings. Google only shares attendance with the organizer.

## Rules (in SETTINGS at the top of Code.gs)

| Status | Rule |
|---|---|
| Present | Joined by start time + 5 minutes and stayed at least 3 minutes |
| Late | Joined more than 5 minutes after start |
| Absent | Didn't join, or stayed less than 3 minutes |
| Excused | On the Leave tab for that date |
