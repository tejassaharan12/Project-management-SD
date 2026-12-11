# Standup attendance tracker (Google Sheet only)

Checks who joined each cluster's Google Meet standup. The results go into one tab.

## Tabs

| Tab | What it is |
|---|---|
| **Clusters** | One row per cluster: name, Meet link, standup time (24-hour, for example `10:30`), Active Y/N. Edit this tab to change a time or add a cluster. |
| **Roster** | One row per person: name (optional, worked out from the email), email, cluster, Meet name if it's different, Active Y/N. |
| **Attendance** | Filled in automatically. A grid with one row per person and one column per week (newest on the left, for example `7-11 Dec`). Each cell is the number of days missed that week; 2+ is red. Each cluster has a heading row showing how many standups were held. |

There's also a hidden **Log** tab that holds the raw daily results. You don't need to open it.

## How it runs

The script runs every hour. About an hour after each cluster's standup time, it checks that day's call once and updates the Attendance tab. Changing a time in Clusters takes effect automatically.

A person counts as having missed the standup if they didn't join, or stayed less than 3 minutes. Days with no call on the link don't count as standups held.

## Menu (Standup)

- **Check setup:** shows a pop-up listing anything that's wrong, including Meet names it can't match to the Roster.
- **Update attendance now:** checks today right away. Use it only after the standup has ended, or anyone yet to join counts as missed.
- **Re-check last 7 days:** redoes the past week, for example after fixing a name on the Roster.
- **Install / reset:** run once after pasting new code.

The script must be installed by the Google account that organizes the standup meetings.
