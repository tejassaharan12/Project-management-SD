# Standup attendance tracker

Checks who joined each cluster's Google Meet standup and emails the operations manager a weekly report.

## Sheet

| Tab | What it is |
|---|---|
| **Clusters** | One row per meeting: name, Meet link, standup time (24-hour, for example `10:35`), Active Y/N. Edit it to change a time or add a meeting. |
| **Roster** | One row per person: email, cluster, Meet name if it's different, Active Y/N. The name is optional; it's worked out from the email. |
| Log (hidden) | Raw daily records. The script keeps it up to date; you don't need to open it. |

## Weekly email

Sent every Friday around 6pm to `REPORT_TO`, with `REPORT_CC` copied. For each cluster it includes:
- How many standups were held, and how many people joined each day (proof the calls happened)
- Everyone who missed at least one standup: how many they missed and the exact dates. People who missed 2 or more are highlighted.
- Who attended every standup
- A CSV attachment with every person's record for every day, as backup proof

Joining for less than 3 minutes counts as missed.

## Menu (Standup)

- **Check setup:** a pop-up listing anything that's wrong
- **Preview this week's report (email to me):** sends the report only to you
- **Send this week's report now:** sends it to the manager straight away
- **Re-check last 7 days:** redoes recent days, for example after fixing a Meet name on the Roster
- **Install / reset:** run once after pasting new code

The script must be installed by the Google account that organizes the meetings.
