# Standup attendance tracker

Checks who joined each cluster's Google Meet standup and emails the operations manager a weekly report.

## Sheet

| Tab | What it is |
|---|---|
| **Clusters** | One row per meeting: name, Meet link, standup time (24-hour, for example `10:35`), Active Y/N. Edit it to change a time or add a meeting. |
| **Roster** | One row per person: email, cluster, Meet name if it's different, Active Y/N. The name is optional; it's worked out from the email. |
| Log (hidden) | Raw daily records. The script keeps it up to date; you don't need to open it. |

## Weekly email

Sent every Friday around 6pm to `REPORT_TO`, with `REPORT_CC` copied. For each cluster it shows:
- How many standups were held, and how many people joined each day (proof the calls happened)
- **Only the people who missed 3 or more standups** (`EMAIL_MIN_MISSED`), with the exact dates

Two CSV files are attached:
- **Summary:** everyone's weekly numbers and the dates they missed, most missed first
- **Daily:** every person's record for every day, as backup proof

Joining the call at all counts as attending.

## Menu (Standup)

- **Check setup:** a pop-up listing anything that's wrong
- **Preview this week's report (email to me):** sends the report only to you
- **Send this week's report now:** sends it to the manager straight away
- **Re-check last 7 days:** redoes recent days, for example after fixing a Meet name on the Roster
- **Install / reset:** run once after pasting new code

The script must be installed by the Google account that organizes the meetings.
