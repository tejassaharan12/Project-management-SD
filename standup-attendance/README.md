# Standup attendance tracker

A Google Sheet plus Apps Script. Every weekday it checks who joined the morning standup on Google Meet, logs each person as Present, Late, Absent or Excused, and every Friday it emails a weekly report (Slack is optional).

## How it works

- **Roster** tab: your team list. The script compares it with the people who actually joined.
- **Leave** tab: add a date and a name when someone is on approved leave, so they show as Excused, not Absent.
- **Log** tab: one row per person per day (filled automatically).
- **Weekly Report** tab plus email: present, late and absent counts, attendance %, and the dates each person missed. Anyone with 2 or more absences is highlighted.

Data comes from the Google Meet REST API (conference records and participants), so nobody has to take attendance by hand.

## Requirements

- The script must be installed by the account that **owns the standup meeting** (the calendar event organizer). The Meet API only returns attendance for meetings you own.
- The standup must use the **same Meet link every day** (a recurring calendar event does this).
- Meet keeps attendance records for about 30 days, so `backfill()` can only go back that far.

## Setup (about 15 minutes, once)

1. **Make the sheet.** Signed in as the meeting owner, create a new Google Sheet, then go to Extensions > Apps Script.
2. **Paste the code.** Replace the contents of `Code.gs` with this folder's `Code.gs`. In Project Settings, tick "Show appsscript.json manifest file in editor", then replace `appsscript.json` with this folder's copy. Set `timeZone` to your office time zone.
3. **Turn on the Meet API.** Apps Script's built-in project can't do this, so:
   1. In [Google Cloud Console](https://console.cloud.google.com/), create a project (or use one you have).
   2. APIs & Services > Library > enable **Google Meet REST API**.
   3. APIs & Services > OAuth consent screen > set it up (choose "Internal" if you're on Google Workspace).
   4. Copy the **project number** from the project dashboard.
   5. Back in Apps Script: Project Settings > Google Cloud Platform (GCP) Project > Change project > paste the number.
4. **Edit `CONFIG`** at the top of `Code.gs`: the meeting code (the `abc-defg-hij` part of the Meet link), standup time, late grace minutes, who gets the report, and an optional Slack webhook.
5. **Run `setup()`** once from the editor and approve the permissions. It creates the tabs and schedules the daily check and the Friday report.
6. **Fill in the Roster tab.** Name, email, and the name they show up as in Meet if it differs (for example `Rahul S, Rahul Sharma`). Set Active to `N` for anyone who shouldn't be tracked.
7. **Test it.** Run `backfill` (checks the last 7 days), look at the Log tab, then run `sendWeeklyReport` to see the email.

## Daily upkeep

- **"Unmatched" rows in the Log** are people who joined but whose Meet name doesn't match anyone on the Roster. Add that name to their alias column. After fixing it, run `checkDate('2026-12-02')` (with that date) to redo the day.
- **Approved leave:** add it to the Leave tab before the daily check runs (or re-run `checkDate` for that day afterwards).
- **Holidays:** if no standup happened, that day is logged as "No meeting" and nobody is marked absent.

## Rules (change them in CONFIG)

| Status  | Rule |
|---------|------|
| Present | Joined by start time + `LATE_GRACE_MINUTES` and stayed at least `MIN_MINUTES_PRESENT` |
| Late    | Joined after the grace window |
| Absent  | Didn't join, or stayed less than `MIN_MINUTES_PRESENT` (stops people from joining for 30 seconds) |
| Excused | Listed on the Leave tab for that date |

## Limits

- Matching is done by Meet display name. People who join from a personal Gmail account or by phone may show a different name. That's what the alias column and "Unmatched" rows are for.
- Joining with the camera off still counts as present. The API can't tell whether someone is actually engaged.
