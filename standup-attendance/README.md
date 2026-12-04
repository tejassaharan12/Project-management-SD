# Standup attendance tracker (cluster-wise)

A Google Sheet plus Apps Script. Every weekday it checks who joined each cluster's standup on Google Meet and logs each person as Present, Late, Absent or Excused. Every Friday it emails each cluster's report to that cluster's managers. The pilot is **Mcnroe**. More clusters can be added later with one block of settings each.

## Install (replacing the old ChatGPT script)

1. **Remove the old code.** Open the sheet, then Extensions > Apps Script. Delete every existing `.gs` file except one, rename that one to `Code`, and paste this folder's `Code.gs` into it.
2. **Replace the manifest.** Project Settings (gear icon) > tick "Show appsscript.json manifest file in editor". Open `appsscript.json` and replace it with this folder's copy. Change `timeZone` if you're not on India time.
3. **Check the Cloud link.** Still in Project Settings, under "Google Cloud Platform (GCP) Project", you should see your project number, not "Default". If it says Default, click Change project and paste the project number where you enabled the Meet API.
4. **Fill in the settings.** At the top of `Code.gs`, under `CLUSTERS > Mcnroe`, enter:
   - `MEETING_CODE`: the `xxx-xxxx-xxx` part of the Mcnroe standup link
   - `STANDUP_TIME`: for example `10:00`
   - `REPORT_RECIPIENTS`: who gets the weekly email
5. **Install.** Save, choose `setup` in the function dropdown, click Run, and approve the permissions. If Google shows "unverified app", click Advanced > Go to project. This deletes the old script's schedules, creates the tabs, and sets up the daily and weekly runs.
6. **Fill in the Roster tab**, one row per person:

   | Name | Email | Cluster | Meet display name(s), comma separated | Active (Y/N) |
   |---|---|---|---|---|
   | Rahul | rahul@co.com | Mcnroe | Rahul Sharma | Y |
   | You (organizer) | you@co.com | Mcnroe | Your Meet name | N |

   Put yourself in as `N` so you're recognised but not tracked.
7. **Check the setup.** Reload the sheet. A **Standup** menu appears. Click Standup > **Check setup**. It writes a "Setup Check" tab with a green, red or yellow result for each item. It tests the Cloud link, Meet API access, meeting code, roster and schedule, and does a dry run on the latest Mcnroe call to show who matched and which names it didn't recognise. Fix anything red.
8. **Fill past data (optional).** Standup > Re-check last 7 days fills in the Log from recent calls.

## The Standup menu

| Item | What it does |
|---|---|
| Check setup | Tests everything and shows what's broken |
| Run today's check now | Same as the automatic daily run |
| Re-check a past date… | Redo one day, for example after adding leave or an alias |
| Re-check last 7 days | Fills in recent history (Meet keeps about 30 days) |
| Send weekly report now | Sends the weekly email immediately |
| Install / reset | Recreates the tabs (if missing) and the schedule |

## Day to day

- **Leave tab:** add the date and name for approved leave, and that person is marked Excused. If you add it after the day was checked, use "Re-check a past date…".
- **"Unmatched" rows in the Log** are people whose Meet name didn't match anyone on the Roster. Add that name to the right person's alias column, then re-check that date.
- **No standup that day** (for example a holiday): it's logged as "No meeting" and nobody is marked absent.
- **If the daily run fails**, you get an email explaining why.

## Rules (change them in SETTINGS)

| Status | Rule |
|---|---|
| Present | Joined by start time + 5 minutes and stayed at least 3 minutes |
| Late | Joined more than 5 minutes after start |
| Absent | Didn't join, or stayed less than 3 minutes |
| Excused | Listed on the Leave tab for that date |

## Adding the next cluster

Add a block under `CLUSTERS` with that cluster's meeting code, time and recipients. Add its people to the Roster with that cluster name, then run Check setup. The same Google account must organize that cluster's standup, because Meet only shares attendance with the organizer.
