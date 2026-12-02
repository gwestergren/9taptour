# 9 Tap Tour data service

The website keeps Tour data in the Google Sheet **9 Tap Tour Data** (Greg's Drive, folder `9taptour`).
`Code.gs` is a small Google Apps Script web app that sits inside that sheet: the site reads data from it and sends
check-ins, scores, Setup, venues, member edits, pots and finalized results to it.

## Install it (about 5 minutes, once)

1. Open the sheet **9 Tap Tour Data**. In the menu choose **Extensions → Apps Script**. A new tab opens.
2. At the top left, click **Untitled project** and rename it **9 Tap Tour API**.
3. In `Code.gs`, select everything and delete it. Paste in the whole of `backend/Code.gs` from this repo. Press **Ctrl+S**.
4. In the toolbar, pick **setup** in the function list (next to Debug), then click **Run**.
   - Google asks for permission: **Review permissions** → pick your Google account → **Advanced** →
     **Go to 9 Tap Tour API (unsafe)** → **Allow**. (It says "unsafe" only because the script is yours and not published by Google.)
   - The Execution log at the bottom shows `Staff key: ...`. Keep it private, like a password. Don't paste it in chat or email.
     It will go into the website's private Azure settings when staff sign-in is turned on.
5. Click **Deploy → New deployment**. Click the gear next to "Select type" and choose **Web app**.
   - Description: `v1`
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Click **Deploy**, then **Copy** the **Web app URL** (it ends in `/exec`).
6. Test it: paste the URL in a browser and add `?ping=1` to the end. You should see `{"ok":true,...}`.
   Add `?tabs=Pots` instead and you should see the pots from the sheet.

## Updating the script later

Paste the new code, press **Ctrl+S**, then **Deploy → Manage deployments** → pencil icon →
Version: **New version** → **Deploy**. The web app URL stays the same.

After an update, pick **runFixes** in the function list and click **Run** once. It does any one-time tidy-up of the tabs right away
(otherwise the first visitor's page waits while it runs). The Execution log shows nothing when all went well.

## Where each value lives (Nov 28, 2026)

Every value has one home, and each website page reads the tab that holds it. The **Read me** tab in the sheet has the full list.
Schedule = dates, centers, squad times. Tournaments = what happened that day (check-in open, closed squads, lanes out of service, entries, total paid, cut).
Results = places (1st place is the winner). Venues = lanes and format. Settings = fees, check-in minutes, handicap formula.
Members = bowlers (Hdcp is always worked out from Average). Pots, BOTY, Recaps, Jackpot Winners as named. Check-ins and Scores are filled on tournament day and are kept (Finalize never wipes them; Greg, Nov 28 and Dec 2).

## What it allows

- Anyone can read the public tabs. Phone and Email columns are never sent out.
- Anyone can add a check-in (bowlers check in from their phones).
- Everything else needs the staff key. If it ever leaks, run **newStaffKey** once and the old key stops working.

## Running averages (Dec 2, 2026)

Averages are worked out after every event (Mark's notes), from Tour games only.

- **Finalize day** adds each bowler's games and scratch pins from that day's Scores to two Members columns, **Tour games** and **Tour pins**.
  Sample (demo) games never count.
- **Average** = Tour pins / Tour games, rounded down, once a bowler has at least the Settings value **Averages: minimum games**
  (3 if blank, one tournament). Until then the average already on file stays. **Hdcp** follows the Average as always.
- The **Averages log** tab keeps one row per bowler per finalized day (games and pins added). **Reopen** takes that day back out;
  finalizing again replaces it, so a day never counts twice.
- Because the running totals live on Members, old Scores are never needed to work out an average, so they can be archived.
- When the old site's averages are imported, put each bowler's past games and pins in Tour games / Tour pins so new events add on top.

## Season archive (Dec 2, 2026)

A Google Sheet file holds 10 million cells. Check-ins and Scores grow fastest (about 350,000 cells a season), so the file would
fill up in roughly 25 years. To keep it small, each finished season's Check-ins and Scores rows move to their own file.

**It runs by itself each January.** Google timers can't be set to once a year, so a timer (made by runFixes) checks on the 15th of
each month at about 3 AM. The first check of a new year (normally Jan 15) archives last season; the other checks see it's done and stop. If a day from last season still needs
Finalize, nothing moves and you get an email listing it; the next month's run tries again.

**To archive by hand** (for example right after fixing what the email said):

1. Open the sheet. A **9 Tap Tour** menu appears next to Help (reload the sheet once after installing this version).
2. **9 Tap Tour → Archive a season...**, type the year (last year is suggested), **OK**.
3. Google asked for Drive, Sheets, email and timer access when this version was installed; that's what lets it create the archive file, email you, and run every month.

**What it does:**

- Makes a new file **9 Tap Tour Data <year>** in the same Drive folder, with that year's Check-ins and Scores rows.
- Checks the copy has every row, then adds a Settings row **Archive <year>** with the new file's id, then removes those rows here.
  If the check fails nothing is removed.
- Refuses the current season, a season already archived, and any day that has scores but no Results yet (finalize it first).
- Results, Members, Jackpot Winners, BOTY, Pots, Recaps, Schedule, Tournaments and Venues stay in this file. The public pages read only those,
  so nothing on the website changes.

**How the website reads it:** when a page asks for Check-ins or Scores of a date whose year has an **Archive <year>** row in Settings,
the script reads that file instead. Nothing to set up on the site. Archived days are read-only: check-ins, scores, Finalize and Reopen
for them are refused. Don't rename the Settings row or delete the archive file; moving or renaming the file is fine.

## One-time data fixes (Dec 2, 2026)

When data has to go into the sheet from outside (payout lists, member averages, name fixes), it ships inside Code.gs as a
one-time fix that runFixes runs once. Once runFixes shows **Completed**, the fix and its data are taken out of Code.gs again,
so the script stays short. The Dec 2 cleanup removed all fixes up to then; the full file with that data is kept in the
project files (backend/one-time-fixes). A bulk fix must write each tab in one go, never row by row, or Google stops it at 6 minutes.
