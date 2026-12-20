# Google Sheets two-way sync

`Code.gs` keeps the **Data** tab of each yearly workbook ("Parkway Associates 2026",
"Parkway Associates 2027", ...) in sync with the app's `data.json`.

## What syncs
- Every month's **Paid** date (the app's Check date) and **Amount** for every unit, in both directions. The app's Check deposited date stays in the app only.
  If the app has more than one payment in a month, the sheet shows the latest date and the total.
- **Acct, name, address and rent**, in both directions, but only in the workbook for the
  current calendar year. Names differ between yearly books, so 2027 won't rename tenants during 2026.
- A unit added in the app gets a new row at the end of its location section.
  A row added to the Data tab becomes a new unit in the app.
- If the same month changed in both places since the last sync, the most recent edit wins.
  Every change and conflict is written to a **Sync log** tab.
- A run that changes nothing writes nothing to the Sync log. When GitHub or the network briefly doesn't
  answer, the sync tries again a few seconds later, and the next 5-minute run tries again too. The Sync log
  only shows an error once that has happened 3 runs in a row (about 15 minutes), then once an hour while it
  lasts, and "Sync is working again." when it recovers. Any other error (a bad token, a missing file) is logged at once.
- Taxes, lease links, status logs and to-dos stay in the app only.
- **Location tabs** (Frey Rd (A-P), Frey Rd (P-Z), Old Wm Pn): each month cell gets **PAID** or **PARTIAL**
  to mirror the app, using the app's rule (payments that cover the rent = PAID, less than the rent = PARTIAL).
  - Only blank, PAID, PARTIAL or LATE cells are changed. Any other text, and any formula, is left alone.
  - A month with no payment in the app is left as it is, so hand-typed LATE stays (and still counts in Months Late).
  - If a payment is deleted in the app, the cell is cleared only if it still shows what the sync wrote.
  - Columns are tied to units by a hidden **App ID** row under each tab, filled in on the first run by matching
    tenant name, acct, address and rent. Every match is written to the Sync log. If a column is matched wrong
    or not at all, unhide that row and type the right app ID (u01, u02, ...) in it.
  - This direction is one-way: typing PAID/LATE in these tabs does not change the app.

- **Google Calendar** (To-Do tab calendar): the workbook for the current calendar year also keeps the app's
  events and reminders in two-way sync with a Google Calendar named **Parkway Associates**. The first run creates
  that calendar in the Google account that approved the script. Then, every 5 minutes:
  - Events and reminders added, changed or deleted in the app are added, changed or deleted on the calendar.
  - Events added, changed or deleted on the calendar (in Google Calendar on a phone or computer) do the same in the app.
  - If one event changed in both places, the newer change wins. Every change is written to the Sync log tab.
  - "Notify me" becomes the event's Google notification. A reminder is a short event tagged as a reminder.
  - To-dos linked to an event are listed at the bottom of its Google description, with [x] when done.
  - Repeating Google events show in the app as read-only copies; change those in Google Calendar.
  - The sync looks 4 months back and 18 months ahead.
  - The calendar uses the time zone of your main Google Calendar (Eastern). A calendar made by a script starts in UTC,
    so the sync switches it on every run; events entered before 2026-12-17's fix move to the right time on the next sync.
  - To let Rich and Rob see it in their own Google Calendar, share it from Google Calendar:
    Settings > Parkway Associates > Share with specific people.

The sync matches rows to units using a hidden **App ID** column (AC), which it fills in on the first run.
Don't delete that column.

## Updating the script
When `Code.gs` changes, open each workbook's **Extensions > Apps Script**, replace `Code.gs` with the new file and Save.
You don't need to run Set up sync again; the 5-minute sync picks up the new code.

**After the 2026-12-17 calendar update:** the script now also uses Google Calendar, so Google must approve that
once. After pasting the new `Code.gs`, choose **Parkway > Sync now** in each workbook and approve the prompt
(Advanced > Go to project). Until you do, the 5-minute sync in that workbook stops with "Authorization required".

## One-time setup (per workbook, about 5 minutes)
1. **Make a token for the sheet.** On GitHub, go to Settings > Developer settings >
   Fine-grained tokens > Generate new token. Choose "Only select repositories" > `parkway-rent-data`,
   then Permissions > Contents: **Read and write**. Copy the token.
2. Open the workbook and choose **Extensions > Apps Script**.
3. Delete whatever is in `Code.gs`, paste in this folder's `Code.gs`, and click **Save**.
4. Close the script tab and reload the workbook. A **Parkway** menu appears.
5. Choose **Parkway > Set up sync**. Enter `Calmar110/parkway-rent-data` and the token.
   Approve Google's permission prompt. It says the script is "unverified" because it's your own script.
   Choose Advanced > Go to project.
6. Setup runs a first sync. After that the sync runs every 5 minutes, and you can run
   **Parkway > Sync now** any time.

Repeat steps 2 to 6 for the 2027 workbook. You can reuse the same token.
