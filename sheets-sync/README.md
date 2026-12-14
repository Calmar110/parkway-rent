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
- Taxes, lease links, status logs and to-dos stay in the app only.
- The PAID/LATE tabs (Frey Rd, Old Wm Pn) are typed by hand and are not touched.

The sync matches rows to units using a hidden **App ID** column (AC), which it fills in on the first run.
Don't delete that column.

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
