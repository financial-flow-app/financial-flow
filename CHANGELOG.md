# Changelog

## 0.10.0

- **Appearance choice.** On the Workbook page under This app, pick **Phone setting** (the default), **Light** or **Dark**. The choice stays on the phone even if you remove the workbook.
- **Giving puts the balance first.** Tithe this month and the log come first; the donation form opens from **+ Add a donation** and folds away again after you add one. Amounts on Giving show cents, so the balance and Tithe by month match to the penny.
- **The end of a month.** Below This month, the month says what's still to do (the required balances missing), or that it's in, with **Export now** when the workbook hasn't been exported since.
- **Less reading each month.** Once a month has been finished, the how-to text on Balances, Income and Investments folds behind **How to fill this**.
- **Easier to tap and read.** Small controls (×, ⋯, ±, the Workbook chip, the Dashboard's Fill button, deposit rows and their Add buttons) have full 44 px tap areas; buttons and rows give a quick press and focus cue (respecting Reduce Motion). Automatic numbers are easier to read and carry an **AUTO** tag alongside the italics; muted labels have more contrast.
- **Clearer feedback.** **Tithe by month** shows ▸ / ▾ again; failed imports, exports and storage errors show in red with ⚠ and a × to dismiss them; Import and Export show **Importing…** / **Exporting…** while working.

## 0.9.0

- **Tithe by month, worked out by date.** Tithe is now kept by calendar month instead of by quarter. Each dated deposit adds its tithe on its own date; income with no date counts on the 1st of its month; each donation pays down what is owed when it is given, and on the same day pay counts first. When extra giving doesn't carry forward, anything given beyond what is owed is dropped at once.
- **Dated deposits.** Inside a month in the Ledger, each tithe-able income source has **+ Add a deposit** (date, amount, an optional note). A deposit stays in the month where you added it, whatever its date, and the source's grey amount includes it. Tap a deposit to change or delete it. Renaming a source keeps its deposits with it.
- **Statement closes on day**, from the ⋯ beside an income source (or when adding one): it suggests the month for deposits typed in Excel without one.
- The Dashboard and Giving show **this month's** tithe ("This month: $X given of $Y owed"). Giving lists **tithe by month**: carried in, due, given, the balance, and any extra that wasn't counted.
- New wording for which month a statement belongs to: each month holds the statements that cover most of it (a statement ending on the 1st–15th goes in the month before; one ending on the 16th or later goes in that month). Type each statement's own ending balance (cards: the statement's new balance). Income and money moved into investments go in the month of the statement they appear on.
- Reads FFOS 4.2 workbooks (the new Income log sheet and close days) and still opens FFOS 4.0 and 4.1; dated deposits need the workbook updated to 4.2. Export writes only the deposits and close days you changed; every formula stays as it was.

## 0.8.2

- Clearer balance wording in the Ledger: every balance is as of the last day of the month, and a card or loan is what was owed that day (its current balance, not the statement). A statement balance is from a different day than the bank balances, so a card payment made in between was counted as spending one month and taken back the next. Paying a card early or in parts doesn't change spending, as long as every balance is from the same day.

## 0.8.1

- Safer updates: a new version's files are fetched under its build number, so GitHub's cache can't hand back an older copy, and they're kept only if their fingerprint matches the build. An update can no longer store a mix of old and new files; if something doesn't match, the version already on the phone keeps working and the next visit tries again.
- The browser check now cuts the network and reopens the app, and checks that it opens from the phone's copy with its data (on Chromium; Playwright's WebKit can't do this).

## 0.8.0

- Add accounts, investments and income sources inside a month in the Ledger (+ Add account, + Add investment, + Add income source). A new account takes an unused row of Settings, starts at $0 and isn't required, so no past month changes. The ⋯ beside each one renames it (goals that track an account follow), closes it in that month ($0 that month, then marked closed) or ends an income source (its Until date).
- The Ledger tab replaces Month and History: the month to fill next, this year's totals, the average month and every month (tap one to fill or fix it).
- No menu: Health checks open from the Dashboard's warning line, and the Workbook page (export, import, the app's version) from the chip in the top bar, which is always shown. The red dot is gone.

## 0.7.0

- Each tab has one job. Along the bottom: Dashboard, Month, Giving and Goals. At the top, ☰ More holds History, Import & export (was the File tab), Health checks and About.
- The Dashboard fits one phone screen: the most urgent health check with "+N more", net worth, liquid cash, owed, investments, tithe this quarter, a goals line and the accounts. Net worth opens History; tithe opens Giving; the goals line opens Goals.
- Goals has its own tab. History shows this year's totals, the average month and every month since the opening date. Giving shows the tithe balance and this year's tax-deductible giving at the top.
- The More button shows a red dot when an export is due; the phone's Back button returns from a page under More to its menu.

## 0.6.0

- Goals can be added, changed and deleted on the Dashboard. The form asks only for what the goal's type needs, with choices from your workbook. Export writes them into the goal rows of Settings, and nothing else there; other settings are still changed in Excel.

## 0.5.2

- The app turns with the phone. It used to stay upright when the phone was turned sideways. An app already on the home screen may take up to a day to pick this up; adding it to the home screen again makes it immediate (export first, to be safe).

## 0.5.1

- A ± button beside the “Moved into” fields, for phone number pads without a minus key.
- Export names show the time in 12-hour form, for example “FFOS 2026-10-18 12.01 AM.xlsx”.

## 0.5.0 (first release)

- Dashboard, Month, Giving and File screens for workbooks in the FFOS 4.0 format.
- Calculations identical to the workbook's, checked against Excel's own results.
- Export writes only the edited cells, names the file with the date and time, and stamps it, so an
  older copy is caught on import.
- Works offline; installs to the home screen; new versions wait for an Update tap.
- Reminder to export when entries have waited a month.
