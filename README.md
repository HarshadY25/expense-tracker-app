# Expenses

A free iPhone app (installable web app) for logging bank payments, receipts and transfers across banks and projects, with one-tap Push to Sheet into the Google Sheet tracker.

- Date and Mode are required on every entry. Works offline. Entries are stored on the phone.
- Push to Sheet appends new entries to the tracker tab, columns A to K (Date, Bank, Mode, Amount, Type, From / To, Purpose / Transaction Note, Property / Business, Reference / UTR, Remarks, Running Balance).
- A transfer between two banks becomes a Debit row and a Credit row.
- Settings: edit banks and projects, manage people, export CSV, backup and restore.

## Setup (once)

### 1. Connect your Google Sheet
1. Open the tracker sheet on a computer. Go to **Extensions > Apps Script**.
2. Click **+** next to Files, choose **Script**, name it `Expenses`, and paste the contents of [`apps-script/Code.gs`](apps-script/Code.gs).
3. Change `SECRET` at the top to any long password-like text. Save.
4. Click **Deploy > New deployment**. Type: **Web app**. Execute as: **Me**. Who has access: **Anyone**. Click **Deploy** and allow access when Google asks.
5. Copy the **Web app URL** (ends in `/exec`).

"Anyone" only lets someone who has both the secret link and the secret text add rows. Nobody can read your sheet through it.

### 2. Install on iPhone
1. Open the app link in **Safari**.
2. Tap **Share > Add to Home Screen**.
3. Open it from the home screen, go to **Settings**, paste the Web app URL and your secret, and tap **Test connection**.

## Files
- `index.html` the app
- `sw.js` offline support
- `apps-script/Code.gs` the Google Sheet bridge
