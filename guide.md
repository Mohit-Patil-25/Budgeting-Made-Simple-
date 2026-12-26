# Complete Setup Guide — Household & Group Finance System

Follow this step-by-step guide to set up the system from scratch in Google Sheets and Google Apps Script.

---

## Step 1: Create the Google Sheet
1. Open [Google Sheets](https://sheets.google.com) and create a **Blank spreadsheet**.
2. Rename it to **Household Finance** (or any name you prefer).
3. Open **Extensions → Apps Script**.

---

## Step 2: Add the Apps Script & HTML Files
In the Apps Script editor (left sidebar under **Files**):

1. Open the default `Code.gs` file, delete its contents, and paste the contents of `Code.gs`.
2. Click the **+** icon next to **Files** → **Script** and create the following files, pasting the corresponding code into each:
   - `Phase2` (from `Phase2.gs`)
   - `Phase3` (from `Phase3.gs`)
   - `WebAppApi` (from `WebAppApi.gs`)
   - `SetupWizard` (from `SetupWizard.gs`)
3. Click **+** → **HTML** and create:
   - `Form` (from `Form.html`) — *make sure the name is exactly `Form` without `.html`*.
4. Press **Ctrl + S** (or **Cmd + S**) to save the project.

---

## Step 3: Initialize Sheets & Permissions
1. Return to your Google Sheet tab and **refresh the page**.
2. Wait a few seconds for the **Finance** menu to appear in the top menu bar.
3. Click **Finance → Setup sheets**.
4. When prompted for authorization:
   - Click **Continue** → choose your Google account.
   - Click **Advanced → Go to [Project Name] (unsafe) → Allow**.
5. Once finished, click **Finance → Setup phase 2-3**.

---

## Step 4: Simplify the Spreadsheet Tabs (Optional)
To hide internal system tabs (`Ledger`, `Expense Splits`, `Audit Log`, `Categories`, `Monthly Reports`) so only the clean core tabs are visible:
1. Open **Extensions → Apps Script**.
2. In the top toolbar, select `setupSimpleView` from the function dropdown and click **Run**.
3. *(To unhide all tabs later for auditing, run `showAllTabs`.)*

---

## Step 5: Deploy the Web App (Mobile & Desktop UI)
1. In the Apps Script editor, click **Deploy → New deployment**.
2. Click the gear icon next to *Select type* and choose **Web app**.
3. Configure:
   - **Description**: `v1`
   - **Execute as**: `Me`
   - **Who has access**: `Only myself` *(or `Anyone with Google account` if sharing with family)*
4. Click **Deploy** and copy the **Web app URL**.
5. Open the URL on your phone's browser and tap **Add to Home Screen** to use it like a native app.

---

## Step 6: Configure Automation Triggers (Optional)
In the Apps Script editor, run these functions once from the toolbar:
- `installTriggers`: Enables hourly Gmail bank alert imports + daily budget rollovers and recurring expense checks.
- `installWeeklyDigestTrigger`: Sends a weekly financial summary email every Sunday at 9:00 AM.

---

## Step 7: Test with Demo Data (Optional)
1. Run `loadDemoData` from the Apps Script editor to populate sample transactions (income, transfer, shared dinner, loan, partial repayment).
2. Open your Web App URL to explore the **Dashboard**, **Pending**, and **Ledgers** tabs.
3. When ready to start using it for real, run `resetToCleanLedger` to clear the sample transactions while keeping your accounts, people, and categories.
