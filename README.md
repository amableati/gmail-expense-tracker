# 📧 Gmail Expense Tracker

An automated personal finance management tool that extracts transaction details from Gmail and syncs them into Google Sheets using a single, modular Google Apps Script file—**intentionally built without any LLM or external AI APIs**.

Instead of forwarding sensitive bank emails to an LLM to translate fields or guess categories, the tracker uses **deterministic, programmatic pattern matching** (regex parsers, account aliases, and spreadsheet-driven mappings) to identify accounts, parse columns, and assign categories privately inside your Google account.

## 🚀 Key Features

* **Zero-LLM & Privacy-First:** No prompts, API keys, token quotas, or third-party model calls. All email parsing and categorization run deterministically inside Google Apps Script.
* **Pattern-Based Auto-Fetch:** Parses bank, credit card, prepaid card, auto-debit, investment, and UPI transaction alerts directly from Gmail, while filtering out OTPs, failed/declined alerts, marketing emails, wallet reloads, and mandate setup notices.
* **Config-Backed Account Resolution:** Resolves account and card aliases from a private `Config` sheet so raw account/card numbers are never hardcoded in the public script.
* **Dynamic Categorization:** Uses a tiered programmatic engine—checking explicit transfer/investment rules, `Mappings` sheet overrides (substring and two-word prefix matching), `Config` account aliases, and built-in keyword rules.
* **Smart Sync & Redacted Logging:** Maintains chronological order, supports interactive duplicate merging/cleanup, redacts raw account/card numbers in logged email snippets, and syncs category updates back to `Mappings`.

## 🧠 Why Zero-LLM / Deterministic Pattern Matching?

* **No External Data Exposure:** Financial emails and account identifiers stay inside your Gmail and Google Sheet.
* **Predictable & Debuggable:** Every parser rule and category match can be inspected and tested without model drift.
* **Zero Ongoing AI Cost:** Safe to run on hourly or daily triggers with no rate-limit failures.

## 🛠 Setup Instructions

### 1. Spreadsheet Setup

1. Create a Google Sheet named **Expenses**.
2. Create three tabs (keep `Config` and `Mappings` private—do not commit real account data to GitHub):
   * **`Expenses`**: Required columns are: `Date`, `Amount`, `Merchant`, `Payment Mode`, `Category`, `Column Type`, `Source Bank`, and `Raw Text`.
   * **`Config`**: Maps internal lookup keys, canonical aliases, and trailing digits (`Key`, `Alias`, `LastDigits`).
   * **`Mappings`**: Requires two columns: `Merchant Keyword` (A) and `Category` (B).

### 2. Apps Script Configuration

1. In your Google Sheet, go to **Extensions > Apps Script**.
2. Delete any existing code and paste your complete script.
3. Save the project.
4. Refresh your spreadsheet—the **"📊 Expense Tracker"** menu will appear in your toolbar:
   * `1. Fetch New Emails`
   * `2. Clean Duplicate Rows`
   * `3. Sync Mappings`

### 3. Automation (The "Set and Forget" Step)

1. In the Apps Script editor, click the **Triggers** tab (the alarm clock icon on the left sidebar).
2. Click **+ Add Trigger**.
3. Select `runAutomatedExpenseWorkflow` (or `fetchAllEmailsRaw` for fetch-only runs) as the function to run.
4. Change the "Select event source" to **Time-driven**.
5. Set it to run **Daily** or **Hourly** based on your preference.

## 💡 How to "Train" the Tracker

To teach the system how to categorize your transactions without retraining any model:

1. Identify a transaction in your `Expenses` sheet that needs a better category.
2. Manually change the **Category** in that row to your preferred value (using the allowed categories: `Travel`, `Shopping`, `Entertainment`, `Utility`, `Groceries`, `Investment`, `Food`, `Self Transfer`, `Health`, `Misc`).
3. Click **📊 Expense Tracker > 3. Sync Mappings**.
4. Future runs will reuse those `Mappings` rules automatically during programmatic categorization.

## ⚙️ How it Works

* **`parseEmailMessage` & `shouldIgnoreEmail`**: Deterministic text cleanup, noise filtering, and bank/instrument regex extractors.
* **`getConfigData` & `resolveAccountAlias`**: Reads account keys, aliases, and last digits from the `Config` tab so public code stays free of personal identifiers.
* **`autoCategorize`**: Applies tiered rules—explicit transfers/investments, `Mappings` sheet overrides, `Config` alias defaults, and keyword fallbacks.
* **`processAndLogExpense` & `redactAccountNumbers`**: Normalizes dates/amounts, attaches alias-backed bank labels, and redacts raw account/card numbers before writing the raw log column.
* **`syncMapping`**: Reconciles non-`Misc` categories from `Expenses` back into `Mappings`.
* **`clearSheetDuplicates`**: A built-in wizard to keep your data clean by merging or removing duplicate entries.

---

### Pro-Tip for Single-File Management

Because everything is in one file, **the order of functions does not matter** to the script execution. However, for your own sanity, keep the "Main" functions (like `onOpen` and `runAutomatedExpenseWorkflow`) at the top and the "Helper" functions (like `cleanText`, `redactAccountNumbers`, or `parseMyDate`) at the bottom. This makes the code much easier to navigate when you need to make changes!
