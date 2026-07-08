# Kaizen Statement Categorizer

A Streamlit dashboard for categorizing Chase Business, Personal, and credit card statement PDFs into accountant-ready Excel workbooks.

## Features

- **Upload any number of monthly PDF statements** — business and personal side-by-side
- **Auto-detects three statement layouts**: Business Complete Checking, Personal Total Checking
  (including the newer unified-ledger format), and Chase credit card statements
- **Automatic categorization** using editable keyword-based rules
- **Pre-generation review**: before building the Excel, unrecognized vendors are grouped (once per
  vendor, not once per transaction) so you can assign categories and optionally save them as
  permanent rules
- **Filterable everywhere**: every sheet has AutoFilter dropdowns, plus a consolidated
  "All Transactions" sheet spanning every period
- **Full separation** of operating totals from capital / non-operating items (property, owner
  distributions, refunds, credit card payments that would otherwise double-count)
- **Rules persist** between sessions in JSON files

## How to run locally

### 1. Install Python 3.10 or newer

Download from [python.org](https://www.python.org/downloads/) if you don't have it.

### 2. Install dependencies

Open a terminal in this folder and run:

```bash
pip install -r requirements.txt
```

### 3. Install `pdftotext` (recommended, best PDF parsing quality)

- **macOS**: `brew install poppler`
- **Ubuntu/Debian**: `sudo apt-get install poppler-utils`
- **Windows**: download poppler from [poppler-windows](https://github.com/oschwartz10612/poppler-windows/releases/) and add it to your PATH

If you skip this, the app falls back to pdfplumber (already installed via requirements.txt) — slightly slower and slightly less robust at page boundaries, but still works, and the app will warn you if totals don't reconcile.

### 4. Start the app

```bash
streamlit run app.py
```

It should open automatically in your browser. **If the page hangs with an endless spinner and never loads**, this is a known quirk where some browsers try to reach the server over IPv6 first, get no response, and never fall back to IPv4. Manually go to:

```
http://127.0.0.1:8501
```

(type the address `127.0.0.1`, not `localhost`) — this almost always fixes it immediately.

## How to deploy publicly (free, permanent URL)

1. **Sign up for GitHub** (free) at https://github.com if you don't have an account.

2. **Create a new repository** and upload this folder's files to it (drag the individual files — `app.py`, `parser.py`, etc. — not the outer folder — into GitHub's "Add file → Upload files").

3. **Sign in to Streamlit Community Cloud** at https://streamlit.io/cloud using your GitHub account.

4. Click **"New app"**, select your repository, and click **Deploy**.

5. You'll get a permanent URL like `https://kaizen-categorizer.streamlit.app`.

**Important:** Make sure `packages.txt` (listing `poppler-utils`) is included when you upload the files — Streamlit Cloud reads this to install `pdftotext` automatically, giving you the same reliable parsing as a local install. Double-check it shows up in your repo's file list after uploading (GitHub sometimes hides less common filenames in drag-and-drop).

## File structure

```
dashboard/
├── app.py                  # Streamlit UI (Upload / Rules / About tabs)
├── parser.py                # Chase PDF parser — 3 statement layouts, auto-detected
├── categorizer.py           # Rule engine + pre-generation review grouping helpers
├── excel_builder.py          # Excel generators for business and personal accounts
├── rules_store.py           # JSON persistence + default rules
├── requirements.txt          # Python dependencies
├── packages.txt              # apt packages for Streamlit Cloud (poppler-utils)
├── rules_business.json       # (auto-generated on first run) — editable in the UI
├── rules_personal.json       # (auto-generated on first run) — editable in the UI
└── README.md                 # this file
```

## How the categorizer works

Rules are ordered lists of `[keyword, category]` pairs. When a transaction comes in, its
description is lowercased, and the categorizer walks through the rules top-to-bottom. The
**first rule whose keyword is a substring of the description wins**.

More specific rules should be at the top; more general (catch-all) rules at the bottom.

Categories can be marked as **Capital / Non-Operating** (excluded from the main totals) and/or
**Distribuição de Lucro** (owner distributions sub-group, business only). Do this in the Rules tab.

## Statement types

The parser auto-detects which of the three layouts a PDF uses — you don't need to tell it.

- **Business Complete Checking**: separate DEPOSITS / ATM & DEBIT / ELECTRONIC / FEES / CHECKS
  PAID / OTHER WITHDRAWALS sections.
- **Personal Total Checking (unified ledger)**: a single "TRANSACTION DETAIL" table with a
  running balance column; amount sign (+/-) determines income vs. expense.
- **Credit card statements**: "ACCOUNT ACTIVITY" split into "PAYMENTS AND OTHER CREDITS" (money
  paying down the card — categorized as `CREDIT CARD PAYMENT` and marked Capital/Non-Operating by
  default, since it's normally already counted once as a checking-account expense) and "PURCHASE"
  (real spending — categorized normally, same rule set as debit card purchases). Upload these in
  the **Personal** box.

## Adding new banks or statement types

The parser assumes Chase's specific section headers. To add support for a different bank or a
new Chase layout, look at `is_credit_card_statement()` / `_detect_period()` in `parser.py` as a
template for how detection + parsing branches work, and add a new branch following the same
pattern.

## Troubleshooting

- **"No PDF library available"** — install poppler-utils or pdfplumber (should be automatic via requirements.txt).
- **Categories look wrong** — check the Rules tab. Rules are checked top-to-bottom; you may need to move a rule higher up.
- **A transaction is "UNCATEGORIZED"** — it didn't match any rule. The pre-generation review step
  will show it to you before building the Excel; assign a category there.
- **Parsed totals don't match the statement's own summary** — you'll see a warning banner. This
  usually means PDF text extraction quality was degraded (missing `pdftotext`/poppler). Installing
  poppler (see above) resolves this in almost all cases.
- **Excel shows a "circular reference" warning when opened** — this was a real bug in an earlier
  version (a subtotal formula could reference its own cell when a whole category section was
  empty) and has been fixed. If you still see it, you're on an old version of the files — redeploy
  with the current ones.
- **App hangs on an endless spinner when run locally** — see the IPv4/IPv6 note above.
