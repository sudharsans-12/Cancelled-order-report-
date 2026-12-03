# Monthly Cancelled Orders Report

A Streamlit app that turns a raw order export (`.xlsx` or `.csv`) into a monthly
**cancelled order count** report — by `nickname` and by `cancelled_by`.
Counts only: no sales, revenue or payment figures.

## Run locally

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

Then open the URL Streamlit prints (usually http://localhost:8501), upload the
file, choose year and month, and download the Excel reports.

## What the app does

| Section | Content |
|---|---|
| Upload | `.xlsx` / `.csv`; shows filename, total raw records, column check |
| KPI summary | Total Raw Orders · Total Cancelled Orders · Total Unique Cancelled Orders · Number of Nicknames · Number of Cancellation Types |
| Blank values | Counts of blank nickname, blank cancelled_by (shown as Unknown) and cancelled records with a blank order_number (excluded) |
| Report 1 | Nickname-wise cancelled order count (+ grand total) |
| Report 2 | Cancelled By-wise cancelled order count (+ grand total) |
| Details | Preview of the cancelled orders (original 12 columns) |
| Downloads | Nickname Summary · Cancelled By Summary · Complete Monthly Report |

There is no period filter: every number on screen and in every download covers all dates in the uploaded file.
File names use `MM_YYYY` when the data sits in one month, otherwise `MM_YYYY_to_MM_YYYY`.

### Required columns

`order_number, order_status, payment_status, order_item_status, ordered_date, channel,
nickname, cancelled_by, cancel_reason, cancel_reason_memo, seller_comments, payment_methods`

Header matching ignores case and spaces (`Order Number` is accepted). Extra columns are ignored.
A missing column produces a clear error naming every missing column.

## Counting rules

1. **Cancelled** = the normalised `order_status` contains the word *cancelled* / *canceled*
   (case, extra spaces, `_` and `-` are ignored). `payment_status` and `order_item_status`
   are never used. Statuses such as *Cancel Requested* are **not** counted — the
   "Order status overview" panel shows exactly which statuses were included or left out.
2. **Unique orders** — each `order_number` is counted once.
3. **Dates** — all dates in the file are included; `ordered_date` is only used for the date range shown and the file names.
4. **Blank** `nickname` / `cancelled_by` → **Unknown**. (The details sheet keeps the original blanks.)
5. **Conflicting duplicates** — if the same `order_number` appears with different
   `nickname` / `cancelled_by` values, the order is still counted once using its **first
   record in the file**, and a validation warning plus a list of those orders is shown.
6. **Not counted, with a warning:** cancelled records with no `order_number` (they cannot be de-duplicated); their count is shown under *Blank values*.
7. **Reconciliation** — both summaries and the detail list must add up to the unique
   cancelled order count; the dashboard shows ✅ when they do.

Nicknames are compared as written (after trimming spaces), so `Store A` and `store a`
are separate rows.

## Excel output

*Complete Monthly Report* — `Monthly_Cancelled_Orders_Report_MM_YYYY.xlsx`, exactly three sheets:

1. **Nickname Summary** — `nickname`, `cancelled_order_count`, Grand Total row
2. **Cancelled By Summary** — `cancelled_by`, `cancelled_order_count`, Grand Total row
3. **Cancelled Order Details** — the original 12 columns, one row per unique cancelled order

Also available separately: `Nickname_Cancellation_Summary_MM_YYYY.xlsx` and
`Cancelled_By_Summary_MM_YYYY.xlsx`.

Formatting: bold white headers on a dark-blue fill, auto column widths, filters,
frozen header row, right-aligned counts, highlighted Grand Total row (kept outside the
filter range so sorting never moves it), landscape print setup.

## Dates

ISO dates, real Excel dates, Excel serial numbers and `yyyymmdd` are read automatically.
For text such as `03/11/2026`, tick **Dates are day-first** in the sidebar if the data is DD/MM/YYYY.

## Tests

```bash
pip install pytest
python -m pytest -q
```

`test_report.py` checks the app against an independent plain-Python calculation
(6,000 randomised rows, CSV and Excel input) plus targeted cases: status variants,
duplicates, conflicts, month boundaries, bad dates, missing columns, empty files,
Excel structure and formatting, file names.

## Deploy (GitHub → Streamlit Community Cloud)

1. Push this folder to a GitHub repository (`.gitignore` already excludes data files).
2. On https://share.streamlit.io choose **New app**, pick the repository, branch and `app.py`.
3. Streamlit Cloud installs `requirements.txt` automatically. Theme and upload limit
   live in `.streamlit/config.toml`.

Raw exports contain customer data — if the app is public, restrict viewer access in the app's sharing settings.

## Project layout

```
app.py              the application (data logic + Excel export + UI)
requirements.txt    streamlit, pandas, openpyxl
test_report.py      verification suite
.streamlit/config.toml   theme and upload limit
```
