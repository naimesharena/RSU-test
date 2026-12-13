# RSU — ETrade statements, capital gains and SBI TT rates

This repository holds the ETrade / Qualcomm / AMD statement PDFs, the capital-gains
working papers, and a daily archive of the **SBI telegraphic-transfer (TT) rate**
used to convert USD amounts into INR for Indian tax purposes (Rule 115 / Rule 206).

## SBI TT rate archive (automated, daily)

SBI publishes one **FOREX CARD RATES** PDF per business day at a stable URL:

<https://sbi.bank.in/documents/16012/1400784/FOREX_CARD_RATES.pdf>

It quotes eight rates per currency for a card covering transactions between
₹10 lakh and ₹20 lakh: TT buy, TT sell, bill buy, bill sell, forex-travel-card
buy/sell and currency-note (CN) buy/sell. **The TT BUY figure is the one Rule 115
uses to convert foreign salary, RSU perquisites, dividends and capital gains.**

### What gets produced

| Path | What it is |
| --- | --- |
| `data/history/<CCC>.xlsx` | **One workbook per currency** (30 files: `USD.xlsx`, `EUR.xlsx`, `GBP.xlsx`, …). Each has a `<CCC>` sheet and an `About` sheet |
| `data/pdf/<YYYY>/<MM>/<YYYY-MM-DD>.pdf` | The original SBI PDF, filed by year → month → card date |
| `data/sbi_forex_card_rates.csv` | Tidy history, one row per currency per card — the single source the workbooks are built from |

**Each currency workbook** has one row per rate card, in the same column layout as
the `exchangerate` sheet in `final Calculation sheet-2025-26- DEEPAK.xlsx`:

`DATE | CARD TIME | TT BUY | TT SELL | BILL BUY | BILL SELL | FOREX TRAVEL CARD BUY | FOREX TRAVEL CARD SELL | CN BUY | CN SELL`

`DATE` carries the card date plus the IST time SBI stamped on it, so an intraday
revision appears as a second row rather than overwriting the morning one. The
`About` sheet in each file records the currency, its unit, the source URL and the
date range covered.

SBI quotes **JPY, THB and KRW per 100 units** — the CSV marks these `unit = 100`
and their workbook notes it. For those, INR = amount × TT BUY ÷ 100.

**PDF folders** keep one file per card date, so the tree fills in naturally:

```
data/pdf/
├── 2026/
│   ├── 11/
│   │   └── 2026-11-13.pdf
│   └── 12/
│       └── 2026-12-11.pdf
```

A second card on the same date replaces that day's PDF (the latest revision of the
day is the one worth keeping as proof); every earlier date is preserved.

### How it runs

`.github/workflows/sbi-tt-rate.yml` runs on GitHub Actions:

* **Weekdays 05:00 UTC (10:30 IST)** — SBI's first card of the day.
* **Weekdays 11:30 UTC (17:00 IST)** — picks up a later in-day revision.
* **Manual** — *Actions → SBI TT rate (daily) → Run workflow*.

Each run downloads the PDF, parses the date/time stamped *inside* the file, archives
the PDF under `data/pdf/<YYYY>/<MM>/`, appends unseen rows to the CSV, rewrites the
workbooks for the currencies on that card, and commits everything back.

Notes:

* Runs are **idempotent** — rows are keyed on `(card_date, card_time, currency)`,
  so re-running, or running twice before SBI updates, adds nothing.
* SBI publishes **no card on weekends or bank holidays**. For a date with no card,
  use the most recent earlier date in the archive and record which date you used.
* If the PDF is more than 10 days old, the job prints a warning — that usually means
  a weekend/holiday stretch or that SBI moved the document link.
* Scheduled workflows only run from the **default branch**, so the daily job starts
  once this workflow is merged into `main`.

### Running it locally

```bash
python -m venv .venv && .venv/bin/pip install -r scripts/requirements.txt

python scripts/fetch_sbi_tt_rate.py                  # fetch, append, update workbooks
python scripts/fetch_sbi_tt_rate.py --dry-run        # parse and print, write nothing
python scripts/fetch_sbi_tt_rate.py --pdf card.pdf   # parse a saved PDF
python scripts/fetch_sbi_tt_rate.py --rebuild        # regenerate all workbooks from the CSV

python -m pytest tests -q                      # parser tests
```

The parser refuses to record a card it does not trust: no `USD/INR` row, fewer than
15 currencies, or a USD TT BUY outside 40–150 raises an error instead of writing
bad data. GitHub Actions runs the tests before every update.

#### How the PDF is read

SBI prints a labelled table (TT BUY … CN SELL) inside the PDF, so the parser locates
each of the eight rate columns **by its header label** and reads every currency row
through that mapping. This keeps all eight columns correctly aligned — critically
**CN SELL**, the right-most column, which text-order extraction silently loses when a
cell is blank or when column widths differ. Two weaker readers (x-position
clustering, then plain text) act as fallbacks if SBI ever changes the document, and
`--inspect` prints what each one extracts from the live PDF:

```bash
python scripts/fetch_sbi_tt_rate.py --inspect
```

Regression tests in `tests/test_parse.py` cover a filled CN SELL, a blank CN SELL
(it must stay blank rather than shifting into CN BUY), and an eight-column check
across every currency.

### Using the rates in your calculation sheet

Point a lookup at the per-currency workbook — for example the USD TT BUY rate on a
given date:

```excel
=INDEX('/path/data/history/USD.xlsx'!C:C,
       MATCH(DATE(2026,5,31), '/path/data/history/USD.xlsx'!A:A, 1))
```

`MATCH(...,1)` finds the latest card on or before the date, which is the correct
Rule 115 step-back when the target date falls on a weekend or holiday. Swap `USD`
for `EUR`, `GBP`, … and the workbook name follows the currency.
