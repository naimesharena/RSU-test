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

| File | What it is |
| --- | --- |
| `data/sbi_forex_card_rates.csv` | Tidy history, one row per currency per rate card |
| `data/SBI_TT_Rates.xlsx` | Excel workbook — `USD` sheet, `All Currencies` sheet, `About` sheet |
| `data/pdf/SBI_FOREX_CARD_RATES_YYYY-MM-DD.pdf` | The original SBI PDF kept as proof |

| Sheet | Columns |
| --- | --- |
| `USD` | DATE, CARD TIME, TT BUY, TT SELL, BILL BUY, BILL SELL, FOREX TRAVEL CARD BUY/SELL, CN BUY/SELL — same layout as the `exchangerate` sheet in `final Calculation sheet-2025-26- DEEPAK.xlsx` |
| `All Currencies` | Every currency, long format, with a `UNIT (FC)` column |
| `About` | Source URL, scope, which rate applies to tax, coverage |

SBI quotes **JPY, THB and KRW per 100 units** — the CSV marks these with `unit = 100`.
For those, INR = amount × TT BUY ÷ 100.

### How it runs

`.github/workflows/sbi-tt-rate.yml` runs on GitHub Actions:

* **Weekdays 05:00 UTC (10:30 IST)** — SBI's first card of the day.
* **Weekdays 11:30 UTC (17:00 IST)** — picks up a later in-day revision.
* **Manual** — *Actions → SBI TT rate (daily) → Run workflow*.

Each run downloads the PDF, parses the date/time stamped *inside* the file, appends
only unseen rows, rebuilds the Excel workbook, and commits both to the repository.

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

python scripts/fetch_sbi_tt_rate.py            # fetch, append, rebuild the xlsx
python scripts/fetch_sbi_tt_rate.py --dry-run  # parse and print, write nothing
python scripts/fetch_sbi_tt_rate.py --pdf card.pdf   # parse a saved PDF

python -m pytest tests -q                      # parser tests
```

The parser refuses to record a card it does not trust: no `USD/INR` row, fewer than
15 currencies, or a USD TT BUY outside 40–150 raises an error instead of writing
bad data. GitHub Actions runs the tests before every update.

### Using the rate in the workbook

To pull today's/recent rates into an existing sheet, use a lookup against the USD
sheet, e.g. for the last day of a month:

```excel
=INDEX(SBI_TT_Rates.xlsx!USD!C:C, MATCH(DATE(2026,5,31), SBI_TT_Rates.xlsx!USD!A:A, 1))
```

`MATCH(...,1)` finds the latest card on or before the date, which is the correct
Rule 115 step-back when the target date falls on a weekend or holiday.
