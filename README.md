# Foreign Assets & Income Tax Working Tool

A local desktop working-paper application for Indian FY-based reporting. It creates a **new** Excel workbook from selected inputs and independently calculates the supported schedules; it does not copy the original FA Valuation or G&L calculation tabs.

## Run

- Python 3.10+
- Install dependencies: `python -m pip install -r requirements.txt`
- Start: `python run_app.py`
- A graphical desktop session with Tkinter is required.

## Input / workbook mapping

1. Set the FY start year (for FY 2025–26 enter `2025`). The application sets capital-gain/income period to 1 April–31 March, Schedule FA reporting period to 1 January–31 December of the FY start year, and the asset/liability reference date to 31 March of the next year.
2. In auto mode, the app fetches the required feed files from the public branch `arena/d0bb8a22-rsu` only when Generate is clicked. The feed bytes are held in memory and are not written to a local cache. It uses `data/stock-history/US_Stock_History.xlsx` and maps each imported ticker to a same-named worksheet. A local feed checkout or separate stock workbook can be selected as an override. Price sheets need `Date` and `Close/Last` (or `Close`); `High` is optional. The peak measure uses the highest `Close/Last`, not intraday `High`.
3. Repository-feed rates are the default. The app fetches the historical `exchangerate` sheet (DATE / TT BUY) from the feed branch's calculation workbook and merges it with `data/SBI-TT-rate/USD.xlsx`; cards are ordered by date/time, with JPY/THB/KRW normalized from per-100 quotes. It also fetches `data/RBI-reference-rate/USD.xlsx`. SBI TT BUY is preferred; lookup steps back to the latest available SBI card on or before the lookup date. RBI reference is only used when **no SBI quote exists on or before that date**, and every such fallback is flagged in Error Report because RBI's mid-rate is not SBI TT BUY. This intentionally does not replace an earlier SBI TT quote with a same-day RBI rate. Fetch failures are reported and leave missing conversions blank. Manual workbook mode remains available. For purchase, sale, dividend and peak-date conversions, the default lookup date follows the existing workbook pattern: last available rate on or before the prior month-end. Snapshot valuation uses the last available rate on or before its valuation date. Review RBI fallback values before filing.
4. Add one or more transaction `G&L Expanded` workbook(s). The supported import uses `Record Type=Sell` rows and fields for Symbol, Quantity, Date Acquired, Adjusted Cost Basis, Date Sold and Total Proceeds. Acquisition cost/proceeds in foreign currency are source facts; INR values and gain/loss are recalculated by this application.
5. Separately add one or more `ByStatus_expanded_*_holding.xlsx` workbooks. The app imports `Sellable` worksheet rows with Record Type, Symbol, Date Acquired and Sellable Qty. These are treated as candidate current open lots, not as historical balances. Lots with acquisition dates after a selected reporting date are excluded from that date's reconstructed balance.
6. Add dated PDF statements individually. For supported E*TRADE statements, the app extracts matching ticker position-share totals and statement end dates, plus identifiable `Qualified Dividend`, `Tax Withholding`, and `Interest Income` rows from `CASH FLOW ACTIVITY BY DATE`. Reconstructed lot totals from ByStatus plus G&L sales are compared with dated statement balances. Parsed dividend/interest amounts are converted using the prior-month-end rate from the selected INR sheet, as in the existing workbook method. PDFs and parsed activity rows remain visible in PDF Extraction; image-only pages need OCR/manual extraction.
7. G&L, ByStatus, and PDF inputs are optional. Missing files/sheets do not block generation; the workbook is still created with blank sections and explicit Error Report warnings. Choose an output path and generate. Review all schedules before any filing use.

## Included output tabs

Dashboard, FA Valuation, Capital Gains, Dividend, Other Income, INR Working, Stock Transactions, PDF Extraction, Reconciliation, Tax Summary and Error Report.

## Current boundaries — important

- This is an initial working tool, not a return-filing product or a tax opinion. Identifiable E*TRADE cash-flow qualified dividends, tax withholding and bank interest are extracted into Dividend and Other Income; confirm statement completeness and classifications manually. Peak-price FX uses the prior-month-end supplied rate, consistent with the source workbook's lookup pattern. Other foreign income, foreign tax credit/Form 67/Schedule TR and tax liability are not fully determined by the app and require supporting evidence and professional review.
- FA lot assembly combines G&L sale lots with ByStatus Sellable lots; statement PDFs supply dated stock-level share control totals. Any of these inputs can be omitted to produce a draft, but missing G&L can leave Capital Gains empty, missing ByStatus can omit open holdings, and missing PDFs removes extracted income and balance reconciliation. A ByStatus workbook is a point-in-time source, not a historical ledger. Later dispositions missing from G&L, partial sales, transfers, splits, mergers, vesting/release tax basis and unreported share movements can still cause differences; mismatches and absent controls are flagged for manual reconciliation.
- The FA peak measure is the highest supplied daily closing price (`Close/Last`) while each lot existed in the calendar reporting period—not intraday `High`. It uses supplied daily history and does not interpolate intraday holdings.
- In FA Valuation, the independently calculated acquisition cost is historical `Close/Last × shares × the selected acquisition FX lookup`; sale consideration INR is foreign proceeds × selected sale FX lookup. These are workpaper calculations, not a legal conclusion about Schedule FA valuation, ownership, cost or reportability. AL shares/cost columns must be reconciled to the taxpayer's 31 March position and applicable instructions.
- Capital-gain holding period is shown in days; the tool leaves tax classification unclassified and does not assume rates. Validate the applicable Act, Rules, Finance Act, notified schedules, taxpayer facts and AY instructions.
- The Reconciliation tab provides audit/source traceability for imported rows. A cell-by-cell audit of a separate original calculation workbook is not currently wired into the interface; do not interpret the absence of a formula exception as validation.

The app flags missing prices/rates rather than substituting estimated values. Retain source files and professional review evidence with the generated workbook.

## Feed transport / privacy note

The desktop app makes HTTPS requests to GitHub's Contents API when Generate is clicked and parses the responses in memory; it does not store feed files under AppData or another cache folder. The current feed publishes all tickers in one stock-history workbook, so that workbook's bytes still reach the local app process. Avoiding transfer of unrelated tickers requires per-ticker feed artifacts or a server-side service; a static GitHub branch does not provide a WebSocket endpoint.
