#!/usr/bin/env python3
"""
Fetch the State Bank of India (SBI) daily "FOREX CARD RATES" sheet and store the
TT (telegraphic transfer) buying/selling rates for every currency SBI publishes.

SBI publishes one PDF per business day at a stable URL:
    https://sbi.bank.in/documents/16012/1400784/FOREX_CARD_RATES.pdf

The PDF always shows the *current* card. To build a history we run this script on
a schedule (see .github/workflows/sbi-tt-rate.yml): each run reads the PDF date
stamped inside the file and appends a new row per currency only when that
(date, time) pair is not already recorded.

Outputs
-------
data/sbi_forex_card_rates.csv   long/tidy history, one row per currency per card
data/SBI_TT_Rates.xlsx          Excel workbook, USD sheet + all-currency sheet

Usage
-----
    python scripts/fetch_sbi_tt_rate.py              # fetch, append, rebuild xlsx
    python scripts/fetch_sbi_tt_rate.py --dry-run    # fetch + parse, write nothing
    python scripts/fetch_sbi_tt_rate.py --pdf x.pdf  # parse a local file instead
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import os
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import requests

PRIMARY_URL = "https://sbi.bank.in/documents/16012/1400784/FOREX_CARD_RATES.pdf"
FALLBACK_URL = "https://www.sbi.co.in/documents/16012/1400784/FOREX_CARD_RATES.pdf"

REPO_ROOT = Path(__file__).resolve().parent.parent
HISTORY_DIR = REPO_ROOT / "data" / "history"      # per-currency workbooks
PDF_ROOT = REPO_ROOT / "data" / "pdf"              # pdf/<YYYY>/<MM>/<YYYY-MM-DD>.pdf
CSV_PATH = REPO_ROOT / "data" / "sbi_forex_card_rates.csv"


def pdf_path_for(card_date: dt.date) -> Path:
    """data/pdf/<YYYY>/<MM>/<YYYY-MM-DD>.pdf — one file per card date."""
    return PDF_ROOT / f"{card_date:%Y}" / f"{card_date:%m}" / f"{card_date:%Y-%m-%d}.pdf"


def workbook_path_for(currency: str) -> Path:
    """data/history/<CCC>.xlsx — one workbook per currency."""
    return HISTORY_DIR / f"{currency.upper()}.xlsx"

CSV_COLUMNS = [
    "card_date",       # date printed on the SBI sheet, YYYY-MM-DD
    "card_time",       # time printed on the SBI sheet, 24h HH:MM (IST)
    "currency",        # ISO code, e.g. USD
    "unit",            # 1, or 100 for JPY / THB / KRW
    "tt_buy",          # TT BUY   <- the Rule 115 / Rule 206 rate for USD
    "tt_sell",
    "bill_buy",
    "bill_sell",
    "card_buy",
    "card_sell",
    "cn_buy",
    "cn_sell",         # currency notes
    "captured_utc",    # when our job downloaded the PDF
    "source_url",
]

# SBI quotes these three in terms of 100 foreign-currency units.
HUNDRED_UNIT_CURRENCIES = {"JPY", "THB", "KRW"}

CURRENCY_NAMES = {
    "AED": "UAE Dirham", "AUD": "Australian Dollar", "BDT": "Bangladeshi Taka",
    "BHD": "Bahraini Dinar", "CAD": "Canadian Dollar", "CHF": "Swiss Franc",
    "CNY": "Chinese Yuan", "DKK": "Danish Kroner", "EUR": "Euro",
    "GBP": "Great Britain Pound", "HKD": "Hong Kong Dollar", "JPY": "Japanese Yen",
    "KES": "Kenyan Shilling", "KRW": "Korean Won", "KWD": "Kuwaiti Dinar",
    "LKR": "Sri Lankan Rupee", "MYR": "Malaysian Ringgit", "NOK": "Norwegian Kroner",
    "NZD": "New Zealand Dollar", "OMR": "Omani Riyal", "PKR": "Pakistani Rupee",
    "QAR": "Qatari Rial", "RUB": "Ruble", "SAR": "Saudi Arabian Riyal",
    "SEK": "Swedish Krona", "SGD": "Singapore Dollar", "THB": "Thai Baht",
    "TRY": "Turkish Lira", "USD": "United States Dollar", "ZAR": "South African Rand",
}


class ParseError(RuntimeError):
    pass


@dataclass
class RateCard:
    date: dt.date
    time: str                             # "HH:MM" IST, 24h
    rates: dict[str, list[float | None]]  # code -> [tt_buy, tt_sell, bill_buy, ...]
    source_url: str = ""
    pdf_path: Path | None = None
    warnings: list[str] = field(default_factory=list)


# --------------------------------------------------------------------------- #
# Download
# --------------------------------------------------------------------------- #
def download_pdf(url: str | None = None, timeout: int = 60) -> tuple[bytes, str]:
    """Download the SBI rate card PDF, trying the fallback host on failure."""
    candidates = [url] if url else [PRIMARY_URL, FALLBACK_URL]
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
        ),
        "Accept": "application/pdf,*/*",
    }
    last_error: Exception | None = None
    for candidate in candidates:
        try:
            resp = requests.get(candidate, headers=headers, timeout=timeout)
            resp.raise_for_status()
            blob = resp.content
            if not blob.startswith(b"%PDF"):
                raise ParseError(f"{candidate} did not return a PDF (got {blob[:16]!r})")
            if len(blob) < 5_000:
                raise ParseError(f"{candidate} returned an implausibly small PDF ({len(blob)} bytes)")
            return blob, candidate
        except Exception as exc:  # noqa: BLE001 - fall through to next host
            last_error = exc
            print(f"  ! {candidate}: {exc}", file=sys.stderr)
    raise RuntimeError(f"Could not download the SBI rate card PDF: {last_error}")


def pdf_to_text(blob: bytes) -> str:
    """Extract plain text from the PDF, table-aware so rows stay on one line."""
    try:
        import pdfplumber
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("pdfplumber is required (pip install pdfplumber)") from exc

    table_lines: list[str] = []
    text_lines: list[str] = []
    with pdfplumber.open(io.BytesIO(blob)) as pdf:
        for page in pdf.pages:
            # Tables first: one currency row per line, with "|" keeping empty
            # cells in place (SBI leaves some cells blank, and a blank must not
            # let the following column's value shift left into the wrong slot).
            for table in page.extract_tables() or []:
                for row in table:
                    cells = [(c or "").replace("\n", " ").strip() for c in row]
                    if any(cells):
                        table_lines.append("|".join(cells))
            text_lines.append(page.extract_text() or "")

    if any("/INR" in line for line in table_lines):
        return "\n".join(table_lines)   # table-aware extraction is authoritative
    return "\n".join(text_lines)        # fall back to raw text if no table detected


# --------------------------------------------------------------------------- #
# Parse
# --------------------------------------------------------------------------- #
_NUM = r"-?\d+(?:\.\d+)?"
_NUM_FULL = re.compile(rf"^{_NUM}$")


def _score(values: list[float | None]) -> float:
    """Prefer the more fully populated row when a currency is listed twice."""
    present = [v for v in values if v is not None]
    return len(present) * 1000 + sum(present)


def _parse_pipe_row(line: str) -> tuple[str, list[float | None]] | None:
    """Parse 'UNITED STATES DOLLAR||USD/INR|92|92.85|...' keeping blanks in place."""
    cells = [c.strip() for c in line.split("|")]
    idx = next((i for i, c in enumerate(cells) if re.fullmatch(r"[A-Z]{3}\s*/\s*INR", c, re.I)), None)
    if idx is None:
        return None
    code = re.sub(r"\s*/\s*INR", "", cells[idx], flags=re.I).upper()
    values: list[float | None] = []
    for cell in cells[idx + 1:]:
        if not cell:
            values.append(None)
        elif _NUM_FULL.match(cell):
            values.append(float(cell))
        else:
            break          # first non-numeric, non-empty cell ends the row
    while values and values[-1] is None:
        values.pop()
    if len(values) < 8:
        values.extend([None] * (8 - len(values)))
    return code, values[:8]


def _parse_text_row(line: str) -> tuple[str, list[float | None]] | None:
    """Parse 'UNITED STATES DOLLAR USD/INR 92 92.85 ...' (blank trailing cells lost)."""
    m = re.search(r"\b([A-Z]{3})\s*/\s*INR\b((?:\s+" + _NUM + r")+)", line, re.I)
    if not m:
        return None
    values = [float(v) for v in re.findall(_NUM, m.group(2))]
    if len(values) > 8:
        return None
    values.extend([None] * (8 - len(values)))
    return m.group(1).upper(), values


def parse_text(text: str) -> RateCard:
    """Parse the SBI rate-card text into a RateCard."""
    flat = re.sub(r"[ \t]+", " ", text)
    delimited = "|" in text

    # ---- header: date ------------------------------------------------------
    m = re.search(r"Date\D{0,6}(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})", flat, re.I)
    if not m:
        raise ParseError("Could not find the 'Date' stamp in the SBI sheet")
    d, mo, y = (int(x) for x in m.groups())
    if y < 100:
        y += 2000
    try:
        card_date = dt.date(y, mo, d)
    except ValueError as exc:
        raise ParseError(f"Invalid date {d}-{mo}-{y} in SBI sheet") from exc

    # ---- header: time ------------------------------------------------------
    card_time = "00:00"
    mt = re.search(r"Time\D{0,6}(\d{1,2}):(\d{2})\s*([AaPp])?\.?[Mm]?\.?", flat, re.I)
    if mt:
        hh, mm = int(mt.group(1)), int(mt.group(2))
        ampm = (mt.group(3) or "").upper()
        if ampm == "P" and hh < 12:
            hh += 12
        elif ampm == "A" and hh == 12:
            hh = 0
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            card_time = f"{hh:02d}:{mm:02d}"

    # ---- currency rows -----------------------------------------------------
    rates: dict[str, list[float | None]] = {}
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if "INR" not in line.upper():
            continue
        parsed = _parse_pipe_row(line) if delimited else _parse_text_row(line)
        if not parsed:
            continue
        code, values = parsed
        if len(values) != 8 or all(v is None for v in values):
            continue
        if code not in rates or _score(values) > _score(rates[code]):
            # Keep the populated row when a currency appears twice (0-filled duplicates).
            rates[code] = values

    if "USD" not in rates:
        raise ParseError("USD/INR row not found — SBI may have changed the sheet layout")
    if len(rates) < 15:
        raise ParseError(f"Only {len(rates)} currency rows parsed; expected ~30")

    tt_buy = rates["USD"][0]
    if tt_buy is None or not 40 <= tt_buy <= 150:
        raise ParseError(f"USD TT BUY {tt_buy} looks wrong; refusing to record it")

    card = RateCard(date=card_date, time=card_time, rates=rates)

    today = dt.date.today()
    if card_date > today + dt.timedelta(days=1):
        card.warnings.append(f"PDF is dated in the future ({card_date}); check the source")
    if card_date < today - dt.timedelta(days=10):
        card.warnings.append(
            f"PDF is dated {card_date}, {(today - card_date).days} days ago — "
            "SBI may not have refreshed it (weekend/holiday, or the link changed)."
        )
    return card


def fetch(dry_run: bool = False, pdf_path: str | None = None, url: str | None = None) -> RateCard:
    if pdf_path:
        blob = Path(pdf_path).read_bytes()
        source = f"file://{Path(pdf_path).resolve()}"
    else:
        blob, source = download_pdf(url)

    card = parse_text(pdf_to_text(blob))
    card.source_url = source

    if not dry_run:
        archive = pdf_path_for(card.date)
        archive.parent.mkdir(parents=True, exist_ok=True)
        archive.write_bytes(blob)
        card.pdf_path = archive
    return card


# --------------------------------------------------------------------------- #
# Storage
# --------------------------------------------------------------------------- #
def load_history() -> list[dict]:
    if not CSV_PATH.exists():
        return []
    with CSV_PATH.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def _fmt(value: float | None) -> str:
    return "" if value is None else f"{value:g}"


def append_history(card: RateCard) -> int:
    """Append currencies not yet stored for this (date, time). Returns rows added."""
    history = load_history()
    seen = {(r["card_date"], r["card_time"], r["currency"]) for r in history}

    captured = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    new_rows = []
    for code in sorted(card.rates):
        if (card.date.isoformat(), card.time, code) in seen:
            continue
        v = card.rates[code]
        new_rows.append(
            {
                "card_date": card.date.isoformat(),
                "card_time": card.time,
                "currency": code,
                "unit": 100 if code in HUNDRED_UNIT_CURRENCIES else 1,
                "tt_buy": _fmt(v[0]),
                "tt_sell": _fmt(v[1]),
                "bill_buy": _fmt(v[2]),
                "bill_sell": _fmt(v[3]),
                "card_buy": _fmt(v[4]),
                "card_sell": _fmt(v[5]),
                "cn_buy": _fmt(v[6]),
                "cn_sell": _fmt(v[7]),
                "captured_utc": captured,
                "source_url": card.source_url,
            }
        )
    if not new_rows:
        return 0

    CSV_PATH.parent.mkdir(parents=True, exist_ok=True)
    write_header = not CSV_PATH.exists() or CSV_PATH.stat().st_size == 0
    with CSV_PATH.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS)
        if write_header:
            writer.writeheader()
        writer.writerows(new_rows)
    return len(new_rows)


def _f(value: str) -> float | None:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _as_datetime(row: dict) -> dt.datetime | str:
    """DATE column: date + the time SBI stamped, matching the workbook's style."""
    try:
        d = dt.date.fromisoformat(row["card_date"])
        h, m = (int(x) for x in row["card_time"].split(":"))
        return dt.datetime(d.year, d.month, d.day, h, m)
    except Exception:  # noqa: BLE001
        return row.get("card_date", "")


COLUMNS = [
    "DATE", "CARD TIME", "TT BUY", "TT SELL", "BILL BUY", "BILL SELL",
    "FOREX TRAVEL CARD BUY", "FOREX TRAVEL CARD SELL", "CN BUY", "CN SELL",
]


def _write_currency_workbook(code: str, rows: list[dict], *, unit: int) -> Path:
    """Write data/history/<CODE>.xlsx for one currency."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    name = CURRENCY_NAMES.get(code, code)
    scale = " (per 100 units)" if unit == 100 else ""

    wb = Workbook()
    bold = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="DDEBF7")
    ws = wb.active
    ws.title = code
    ws.append(COLUMNS)
    for r in rows:
        ws.append([
            _as_datetime(r), r["card_time"],
            _f(r["tt_buy"]), _f(r["tt_sell"]), _f(r["bill_buy"]), _f(r["bill_sell"]),
            _f(r["card_buy"]), _f(r["card_sell"]), _f(r["cn_buy"]), _f(r["cn_sell"]),
        ])

    for cell in ws["A"][1:]:
        cell.number_format = "DD-MM-YYYY HH:MM"
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=10):
        for cell in row:
            cell.number_format = "0.0000"
    for i, w in enumerate([18, 10, 10, 10, 10, 10, 20, 20, 10, 10], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for col in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = bold
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{max(ws.max_row, 1)}"

    # ---- About sheet, so every file is self-describing ---------------------
    about = wb.create_sheet("About")
    for row in [
        ["Currency", f"{code} — {name}{scale}"],
        ["Source", "State Bank of India — FOREX CARD RATES"],
        ["Source URL", "https://sbi.bank.in/documents/16012/1400784/FOREX_CARD_RATES.pdf"],
        ["Rate scope", "Card rates for transactions between Rs. 10 lakhs and Rs. 20 lakhs"],
        ["Currency unit", "INR per 100 units (SBI quotes this currency per 100)" if unit == 100
                          else "INR per 1 unit"],
        ["Which rate for tax", "TT BUY — the Rule 115 / Rule 206 telegraphic-transfer buying rate"],
        ["Updates", "Daily on business days via .github/workflows/sbi-tt-rate.yml"],
        ["Rows", len(rows)],
        ["Range", f"{rows[0]['card_date']} to {rows[-1]['card_date']}" if rows
                  else "no data yet"],
        ["Weekends/holidays", "SBI publishes no card; use the latest earlier date (MATCH(...,1))"],
    ]:
        about.append(row)
    about.column_dimensions["A"].width = 20
    about.column_dimensions["B"].width = 100
    for cell in about["A"][:]:
        cell.font = bold
    for row in about.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    path = workbook_path_for(code)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def build_workbooks(history: list[dict] | None = None,
                    only: set[str] | None = None) -> list[Path]:
    """Rebuild one workbook per currency under data/history/.

    `only` limits the rebuild to those currencies (used for the currency that a
    particular card updated); with no argument every currency is rebuilt.
    """
    history = history if history is not None else load_history()
    history.sort(key=lambda r: (r["card_date"], r["card_time"], r["currency"]))

    by_currency: dict[str, list[dict]] = {}
    for row in history:
        by_currency.setdefault(row["currency"].upper(), []).append(row)

    stubs = sorted(by_currency)
    if only:
        # A currency we have never seen still gets an (empty) workbook stub.
        stubs = sorted(set(stubs) | {c.upper() for c in only})
        targets = [c for c in stubs if c in {x.upper() for x in only}]
    else:
        targets = stubs

    written = []
    for code in targets:
        rows = by_currency.get(code, [])
        unit = int(rows[0]["unit"]) if rows else (100 if code in HUNDRED_UNIT_CURRENCIES else 1)
        written.append(_write_currency_workbook(code, rows, unit=unit))
    return written


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Fetch SBI FOREX CARD RATES and store TT rates")
    ap.add_argument("--dry-run", action="store_true", help="parse but write nothing")
    ap.add_argument("--pdf", help="parse a local PDF instead of downloading")
    ap.add_argument("--url", help="override the SBI PDF URL")
    ap.add_argument("--rebuild", action="store_true",
                    help="rebuild every workbook in data/history from the CSV, no download")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    if args.rebuild:
        written = build_workbooks()
        print(f"Rebuilt {len(written)} workbooks in {HISTORY_DIR.relative_to(REPO_ROOT)}/")
        return 0

    card = fetch(dry_run=args.dry_run, pdf_path=args.pdf, url=args.url)

    usd = card.rates["USD"]
    print(f"SBI card: {card.date} {card.time} IST — {len(card.rates)} currencies")
    print(f"  USD TT BUY = {usd[0]:g}   TT SELL = {usd[1]:g}")
    for w in card.warnings:
        print(f"  warning: {w}", file=sys.stderr)

    if not args.dry_run and card.pdf_path:
        print(f"  PDF saved: {card.pdf_path.relative_to(REPO_ROOT)}")

    if args.dry_run:
        print("Dry run: nothing written.")
        return 0

    added = append_history(card)
    # Rebuild only the workbooks this card touched; falls back to the currency
    # already on record when the card brought no new rows.
    changed = {c for c in card.rates}
    build_workbooks(only=changed if added else set(card.rates))

    # Expose the card stamp to the workflow so the commit message can carry it.
    gh_output = os.environ.get("GITHUB_OUTPUT")
    if gh_output:
        with open(gh_output, "a", encoding="utf-8") as fh:
            fh.write(f"card_stamp={card.date} {card.time} IST\n")
            fh.write(f"rows_added={added}\n")

    if added:
        print(f"Added {added} rows to {CSV_PATH.relative_to(REPO_ROOT)}")
        print(f"Updated {len(card.rates)} currency workbooks in "
              f"{HISTORY_DIR.relative_to(REPO_ROOT)}/")
    else:
        print(f"Card {card.date} {card.time} already recorded — history unchanged.")
        print("Workbooks rewritten idempotently.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
