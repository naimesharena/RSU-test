"""Tests for the SBI rate-card parser. Run with: python -m pytest tests -q"""

from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from fetch_sbi_tt_rate import (  # noqa: E402
    HUNDRED_UNIT_CURRENCIES,
    ParseError,
    parse_text,
)

FIXTURE = Path(__file__).parent / "fixtures" / "sbi_forex_card_rates_2026-12-11.txt"


@pytest.fixture(scope="module")
def card():
    return parse_text(FIXTURE.read_text(encoding="utf-8"))


def test_date_and_time(card):
    assert card.date == dt.date(2026, 12, 11)
    assert card.time == "15:06"  # "3:06 PM"


def test_usd_row(card):
    assert card.rates["USD"][0] == 92.0        # TT BUY
    assert card.rates["USD"][1] == 92.85      # TT SELL


def test_all_currencies_parsed(card):
    assert len(card.rates) == 30
    for code in ("USD", "EUR", "GBP", "JPY", "AED", "ZAR"):
        assert code in card.rates
        assert len(card.rates[code]) == 8


def test_hundred_unit_currencies():
    assert HUNDRED_UNIT_CURRENCIES == {"JPY", "THB", "KRW"}


def test_rejects_garbage():
    with pytest.raises(ParseError):
        parse_text("no date and no rows here")


def test_rejects_missing_usd():
    text = "Date 11-12-2026\nTime 3:06 PM\n" + "\n".join(
        f"X{i} EUR/INR 1 2 3 4 5 6 7 8" for i in range(20)
    )
    with pytest.raises(ParseError):
        parse_text(text)


def test_rejects_implausible_rate():
    rows = "\n".join(f"C{i} AAA/INR 1 2 3 4 5 6 7 8" for i in range(20))
    with pytest.raises(ParseError):
        parse_text(f"Date 11-12-2026\nTime 3:06 PM\nUSD/INR 0 0 0 0 0 0 0 0\n{rows}")


# --------------------------------------------------------------------------- #
# Layout: per-currency workbooks and year/month PDF archive
# --------------------------------------------------------------------------- #
def test_pdf_path_is_year_month_date():
    from fetch_sbi_tt_rate import pdf_path_for

    p = pdf_path_for(dt.date(2026, 12, 11))
    assert p.parts[-3:] == ("2026", "12", "2026-12-11.pdf")


def test_pdf_path_zero_pads_month():
    from fetch_sbi_tt_rate import pdf_path_for

    assert pdf_path_for(dt.date(2027, 1, 5)).parts[-3:] == ("2027", "01", "2027-01-05.pdf")


def test_workbook_path_is_per_currency():
    from fetch_sbi_tt_rate import workbook_path_for

    assert workbook_path_for("usd").name == "USD.xlsx"
    assert workbook_path_for("jpy").parent.name == "history"
