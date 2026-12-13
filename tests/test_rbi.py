"""Tests for the RBI reference-rate parser. Run: python -m pytest tests -q"""

from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from fetch_rbi_reference_rate import (  # noqa: E402
    ParseError,
    page_path_for,
    parse_table,
    workbook_path_for,
)

# Structure copied from the real RBI archive response (header labels carry the unit).
HTML = """
<html><body>
<table><tr><td>Search Reference Rate</td></tr></table>
<table>
  <tr>
    <td>Date</td>
    <td>USD (INR / 1 USD)</td>
    <td>GBP (INR / 1 GBP)</td>
    <td>EUR (INR / 1 EUR)</td>
    <td>JPY (INR / 100 JPY)</td>
    <td>AED (INR / 1 AED)</td>
    <td>IDR (INR / 10000 IDR)</td>
    <td>RUB (INR / 1 RUB)</td>
  </tr>
  <tr><td>30/11/2026</td><td>92.5699</td><td>121.0743</td><td>101.0391</td>
      <td>57.9700</td><td>25.2029</td><td>50.3179</td><td>1.1236</td></tr>
  <tr><td>27/11/2026</td><td>92.9139</td><td>121.9563</td><td>102.0086</td>
      <td>58.3200</td><td>25.2967</td><td>50.5790</td><td>1.1297</td></tr>
</table>
</body></html>
"""


@pytest.fixture(scope="module")
def rows():
    return parse_table(HTML)


def test_parses_dates_and_order(rows):
    assert [d for d, _ in rows] == [dt.date(2026, 11, 30), dt.date(2026, 11, 27)]


def test_parses_all_currencies(rows):
    _, values = rows[0]
    assert set(values) == {"USD", "GBP", "EUR", "JPY", "AED", "IDR", "RUB"}
    assert values["USD"] == (92.5699, 1)
    assert values["GBP"] == (121.0743, 1)
    assert values["EUR"] == (101.0391, 1)


def test_unit_comes_from_column_header(rows):
    _, values = rows[0]
    # RBI quotes JPY per 100 and IDR per 10,000.
    assert values["JPY"] == (57.97, 100)
    assert values["IDR"] == (50.3179, 10000)
    assert values["AED"] == (25.2029, 1)


def test_jpy_normalises_to_one_unit():
    _, values = parse_table(HTML)[0]
    rate, unit = values["JPY"]
    assert rate / unit == pytest.approx(0.5797)


def test_missing_cell_is_skipped():
    html = HTML.replace("<td>25.2029</td>", "<td></td>")
    _, values = parse_table(html)[0]
    assert "AED" not in values
    assert "USD" in values


def test_rejects_page_without_table():
    with pytest.raises(ParseError):
        parse_table("<html><body><p>Service unavailable</p></body></html>")


def test_rejects_implausible_usd():
    with pytest.raises(ParseError):
        parse_table(HTML.replace("92.5699", "9.25").replace("92.9139", "9.30"))


def test_workbook_and_page_paths():
    assert workbook_path_for("usd").name == "USD.xlsx"
    assert workbook_path_for("jpy").parent.name == "reference-rate"
    p = page_path_for(dt.date(2026, 12, 11))
    assert p.parts[-3:] == ("2026", "12", "rbi-2026-12-11.html")


# --------------------------------------------------------------------------- #
# Backfill: year slicing and resume detection
# --------------------------------------------------------------------------- #
def test_year_slices_splits_by_calendar_year():
    from fetch_rbi_reference_rate import year_slices

    got = year_slices(dt.date(2024, 11, 15), dt.date(2026, 2, 3))
    assert got == [
        (dt.date(2024, 11, 15), dt.date(2024, 12, 31)),
        (dt.date(2025, 1, 1), dt.date(2025, 12, 31)),
        (dt.date(2026, 1, 1), dt.date(2026, 2, 3)),
    ]


def test_year_slices_single_year():
    from fetch_rbi_reference_rate import year_slices

    got = year_slices(dt.date(2025, 3, 1), dt.date(2025, 3, 31))
    assert got == [(dt.date(2025, 3, 1), dt.date(2025, 3, 31))]


def test_covered_years_counts_usd_only():
    from fetch_rbi_reference_rate import covered_years

    history = [
        {"rate_date": "2025-01-01", "currency": "USD"},
        {"rate_date": "2025-01-02", "currency": "USD"},
        {"rate_date": "2025-01-01", "currency": "EUR"},
        {"rate_date": "2024-06-01", "currency": "USD"},
    ]
    assert covered_years(history) == {2025: 2, 2024: 1}


def test_archive_start_is_1998():
    from fetch_rbi_reference_rate import ARCHIVE_START

    assert ARCHIVE_START == dt.date(1998, 8, 25)
