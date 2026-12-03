"""
Verification suite for the Monthly Cancelled Orders Report.

Run:  python test_report.py          (or:  pytest -q)

The expected numbers are computed by plain-Python loops that do not share any
code with app.py, so the pandas implementation is checked against an
independent calculation.
"""

from __future__ import annotations

import io
import random
from collections import Counter
from datetime import datetime

import pandas as pd
import pytest
from openpyxl import load_workbook

import app
from app import (
    REQUIRED_COLUMNS, SHEET_CANCELLED_BY, SHEET_DETAILS, SHEET_NICKNAME, DataError,
    build_excel, build_monthly_report, download_filename, prepare_data, read_uploaded_file,
)


# --------------------------------------------------------------------------- #
# Test data helpers (test-only; the application itself contains no sample data)
# --------------------------------------------------------------------------- #

def make_row(order_number, status="Cancelled", date="2026-11-05 10:00:00",
             nickname="Store A", cancelled_by="Buyer", **extra):
    row = dict.fromkeys(REQUIRED_COLUMNS, "")
    row.update(order_number=order_number, order_status=status, payment_status="PAID",
               order_item_status="CANCELLED", ordered_date=date, channel="Lazada",
               nickname=nickname, cancelled_by=cancelled_by, cancel_reason="reason",
               cancel_reason_memo="memo", seller_comments="", payment_methods="COD")
    row.update(extra)
    return row


def to_csv_bytes(rows) -> bytes:
    return pd.DataFrame(rows, columns=REQUIRED_COLUMNS).to_csv(index=False).encode("utf-8")


def to_xlsx_bytes(rows) -> bytes:
    buffer = io.BytesIO()
    pd.DataFrame(rows, columns=REQUIRED_COLUMNS).to_excel(buffer, index=False)
    return buffer.getvalue()


def report_for(rows, year=2026, month=11, dayfirst=False):
    raw, _ = read_uploaded_file(to_csv_bytes(rows), "data.csv")
    prep = prepare_data(raw, dayfirst)
    return build_monthly_report(raw, prep, year, month), raw, prep


def summary_dict(df, col):
    return dict(zip(df[col], df["cancelled_order_count"]))


# --------------------------------------------------------------------------- #
# Independent brute-force implementation (pure Python loops)
# --------------------------------------------------------------------------- #

def brute_force(rows, year, month):
    def is_cancelled(status):
        tokens = str(status or "").replace("_", " ").replace("-", " ").lower().split()
        return "cancelled" in tokens or "canceled" in tokens

    def parse(value):
        try:
            return datetime.strptime(str(value).strip(), "%Y-%m-%d %H:%M:%S")
        except ValueError:
            return None

    def label(value):
        value = " ".join(str(value or "").split())
        return value or "Unknown"

    cancelled = [(i, r) for i, r in enumerate(rows) if is_cancelled(r["order_status"])
                 and str(r["order_number"] or "").strip()]
    dates = {}
    for _, r in cancelled:
        d = parse(r["ordered_date"])
        if d:
            key = str(r["order_number"]).strip()
            dates[key] = min(dates.get(key, d), d)

    selected = [(i, r) for i, r in cancelled
                if str(r["order_number"]).strip() in dates
                and (dates[str(r["order_number"]).strip()].year,
                     dates[str(r["order_number"]).strip()].month) == (year, month)]
    first = {}
    members = {}
    for i, r in selected:
        key = str(r["order_number"]).strip()
        first.setdefault(key, r)
        members.setdefault(key, []).append(r)

    nick = Counter(label(r["nickname"]) for r in first.values())
    by = Counter(label(r["cancelled_by"]) for r in first.values())
    conflicts = [k for k, rs in members.items()
                 if len({label(r["nickname"]) for r in rs}) > 1
                 or len({label(r["cancelled_by"]) for r in rs}) > 1]
    raw_in_month = sum(1 for r in rows if (d := parse(r["ordered_date"]))
                       and (d.year, d.month) == (year, month))
    return dict(unique=set(first), nick=dict(nick), by=dict(by), conflicts=set(conflicts),
                cancelled_rows=len(selected), raw_in_month=raw_in_month)


# --------------------------------------------------------------------------- #
# Tests
# --------------------------------------------------------------------------- #

def test_only_cancelled_orders_are_included():
    rows = [
        make_row("1", "Cancelled"),
        make_row("2", "Delivered"),
        make_row("3", "Completed", order_item_status="CANCELLED", payment_status="CANCELLED"),
        make_row("4", "Cancel Requested"),
    ]
    report, _, _ = report_for(rows)
    assert report.unique_cancelled == 1
    assert list(report.details["order_number"]) == ["1"]


def test_status_normalisation_case_and_spaces():
    statuses = ["CANCELLED", " cancelled ", "Cancelled", "cAnCeLlEd", "  Canceled", "ORDER_CANCELLED",
                "Cancelled "]
    rows = [make_row(str(i), s) for i, s in enumerate(statuses)]
    report, _, _ = report_for(rows)
    assert report.unique_cancelled == len(statuses)


def test_duplicate_order_numbers_counted_once():
    rows = [make_row("A1"), make_row("A1"), make_row("A1", nickname="Store A"), make_row("B2")]
    report, _, _ = report_for(rows)
    assert report.cancelled_records == 4
    assert report.unique_cancelled == 2
    assert summary_dict(report.nickname_summary, "nickname") == {"Store A": 2}
    assert report.conflicts.empty and report.reconciled


def test_numeric_and_text_order_numbers_match():
    raw = pd.DataFrame([make_row(1001), make_row(1001.0), make_row("1001")],
                       columns=REQUIRED_COLUMNS).astype({"order_number": object})
    prep = prepare_data(raw)
    assert prep["_order_key"].nunique() == 1


def test_blank_nickname_and_cancelled_by_become_unknown():
    rows = [make_row("1", nickname="", cancelled_by=""), make_row("2", nickname="   ", cancelled_by=None),
            make_row("3")]
    report, _, _ = report_for(rows)
    assert summary_dict(report.nickname_summary, "nickname") == {"Unknown": 2, "Store A": 1}
    assert summary_dict(report.cancelled_by_summary, "cancelled_by") == {"Unknown": 2, "Buyer": 1}
    # the detail sheet keeps the ORIGINAL (blank) values
    assert report.details.loc[report.details["order_number"] == "1", "nickname"].isna().all()


def test_conflicting_duplicates_warn_and_use_first_record():
    rows = [make_row("X1", nickname="Store A", cancelled_by="Buyer"),
            make_row("X1", nickname="Store B", cancelled_by="Seller"),
            make_row("X2", nickname="Store B", cancelled_by="Seller")]
    report, _, _ = report_for(rows)
    assert len(report.conflicts) == 1
    assert any("conflicting" in w for w in report.warnings)
    assert summary_dict(report.nickname_summary, "nickname") == {"Store A": 1, "Store B": 1}
    assert report.unique_cancelled == 2 and report.reconciled


def test_month_filter_uses_ordered_date():
    rows = [make_row("1", date="2026-10-31 23:59:59"), make_row("2", date="2026-11-01 00:00:00"),
            make_row("3", date="2026-11-30 23:59:59"), make_row("4", date="2026-12-01 00:00:00"),
            make_row("5", date="2025-11-15 12:00:00")]
    raw, _ = read_uploaded_file(to_csv_bytes(rows), "d.csv")
    prep = prepare_data(raw)
    assert build_monthly_report(raw, prep, 2026, 11).unique_cancelled == 2
    assert build_monthly_report(raw, prep, 2026, 10).unique_cancelled == 1
    assert build_monthly_report(raw, prep, 2026, 12).unique_cancelled == 1
    assert build_monthly_report(raw, prep, 2025, 11).unique_cancelled == 1
    assert build_monthly_report(raw, prep, 2026, 9).unique_cancelled == 0
    assert app.available_periods(prep) == [(2025, 11), (2026, 10), (2026, 11), (2026, 12)]


def test_invalid_dates_warn_and_are_excluded():
    rows = [make_row("1"), make_row("2", date="not a date"), make_row("3", date="")]
    report, _, _ = report_for(rows)
    assert report.unique_cancelled == 1
    assert any("invalid" in w for w in report.warnings)


def test_order_is_not_counted_in_two_months():
    rows = [make_row("S1", date="2026-10-31 23:00:00"), make_row("S1", date="2026-11-01 01:00:00")]
    raw, _ = read_uploaded_file(to_csv_bytes(rows), "d.csv")
    prep = prepare_data(raw)
    assert build_monthly_report(raw, prep, 2026, 10).unique_cancelled == 1
    assert build_monthly_report(raw, prep, 2026, 11).unique_cancelled == 0


def test_cancelled_records_without_order_number_are_excluded_with_warning():
    rows = [make_row("1"), make_row(""), make_row("")]
    report, _, _ = report_for(rows)
    assert report.unique_cancelled == 1
    assert any("no `order_number`" in w for w in report.warnings)


@pytest.mark.parametrize("value,expected", [
    ("2026-11-05", (2026, 11, 5)), ("2026-11-05T10:30:00", (2026, 11, 5)),
    ("2026-11-05 10:30:00+07:00", (2026, 11, 5)), ("2026-11-05T23:30:00+07:00", (2026, 11, 5)),
    ("05 Nov 2026", (2026, 11, 5)), ("Nov 5, 2026", (2026, 11, 5)),
    ("20261105", (2026, 11, 5)), (46331, (2026, 11, 5)), ("46331", (2026, 11, 5)),
    (20261105, (2026, 11, 5)), (datetime(2026, 11, 5, 8), (2026, 11, 5)),
])
def test_date_parsing_formats(value, expected):
    parsed = app.parse_dates(pd.Series([value], dtype=object))
    assert (parsed.dt.year[0], parsed.dt.month[0], parsed.dt.day[0]) == expected


def test_dayfirst_option():
    s = pd.Series(["03/11/2026"], dtype=object)
    assert app.parse_dates(s, dayfirst=True).dt.month[0] == 11
    assert app.parse_dates(s, dayfirst=False).dt.month[0] == 3


def test_missing_columns_error_names_every_missing_column():
    df = pd.DataFrame([make_row("1")], columns=REQUIRED_COLUMNS).drop(columns=["nickname", "channel"])
    with pytest.raises(DataError) as err:
        read_uploaded_file(df.to_csv(index=False).encode(), "x.csv")
    assert "nickname" in str(err.value) and "channel" in str(err.value)


def test_empty_files_are_handled():
    for name in ("e.csv", "e.xlsx"):
        with pytest.raises(DataError):
            read_uploaded_file(b"", name)
    with pytest.raises(DataError):
        read_uploaded_file(b"\n", "e.csv")
    with pytest.raises(DataError):  # headers only
        read_uploaded_file(to_csv_bytes([]), "h.csv")
    with pytest.raises(DataError):
        read_uploaded_file(b"abc", "x.txt")
    with pytest.raises(DataError):
        read_uploaded_file(b"not really excel", "x.xlsx")


def test_header_matching_is_case_and_space_insensitive_and_extra_columns_ignored():
    df = pd.DataFrame([make_row("1")], columns=REQUIRED_COLUMNS)
    df.columns = [c.replace("_", " ").title() for c in df.columns]
    df["extra_col"] = "x"
    raw, _ = read_uploaded_file(df.to_csv(index=False).encode(), "x.csv")
    assert list(raw.columns) == REQUIRED_COLUMNS


def test_excel_input_roundtrip_keeps_numbers_and_dates():
    rows = [make_row(123456789012, date=datetime(2026, 11, 5, 9, 30)),
            make_row(123456789013, date=datetime(2026, 11, 6, 9, 30), nickname=None)]
    raw, _ = read_uploaded_file(to_xlsx_bytes(rows), "d.xlsx")
    prep = prepare_data(raw)
    assert list(prep["_order_key"]) == ["123456789012", "123456789013"]
    assert build_monthly_report(raw, prep, 2026, 11).unique_cancelled == 2


def test_blank_rows_are_skipped_and_original_not_modified():
    rows = [make_row("1"), dict.fromkeys(REQUIRED_COLUMNS, None), make_row("2", status=" CANCELLED ")]
    raw, blank = read_uploaded_file(to_csv_bytes(rows), "d.csv")
    assert blank == 1 and len(raw) == 2
    before = raw.copy(deep=True)
    prep = prepare_data(raw)
    build_monthly_report(raw, prep, 2026, 11)
    pd.testing.assert_frame_equal(raw, before)  # the loaded data is never modified
    assert raw["order_status"].iloc[1] == " CANCELLED "


def test_excel_workbook_structure_and_formatting():
    rows = ([make_row(str(i), nickname=f"Store {i % 3}", cancelled_by=["Buyer", "Seller", "System"][i % 3])
             for i in range(10)]
            + [make_row("100", seller_comments="=SUM(1,2)"), make_row("101", seller_comments="bad\x07char")])
    report, raw, _ = report_for(rows)
    wb = load_workbook(io.BytesIO(build_excel(report, "complete")))
    assert wb.sheetnames == [SHEET_NICKNAME, SHEET_CANCELLED_BY, SHEET_DETAILS]

    for name, header in ((SHEET_NICKNAME, "nickname"), (SHEET_CANCELLED_BY, "cancelled_by")):
        ws = wb[name]
        assert [c.value for c in ws[1]] == [header, "cancelled_order_count"]
        assert ws[1][0].font.bold and ws[1][0].fill.start_color.rgb.endswith("1F4E78")
        assert ws.freeze_panes == "A2"
        last = ws.max_row
        assert ws.cell(last, 1).value == "Grand Total" and ws.cell(last, 1).font.bold
        assert ws.cell(last, 2).value == report.unique_cancelled == 12
        assert sum(ws.cell(r, 2).value for r in range(2, last)) == ws.cell(last, 2).value
        assert ws.auto_filter.ref == f"A1:B{last - 1}"
        assert ws.column_dimensions["A"].width >= 12

    ws = wb[SHEET_DETAILS]
    assert [c.value for c in ws[1]] == REQUIRED_COLUMNS
    assert ws.max_row == 1 + report.unique_cancelled and ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == f"A1:L{ws.max_row}"
    comments = {ws.cell(r, 1).value: ws.cell(r, 11).value for r in range(2, ws.max_row + 1)}
    assert comments["100"] == "=SUM(1,2)" and ws.cell(2, 1).value is not None  # kept as text
    assert [r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value == "100"][0] \
        and ws.cell([r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value == "100"][0], 11).data_type == "s"
    assert comments["101"] == "badchar"


def test_individual_downloads_and_file_names():
    report, _, _ = report_for([make_row("1"), make_row("2", nickname="Store B")])
    one = load_workbook(io.BytesIO(build_excel(report, "nickname")))
    two = load_workbook(io.BytesIO(build_excel(report, "cancelled_by")))
    assert one.sheetnames == [SHEET_NICKNAME] and two.sheetnames == [SHEET_CANCELLED_BY]
    assert download_filename("nickname", "03_2026") == "Nickname_Cancellation_Summary_03_2026.xlsx"
    assert download_filename("cancelled_by", "11_2026") == "Cancelled_By_Summary_11_2026.xlsx"
    assert download_filename("complete", "01_2026") == "Monthly_Cancelled_Orders_Report_01_2026.xlsx"
    assert report.file_suffix == "11_2026"


def test_whole_file_report_has_no_period_filter_and_counts_blanks():
    rows = [make_row("1", date="2026-10-05 10:00:00"), make_row("2", date="2026-11-05 10:00:00", nickname=""),
            make_row("3", date="2026-12-31 10:00:00", cancelled_by=""), make_row("3", date="2026-12-31 10:00:00"),
            make_row("4", date="not a date"), make_row("", date="2026-11-01 00:00:00"),
            make_row("9", status="Delivered")]
    raw, _ = read_uploaded_file(to_csv_bytes(rows), "d.csv")
    report = build_monthly_report(raw, prepare_data(raw))
    assert report.unique_cancelled == 4 and report.cancelled_records == 5 and report.raw_records == 7
    assert (report.blank_nickname, report.blank_cancelled_by, report.blank_order_number) == (1, 1, 1)
    assert summary_dict(report.nickname_summary, "nickname") == {"Store A": 3, "Unknown": 1}
    assert report.reconciled and report.month_label == "All dates in the file"
    assert report.file_suffix == "10_2026_to_12_2026"


def test_empty_month_still_exports_valid_workbook():
    report, _, _ = report_for([make_row("1", date="2026-10-01 00:00:00")], month=11)
    assert report.unique_cancelled == 0 and report.reconciled
    wb = load_workbook(io.BytesIO(build_excel(report, "complete")))
    assert wb[SHEET_NICKNAME].cell(2, 1).value == "Grand Total" and wb[SHEET_NICKNAME].cell(2, 2).value == 0
    assert wb[SHEET_DETAILS].max_row == 1


def test_randomised_against_independent_brute_force():
    rnd = random.Random(2026)
    statuses = ["Cancelled", "CANCELLED", " cancelled ", "Canceled", "Order_Cancelled", "Delivered",
                "Completed", "Shipped", "Cancel Requested", "Pending", "", "Cancelled  "]
    nicknames = ["Store A", "Store B", "store a", " Store C ", "", None, "Store D", "   "]
    by = ["Buyer", "Seller", "System", "", None, "Admin"]
    rows = []
    for _ in range(6000):
        n = rnd.choice([str(rnd.randint(1, 2500)), str(rnd.randint(1, 2500)), "", "  "])
        d = rnd.choice(["2026-%02d-%02d %02d:00:00" % (rnd.randint(9, 12), rnd.randint(1, 28), rnd.randint(0, 23)),
                        "2026-%02d-%02d %02d:00:00" % (rnd.randint(9, 12), rnd.randint(1, 28), rnd.randint(0, 23)),
                        "garbage", ""])
        rows.append(make_row(n, rnd.choice(statuses), d, rnd.choice(nicknames), rnd.choice(by)))

    for fmt in ("csv", "xlsx"):
        data = to_csv_bytes(rows) if fmt == "csv" else to_xlsx_bytes(rows)
        raw, _ = read_uploaded_file(data, f"data.{fmt}")
        prep = prepare_data(raw)
        for month in (9, 10, 11, 12):
            expected = brute_force(rows, 2026, month)
            report = build_monthly_report(raw, prep, 2026, month)
            assert set(report.details["order_number"].astype(str).str.strip()) == expected["unique"]
            assert report.unique_cancelled == len(expected["unique"]) == len(report.details)
            assert summary_dict(report.nickname_summary, "nickname") == expected["nick"]
            assert summary_dict(report.cancelled_by_summary, "cancelled_by") == expected["by"]
            assert report.cancelled_records == expected["cancelled_rows"]
            assert report.raw_records == expected["raw_in_month"]
            assert set(report.conflicts["order_number"]) == expected["conflicts"]
            assert report.reconciled
            assert report.nickname_summary["cancelled_order_count"].sum() == report.unique_cancelled
            assert report.cancelled_by_summary["cancelled_order_count"].sum() == report.unique_cancelled


if __name__ == "__main__":
    raise SystemExit(pytest.main([__file__, "-q"]))
