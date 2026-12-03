"""
Monthly Cancelled Orders Report - Streamlit application
=======================================================

Upload a raw order export (.xlsx or .csv) and get, for everything in the uploaded file:

  * Report 1 - cancelled order count by ``nickname``
  * Report 2 - cancelled order count by ``cancelled_by``
  * A cancelled-order detail list (original 12 columns, one row per order)

Business rules (see README.md for the full list)
------------------------------------------------
  * A record is "cancelled" when its normalised ``order_status`` contains the
    word "cancelled" / "canceled" (case, extra spaces, ``_`` and ``-`` ignored).
    ``payment_status`` and ``order_item_status`` are never used for filtering.
  * An order is identified by ``order_number`` and counted once.
  * The reporting month comes from ``ordered_date``.
  * Blank ``nickname`` / ``cancelled_by`` become "Unknown".
  * Only order counts are reported - no sales, revenue or payment amounts.

The module keeps all data logic in plain functions (no Streamlit calls) so the
logic can be tested on its own - see ``test_report.py``.

Run with:  streamlit run app.py
"""

from __future__ import annotations

import calendar
import hashlib
import io
import re
from dataclasses import dataclass, field

import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# --------------------------------------------------------------------------- #
# Constants
# --------------------------------------------------------------------------- #

APP_TITLE = "Monthly Cancelled Orders Report"

# The 12 columns every raw file must contain (order is kept in the details sheet).
REQUIRED_COLUMNS = [
    "order_number",
    "order_status",
    "payment_status",
    "order_item_status",
    "ordered_date",
    "channel",
    "nickname",
    "cancelled_by",
    "cancel_reason",
    "cancel_reason_memo",
    "seller_comments",
    "payment_methods",
]

UNKNOWN_LABEL = "Unknown"
COUNT_COLUMN = "cancelled_order_count"

# Worksheet names used in the Excel downloads.
SHEET_NICKNAME = "Nickname Summary"
SHEET_CANCELLED_BY = "Cancelled By Summary"
SHEET_DETAILS = "Cancelled Order Details"

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# "cancelled" / "canceled" as a whole word, after the status has been normalised.
_CANCELLED_REGEX = r"\bcancell?ed\b"

# Excel serial dates are 5-digit numbers (e.g. 46327 = 2026-11-01).
_SERIAL_TEXT_REGEX = r"\d{5}(?:\.\d+)?"

MONTH_NAMES = list(calendar.month_name)[1:]  # ["January", ... "December"]


class DataError(Exception):
    """A problem with the uploaded file that the user needs to fix."""


# --------------------------------------------------------------------------- #
# Reading the uploaded file
# --------------------------------------------------------------------------- #

def list_excel_sheets(file_bytes: bytes) -> list[str]:
    """Return the worksheet names of an .xlsx file."""
    try:
        with pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl") as workbook:
            return list(workbook.sheet_names)
    except Exception as exc:  # corrupt / not really an xlsx
        raise DataError(f"The Excel file could not be opened: {exc}") from exc


def _read_csv(file_bytes: bytes) -> pd.DataFrame:
    """Read a CSV as text (nothing converted), trying common encodings/delimiters."""
    options = dict(dtype=str, keep_default_na=False, na_values=[""])
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            df = pd.read_csv(io.BytesIO(file_bytes), encoding=encoding, **options)
            if df.shape[1] <= 1:  # probably ';' or tab separated - let pandas sniff
                try:
                    df = pd.read_csv(
                        io.BytesIO(file_bytes), encoding=encoding,
                        sep=None, engine="python", **options,
                    )
                except Exception:
                    pass
            return df
        except UnicodeDecodeError:
            continue
        except pd.errors.EmptyDataError as exc:
            raise DataError("The uploaded CSV file is empty.") from exc
        except pd.errors.ParserError as exc:
            raise DataError(f"The CSV file could not be parsed: {exc}") from exc
    raise DataError("The CSV file could not be decoded.")


def _read_excel(file_bytes: bytes, sheet: str | None) -> pd.DataFrame:
    """Read one worksheet keeping native cell types (nothing coerced to float)."""
    try:
        return pd.read_excel(
            io.BytesIO(file_bytes),
            sheet_name=sheet if sheet else 0,
            dtype=object,
            keep_default_na=False,
            na_values=[""],
            engine="openpyxl",
        )
    except Exception as exc:
        raise DataError(f"The Excel file could not be read: {exc}") from exc


def _header_key(name: object) -> str:
    """'  Order Number ' -> 'order_number' (used only to *match* headers)."""
    return re.sub(r"[\s\-]+", "_", str(name).strip().lower())


def standardise_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Keep exactly the 12 required columns, in the required order.

    Header matching ignores case and surrounding/inner spaces, so "Order Number"
    is accepted as ``order_number``.  Any other (extra) columns are ignored.
    Raises DataError listing every missing column.
    """
    mapping: dict[object, str] = {}
    for column in df.columns:
        key = _header_key(column)
        if key in REQUIRED_COLUMNS and key not in mapping.values():
            mapping[column] = key

    missing = [c for c in REQUIRED_COLUMNS if c not in mapping.values()]
    if missing:
        raise DataError(
            "Missing required column(s): " + ", ".join(f"`{c}`" for c in missing)
            + ".  Columns found in the file: "
            + (", ".join(str(c) for c in df.columns) or "none")
        )
    out = df[list(mapping)].rename(columns=mapping)
    return out[REQUIRED_COLUMNS]


def read_uploaded_file(
    file_bytes: bytes, filename: str, sheet: str | None = None
) -> tuple[pd.DataFrame, int]:
    """Read and validate an uploaded .xlsx / .csv file.

    Returns ``(raw_df, blank_rows_dropped)``.  ``raw_df`` holds the 12 required
    columns exactly as they appear in the file (no values are changed).
    Completely empty rows are skipped because they are not records.
    """
    if not file_bytes:
        raise DataError("The uploaded file is empty.")

    name = filename.lower()
    if name.endswith(".csv"):
        df = _read_csv(file_bytes)
    elif name.endswith(".xlsx"):
        df = _read_excel(file_bytes, sheet)
    else:
        raise DataError("Unsupported file type. Please upload an .xlsx or .csv file.")

    if df.shape[1] == 0:
        raise DataError("The uploaded file contains no columns.")

    df = standardise_columns(df)

    blank = df.isna().all(axis=1)
    blank_rows = int(blank.sum())
    df = df.loc[~blank].reset_index(drop=True)
    if df.empty:
        raise DataError("The file has the right columns but contains no data rows.")
    return df, blank_rows


# --------------------------------------------------------------------------- #
# Normalisation helpers
# --------------------------------------------------------------------------- #

def _normalise_text(series: pd.Series) -> pd.Series:
    """Blank -> '', trim and collapse repeated whitespace."""
    text = series.astype("object").where(series.notna(), "").astype(str)
    return text.str.replace(r"\s+", " ", regex=True).str.strip()


def normalise_status(series: pd.Series) -> pd.Series:
    """Lower-case the status; treat '_' and '-' as spaces; collapse whitespace."""
    text = _normalise_text(series).str.lower()
    text = text.str.replace(r"[_\-]+", " ", regex=True)
    return text.str.replace(r"\s+", " ", regex=True).str.strip()


def normalise_order_key(series: pd.Series) -> pd.Series:
    """Order-number key used for de-duplication ('' when blank).

    Whole-number floats (123.0, as Excel sometimes yields) match their integer
    form so the same order is never counted twice because of its type.
    """
    def convert(value: object) -> str:
        if value is None or (not isinstance(value, str) and pd.isna(value)):
            return ""
        if isinstance(value, (float, np.floating)) and float(value).is_integer():
            return str(int(value))
        return re.sub(r"\s+", " ", str(value)).strip()

    return series.map(convert).astype(str)


def _label_or_unknown(series: pd.Series) -> pd.Series:
    """Trimmed text where blanks become 'Unknown'."""
    text = _normalise_text(series)
    return text.where(text != "", UNKNOWN_LABEL)


def _numbers_to_datetime(values: pd.Series) -> pd.Series:
    """Excel serial numbers and yyyymmdd integers -> datetimes (invalid -> NaT)."""
    numbers = pd.to_numeric(values, errors="coerce")
    out = pd.Series(pd.NaT, index=values.index, dtype="datetime64[ns]")
    as_yyyymmdd = numbers.between(19000101, 21001231)
    as_serial = numbers.between(1, 2958465)
    if as_yyyymmdd.any():
        text = numbers[as_yyyymmdd].astype("int64").astype(str)
        out[as_yyyymmdd] = pd.to_datetime(text, format="%Y%m%d", errors="coerce")
    if as_serial.any():
        out[as_serial] = pd.to_datetime(
            numbers[as_serial], unit="D", origin="1899-12-30", errors="coerce"
        )
    return out


def _strip_timezone(parsed: pd.Series) -> pd.Series:
    """Keep the wall-clock time of tz-aware values (a 23:30 order stays that day)."""
    if getattr(parsed.dt, "tz", None) is not None:
        return parsed.dt.tz_localize(None)
    return parsed


def _text_to_datetime(text: pd.Series, dayfirst: bool) -> pd.Series:
    """Parse date strings; unparseable values become NaT."""
    if text.empty:
        return pd.Series(pd.NaT, index=text.index, dtype="datetime64[ns]")
    try:
        # Fast pass for ISO strings (2026-11-01, 2026-11-01 10:30:00, ...).
        parsed = _strip_timezone(pd.to_datetime(text, errors="coerce", format="ISO8601"))
        retry = parsed.isna()
        if retry.any():  # everything else: per-value, flexible parsing
            second = pd.to_datetime(
                text[retry], errors="coerce", format="mixed", dayfirst=dayfirst
            )
            parsed = parsed.copy()
            parsed[retry] = _strip_timezone(second)
        return parsed
    except (ValueError, TypeError, OverflowError):
        # Mixed time-zone offsets etc.: fall back to one value at a time.
        def one(value: str):
            try:
                ts = pd.to_datetime(value, errors="coerce", dayfirst=dayfirst)
                if ts is not pd.NaT and ts.tzinfo is not None:
                    ts = ts.tz_localize(None)
                return ts
            except Exception:
                return pd.NaT

        return pd.to_datetime(text.map(one), errors="coerce")


def parse_dates(series: pd.Series, dayfirst: bool = False) -> pd.Series:
    """Convert an ``ordered_date`` column to datetimes; invalid/blank -> NaT.

    Handles real Excel dates, ISO / typical text dates, Excel serial numbers and
    yyyymmdd numbers.  ``dayfirst`` decides ambiguous text such as 03/11/2026.
    """
    result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    if series.empty:
        return result

    if pd.api.types.is_datetime64_any_dtype(series):
        return _strip_timezone(series).astype("datetime64[ns]")

    is_number = series.map(
        lambda v: isinstance(v, (int, float, np.integer, np.floating))
        and not isinstance(v, bool) and pd.notna(v)
    ).astype(bool)
    if is_number.any():
        result[is_number] = _numbers_to_datetime(series[is_number])

    other = series[~is_number & series.notna()]
    if not other.empty:
        text = other.astype(str).str.strip()
        text = text[text != ""]
        serial_like = text.str.fullmatch(_SERIAL_TEXT_REGEX)
        if serial_like.any():
            result[serial_like[serial_like].index] = _numbers_to_datetime(text[serial_like])
        rest = text[~serial_like]
        if not rest.empty:
            result[rest.index] = _text_to_datetime(rest, dayfirst)
    return result


# --------------------------------------------------------------------------- #
# Preparing the data and building the monthly report
# --------------------------------------------------------------------------- #

def prepare_data(raw: pd.DataFrame, dayfirst: bool = False) -> pd.DataFrame:
    """Build helper columns (same index as ``raw``); ``raw`` itself is not changed.

    _status        normalised order_status
    _is_cancelled  True when the status says cancelled
    _date          parsed ordered_date (NaT when blank/invalid)
    _order_key     cleaned order_number ('' when blank)
    _nickname      nickname, blank -> Unknown
    _cancelled_by  cancelled_by, blank -> Unknown
    """
    status = normalise_status(raw["order_status"])
    return pd.DataFrame(
        {
            "_status": status,
            "_is_cancelled": status.str.contains(_CANCELLED_REGEX, regex=True).astype(bool),
            "_date": parse_dates(raw["ordered_date"], dayfirst),
            "_order_key": normalise_order_key(raw["order_number"]),
            "_nickname": _label_or_unknown(raw["nickname"]),
            "_cancelled_by": _label_or_unknown(raw["cancelled_by"]),
        },
        index=raw.index,
    )


def available_periods(prep: pd.DataFrame) -> list[tuple[int, int]]:
    """Sorted (year, month) pairs found in the valid ordered_date values."""
    dates = prep["_date"].dropna()
    if dates.empty:
        return []
    pairs = pd.DataFrame({"y": dates.dt.year, "m": dates.dt.month}).drop_duplicates()
    pairs = pairs.sort_values(["y", "m"])
    return [(int(y), int(m)) for y, m in zip(pairs["y"], pairs["m"])]


def _in_month(dates: pd.Series, year: int, month: int) -> pd.Series:
    return (dates.dt.year == year) & (dates.dt.month == month)


def _summarise(unique_orders: pd.DataFrame, source_col: str, label_col: str) -> pd.DataFrame:
    """Count unique orders per value, biggest first (ties alphabetical)."""
    counts = (
        unique_orders.groupby(source_col, sort=False).size()
        .rename(COUNT_COLUMN).reset_index()
        .rename(columns={source_col: label_col})
    )
    counts[COUNT_COLUMN] = counts[COUNT_COLUMN].astype("int64")
    return counts.sort_values(
        [COUNT_COLUMN, label_col], ascending=[False, True], kind="stable"
    ).reset_index(drop=True)


@dataclass
class MonthlyReport:
    """Everything the dashboard and the Excel files need for one month."""

    year: int | None                 # None = whole file (no period filter)
    month: int | None
    raw_records: int                 # all raw records in scope
    cancelled_records: int           # cancelled records (duplicates included)
    unique_cancelled: int            # unique cancelled order_numbers
    nickname_summary: pd.DataFrame   # nickname | cancelled_order_count
    cancelled_by_summary: pd.DataFrame
    details: pd.DataFrame            # original 12 columns, one row per order
    conflicts: pd.DataFrame          # duplicate orders with differing values
    status_breakdown: pd.DataFrame
    warnings: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    blank_nickname: int = 0          # unique cancelled orders with a blank nickname
    blank_cancelled_by: int = 0      # unique cancelled orders with a blank cancelled_by
    blank_order_number: int = 0      # cancelled records with no order_number (excluded)
    date_from: pd.Timestamp | None = None  # earliest / latest ordered_date in scope
    date_to: pd.Timestamp | None = None

    @property
    def reconciled(self) -> bool:
        """Both summaries and the detail list add up to the unique order count."""
        return (
            int(self.nickname_summary[COUNT_COLUMN].sum()) == self.unique_cancelled
            and int(self.cancelled_by_summary[COUNT_COLUMN].sum()) == self.unique_cancelled
            and len(self.details) == self.unique_cancelled
        )

    @property
    def month_label(self) -> str:
        if self.year is None:
            return "All dates in the file"
        return f"{MONTH_NAMES[self.month - 1]} {self.year}"

    @property
    def file_suffix(self) -> str:
        """MM_YYYY for a chosen month, otherwise the first/last month of the data."""
        if self.year is not None:
            return f"{self.month:02d}_{self.year}"
        if self.date_from is None or self.date_to is None:
            return "all"
        first, last = self.date_from, self.date_to
        if (first.year, first.month) == (last.year, last.month):
            return f"{first.month:02d}_{first.year}"
        return f"{first.month:02d}_{first.year}_to_{last.month:02d}_{last.year}"


def build_monthly_report(
    raw: pd.DataFrame, prep: pd.DataFrame, year: int | None = None, month: int | None = None
) -> MonthlyReport:
    """Create the report for one month - or for the whole file when year is None.

    How an order is assigned to a month and counted
    -----------------------------------------------
    1. Only cancelled records that have an order_number are considered.
    2. An order belongs to the month of its EARLIEST valid ordered_date, so an
       order whose rows disagree on the month is never counted in two months.
    3. Duplicate rows of an order are collapsed to one: the FIRST row in the file
       supplies nickname / cancelled_by / the detail row.  If duplicates disagree
       a warning is raised (the order is still counted exactly once).
    """
    warnings: list[str] = []
    notes: list[str] = []

    # ---- raw records dated in the month (all statuses) ---------------------
    whole_file = year is None
    raw_in_month = (pd.Series(True, index=prep.index) if whole_file
                    else _in_month(prep["_date"], year, month))

    # ---- file-level data-quality checks ------------------------------------
    bad_date = prep["_date"].isna()
    if bad_date.any() and not whole_file:
        bad_cancelled = int((bad_date & prep["_is_cancelled"]).sum())
        warnings.append(
            f"{int(bad_date.sum()):,} record(s) in the file ({bad_cancelled:,} cancelled) have a "
            "blank or invalid `ordered_date`. They cannot be placed in a month, so "
            "they are left out of the monthly figures unless another row of the same "
            "cancelled order has a valid date."
        )

    # ---- cancelled candidates ----------------------------------------------
    cancelled = prep[prep["_is_cancelled"]]
    no_number = cancelled["_order_key"] == ""
    no_number_in_month = int((no_number if whole_file
                              else no_number & _in_month(cancelled["_date"], year, month)).sum())
    if no_number_in_month:
        warnings.append(
            f"{no_number_in_month:,} cancelled record(s) have no "
            "`order_number`. They cannot be de-duplicated, so they are excluded from the counts."
        )

    candidates = cancelled[~no_number].copy()
    candidates["_order_date"] = candidates.groupby("_order_key")["_date"].transform("min")

    selected = (candidates if whole_file
                else candidates[_in_month(candidates["_order_date"], year, month)])
    unique = selected.drop_duplicates("_order_key", keep="first")

    # ---- orders spread over several months ---------------------------------
    months_per_order = (
        candidates["_date"].dt.to_period("M").groupby(candidates["_order_key"]).nunique()
    )
    split_orders = months_per_order[months_per_order > 1].index
    split_in_month = unique["_order_key"].isin(split_orders).sum()
    if split_in_month and not whole_file:
        warnings.append(
            f"{int(split_in_month):,} cancelled order(s) have `ordered_date` values in more than "
            "one month. Each is counted once, in its earliest month."
        )

    # ---- duplicates and conflicts ------------------------------------------
    duplicate_rows = len(selected) - len(unique)
    conflicts = pd.DataFrame(
        columns=["order_number", "records", "nickname_values", "cancelled_by_values",
                 "nickname_used", "cancelled_by_used"]
    )
    if duplicate_rows:
        repeated = selected[selected.duplicated("_order_key", keep=False)]
        grouped = repeated.groupby("_order_key", sort=False)
        differs = (grouped["_nickname"].nunique() > 1) | (grouped["_cancelled_by"].nunique() > 1)
        bad_keys = differs[differs].index
        if len(bad_keys):
            joined = lambda s: " | ".join(dict.fromkeys(s))  # noqa: E731 - unique, in order
            conflicts = (
                repeated[repeated["_order_key"].isin(bad_keys)]
                .groupby("_order_key", sort=False)
                .agg(
                    records=("_nickname", "size"),
                    nickname_values=("_nickname", joined),
                    cancelled_by_values=("_cancelled_by", joined),
                    nickname_used=("_nickname", "first"),
                    cancelled_by_used=("_cancelled_by", "first"),
                )
                .reset_index()
                .rename(columns={"_order_key": "order_number"})
            )
            warnings.append(
                f"Data validation: {len(conflicts):,} order_number(s) appear on several cancelled "
                "records with conflicting `nickname` and/or `cancelled_by`. Each order is counted "
                "once using its first record in the file. Review the list below."
            )
        repeated_orders = repeated["_order_key"].nunique()
        notes.append(
            f"{duplicate_rows:,} duplicate cancelled record(s) across {repeated_orders:,} "
            "order_number(s) were merged so each order is counted once."
        )

    blank_counts = {}
    for column, label in (("_nickname", "nickname"), ("_cancelled_by", "cancelled_by")):
        blanks = int((unique[column] == UNKNOWN_LABEL).sum())
        blank_counts[column] = blanks
        if blanks:
            notes.append(f"{blanks:,} cancelled order(s) have a blank `{label}` and are shown as \"{UNKNOWN_LABEL}\".")

    # ---- summaries and details ---------------------------------------------
    nickname_summary = _summarise(unique, "_nickname", "nickname")
    cancelled_by_summary = _summarise(unique, "_cancelled_by", "cancelled_by")
    details = raw.loc[unique.index].reset_index(drop=True)  # original values untouched

    # ---- order status overview (records dated in the month) ----------------
    month_prep = prep[raw_in_month]
    breakdown = (
        month_prep.groupby("_status", sort=False)
        .agg(records=("_status", "size"), counted=("_is_cancelled", "first"))
        .reset_index()
        .rename(columns={"_status": "order_status (normalised)"})
    )
    breakdown["treated_as"] = np.where(
        breakdown["counted"], "Cancelled (included)",
        np.where(breakdown["order_status (normalised)"].str.contains("cancel"),
                 "NOT counted - contains 'cancel'", "Not cancelled (excluded)"),
    )
    breakdown = breakdown.drop(columns="counted").sort_values(
        "records", ascending=False, kind="stable"
    ).reset_index(drop=True)

    return MonthlyReport(
        year=year,
        month=month,
        raw_records=int(raw_in_month.sum()),
        cancelled_records=len(selected),
        unique_cancelled=len(unique),
        nickname_summary=nickname_summary,
        cancelled_by_summary=cancelled_by_summary,
        details=details,
        conflicts=conflicts,
        status_breakdown=breakdown,
        warnings=warnings,
        notes=notes,
        blank_nickname=blank_counts["_nickname"],
        blank_cancelled_by=blank_counts["_cancelled_by"],
        blank_order_number=no_number_in_month,
        date_from=prep.loc[raw_in_month, "_date"].min(),
        date_to=prep.loc[raw_in_month, "_date"].max(),
    )


# --------------------------------------------------------------------------- #
# Excel export (OpenPyXL)
# --------------------------------------------------------------------------- #

_HEADER_FILL = PatternFill("solid", start_color="1F4E78", end_color="1F4E78")
_HEADER_FONT = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
_TOTAL_FILL = PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")
_TOTAL_FONT = Font(bold=True, name="Calibri", size=11)
_THIN = Side(style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_TOTAL_BORDER = Border(left=_THIN, right=_THIN, top=Side(style="medium", color="1F4E78"),
                       bottom=Side(style="double", color="1F4E78"))


def _clean_cell(value: object) -> object:
    """Convert a pandas/numpy value into something OpenPyXL can store."""
    if value is None or value is pd.NaT or value is pd.NA:
        return None
    if isinstance(value, (float, np.floating)):
        return None if np.isnan(value) else float(value)
    if isinstance(value, np.integer):
        return int(value)
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if isinstance(value, str):
        return ILLEGAL_CHARACTERS_RE.sub("", value)  # control chars break .xlsx files
    return value


def _style_header(ws, n_columns: int) -> None:
    for col in range(1, n_columns + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 22


def _auto_width(ws, n_columns: int, sample_rows: int = 2000) -> None:
    """Set each column's width from its header and the first rows of data."""
    for col in range(1, n_columns + 1):
        longest = 0
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, sample_rows),
                                min_col=col, max_col=col, values_only=True):
            value = row[0]
            if value is not None:
                longest = max(longest, len(str(value)))
        ws.column_dimensions[get_column_letter(col)].width = min(max(longest + 3, 12), 60)


def _page_setup(ws) -> None:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = "1:1"


def _write_summary_sheet(ws, summary: pd.DataFrame, label_column: str) -> None:
    """Two-column summary + Grand Total row (filter covers the data rows only)."""
    ws.append([label_column, COUNT_COLUMN])
    for label, count in summary[[label_column, COUNT_COLUMN]].itertuples(index=False, name=None):
        ws.append([_clean_cell(label), int(count)])
    last_data_row = ws.max_row
    ws.append(["Grand Total", int(summary[COUNT_COLUMN].sum())])
    total_row = ws.max_row

    _style_header(ws, 2)
    for row in range(2, last_data_row + 1):
        ws.cell(row=row, column=1).alignment = Alignment(horizontal="left")
        ws.cell(row=row, column=1).border = _BORDER
        count_cell = ws.cell(row=row, column=2)
        count_cell.alignment = Alignment(horizontal="right")
        count_cell.number_format = "#,##0"
        count_cell.border = _BORDER
    for col in (1, 2):
        cell = ws.cell(row=total_row, column=col)
        cell.font, cell.fill, cell.border = _TOTAL_FONT, _TOTAL_FILL, _TOTAL_BORDER
    ws.cell(row=total_row, column=1).alignment = Alignment(horizontal="left")
    ws.cell(row=total_row, column=2).alignment = Alignment(horizontal="right")
    ws.cell(row=total_row, column=2).number_format = "#,##0"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:B{max(last_data_row, 1)}"  # Grand Total stays out of sorting
    _auto_width(ws, 2)
    _page_setup(ws)


def _write_details_sheet(ws, details: pd.DataFrame) -> None:
    """Original 12 columns, one row per cancelled order."""
    ws.append(list(details.columns))
    for row in details.itertuples(index=False, name=None):
        values = [_clean_cell(v) for v in row]
        ws.append(values)
        for col, value in enumerate(values, start=1):
            if isinstance(value, str) and value.startswith("="):
                ws.cell(row=ws.max_row, column=col).data_type = "s"  # keep text, not a formula

    n_columns = len(details.columns)
    _style_header(ws, n_columns)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(n_columns)}{max(ws.max_row, 1)}"
    _auto_width(ws, n_columns)
    _page_setup(ws)


def build_excel(report: MonthlyReport, kind: str) -> bytes:
    """Create an .xlsx file in memory.

    kind = "nickname"     -> Nickname Summary only
           "cancelled_by" -> Cancelled By Summary only
           "complete"     -> all three worksheets
    """
    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.title = f"{APP_TITLE} - {report.month_label}"

    if kind in ("nickname", "complete"):
        _write_summary_sheet(wb.create_sheet(SHEET_NICKNAME), report.nickname_summary, "nickname")
    if kind in ("cancelled_by", "complete"):
        _write_summary_sheet(wb.create_sheet(SHEET_CANCELLED_BY), report.cancelled_by_summary, "cancelled_by")
    if kind == "complete":
        _write_details_sheet(wb.create_sheet(SHEET_DETAILS), report.details)
    if not wb.sheetnames:
        raise ValueError(f"Unknown report kind: {kind}")

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def download_filename(kind: str, suffix: str) -> str:
    """``suffix`` is MonthlyReport.file_suffix (MM_YYYY, or a range for whole-file reports)."""
    stem = {
        "nickname": "Nickname_Cancellation_Summary",
        "cancelled_by": "Cancelled_By_Summary",
        "complete": "Monthly_Cancelled_Orders_Report",
    }[kind]
    return f"{stem}_{suffix}.xlsx"


# --------------------------------------------------------------------------- #
# Streamlit layer (cached loaders + UI)
# --------------------------------------------------------------------------- #

@st.cache_data(show_spinner="Reading and validating the file...")
def load_dataset(file_bytes: bytes, filename: str, sheet: str | None, dayfirst: bool):
    """Cached: read the file once and prepare helper columns."""
    raw, blank_rows = read_uploaded_file(file_bytes, filename, sheet)
    return raw, prepare_data(raw, dayfirst), blank_rows


@st.cache_data(show_spinner=False)
def cached_excel(cache_key: str, kind: str, _report: MonthlyReport) -> bytes:
    """Cached Excel bytes. ``cache_key`` identifies file + settings + month;
    the leading underscore on ``_report`` keeps Streamlit from hashing it."""
    return build_excel(_report, kind)


_CSS = """
<style>
.block-container {padding-top: 2.2rem; max-width: 1400px;}
h1 {font-weight: 700; letter-spacing: -0.5px;}
.subtitle {color: #5f6b7a; margin-top: -0.6rem; margin-bottom: 1.2rem;}
div[data-testid="stMetricValue"] {font-size: 1.9rem;}
</style>
"""


def _show_summary_table(df: pd.DataFrame, label_column: str, display_label: str) -> None:
    st.dataframe(
        df,
        hide_index=True,
        width="stretch",
        column_config={
            label_column: st.column_config.TextColumn(display_label),
            COUNT_COLUMN: st.column_config.NumberColumn("Cancelled Order Count", format="%d"),
        },
    )
    st.caption(f"**Grand Total: {int(df[COUNT_COLUMN].sum()):,}** across {len(df):,} row(s)")


def render_dashboard(raw: pd.DataFrame, prep: pd.DataFrame, cache_prefix: str) -> None:
    """KPIs, both reports, detail preview and downloads (whole file, no period filter)."""
    if raw.empty:
        st.error("The file contains no records.")
        return
    report = build_monthly_report(raw, prep)  # year/month omitted = every date in the file
    year = month = None
    if report.date_from is not None and pd.notna(report.date_from):
        st.caption(f"Data covers ordered_date {report.date_from:%d %b %Y} to {report.date_to:%d %b %Y}.")

    # ---- data validation messages ------------------------------------------
    for message in report.warnings:
        st.warning(message, icon="⚠️")
    for message in report.notes:
        st.caption(f"ℹ️ {message}")

    # ---- KPI summary --------------------------------------------------------
    st.subheader("KPI summary")
    kpis = [
        ("Total Raw Orders", report.raw_records,
         "Raw records with ordered_date in the selected month (all statuses)."),
        ("Total Cancelled Orders", report.cancelled_records,
         "Cancelled records in the month, before removing duplicate order_numbers."),
        ("Total Unique Cancelled Orders", report.unique_cancelled,
         "Distinct cancelled order_numbers - the figure both reports add up to."),
        ("Number of Nicknames", len(report.nickname_summary),
         "Distinct nicknames among the unique cancelled orders (Unknown included)."),
        ("Cancellation Types (cancelled_by)", len(report.cancelled_by_summary),
         "Distinct cancelled_by values among the unique cancelled orders."),
    ]
    for column, (label, value, help_text) in zip(st.columns(len(kpis)), kpis):
        with column, st.container(border=True):
            st.metric(label, f"{value:,}", help=help_text)

    st.markdown("##### Blank values")
    blanks = [
        ("Blank Nickname", report.blank_nickname,
         "Unique cancelled orders with an empty nickname - shown as Unknown in Report 1."),
        ("Blank Cancelled By", report.blank_cancelled_by,
         "Unique cancelled orders with an empty cancelled_by - shown as Unknown in Report 2."),
        ("Blank Order Number", report.blank_order_number,
         "Cancelled records with no order_number. They cannot be de-duplicated, so they are NOT in the counts."),
    ]
    for column, (label, value, help_text) in zip(st.columns(len(blanks)), blanks):
        with column, st.container(border=True):
            st.metric(label, f"{value:,}", help=help_text)

    if report.unique_cancelled == 0:
        st.info("No cancelled orders found in this file.")
    elif report.reconciled:
        st.success(
            f"Reconciled: both reports and the detail list add up to {report.unique_cancelled:,} "
            "unique cancelled orders.", icon="✅",
        )
    else:  # should never happen - guards against future code changes
        st.error("The summaries do not reconcile with the unique cancelled order count.", icon="🚨")

    # ---- the two separate reports ------------------------------------------
    left, right = st.columns(2)
    with left, st.container(border=True):
        st.subheader("Report 1: Nickname-wise Cancellation Summary")
        _show_summary_table(report.nickname_summary, "nickname", "Nickname")
    with right, st.container(border=True):
        st.subheader("Report 2: Cancelled By-wise Cancellation Summary")
        _show_summary_table(report.cancelled_by_summary, "cancelled_by", "Cancelled By")

    # ---- validation details -------------------------------------------------
    if not report.conflicts.empty:
        with st.expander(f"Conflicting duplicate orders ({len(report.conflicts):,})", expanded=True):
            st.caption("Counted once each, using the first record in the file.")
            st.dataframe(report.conflicts, hide_index=True, width="stretch")
    with st.expander("Order status overview for this month"):
        st.caption("Shows which statuses were treated as cancelled.")
        st.dataframe(report.status_breakdown, hide_index=True, width="stretch")

    # ---- details preview ----------------------------------------------------
    st.subheader("Cancelled order details")
    preview_rows = 500
    st.caption(
        f"One row per unique cancelled order - {len(report.details):,} row(s)"
        + (f"; showing the first {preview_rows:,}. The Excel report contains all rows."
           if len(report.details) > preview_rows else ".")
    )
    preview = report.details.head(preview_rows)
    # Show everything as text (blank stays blank) so mixed-type columns display cleanly.
    preview = preview.astype("object").where(preview.notna(), "").astype(str)
    st.dataframe(preview, hide_index=True, width="stretch")

    # ---- downloads ----------------------------------------------------------
    st.subheader("Download Excel reports")
    key_base = f"{cache_prefix}-all"
    buttons = [
        ("Download Nickname Summary", "nickname", "secondary"),
        ("Download Cancelled By Summary", "cancelled_by", "secondary"),
        ("Download Complete Monthly Report", "complete", "primary"),
    ]
    for column, (label, kind, style) in zip(st.columns(len(buttons)), buttons):
        with column:
            st.download_button(
                label,
                data=cached_excel(f"{key_base}-{kind}", kind, report),
                file_name=download_filename(kind, report.file_suffix),
                mime=XLSX_MIME,
                type=style,
                icon=":material/download:",
                width="stretch",
                key=f"dl_{kind}",
            )
    st.caption("The complete report holds three worksheets: Nickname Summary, "
               "Cancelled By Summary and Cancelled Order Details.")


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="📉", layout="wide")
    st.markdown(_CSS, unsafe_allow_html=True)
    st.title(APP_TITLE)
    st.markdown('<div class="subtitle">Cancelled order counts by nickname and by cancelled_by, '
                "for everything in the uploaded file.</div>", unsafe_allow_html=True)

    with st.sidebar:
        st.header("Settings")
        dayfirst = st.checkbox(
            "Dates are day-first (DD/MM/YYYY)", value=False,
            help="Only affects ambiguous text dates such as 03/11/2026. "
                 "ISO dates (2026-11-03) and real Excel dates are always read correctly.",
        )
        st.divider()
        st.markdown("**How cancelled orders are found**\n\n"
                    "- `order_status` contains *cancelled* / *canceled* (case and spaces ignored)\n"
                    "- Each `order_number` is counted once\n"
                    "- Blank nickname / cancelled_by = *Unknown*\n"
                    "- All dates in the file are included")

    st.subheader("1. Upload raw data")
    uploaded = st.file_uploader("Raw order export (.xlsx or .csv)", type=["xlsx", "csv"])
    if uploaded is None:
        st.info("Upload a file to begin. It must contain these columns:")
        st.code(", ".join(REQUIRED_COLUMNS), language=None)
        return

    file_bytes = uploaded.getvalue()
    sheet = None
    try:
        if uploaded.name.lower().endswith(".xlsx"):
            sheets = list_excel_sheets(file_bytes)
            if len(sheets) > 1:
                with st.sidebar:
                    sheet = st.selectbox("Worksheet to read", sheets)
            else:
                sheet = sheets[0] if sheets else None
        raw, prep, blank_rows = load_dataset(file_bytes, uploaded.name, sheet, dayfirst)
    except DataError as exc:
        st.error(str(exc), icon="🚫")
        return

    c1, c2, c3 = st.columns(3)
    c1.metric("File", uploaded.name)
    c2.metric("Total raw data records", f"{len(raw):,}")
    c3.metric("Required columns", f"{len(REQUIRED_COLUMNS)} / {len(REQUIRED_COLUMNS)} found")
    if blank_rows:
        st.caption(f"ℹ️ {blank_rows:,} completely blank row(s) were skipped.")

    digest = hashlib.md5(file_bytes).hexdigest()
    render_dashboard(raw, prep, f"{digest}-{sheet}-{int(dayfirst)}")


if __name__ == "__main__":
    main()
