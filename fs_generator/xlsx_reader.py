"""Reads the current-year audit working file (xlsx) and extracts the data the
rest of the pipeline needs:

- a mapping of ``keyword -> current year total`` (from the Trial Balance
  "Finals" column, grouped by the "Groupings" column)
- the same mapping for the prior year (used purely to calibrate sign
  conventions against the existing docx figures -- see ``matching.py``)
- the reporting period end date, used to detect the new current year
"""

from __future__ import annotations

import datetime
import re
from dataclasses import dataclass, field

import openpyxl
from openpyxl.utils import column_index_from_string

TB_SHEET_NAME = "TB"

# Column letters observed in the sample working file. Kept as constructor
# defaults (rather than hardcoded) so a differently laid-out TB can still be
# read without touching the parsing logic.
DEFAULT_KEYWORD_COL = "G"   # "Groupings"
DEFAULT_CY_COL = "F"        # "Finals" (current year Debit/(Credit) balance)
DEFAULT_PY_COL = "S"        # "PY" (prior year Debit/(Credit) balance)
DEFAULT_FIRST_DATA_ROW = 5

PERIOD_END_LABEL = re.compile(r"period\s*end", re.IGNORECASE)

_DATE_FORMATS = ("%d %B %Y", "%d %b %Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d")


@dataclass
class TrialBalanceData:
    keyword_current_year: dict = field(default_factory=dict)
    keyword_prior_year: dict = field(default_factory=dict)
    period_end: datetime.date | None = None
    new_current_year: int | None = None

    def keywords(self):
        return sorted(set(self.keyword_current_year) | set(self.keyword_prior_year))


def load_trial_balance(
    xlsx_path: str,
    sheet_name: str = TB_SHEET_NAME,
    keyword_col: str = DEFAULT_KEYWORD_COL,
    cy_col: str = DEFAULT_CY_COL,
    py_col: str = DEFAULT_PY_COL,
    first_data_row: int = DEFAULT_FIRST_DATA_ROW,
) -> TrialBalanceData:
    """Parse the Trial Balance sheet into keyword -> CY/PY sums."""

    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(
            f"Sheet '{sheet_name}' not found in {xlsx_path!r}. "
            f"Available sheets: {wb.sheetnames}"
        )
    ws = wb[sheet_name]

    data = TrialBalanceData()
    data.period_end = _find_period_end(ws)
    if data.period_end is not None:
        data.new_current_year = data.period_end.year

    keyword_idx = column_index_from_string(keyword_col)
    cy_idx = column_index_from_string(cy_col)
    py_idx = column_index_from_string(py_col)

    for row in ws.iter_rows(min_row=first_data_row):
        keyword = _cell_value(row, keyword_idx)
        if not isinstance(keyword, str) or not keyword.strip():
            continue
        keyword = keyword.strip()

        cy_value = _to_float(_cell_value(row, cy_idx))
        py_value = _to_float(_cell_value(row, py_idx))

        data.keyword_current_year[keyword] = data.keyword_current_year.get(keyword, 0.0) + cy_value
        data.keyword_prior_year[keyword] = data.keyword_prior_year.get(keyword, 0.0) + py_value

    return data


def _cell_value(row, one_based_col_idx: int):
    zero_based = one_based_col_idx - 1
    if zero_based >= len(row):
        return None
    return row[zero_based].value


def _find_period_end(ws) -> datetime.date | None:
    """Look for a 'Period end:' label in the top few rows and parse the value
    sitting in the next non-empty cell of the same row."""

    for row in ws.iter_rows(min_row=1, max_row=6):
        for idx, cell in enumerate(row):
            if isinstance(cell.value, str) and PERIOD_END_LABEL.search(cell.value):
                for other in row[idx + 1 :]:
                    if other.value not in (None, ""):
                        coerced = _coerce_date(other.value)
                        if coerced is not None:
                            return coerced
    return None


def _coerce_date(value) -> datetime.date | None:
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    if isinstance(value, str):
        text = value.strip()
        for fmt in _DATE_FORMATS:
            try:
                return datetime.datetime.strptime(text, fmt).date()
            except ValueError:
                continue
    return None


def _to_float(value) -> float:
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        cleaned = value.replace(",", "").strip()
        if cleaned in ("", "-"):
            return 0.0
        try:
            return float(cleaned)
        except ValueError:
            return 0.0
    return 0.0
