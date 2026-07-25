"""Rolls a docx audited financial statements file forward by one year:

- every comparative table (a table with a header row containing the old
  current year and old prior year, e.g. ``2023`` / ``2022``) has its old
  current-year column shifted into the prior-year position, and its new
  current-year column filled from the xlsx Trial Balance via keyword
  matching (see ``matching.py``);
- a narrowly scoped set of date/year mentions outside those tables (cover
  page period statement, "as at"/"financial year ended" phrases, and
  shareholding-table date headers) are rolled forward by one year too.

Subtotal/total rows are intentionally never guessed -- they are always left
for manual completion and flagged in the review report, since a wrong
auto-summed total in an audited financial statement is worse than a blank
cell.
"""

from __future__ import annotations

import calendar
import re
from dataclasses import dataclass, field

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from . import number_format
from .matching import MappingConfig, MatchResult, match_label, normalize
from .xlsx_reader import TrialBalanceData

YEAR_CELL_RE = re.compile(r"^\s*((?:19|20)\d{2})\s*$")
HEADER_SEARCH_ROWS = 3

_SUBTOTAL_RE = re.compile(
    r"^(total|net |sub[- ]?total|gross profit|gross loss)\b"
    r"|\bcomprehensive (income|loss)\b"
    r"|^\(?(loss|profit)\)?\s*/\s*\(?(profit|loss)\)?\b"
    r"|\b(profit|loss) (before|after) tax\b"
    r"|\bfor the (financial )?year\b.*\b(profit|loss)\b",
    re.IGNORECASE,
)

_MONTHS = "|".join(calendar.month_name[1:])
_FULL_DATE_RE = re.compile(rf"\b(\d{{1,2}}) ({_MONTHS}) ((?:19|20)\d{{2}})\b")
_AS_AT_DOT_DATE_RE = re.compile(r"\b(\d{2})\.(\d{2})\.((?:19|20)\d{2})\b")
_TRIGGER_PHRASES = re.compile(
    r"(financial year ended|year ended|period ended|as at|as of)", re.IGNORECASE
)

MIN_UNCONFIRMED_CONFIDENCE_TO_WRITE = 0.55


def is_subtotal_label(label: str) -> bool:
    return bool(_SUBTOTAL_RE.search(label.strip()))


@dataclass
class RowRecord:
    table_label: str
    row_label: str
    matched_keyword: str | None
    mode: str
    sign: int | None
    confidence: float
    source: str
    old_value: float | None
    new_value: float | None
    status: str


@dataclass
class ProcessResult:
    row_records: list = field(default_factory=list)
    date_changes: list = field(default_factory=list)
    tables_updated: int = 0
    old_current_year: int | None = None
    old_prior_year: int | None = None
    new_current_year: int | None = None


def iter_block_items(document: Document):
    """Yield the document body's Paragraph/Table children in document order."""
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, document)
        elif child.tag == qn("w:tbl"):
            yield Table(child, document)


def _table_label(document: Document, target_table: Table) -> str:
    """Best-effort label for a table: the nearest preceding non-empty
    paragraph text, used purely for the human-readable review report."""
    last_heading = ""
    for block in iter_block_items(document):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if text:
                last_heading = text
        elif isinstance(block, Table):
            if block._element is target_table._element:
                return last_heading
    return last_heading


def find_comparative_columns(table: Table, old_cy: int, old_py: int):
    """Look in the first few rows of a table for cells that are exactly the
    old current/prior year, and return ``(header_row_idx, cy_col, py_col)``
    or ``None`` if this table isn't a comparative-figures table."""
    for row_idx, row in enumerate(table.rows[:HEADER_SEARCH_ROWS]):
        cy_col = py_col = None
        for col_idx, cell in enumerate(row.cells):
            match = YEAR_CELL_RE.match(cell.text)
            if not match:
                continue
            year = int(match.group(1))
            if year == old_cy and cy_col is None:
                cy_col = col_idx
            elif year == old_py and py_col is None:
                py_col = col_idx
        if cy_col is not None and py_col is not None:
            return row_idx, cy_col, py_col
    return None


def _set_cell_text(cell, new_text: str) -> None:
    """Overwrite a cell's text with ``new_text``, preserving formatting.

    Some cells in these statements have a leading blank paragraph purely for
    vertical spacing, with the actual value living in a later paragraph
    (e.g. subtotal rows) -- so the paragraph actually holding a non-empty
    run is targeted, not always the first one.
    """
    paragraphs = cell.paragraphs
    if not paragraphs:
        cell.text = new_text
        return

    target = next((p for p in paragraphs if any(r.text.strip() for r in p.runs)), paragraphs[0])

    if target.runs:
        target.runs[0].text = new_text
        for run in target.runs[1:]:
            run.text = ""
    else:
        target.text = new_text

    for paragraph in paragraphs:
        if paragraph is target:
            continue
        for run in paragraph.runs:
            run.text = ""


def _should_write(result: MatchResult) -> bool:
    if result.keyword is None:
        return False
    if result.reconciled:
        return True
    return result.confidence >= MIN_UNCONFIRMED_CONFIDENCE_TO_WRITE


def _compute_new_value(keyword: str, mode: str, sign: int, tb_data: TrialBalanceData) -> float:
    cy_balance = tb_data.keyword_current_year.get(keyword, 0.0)
    if mode == "movement":
        py_balance = tb_data.keyword_prior_year.get(keyword, 0.0)
        raw = cy_balance - py_balance
    else:
        raw = cy_balance
    return raw * sign


def _process_table(
    document: Document,
    table: Table,
    tb_data: TrialBalanceData,
    mapping_config: MappingConfig,
    old_cy: int,
    old_py: int,
    new_cy: int,
) -> list:
    columns = find_comparative_columns(table, old_cy, old_py)
    if columns is None:
        return []

    header_row_idx, cy_col, py_col = columns
    table_label = _table_label(document, table)
    keywords = tb_data.keywords()
    records = []

    # Rewrite the header cells (old CY -> new CY, old PY -> old CY).
    header_row = table.rows[header_row_idx]
    _set_cell_text(header_row.cells[cy_col], str(new_cy))
    _set_cell_text(header_row.cells[py_col], str(old_cy))

    for row in table.rows[header_row_idx + 1 :]:
        if len(row.cells) <= max(cy_col, py_col):
            continue
        label_cell = row.cells[0]
        cy_cell = row.cells[cy_col]
        py_cell = row.cells[py_col]

        label = label_cell.text.strip()
        old_cy_text = cy_cell.text.strip()

        # The shift: whatever was under the old CY column (numeric or not)
        # moves verbatim into the new PY column position.
        _set_cell_text(py_cell, old_cy_text)

        old_cy_value = number_format.parse_number(old_cy_text)

        if old_cy_value is None:
            continue

        # A numeric row with no label (or a labelled total/net row) is
        # almost always a subtotal computed from the rows above it in the
        # original document. Never guess these -- leave blank and flag.
        if not label or is_subtotal_label(label):
            records.append(
                RowRecord(
                    table_label=table_label,
                    row_label=label or "(unlabeled subtotal row)",
                    matched_keyword=None,
                    mode="",
                    sign=None,
                    confidence=0.0,
                    source="subtotal",
                    old_value=old_cy_value,
                    new_value=None,
                    status="SUBTOTAL - complete/verify manually",
                )
            )
            _set_cell_text(cy_cell, "")
            continue

        normalized_label = normalize(label)
        configured_entry = mapping_config.entries.get(normalized_label)
        mode = configured_entry.mode if configured_entry is not None and hasattr(configured_entry, "mode") else "balance"

        result = match_label(
            label=label,
            old_current_year_value=old_cy_value,
            keywords=keywords,
            keyword_prior_year=tb_data.keyword_prior_year,
            mapping_config=mapping_config,
        )
        mapping_config.record(normalized_label, label, result)

        new_value = None
        if _should_write(result):
            new_value = _compute_new_value(result.keyword, mode, result.sign or 1, tb_data)
            _set_cell_text(cy_cell, number_format.format_number(new_value, old_cy_text))
            status = "OK" if result.reconciled else "OK (unconfirmed match - please verify)"
        else:
            _set_cell_text(cy_cell, "")
            status = "UNRECONCILED - please complete manually" if result.keyword else "NO MATCH - please complete manually"

        records.append(
            RowRecord(
                table_label=table_label,
                row_label=label,
                matched_keyword=result.keyword,
                mode=mode,
                sign=result.sign,
                confidence=result.confidence,
                source=result.source,
                old_value=old_cy_value,
                new_value=new_value,
                status=status,
            )
        )

    return records


def _roll_forward_dates(document: Document, old_cy: int, old_py: int, new_cy: int) -> list:
    """Best-effort, narrowly scoped date rollforward. Returns a log of every
    change made so it can be surfaced to the user for a quick sanity check."""

    def shifted_year(year: int) -> int | None:
        if year == old_cy:
            return new_cy
        if year == old_py:
            return old_cy
        return None

    changes = []

    # 1. Bare "D Month YYYY" paragraphs at the top level of the document only
    #    (e.g. the cover page period statement). Deliberately excludes table
    #    cells so it never touches things like accounting-standard
    #    "effective date" tables.
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        match = _FULL_DATE_RE.fullmatch(text)
        if not match:
            continue
        year = int(match.group(3))
        new_year = shifted_year(year)
        if new_year is None:
            continue
        new_text = f"{match.group(1)} {match.group(2)} {new_year}"
        _replace_paragraph_text(paragraph, text, new_text)
        changes.append(f"Cover page date: {text!r} -> {new_text!r}")

    # 2. Trigger-phrase paragraphs anywhere (top level or inside table
    #    cells), e.g. "... for the financial year ended 30 September 2023".
    for paragraph in _iter_all_paragraphs(document):
        text = paragraph.text
        if not _TRIGGER_PHRASES.search(text):
            continue
        new_text = text
        for match in list(_FULL_DATE_RE.finditer(text)):
            year = int(match.group(3))
            new_year = shifted_year(year)
            if new_year is None:
                continue
            old_date = match.group(0)
            new_date = f"{match.group(1)} {match.group(2)} {new_year}"
            new_text = new_text.replace(old_date, new_date)
        if new_text != text:
            _replace_paragraph_text(paragraph, text, new_text)
            changes.append(f"Dated phrase: {text!r} -> {new_text!r}")

    # 3. "DD.MM.YYYY" dates in table cells (e.g. shareholding table headers
    #    "As at 01.10.2022" / "As at 30.09.2023").
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    text = paragraph.text
                    new_text = text
                    for match in list(_AS_AT_DOT_DATE_RE.finditer(text)):
                        day, month, year = match.group(1), match.group(2), int(match.group(3))
                        new_year = shifted_year(year)
                        if new_year is None:
                            continue
                        old_date = match.group(0)
                        new_date = f"{day}.{month}.{new_year}"
                        new_text = new_text.replace(old_date, new_date)
                    if new_text != text:
                        _replace_paragraph_text(paragraph, text, new_text)
                        changes.append(f"Date header: {text!r} -> {new_text!r}")

    return changes


def _iter_all_paragraphs(document: Document):
    yield from document.paragraphs
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs


def _replace_paragraph_text(paragraph: Paragraph, old_text: str, new_text: str) -> None:
    """Replace text within a paragraph, preserving run formatting when the
    changed substring lives entirely inside a single run (the common case);
    otherwise falls back to collapsing the paragraph into its first run."""
    if not paragraph.runs:
        paragraph.text = new_text
        return

    # Fast path: figure out what actually changed and try to patch just the
    # run(s) containing it.
    if old_text == "".join(r.text for r in paragraph.runs):
        # Whole-paragraph replace (cover-page date case): find the single
        # run holding the differing segment where possible.
        for run in paragraph.runs:
            if run.text == old_text:
                run.text = new_text
                return

    full = "".join(r.text for r in paragraph.runs)
    if full != new_text and old_text in full:
        replaced = full.replace(old_text, new_text)
        # If the difference is confined to one run, patch only that run.
        for run in paragraph.runs:
            if old_text in run.text:
                run.text = run.text.replace(old_text, new_text)
                return
        paragraph.runs[0].text = replaced
        for run in paragraph.runs[1:]:
            run.text = ""


def process_document(
    docx_path: str,
    tb_data: TrialBalanceData,
    mapping_config: MappingConfig,
    old_current_year: int | None = None,
) -> tuple[Document, ProcessResult]:
    if tb_data.new_current_year is None and old_current_year is None:
        raise ValueError(
            "Could not detect the reporting year from the xlsx and none was provided explicitly."
        )

    new_cy = tb_data.new_current_year
    old_cy = old_current_year if old_current_year is not None else new_cy - 1
    old_py = old_cy - 1

    document = Document(docx_path)

    result = ProcessResult(old_current_year=old_cy, old_prior_year=old_py, new_current_year=new_cy)

    for table in document.tables:
        records = _process_table(document, table, tb_data, mapping_config, old_cy, old_py, new_cy)
        if records:
            result.tables_updated += 1
            result.row_records.extend(records)

    result.date_changes = _roll_forward_dates(document, old_cy, old_py, new_cy)

    return document, result
