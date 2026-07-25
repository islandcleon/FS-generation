"""Builds the reconciliation/review report: one row per statement/note line
processed, so a preparer can quickly see what was auto-filled, what needs a
manual look, and what was intentionally skipped (subtotals)."""

from __future__ import annotations

import csv
from pathlib import Path

from .docx_processor import ProcessResult, RowRecord

NEEDS_REVIEW_PREFIXES = ("SUBTOTAL", "UNRECONCILED", "NO MATCH")

CSV_FIELDS = [
    "table",
    "row_label",
    "matched_keyword",
    "mode",
    "sign",
    "confidence",
    "match_source",
    "old_value_now_prior_year",
    "new_current_year_value",
    "status",
]


def needs_review(record: RowRecord) -> bool:
    return record.status.startswith(NEEDS_REVIEW_PREFIXES) or "verify" in record.status.lower()


def write_csv_report(result: ProcessResult, path: str) -> None:
    path = Path(path)
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(CSV_FIELDS)
        for r in result.row_records:
            writer.writerow(
                [
                    r.table_label,
                    r.row_label,
                    r.matched_keyword or "",
                    r.mode,
                    r.sign if r.sign is not None else "",
                    f"{r.confidence:.2f}",
                    r.source,
                    r.old_value if r.old_value is not None else "",
                    r.new_value if r.new_value is not None else "",
                    r.status,
                ]
            )


def print_console_summary(result: ProcessResult) -> None:
    total = len(result.row_records)
    filled = sum(1 for r in result.row_records if r.new_value is not None)
    review = [r for r in result.row_records if needs_review(r)]

    print()
    print("=" * 78)
    print(
        f"Rolled forward FY{result.old_current_year} -> FY{result.new_current_year} "
        f"(new prior year: FY{result.old_current_year})"
    )
    print(f"Comparative tables updated : {result.tables_updated}")
    print(f"Statement/note lines seen  : {total}")
    print(f"Auto-filled current year   : {filled}")
    print(f"Lines needing manual review: {len(review)}")
    print(f"Date/year mentions updated : {len(result.date_changes)}")
    print("=" * 78)

    if review:
        print("\nLines that need manual attention:")
        for r in review:
            table = (r.table_label[:40] + "...") if len(r.table_label) > 40 else r.table_label
            print(f"  - [{table}] {r.row_label!r}: {r.status}")

    print()
