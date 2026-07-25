"""Command-line entry point.

Usage:

    python -m fs_generator.cli \\
        --last-year-docx "FS sample FY23.docx" \\
        --current-year-xlsx "FS sample (3 stt only).xlsx"

Outputs, by default (next to the input docx):
    - "<entity FS> FY<newCY>.docx"        the rolled-forward statements
    - "<entity FS> FY<newCY> review.csv"  the reconciliation/review report
    - "mapping_config.json"                the (re-)used label->keyword map
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .docx_processor import process_document
from .matching import MappingConfig
from .report import print_console_summary, write_csv_report
from .xlsx_reader import load_trial_balance


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="fs_generator",
        description=(
            "Roll last year's audited financial statements (.docx) forward "
            "using the current year's trial balance (.xlsx): last year's "
            "current-year column becomes the new prior-year column, and the "
            "new current-year column is filled by matching each line to a "
            "trial balance keyword."
        ),
    )
    parser.add_argument(
        "--last-year-docx",
        "--docx",
        dest="docx_path",
        required=True,
        help="Path to last year's audited financial statements (.docx).",
    )
    parser.add_argument(
        "--current-year-xlsx",
        "--xlsx",
        dest="xlsx_path",
        required=True,
        help="Path to the current year's working file (.xlsx) with a 'TB' sheet.",
    )
    parser.add_argument(
        "--output",
        "-o",
        dest="output_path",
        help="Path to write the generated .docx to. Defaults next to the input docx.",
    )
    parser.add_argument(
        "--mapping-config",
        dest="mapping_config_path",
        default="mapping_config.json",
        help="Path to the editable label->keyword mapping config (default: ./mapping_config.json).",
    )
    parser.add_argument(
        "--report",
        dest="report_path",
        help="Path to write the CSV reconciliation/review report. Defaults next to the output docx.",
    )
    parser.add_argument(
        "--tb-sheet",
        dest="tb_sheet",
        default="TB",
        help="Name of the Trial Balance sheet in the xlsx (default: 'TB').",
    )
    parser.add_argument(
        "--old-current-year",
        dest="old_current_year",
        type=int,
        default=None,
        help=(
            "Override the year the input docx's current-year column represents. "
            "By default it is inferred as (xlsx period end year - 1)."
        ),
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_arg_parser().parse_args(argv)

    docx_path = Path(args.docx_path)
    xlsx_path = Path(args.xlsx_path)

    if not docx_path.exists():
        print(f"error: docx file not found: {docx_path}", file=sys.stderr)
        return 1
    if not xlsx_path.exists():
        print(f"error: xlsx file not found: {xlsx_path}", file=sys.stderr)
        return 1

    tb_data = load_trial_balance(str(xlsx_path), sheet_name=args.tb_sheet)
    if tb_data.new_current_year is None and args.old_current_year is None:
        print(
            "error: could not detect the reporting year from the xlsx "
            "('Period end:' cell not found or unparsable). Pass --old-current-year explicitly.",
            file=sys.stderr,
        )
        return 1

    mapping_config = MappingConfig.load(args.mapping_config_path)

    document, result = process_document(
        docx_path=str(docx_path),
        tb_data=tb_data,
        mapping_config=mapping_config,
        old_current_year=args.old_current_year,
    )

    if result.tables_updated == 0:
        print(
            "warning: no comparative tables were found/updated. Check that the docx's "
            f"year headers actually contain {result.old_current_year} and {result.old_prior_year}.",
            file=sys.stderr,
        )

    output_path = Path(args.output_path) if args.output_path else docx_path.with_name(
        f"{docx_path.stem} FY{result.new_current_year}.docx"
    )
    report_path = Path(args.report_path) if args.report_path else output_path.with_suffix("").with_name(
        f"{output_path.stem} review.csv"
    )

    document.save(str(output_path))
    write_csv_report(result, str(report_path))
    mapping_config.save(args.mapping_config_path)

    print_console_summary(result)
    print(f"Generated document : {output_path}")
    print(f"Review report       : {report_path}")
    print(f"Mapping config saved: {args.mapping_config_path}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
