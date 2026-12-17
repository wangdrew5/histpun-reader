"""Command line for the Checker: ./run_checker.sh [options]  (see CHECKER.md)."""
import argparse
import sys

from checker.config import FIELDS, load_config
from common import configure_stdout


def build_parser():
    ap = argparse.ArgumentParser(
        prog="run_checker.sh",
        description="Histpun Checker: compare register scans with a transcription spreadsheet and color a copy "
                    "BLUE (confirmed) / YELLOW (uncertain) / RED (wrong or missing) / ORANGE (right, but two rows are swapped). "
                    "Values are never edited.")
    ap.add_argument("--config", default=None, help="JSON config file (defaults are in checker/config.py)")
    ap.add_argument("--spreadsheet", default=None,
                    help="an .xlsx file, or a Google Sheets URL / gsheet:<id> (overrides the config)")
    ap.add_argument("--sheet", default=None, help="worksheet name or 0-based index")
    ap.add_argument("--header-row", type=int, default=None, help="row number holding the column headers (default 1)")
    ap.add_argument("--images", action="append", default=None, metavar="NAMES",
                    help="only these scans (comma-separated names or wildcards, e.g. 100.jpg,101.jpg or '10?.jpg'); "
                         "a page's other half is included when its fields are checked")
    ap.add_argument("--range", default=None, metavar="A-B", help="only scans whose file number is in A-B, e.g. 90-120")
    ap.add_argument("--limit", type=int, default=None, help="only the first N selected pages")
    ap.add_argument("--fields", action="append", default=None, metavar="FIELDS",
                    help=f"only these fields (comma-separated): {', '.join(FIELDS)}")
    ap.add_argument("--skip-names", action="store_true",
                    help="don't check or color the Name column (names are still read, to find the rows); "
                         "saved readings are reused as they are")
    ap.add_argument("--dry-run", action="store_true",
                    help="no Claude calls and no files written: show the plan and what cached readings would give")
    ap.add_argument("--no-read", action="store_true",
                    help="no Claude calls: color and report from cached readings only")
    ap.add_argument("--no-adjudicate", action="store_true",
                    help="skip the crop adjudication (probable errors then stay YELLOW)")
    ap.add_argument("--include-blue", action="store_true",
                    help="also check cells that already have a blue fill (skipped by default)")
    ap.add_argument("--include-blank", action="store_true",
                    help="also check blank cells (skipped by default; then missing values can be RED)")
    ap.add_argument("--out", default=None, help="path of the annotated copy (.xlsx)")
    ap.add_argument("--in-place", action="store_true",
                    help="color the original instead of a copy (the .xlsx is backed up first)")
    ap.add_argument("--model", default=None, help="Claude model for the blind readings (e.g. claude-opus-5-5)")
    ap.add_argument("--effort", default=None, choices=["low", "medium", "high", "xhigh", "max"])
    ap.add_argument("--adjudication-model", default=None, help="model for adjudications only (default: --model)")
    return ap


def main(argv=None, out=print, before_write=None) -> int:
    configure_stdout()
    args = build_parser().parse_args(argv)
    sheet = args.sheet
    if sheet is not None and sheet.isdigit():
        sheet = int(sheet)
    cfg = load_config(args.config, {"spreadsheet": args.spreadsheet, "sheet": sheet, "header_row": args.header_row,
                                    "model": args.model,
                                    "effort": args.effort, "adjudication_model": args.adjudication_model})
    if args.include_blue:
        cfg["skip_blue_cells"] = False
    if args.include_blank:
        cfg["skip_blank_cells"] = False
    from checker.run import Checker  # imported here so --help never loads openpyxl/PIL
    code = Checker(cfg, args, out=out, before_write=before_write).run()
    if argv is None:
        sys.exit(code)
    return code
