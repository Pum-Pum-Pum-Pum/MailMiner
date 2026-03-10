from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
from datetime import datetime

import pandas as pd

from src.config_loader import load_config
from src.logging_setup import setup_logger
from src.excel.io import read_sheets
from src.excel.schema import ColumnMapping
from src.pipeline.dedup import handle_dedup_and_write


def _print_df_row(details_df: pd.DataFrame, mapping: ColumnMapping, external_log_no: str) -> None:
    col = mapping.external_log_no
    if col not in details_df.columns:
        print(f"Details sheet missing column: {col}")
        return
    matches = details_df[details_df[col].astype(str).str.strip() == str(external_log_no).strip()]
    if matches.empty:
        print("No matching row found in details after operation.")
        return
    print("Matching row(s) preview:")
    print(matches.head(3).to_string(index=False))


def main() -> None:
    """
    Standalone tester for the dedup + write logic.

    This script can:
      - Check if an External Log No exists (dedup)
      - Append a new row (with backup) or update an existing one
      - Optionally operate on a temporary copy of the Excel to avoid touching the real file

    Examples:
      # Append to a TEMP copy of Excel
      .venv\\Scripts\\python scripts\\test_dedup.py ^
        --external-log-no 123456 ^
        --subject "Sample subject" ^
        --description "Sample description" ^
        --module "UserUpdateNeeded" ^
        --submodule "" ^
        --temp-copy

      # Update existing (if duplicate) with selected fields on TEMP copy
      .venv\\Scripts\\python scripts\\test_dedup.py ^
        --external-log-no 123456 ^
        --subject "Updated subject" ^
        --description "Updated description" ^
        --module "Payments" ^
        --submodule "NEFT timeout" ^
        --temp-copy ^
        --on-duplicate update_selected

      # Only check dedup without writing
      .venv\\Scripts\\python scripts\\test_dedup.py --external-log-no 123456 --read-only
    """
    parser = argparse.ArgumentParser(description="Test dedup + write pipeline standalone.")
    parser.add_argument("--external-log-no", required=True, help="External Log No (e.g., 123456)")
    parser.add_argument("--subject", default="", help="Subject to write/update")
    parser.add_argument("--description", default="", help="Description to write/update")
    parser.add_argument("--module", default="UserUpdateNeeded", help="Module to write/update")
    parser.add_argument("--submodule", default="", help="Submodule to write/update")
    parser.add_argument("--config", default="config.yaml", help="Path to config.yaml (default: config.yaml)")
    parser.add_argument("--on-duplicate", choices=["update_selected", "skip"], default=None,
                        help="Override cfg.run.on_duplicate for this test")
    parser.add_argument("--read-only", action="store_true", help="Only check dedup; do not write")
    parser.add_argument("--temp-copy", action="store_true",
                        help="Operate on a temporary copy of the Excel and backups dir (safe mode)")
    args = parser.parse_args()

    cfg = load_config(args.config)

    if args.on_duplicate:
        cfg.run.on_duplicate = args.on_duplicate

    # If using a temporary copy, copy Excel and redirect backups dir
    temp_dir = None
    if args.temp_copy:
        temp_dir = tempfile.mkdtemp(prefix="dedup_test_")
        original = os.path.abspath(cfg.excel.path)
        temp_excel = os.path.join(temp_dir, os.path.basename(original))
        os.makedirs(os.path.dirname(temp_excel), exist_ok=True)
        try:
            shutil.copy2(original, temp_excel)
        except Exception as e:
            print(f"Error copying Excel to temp: {e}", file=sys.stderr)
            sys.exit(2)
        # Redirect config to temp paths
        cfg.excel.path = temp_excel
        cfg.backups.dir = os.path.join(temp_dir, "backup")
        os.makedirs(cfg.backups.dir, exist_ok=True)
        print(f"Using TEMP Excel: {cfg.excel.path}")
        print(f"Using TEMP backups dir: {cfg.backups.dir}")

    logger = setup_logger(cfg)

    # Load Details + LOV
    try:
        details_df, lov_df = read_sheets(cfg)
    except Exception as e:
        print(f"Failed to read Excel: {e}", file=sys.stderr)
        sys.exit(2)

    mapping = ColumnMapping.from_config(cfg)

    if args.read_only:
        # Just preview dedup existence
        exists = False
        if mapping.external_log_no in details_df.columns:
            exists = details_df[mapping.external_log_no].astype(str).str.strip().eq(str(args.external_log_no).strip()).any()
        print(f"Exists: {exists}")
        _print_df_row(details_df, mapping, args.external_log_no)
        return

    # Perform dedup + write
    result = handle_dedup_and_write(
        cfg,
        logger=logger,
        details_df=details_df,
        mapping=mapping,
        external_log_no_value=args.external_log_no,
        subject=args.subject,
        description=args.description,
        module=args.module,
        submodule=args.submodule,
    )

    print(f"Action: {result.action}")
    print(f"Success: {result.success}")
    print(f"Details: {result.details or '(none)'}")

    # Reload and preview the affected row (only for temp copy or if you intend to check live)
    try:
        details_df2, _ = read_sheets(cfg)
        _print_df_row(details_df2, mapping, args.external_log_no)
    except Exception as e:
        print(f"Re-read failed: {e}", file=sys.stderr)

    if temp_dir:
        print(f"Temp working directory preserved at: {temp_dir}")


if __name__ == "__main__":
    main()
