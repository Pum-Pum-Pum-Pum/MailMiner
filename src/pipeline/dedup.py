from __future__ import annotations

from datetime import datetime
from typing import Dict, Optional, Tuple

import pandas as pd

from ..config_loader import AppConfig
from ..logging_setup import log_event
from ..excel.schema import ColumnMapping
from ..excel.io import (
    compute_next_ofss_issue_no,
    has_external_log_no,
    append_row_via_com,
    update_row_via_com,
    backup_if_needed,
)


class DedupResult:
    def __init__(self, action: str, success: bool, details: Optional[str] = None):
        # action: "append" | "update" | "skip_duplicate"
        self.action = action
        self.success = success
        self.details = details or ""


def _build_row_data(
    cfg: AppConfig,
    mapping: ColumnMapping,
    *,
    next_ofss_issue_no: int,
    external_log_no: str,
    subject: str,
    description: str,
    module: str,
    submodule: str,
) -> Dict[str, str]:
    """
    Prepare row data dict keyed by mapping field names expected by Excel writer.
    """
    today = datetime.now().strftime("%Y-%m-%d")
    return {
        "ofss_issue_no": str(next_ofss_issue_no),
        "external_log_no": external_log_no,
        "subject": subject,
        "description": description,
        "module": module,
        "submodule": submodule,
        "system_date": today,
    }


def _build_update_fields(
    cfg: AppConfig,
    *,
    subject: str,
    description: str,
    module: str,
    submodule: str,
) -> Dict[str, str]:
    """
    Build fields to update on duplicate, respecting policy (currently update selected fields).
    Never returns 'ofss_issue_no'.
    """
    # For now, always update these selected fields when policy = update_selected
    return {
        "subject": subject,
        "description": description,
        "module": module,
        "submodule": submodule,
    }


def handle_dedup_and_write(
    cfg: AppConfig,
    *,
    logger,
    details_df: pd.DataFrame,
    mapping: ColumnMapping,
    external_log_no_value: str,
    subject: str,
    description: str,
    module: str,
    submodule: str,
) -> DedupResult:
    """
    Decide whether to append or update based on presence of External Log No in Excel.
    - If not present: ensure daily backup, then append a new row with next OFSS Issue No.
    - If present:
        - When run.on_duplicate == "update_selected": update selected fields (no OFSS change)
        - When run.on_duplicate == "skip": skip writing
    Returns DedupResult describing action taken.
    """
    exists = has_external_log_no(details_df, mapping, external_log_no_value)

    if exists:
        # Duplicate path
        if (cfg.run.on_duplicate or "").strip().lower() == "skip":
            return DedupResult("skip_duplicate", True, "duplicate_skipped_by_policy")

        # update_selected
        updates = _build_update_fields(
            cfg,
            subject=subject,
            description=description,
            module=module,
            submodule=submodule,
        )
        ok = update_row_via_com(cfg, external_log_no_value, updates, logger)
        if ok:
            return DedupResult("update", True)
        return DedupResult("update", False, "row_not_found_or_write_failed")

    # New record path
    # Ensure daily backup exists; if backup fails -> skip
    backup_path = backup_if_needed(cfg, logger)
    if backup_path is None:
        return DedupResult("append", False, "backup_failed")

    next_no = compute_next_ofss_issue_no(details_df, mapping)
    row_data = _build_row_data(
        cfg,
        mapping,
        next_ofss_issue_no=next_no,
        external_log_no=external_log_no_value,
        subject=subject,
        description=description,
        module=module,
        submodule=submodule,
    )
    row_idx = append_row_via_com(cfg, row_data, logger)
    if row_idx is not None:
        return DedupResult("append", True)
    return DedupResult("append", False, "append_failed")
