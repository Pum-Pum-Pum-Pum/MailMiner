from __future__ import annotations

import os
import sys
import traceback
from datetime import datetime
import time
import pythoncom

from src.config_loader import load_config, ensure_directories
from src.logging_setup import setup_logger, log_event, SummaryCounters, write_daily_summary, Duration
from src.outlook.client import OutlookClient
from src.outlook.models import EmailItem
from src.utils.text_clean import clean_body, extract_latest_with_n_quotes
from src.pipeline.filters import should_process
from src.pipeline.extract import extract_external_log_no
from src.excel.io import read_sheets, batch_apply_via_com, compute_next_ofss_issue_no, has_external_log_no, backup_if_needed
from src.excel.schema import ColumnMapping
from src.pipeline.summarize import summarize_text
from src.pipeline.predict import predict_module_submodule, apply_threshold
from src.pipeline.actions import on_failed, on_skipped, on_success


DIAGNOSTICS_ERRORS_DIR = os.path.join("src", "diagnostics", "errors")
DIAGNOSTICS_SUMMARIES_DIR = os.path.join("src", "diagnostics", "summaries")


def _dump_forensics(entry_id: str | None, content: str) -> str | None:
    """
    Write cleaned body to diagnostics/errors/<entry_id>.txt for forensic analysis.
    """
    try:
        if not entry_id:
            entry_id = f"no_entry_id_{datetime.now().strftime('%H%M%S')}"
        os.makedirs(DIAGNOSTICS_ERRORS_DIR, exist_ok=True)
        path = os.path.join(DIAGNOSTICS_ERRORS_DIR, f"{entry_id}.txt")
        with open(path, "w", encoding="utf-8") as f:
            f.write(content or "")
        return path
    except Exception:
        return None


def _process_one_email(cfg, logger, outlook: OutlookClient, item: EmailItem, counters: SummaryCounters, modules_lov: list[str], existing_ext: set[str]) -> None | dict:
    """
    Full pipeline for one email that prepares a planned write operation (no Excel writes here).
    Returns a plan dict on success, or None if skipped/failed.
    """
    subject = item.safe_subject
    sender = item.safe_sender

    with Duration() as d_total:
        try:
            # 1) Clean body (prefer HTML) as latest + last N replies (concatenated, pruned)
            n = getattr(cfg.summarization, "include_quoted_fragments", 0)
            cleaned_body = extract_latest_with_n_quotes(item.text_html, item.text_body, n)

            # 2) Filters
            with Duration() as d:
                decision = should_process(
                    cfg,
                    sender=sender,
                    subject=subject,
                    cleaned_body=cleaned_body,
                    received_time=item.received_time,
                )
            if not decision.process:
                counters.skipped += 1
                log_event(
                    logger,
                    "info",
                    f"Email skipped: {decision.reason}",
                    entry_id=item.entry_id,
                    sender=sender,
                    subject=subject,
                    action="filter",
                    outcome=decision.reason,
                    duration_ms=d.ms,
                )
                on_skipped(cfg, outlook, item, logger)
                return

            # 3) Extract External Log No
            with Duration() as d:
                ext_log_no, reason = extract_external_log_no(subject, cleaned_body)
            if not ext_log_no:
                counters.failed += 1
                log_event(
                    logger,
                    "warning",
                    f"External Log No not found: {reason}",
                    entry_id=item.entry_id,
                    sender=sender,
                    subject=subject,
                    action="extract_external_log_no",
                    outcome="not_found",
                    duration_ms=d.ms,
                )
                # As per policy, move to Failed or leave
                on_failed(cfg, outlook, item, logger)
                return

            # 3b) Duplicate check against existing Excel entries (fast path to avoid LLM)
            if str(ext_log_no).strip() in (existing_ext or set()):
                counters.duplicates += 1
                log_event(
                    logger,
                    "info",
                    "Duplicate External Log No; skipping email and moving to Skipped",
                    entry_id=item.entry_id,
                    sender=sender,
                    subject=subject,
                    external_log_no=str(ext_log_no),
                    action="duplicate_check",
                    outcome="exists",
                )
                on_skipped(cfg, outlook, item, logger)
                return

            # Excel is loaded once in main(); modules_lov is provided to this function.

            # 5) Description (always summarize for consistent LLM-driven description)
            with Duration() as d:
                description_text = summarize_text(cfg, cleaned_body, logger)
            log_event(
                logger,
                "info",
                "Description summarized",
                entry_id=item.entry_id,
                sender=sender,
                subject=subject,
                external_log_no=ext_log_no,
                action="summarize",
                outcome="ok",
                duration_ms=d.ms,
            )

            # 6) Prediction (Module & Submodule via LLM)
            with Duration() as d:
                pred = predict_module_submodule(
                    cfg,
                    description=description_text,
                    modules_lov=modules_lov,
                    logger=logger,
                )
                pred = apply_threshold(cfg, pred)
            log_event(
                logger,
                "info",
                f"Predicted module={pred.module}, submodule={pred.submodule}, conf={pred.confidence:.2f}",
                entry_id=item.entry_id,
                sender=sender,
                subject=subject,
                external_log_no=ext_log_no,
                action="predict",
                outcome="ok",
                duration_ms=d.ms,
            )

            # 7) Plan write (deferred batch) – do not touch Excel here
            row_data = {
                "external_log_no": str(ext_log_no),
                "subject": subject or "",
                "description": description_text or "",
                "module": pred.module or "",
                "submodule": pred.submodule or "",
                "system_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            log_event(
                logger,
                "info",
                "Planned operation queued",
                entry_id=item.entry_id,
                sender=sender,
                subject=subject,
                external_log_no=ext_log_no,
                action="plan",
                outcome="queued",
            )
            return {
                "entry_id": item.entry_id,
                "external_log_no": str(ext_log_no),
                "row_data": row_data,
            }

        except Exception as e:
            counters.failed += 1
            tb = traceback.format_exc()
            log_event(
                logger,
                "error",
                f"Unhandled exception: {e}\n{tb}",
                entry_id=item.entry_id if item else None,
                sender=sender,
                subject=subject,
                action="unhandled",
                outcome="exception",
                duration_ms=d_total.ms,
            )
            # Leave in Pending (or move to Failed per policy handled in on_failed if needed)
            _dump_forensics(getattr(item, "entry_id", None), clean_body(item.text_html, item.text_body))
            return None


def main():
    cfg = load_config("config.yaml")
    ensure_directories(cfg)
    logger = setup_logger(cfg)

    log_event(logger, "info", "Runner start", action="runner", outcome="start")

    counters = SummaryCounters()
    outlook = OutlookClient()
    
    backup_path = backup_if_needed(cfg, logger)
    if backup_path is None:
        logger.warning("Excel backup failed; aborting batch write for safety.")
    else:
        log_event(
            logger,
            "info",
            f"Excel backup created at {backup_path}",
            action="backup",
            outcome="ok",
        )
        
    
    try:
        # Load Excel once for LOV + existing External Log Nos
        details_df = None
        lov_df = None
        with Duration() as d:
            details_df, lov_df = read_sheets(cfg)
        log_event(
            logger,
            "info",
            "Excel sheets loaded",
            action="excel_read",
            outcome="ok",
            duration_ms=d.ms,
        )

        mapping = ColumnMapping.from_config(cfg)

        # Build LOV modules list once
        modules_lov: list[str] = []
        mod_col = cfg.excel.columns.module
        try:
            if mod_col in lov_df.columns:
                modules_lov = (
                    lov_df[mod_col]
                    .dropna()
                    .astype(str)
                    .map(str.strip)
                    .replace("", None)
                    .dropna()
                    .unique()
                    .tolist()
                )
        except Exception:
            modules_lov = []

        # Existing External Log Nos and starting OFSS for new appends
        existing_ext: set[str] = set()
        try:
            if mapping.external_log_no in details_df.columns:
                existing_ext = set(
                    details_df[mapping.external_log_no].astype(str).str.strip().tolist()
                )
        except Exception:
            existing_ext = set()

        start_ofss_no = compute_next_ofss_issue_no(details_df, mapping)

        # Snapshot all EntryIDs up front and log the count
        entry_ids = outlook.list_entry_ids_sorted_oldest(cfg.outlook.pending_folder)
        total = len(entry_ids)
        log_event(
            logger,
            "info",
            f"Enumerated {total} item(s) in {cfg.outlook.pending_folder}",
            action="enumerate",
            outcome="ok",
        )

        planned_appends: list[dict] = []
        planned_updates: list[dict] = []
        to_move_after: list[str] = []

        for idx, eid in enumerate(entry_ids, start=1):
            try:
                log_event(
                    logger,
                    "info",
                    f"Starting item {idx}/{total}",
                    action="loop_step",
                    outcome="start",
                    extra_fields={"index": idx, "total": total, "entry_id": eid},
                )
                item = outlook.get_item_by_id(eid)
                if not item:
                    log_event(
                        logger,
                        "warning",
                        f"EntryID not found or not a MailItem; skipping",
                        action="fetch_item",
                        outcome="not_found",
                        extra_fields={"index": idx, "total": total, "entry_id": eid},
                    )
                    continue

                plan = _process_one_email(cfg, logger, outlook, item, counters, modules_lov, existing_ext)
                if not plan:
                    continue

                ext = str(plan["external_log_no"]).strip()
                if ext and ext in existing_ext:
                    # Queue an update
                    upd = {
                        "external_log_no": ext,
                        "updates": {
                            "subject": plan["row_data"]["subject"],
                            "description": plan["row_data"]["description"],
                            "module": plan["row_data"]["module"],
                            "submodule": plan["row_data"]["submodule"],
                        },
                        "entry_id": plan["entry_id"],
                    }
                    planned_updates.append(upd)
                else:
                    # Queue an append
                    planned_appends.append(plan)
                    if ext:
                        existing_ext.add(ext)

                to_move_after.append(plan["entry_id"])

            except Exception as e:
                # Guardrail: never exit the loop on unexpected exceptions
                tb = traceback.format_exc()
                log_event(
                    logger,
                    "error",
                    f"Unhandled exception at loop index {idx}: {e}\n{tb}",
                    action="loop_step",
                    outcome="exception",
                    extra_fields={"index": idx, "total": total, "entry_id": eid},
                )
            finally:
                # Progress log after each email attempt (processed or skipped)
                log_event(
                    logger,
                    "info",
                    f"Loop progress {idx}/{total}",
                    action="loop_step",
                    outcome="ok",
                    extra_fields={"index": idx, "total": total, "last_entry_id": eid},
                )
                # COM/resource cleanup between items to avoid Outlook/Excel handle stickiness
                try:
                    del item  # release COM proxy if present
                except Exception:
                    pass
                # Small pause to let Outlook/Excel settle before next item
                time.sleep(0.2)

        # Batch apply planned operations to Excel in one COM session
        res = batch_apply_via_com(
            cfg=cfg,
            appends=[{"entry_id": p["entry_id"], "row_data": p["row_data"]} for p in planned_appends],
            updates=[{"entry_id": u["entry_id"], "external_log_no": u["external_log_no"], "updates": u["updates"]} for u in planned_updates],
            start_ofss_no=start_ofss_no,
            logger=logger,
        )
        appended = int(res.get("appended", 0))
        updated = int(res.get("updated", 0))
        counters.processed += appended
        counters.updated += updated

        log_event(
            logger,
            "info",
            f"Batch write complete (appended={appended}, updated={updated})",
            action="batch_write",
            outcome="ok",
        )

        # Decide movement based on batch results:
        # - Move to Processed only if append/update succeeded
        # - Otherwise move to Skipped for manual review
        appended_success_eids = set(res.get("appended_success_eids", []) or [])
        appended_failed_eids = set(res.get("appended_failed_eids", []) or [])
        updated_success_eids = set(res.get("updated_success_eids", []) or [])
        updated_failed_eids = set(res.get("updated_failed_eids", []) or [])

        to_processed = list(appended_success_eids.union(updated_success_eids))
        to_skipped = list(appended_failed_eids.union(updated_failed_eids))

        # Move successful ones to Processed
        moved_processed = 0
        for eid in to_processed:
            try:
                it = outlook.get_item_by_id(eid)
                if not it:
                    continue
                _ = outlook.move_item(it, cfg.outlook.processed_folder)
                moved_processed += 1
            except Exception:
                continue

        # Move failed ones to Skipped
        moved_skipped = 0
        for eid in to_skipped:
            try:
                it = outlook.get_item_by_id(eid)
                if not it:
                    continue
                _ = outlook.move_item(it, cfg.outlook.skipped_folder)
                moved_skipped += 1
            except Exception:
                continue

        log_event(
            logger,
            "info",
            f"Moved {moved_processed} to {cfg.outlook.processed_folder}; {moved_skipped} to {cfg.outlook.skipped_folder}",
            action="move",
            outcome="ok",
        )

    finally:
        # Write daily summary JSON
        write_daily_summary(counters, DIAGNOSTICS_SUMMARIES_DIR)
        log_event(
            logger,
            "info",
            f"Runner end: {counters.to_dict()}",
            action="runner",
            outcome="end",
        )


if __name__ == "__main__":
    main()
