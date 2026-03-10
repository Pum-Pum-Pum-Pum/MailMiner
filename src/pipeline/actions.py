from __future__ import annotations

from typing import Optional

from ..config_loader import AppConfig
from ..logging_setup import log_event
from ..outlook.models import EmailItem
from ..outlook.client import OutlookClient


def _maybe_move(
    cfg: AppConfig,
    client: OutlookClient,
    item: EmailItem,
    dest_folder: str,
    logger,
    *,
    enabled: bool,
) -> Optional[str]:
    """
    Move item when enabled and not in dry_run. Returns new EntryID or None.
    """
    if not enabled:
        return None
    if cfg.run.dry_run:
        log_event(
            logger,
            "info",
            f"[dry_run] Would move to {dest_folder}",
            entry_id=item.entry_id,
            subject=item.safe_subject,
            sender=item.safe_sender,
            action="move",
            outcome="dry_run",
        )
        return None
    new_id = client.move_item(item, dest_folder)
    if new_id:
        log_event(
            logger,
            "info",
            f"Moved to {dest_folder}",
            entry_id=item.entry_id,
            subject=item.safe_subject,
            sender=item.safe_sender,
            action="move",
            outcome="ok",
        )
    else:
        log_event(
            logger,
            "warning",
            f"Move to {dest_folder} failed",
            entry_id=item.entry_id,
            subject=item.safe_subject,
            sender=item.safe_sender,
            action="move",
            outcome="failed",
        )
    return new_id


def on_skipped(cfg: AppConfig, client: OutlookClient, item: EmailItem, logger) -> None:
    """
    Handle skipped emails (by filters or dedup skip). Move to Skipped when configured.
    """
    _maybe_move(cfg, client, item, cfg.outlook.skipped_folder, logger, enabled=cfg.run.move_on_skip)


def on_failed(cfg: AppConfig, client: OutlookClient, item: EmailItem, logger) -> None:
    """
    Handle failed emails (e.g., extraction failure). Move to Failed per fail_policy.
    """
    if (cfg.run.fail_policy or "").lower().strip() == "move_failed":
        _maybe_move(cfg, client, item, cfg.outlook.failed_folder, logger, enabled=True)
    else:
        # leave in place
        log_event(
            logger,
            "info",
            "Leaving email in Pending (fail_policy=leave)",
            entry_id=item.entry_id,
            subject=item.safe_subject,
            sender=item.safe_sender,
            action="fail_policy",
            outcome="leave",
        )


def on_success(cfg: AppConfig, client: OutlookClient, item: EmailItem, logger) -> None:
    """
    Handle successfully processed emails. Always move to Processed (no-op in dry_run).
    """
    _maybe_move(cfg, client, item, cfg.outlook.processed_folder, logger, enabled=True)
