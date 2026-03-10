from __future__ import annotations

import argparse
from dataclasses import dataclass
from typing import Optional

from src.config_loader import load_config, ensure_directories
from src.logging_setup import setup_logger
from src.pipeline.actions import on_success, on_failed, on_skipped
from src.outlook.models import EmailItem


@dataclass
class FakeOutlookClient:
    """
    Minimal OutlookClient stub. In dry_run this won't be used,
    but exists to satisfy the function signatures.
    """
    def move_item(self, item: EmailItem, dest_folder_path: str) -> Optional[str]:
        # If we ever call this in tests, return a dummy new EntryID
        return f"{item.entry_id}_MOVED"


def main() -> None:
    """
    Standalone tester for pipeline.actions.* handlers.

    Examples:
      .venv\\Scripts\\python scripts\\test_actions.py --action success
      .venv\\Scripts\\python scripts\\test_actions.py --action skipped --dry-run true
      .venv\\Scripts\\python scripts\\test_actions.py --action failed --dry-run false

    Notes:
      - By default, --dry-run is true so no real Outlook move is attempted.
      - This just exercises the movement + logging paths.
    """
    parser = argparse.ArgumentParser(description="Test actions handlers (on_success/on_failed/on_skipped).")
    parser.add_argument("--action", choices=["success", "failed", "skipped"], default="success")
    parser.add_argument("--dry-run", default="true", choices=["true", "false"], help="Set run.dry_run (default: true)")
    parser.add_argument("--config", default="config.yaml", help="Path to config.yaml (default: config.yaml)")
    args = parser.parse_args()

    cfg = load_config(args.config)
    ensure_directories(cfg)
    # Apply dry-run override
    cfg.run.dry_run = args.dry_run.lower() == "true"

    logger = setup_logger(cfg)

    # Build a dummy EmailItem payload (minimal fields)
    item = EmailItem(
        entry_id="TEST-ENTRY-ID",
        sender="tester@example.com",
        received_time=None,
        subject="Test subject",
        body="Test plain body",
        html_body=None,
        raw_item=None,
    )
    client = FakeOutlookClient()

    if args.action == "success":
        on_success(cfg, client, item, logger)
        print("Invoked on_success")
    elif args.action == "failed":
        on_failed(cfg, client, item, logger)
        print("Invoked on_failed")
    else:
        on_skipped(cfg, client, item, logger)
        print("Invoked on_skipped")

    print(f"dry_run={cfg.run.dry_run} complete.")


if __name__ == "__main__":
    main()
