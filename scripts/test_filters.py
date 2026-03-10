from __future__ import annotations

import argparse
from datetime import datetime
from typing import Optional

from src.config_loader import load_config
from src.pipeline.filters import should_process


def _parse_received(dt_str: Optional[str]) -> Optional[datetime]:
    if not dt_str:
        return None
    # Accept common formats
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(dt_str, fmt)
        except ValueError:
            continue
    print(f"Warning: could not parse received datetime '{dt_str}', ignoring.")
    return None


def main() -> None:
    """
    Standalone test for filtering logic.

    Examples:
      .venv\\Scripts\\python scripts\\test_filters.py --sender noreply@domain.com --subject "Promo" --body "Short" --received "2025-12-18 10:30"
      .venv\\Scripts\\python scripts\\test_filters.py --sender user@example.com --subject "Ticket 123456" --body "Valid body content" --received "2025-12-18"
      .venv\\Scripts\\python scripts\\test_filters.py --config config.yaml --body "Out of office auto-reply"
    """
    parser = argparse.ArgumentParser(description="Test filters.should_process standalone.")
    parser.add_argument("--sender", default="", help="Sender email address")
    parser.add_argument("--subject", default="", help="Email subject")
    parser.add_argument("--body", default="", help="Cleaned email body text (post-cleaning for length checks)")
    parser.add_argument("--received", default="", help="Received timestamp, e.g. 'YYYY-MM-DD [HH:MM[:SS]]'")
    parser.add_argument("--config", default="config.yaml", help="Path to config.yaml (default: config.yaml)")
    args = parser.parse_args()

    cfg = load_config(args.config)
    received_dt = _parse_received(args.received)

    decision = should_process(
        cfg,
        sender=args.sender or None,
        subject=args.subject or None,
        cleaned_body=args.body or "",
        received_time=received_dt,
    )
    print("process:", decision.process)
    print("reason:", decision.reason or "(none)")


if __name__ == "__main__":
    main()
