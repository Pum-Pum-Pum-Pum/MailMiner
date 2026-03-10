from __future__ import annotations

import argparse
import sys

from src.pipeline.extract import extract_external_log_no


def main() -> None:
    """
    Standalone test for External Log No extraction.

    Examples:
      .venv\\Scripts\\python scripts\\test_extract.py --subject "Ref ID: 123456"
      .venv\\Scripts\\python scripts\\test_extract.py --body "ticket no: 987654"
      .venv\\Scripts\\python scripts\\test_extract.py --subject "Hello" --body "Please check 1234567 in logs"
    """
    parser = argparse.ArgumentParser(description="Test External Log No extraction.")
    parser.add_argument("--subject", default="", help="Email subject")
    parser.add_argument("--body", default="", help="Email body (plain text)")
    args = parser.parse_args()

    value, reason = extract_external_log_no(args.subject or "", args.body or "")
    if value:
        print(f"Extracted External Log No: {value}")
    else:
        print(f"NOT FOUND. Reason: {reason}")


if __name__ == "__main__":
    main()
