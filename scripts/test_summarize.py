from __future__ import annotations

import argparse
import sys
from pathlib import Path

from src.config_loader import load_config
from src.pipeline.summarize import summarize_text


def _read_text_from_args(args: argparse.Namespace) -> str:
    if args.text:
        return args.text
    if args.file:
        p = Path(args.file)
        if not p.exists():
            print(f"Error: file not found: {p}", file=sys.stderr)
            sys.exit(2)
        return p.read_text(encoding="utf-8", errors="ignore")
    # Fallback to stdin
    if not sys.stdin.isatty():
        return sys.stdin.read()
    print("Error: provide --text, --file, or pipe input on stdin.", file=sys.stderr)
    sys.exit(2)


def main() -> None:
    """
    Standalone CLI to exercise summarize_text without running the full pipeline.

    Examples:
      .venv\\Scripts\\python scripts\\test_summarize.py --text "Very long noisy email body..."
      .venv\\Scripts\\python scripts\\test_summarize.py --file sample_email.txt
      type sample_email.txt | .venv\\Scripts\\python scripts\\test_summarize.py

    Optional overrides (applied at runtime, not written to disk):
      --max-tokens 80
      --temperature 0.1
      --config config.yaml
    """
    parser = argparse.ArgumentParser(description="Test LLM summarization standalone.")
    parser.add_argument("--text", help="Inline email body text to summarize")
    parser.add_argument("--file", help="Path to a file containing email body text")
    parser.add_argument("--config", default="config.yaml", help="Path to config.yaml (default: config.yaml)")
    parser.add_argument("--max-tokens", type=int, help="Override cfg.llm.max_tokens at runtime")
    parser.add_argument("--temperature", type=float, help="Override cfg.llm.temperature at runtime")
    args = parser.parse_args()

    body = _read_text_from_args(args)

    # Load config and apply optional overrides
    cfg = load_config(args.config)
    if args.max_tokens is not None:
        cfg.llm.max_tokens = int(args.max_tokens)
    if args.temperature is not None:
        cfg.llm.temperature = float(args.temperature)

    # Call summarizer (logger=None for a quick CLI)
    summary = summarize_text(cfg, body, logger=None)
    print("\n=== Summary ===")
    print(summary)


if __name__ == "__main__":
    main()
