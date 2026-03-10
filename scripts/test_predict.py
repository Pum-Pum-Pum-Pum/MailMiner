from __future__ import annotations

import argparse
import sys
from pathlib import Path
import json

from src.config_loader import load_config
from src.excel.io import read_sheets
from src.pipeline.predict import predict_module_submodule, apply_threshold


def _read_text(args: argparse.Namespace) -> str:
    if args.text:
        return args.text
    if args.file:
        p = Path(args.file)
        if not p.exists():
            print(f"Error: file not found: {p}", file=sys.stderr)
            sys.exit(2)
        return p.read_text(encoding="utf-8", errors="ignore")
    if not sys.stdin.isatty():
        return sys.stdin.read()
    print("Error: provide --text, --file, or pipe input on stdin.", file=sys.stderr)
    sys.exit(2)


def main() -> None:
    """
    Standalone CLI to test Module/Submodule prediction with Oracle LLM.

    Examples:
      .venv\\Scripts\\python scripts\\test_predict.py --text "Short issue description..."
      .venv\\Scripts\\python scripts\\test_predict.py --file desc.txt
      type desc.txt | .venv\\Scripts\\python scripts\\test_predict.py

    Optional:
      --config config.yaml
    """
    parser = argparse.ArgumentParser(description="Test LLM classification (Module/Submodule) standalone.")
    parser.add_argument("--text", help="Inline description text")
    parser.add_argument("--file", help="Path to a file containing description text")
    parser.add_argument("--config", default="config.yaml", help="Path to config.yaml (default: config.yaml)")
    args = parser.parse_args()

    description = _read_text(args)
    cfg = load_config(args.config)

    # Load LOV to build allowed modules list
    _, lov_df = read_sheets(cfg)
    mod_col = cfg.excel.columns.module
    if mod_col not in lov_df.columns:
        print(f"Error: LOV sheet missing '{mod_col}' column.", file=sys.stderr)
        sys.exit(2)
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

    pred = predict_module_submodule(cfg, description=description, modules_lov=modules_lov, logger=None)
    pred = apply_threshold(cfg, pred)
    print(json.dumps({"module": pred.module, "submodule": pred.submodule, "confidence": pred.confidence}, indent=2))


if __name__ == "__main__":
    main()
