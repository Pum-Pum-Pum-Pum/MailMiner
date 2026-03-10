from __future__ import annotations

import configparser
import json
import os
from datetime import datetime
from typing import List, Dict, Any

import pandas as pd
from pydantic import ValidationError
from tqdm import tqdm

from src.config_loader import load_config, resolve_path, ensure_directories
from src.excel.io import read_sheets
from src.pipeline.predict import Prediction  # pydantic model for parsing
from app.main import (
    load_oci_config,
    create_generative_ai_client,
    prepare_chat_request,
    extract_generated_text,
)

from classify_from_excel.tag_hints import (
    build_module_tag_index,
    save_tag_index,
    load_tag_index,
    suggest_modules,
)

# Paths
PROMPT_TEMPLATE_PATH = os.path.join(
    "classify_from_excel", "prompts", "module_classifier_system_with_hints.json"
)
BASELINE_TEMPLATE_PATH = os.path.join(
    "classify_from_excel", "prompts", "module_classifier_system.json"
)
OUTPUT_DIR = os.path.join("classify_from_excel", "output")
TAG_INDEX_PATH = os.path.join(OUTPUT_DIR, "module_tags.json")


def _read_llm_connection_from_ini(ini_path: str, profile: str = "DEFAULT"):
    parser = configparser.ConfigParser()
    parser.read(ini_path)
    section = profile
    compartment_id = parser[section]["compartment_id"]
    endpoint = parser[section]["endpoint"]
    model_id = parser[section]["model_id"]
    return compartment_id, endpoint, model_id


def _load_system_prompt_template(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def _build_prompt_from_template(
    template: dict, modules_lov: List[str], description: str, hints: Dict[str, Any] | None = None
) -> str:
    modules_json = json.dumps(
        list(sorted(set(m.strip() for m in modules_lov if str(m).strip()))),
        ensure_ascii=False,
    )
    # Inject the allowed modules into the template (for human readability if needed)
    template_str = json.dumps(template, ensure_ascii=False, indent=2).replace(
        "{{MODULE_LIST_JSON}}", modules_json
    )

    system_prompt = (
        "Use the following JSON object as the system instruction for classification. "
        "You MUST follow it strictly.\n\n"
        f"{template_str}"
    )

    user_prompt = (
        "Classify the following Issue Description. Output STRICT JSON ONLY with keys: module, submodule, confidence.\n\n"
        f"DESCRIPTION:\n{(description or '').strip()}"
    )
    if hints:
        hints_json = json.dumps(hints, ensure_ascii=False)
        user_prompt += f"\n\nHINTS_JSON:\n{hints_json}"

    # The OCI sample app/main.py treats whole prompt as a single 'user' message
    prompt = f"system_prompt:\n{system_prompt}\n\nuser_query:\n{user_prompt}"
    return prompt


def _predict_one(
    cfg,
    client,
    compartment_id: str,
    model_id: str,
    description: str,
    modules_lov: List[str],
    hints: Dict[str, Any] | None = None,
    use_hints_template: bool = True,
) -> Prediction:
    """
    Single prediction using the JSON prompt template; parses strict JSON to Prediction.
    """
    # Build prompt
    template_path = PROMPT_TEMPLATE_PATH if use_hints_template else BASELINE_TEMPLATE_PATH
    template = _load_system_prompt_template(template_path)
    prompt = _build_prompt_from_template(template, modules_lov, description, hints=hints)

    chat_detail = prepare_chat_request(prompt, model_id, compartment_id)
    # Runtime overrides for this batch utility (from config.yaml llm section)
    try:
        chat_detail.chat_request.max_tokens = max(150, int(cfg.llm.max_tokens))
    except Exception:
        chat_detail.chat_request.max_tokens = 160
    try:
        chat_detail.chat_request.temperature = float(cfg.llm.temperature)
    except Exception:
        chat_detail.chat_request.temperature = 0.1

    response = client.chat(chat_detail)
    text = extract_generated_text(response).strip()

    # Some models may wrap JSON in code fences; strip them cautiously.
    if text.startswith("```"):
        # Remove leading/trailing backticks fence
        # Also strip potential "json" prefix
        stripped = text.strip("`").strip()
        if stripped.lower().startswith("json"):
            stripped = stripped[4:].strip()
        text = stripped

    text = text.strip()

    try:
        return Prediction.model_validate_json(text)
    except ValidationError:
        return Prediction(module="UserUpdateNeeded", submodule="", confidence=0.0)


def _load_allowed_modules_from_lov(cfg, lov_df: pd.DataFrame) -> List[str]:
    mod_col = cfg.excel.columns.module
    if mod_col not in lov_df.columns:
        # Fallback: attempt to use unique modules from details if LOV missing module column
        return []
    mods = [str(x).strip() for x in lov_df[mod_col].astype(str).tolist()]
    mods = [m for m in mods if m]
    # Deduplicate preserving order
    seen = set()
    out = []
    for m in mods:
        if m not in seen:
            seen.add(m)
            out.append(m)
    return out


def _build_or_load_tag_index(cfg, details_df: pd.DataFrame) -> Dict[str, list]:
    # Build or load per-module tags from historical labeled data (Details)
    col_module = cfg.excel.columns.module
    col_desc = cfg.excel.columns.description
    col_submodule = cfg.excel.columns.submodule
    col_subject = cfg.excel.columns.subject

    if os.path.exists(TAG_INDEX_PATH):
        try:
            return load_tag_index(TAG_INDEX_PATH)
        except Exception:
            pass

    index = build_module_tag_index(
        details_df,
        col_module=col_module,
        col_description=col_desc,
        col_submodule=col_submodule,
        col_subject=col_subject,
        per_module_limit=30,
    )
    save_tag_index(TAG_INDEX_PATH, index)
    return index


def main():
    cfg = load_config("config.yaml")
    ensure_directories(cfg)

    # Load Excel (Details + LOV)
    details_df, lov_df = read_sheets(cfg)

    # Allowed modules from LOV sheet
    modules_lov = _load_allowed_modules_from_lov(cfg, lov_df)
    if not modules_lov:
        # Fallback: infer from details_df if LOV not properly structured
        mod_col = cfg.excel.columns.module
        if mod_col in details_df.columns:
            modules_lov = sorted(
                set(str(x).strip() for x in details_df[mod_col].dropna().astype(str) if str(x).strip())
            )
        else:
            raise RuntimeError("Cannot determine allowed Modules from LOV or Details sheet.")

    # Optionally exclude catch-all label from prompt list to avoid bias; thresholding can still use it.
    modules_lov = [m for m in modules_lov if m != "UserUpdateNeeded"]

    # Build/load tag index from labeled history
    tag_index = _build_or_load_tag_index(cfg, details_df)

    # Prepare LLM client
    ini_path = resolve_path(cfg.llm.app_config_ini)
    compartment_id, endpoint, model_id = _read_llm_connection_from_ini(ini_path, "DEFAULT")
    oci_cfg = load_oci_config(ini_path, "DEFAULT")
    client = create_generative_ai_client(oci_cfg, endpoint)

    # Columns mapping
    col_desc = cfg.excel.columns.description
    col_extno = cfg.excel.columns.external_log_no
    col_module = cfg.excel.columns.module
    col_submodule = cfg.excel.columns.submodule

    # Prepare output
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_csv = os.path.join(OUTPUT_DIR, f"predictions_{ts}.csv")
    out_rows: List[Dict[str, Any]] = []

    # Decide which rows to classify:
    # Default: classify all rows where description is non-empty.
    iterable = details_df.itertuples(index=False, name=None)
    headers: List[str] = list(details_df.columns)

    # Build column indices
    try:
        idx_desc = headers.index(col_desc)
    except ValueError:
        raise RuntimeError(f"Details sheet missing required column: {col_desc}")

    idx_ext = headers.index(col_extno) if col_extno in headers else None
    idx_mod = headers.index(col_module) if col_module in headers else None
    idx_sub = headers.index(col_submodule) if col_submodule in headers else None

    print("Classifying rows with HINTS...")
    for row in tqdm(list(iterable), desc="Predict"):
        description = str(row[idx_desc] if idx_desc is not None else "").strip()
        if not description:
            continue

        # Build HINTS (top_k modules + per-module tag clues)
        hints = suggest_modules(description, tag_index, top_k=5, tags_per_module=6)

        # Predict using the HINTS-aware template
        pred = _predict_one(
            cfg,
            client,
            compartment_id,
            model_id,
            description,
            modules_lov,
            hints=hints,
            use_hints_template=True,
        )

        ext_no = str(row[idx_ext]).strip() if idx_ext is not None and row[idx_ext] is not None else ""
        existing_module = str(row[idx_mod]).strip() if idx_mod is not None and row[idx_mod] is not None else ""
        existing_submodule = str(row[idx_sub]).strip() if idx_sub is not None and row[idx_sub] is not None else ""

        out_rows.append(
            {
                "External Issue Ref No": ext_no,
                "Issue Description": description,
                "Existing Module": existing_module,
                "Existing Sub Module": existing_submodule,
                "Predicted Module": pred.module,
                "Predicted Sub Module": pred.submodule,
                "Confidence": pred.confidence,
                "Suggested Modules (top_k)": json.dumps(hints.get("suggested_modules", []), ensure_ascii=False),
                "Module Tag Clues": json.dumps(hints.get("module_tag_clues", {}), ensure_ascii=False),
            }
        )

    # Write CSV
    if out_rows:
        pd.DataFrame(out_rows).to_csv(out_csv, index=False, encoding="utf-8-sig")
        print(f"Wrote predictions to: {out_csv}")
    else:
        print("No rows were classified (no descriptions found).")

    # Also persist a small run metadata file
    run_meta = {
        "timestamp": ts,
        "prompt_template": os.path.abspath(PROMPT_TEMPLATE_PATH),
        "allowed_modules_count": len(modules_lov),
        "output_csv": os.path.abspath(out_csv) if out_rows else None,
        "tag_index_path": os.path.abspath(TAG_INDEX_PATH),
        "params": {
            "top_k": 5,
            "tags_per_module": 6,
            "per_module_limit": 30,
        },
    }
    with open(os.path.join(OUTPUT_DIR, f"run_meta_{ts}.json"), "w", encoding="utf-8") as f:
        json.dump(run_meta, f, ensure_ascii=False, indent=2)
    print("Done.")


if __name__ == "__main__":
    main()
