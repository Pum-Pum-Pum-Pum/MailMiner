from __future__ import annotations

import configparser
import os
import json
from typing import List, Optional, Dict, Any

from pydantic import BaseModel, ValidationError

from ..config_loader import AppConfig
from ..logging_setup import log_event

# Reuse Oracle LLM helpers from app/main.py (call exactly as in app/main.py; only prompt changes)
from app.main import (
    load_oci_config,
    create_generative_ai_client,
    prepare_chat_request,
    extract_generated_text,
)
import app.main as oci_main  # to resolve app/config.ini next to app/main.py

from functools import lru_cache
from classify_from_excel.tag_hints import load_tag_index, suggest_modules

def _safe_log(logger, level, message, **kw):
    if logger is None:
        return
    try:
        log_event(logger, level, message, **kw)
    except Exception:
        pass


class Prediction(BaseModel):
    module: str
    submodule: str
    confidence: float


def _read_llm_connection_from_ini(profile: str = "DEFAULT"):
    """
    Read OCI connection values from app/config.ini located next to app/main.py,
    exactly as app/main.py does.
    """
    script_dir = os.path.dirname(os.path.abspath(oci_main.__file__))
    config_path = os.path.join(script_dir, "config.ini")
    parser = configparser.ConfigParser()
    parser.read(config_path)
    section = profile
    compartment_id = parser[section]["compartment_id"]
    endpoint = parser[section]["endpoint"]
    model_id = parser[section]["model_id"]
    return config_path, compartment_id, endpoint, model_id


def _build_system_prompt(modules: List[str], has_hints: bool = False) -> str:
    """
    Build a concise instruction string (we keep a single prompt string, as in app/main.py).
    Only the prompt content differs from app/main.py. When has_hints is True, add a soft-evidence rule.
    """
    modules_json = json.dumps(list(sorted(set(m.strip() for m in modules if str(m).strip()))), ensure_ascii=False)
    system = (
        "You are a classification assistant for software production issues. "
        "Your task is to classify an issue description into a Module from an ALLOWED list, "
        "and provide a concise free-text Submodule. Follow these rules strictly:\n"
        f"- Module MUST be EXACTLY one of these values (JSON array): {modules_json}\n"
        "- Submodule is a short, specific free-text phrase (<= 6 words).\n"
        "- Return ONLY JSON with keys: module, submodule, confidence (0.0-1.0). No extra text.\n"
        "- If uncertain, choose the closest Module and lower confidence accordingly.\n"
    )
    if has_hints:
        system += (
            "- You may receive HINTS_JSON: { suggested_modules: string[], module_tag_clues: { Module: string[] } }. "
            "Treat HINTS as soft evidence; if HINTS conflict with the DESCRIPTION, prefer the DESCRIPTION.\n"
        )
    return system


def _build_user_prompt(description: str, hints: Optional[dict] = None) -> str:
    user = (
        "Classify the following issue description. Output strict JSON only.\n\n"
        f"DESCRIPTION:\n{description.strip()}"
    )
    if hints:
        try:
            hints_json = json.dumps(hints, ensure_ascii=False)
            user += f"\n\nHINTS_JSON:\n{hints_json}"
        except Exception:
            # If serialization fails, just skip hints injection
            pass
    return user


# Optional tag index loader and hint builder (soft-evidence)
_TAG_INDEX_PATH = os.path.join("classify_from_excel", "output", "module_tags.json")

@lru_cache(maxsize=1)
def _load_tag_index_cached() -> Optional[dict]:
    try:
        if os.path.exists(_TAG_INDEX_PATH):
            return load_tag_index(_TAG_INDEX_PATH)
    except Exception:
        return None
    return None

def _build_hints(description: str, modules_lov: List[str]) -> Optional[dict]:
    idx = _load_tag_index_cached()
    if not idx:
        return None
    try:
        raw = suggest_modules(description, idx, top_k=5, tags_per_module=6)
    except Exception:
        return None
    suggested = [m for m in (raw.get("suggested_modules") or []) if m in modules_lov]
    module_tag_clues = {m: v for m, v in (raw.get("module_tag_clues") or {}).items() if m in modules_lov}
    if not suggested:
        return None
    return {"suggested_modules": suggested, "module_tag_clues": module_tag_clues}


def predict_module_submodule(
    cfg: AppConfig,
    *,
    description: str,
    modules_lov: List[str],
    logger,
) -> Prediction:
    """
    Use Oracle LLM (via app/main.py) to classify Module (from LOV) and free-text Submodule.
    Applies runtime overrides for temperature/max_tokens and parses strict JSON.
    Falls back to 'UserUpdateNeeded' when parsing fails.
    """
    description = (description or "").strip()
    if not description:
        return Prediction(module="UserUpdateNeeded", submodule="", confidence=0.0)

    # Exclude catch-all from allowed list presented to the LLM; thresholding can still apply later
    modules_lov_filtered = [m for m in modules_lov if m != "UserUpdateNeeded"]

    # Build optional HINTS from precomputed tag index (if available)
    hints = _build_hints(description, modules_lov_filtered)

    system_prompt = _build_system_prompt(modules_lov_filtered, has_hints=bool(hints))
    user_prompt = _build_user_prompt(description, hints=hints)

    try:
        # Load OCI config and client exactly like app/main.py
        config_path, compartment_id, endpoint, model_id = _read_llm_connection_from_ini("DEFAULT")
        oci_cfg = load_oci_config(config_path, "DEFAULT")
        client = create_generative_ai_client(oci_cfg, endpoint)

        # Single prompt string, same pattern as app/main.py. Only prompt content differs.
        prompt = f"system_prompt:\n{system_prompt}\n\nuser_query:\n{user_prompt}"

        chat_detail = prepare_chat_request(prompt, model_id, compartment_id)
        # Follow app/main.py defaults (do not override chat_request params)

        response = client.chat(chat_detail)
        text = extract_generated_text(response).strip()

        # Some models may wrap JSON in code fences; strip them.
        if text.startswith("```"):
            # Remove first fence
            text = text.strip("`")
            # Remove potential json prefix
            if text.lower().startswith("json"):
                text = text[4:].strip()
        text = text.strip()

        parsed = Prediction.model_validate_json(text)
        return parsed
    except ValidationError as ve:
        _safe_log(logger, "warning", f"Prediction JSON parse failed: {ve}", action="predict", outcome="parse_failed")
        return Prediction(module="UserUpdateNeeded", submodule="", confidence=0.0)
    except Exception as e:
        _safe_log(logger, "warning", f"Prediction failed: {e}", action="predict", outcome="failed")
        return Prediction(module="UserUpdateNeeded", submodule="", confidence=0.0)


def apply_threshold(cfg: AppConfig, pred: Prediction) -> Prediction:
    """
    If confidence below threshold, force Module to 'UserUpdateNeeded' and blank submodule.
    """
    try:
        thr = float(cfg.llm.prediction_threshold)
    except Exception:
        thr = 0.5
    if pred.confidence < thr:
        return Prediction(module="UserUpdateNeeded", submodule="", confidence=pred.confidence)
    return pred
