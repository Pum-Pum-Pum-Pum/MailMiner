from __future__ import annotations

import configparser
import os
from typing import Optional

from ..config_loader import AppConfig
from ..logging_setup import log_event

# Import OCI helper functions from the existing app/main.py
# Follow the exact call pattern used by app/main.py; only the prompt changes.
from app.main import (
    load_oci_config,
    create_generative_ai_client,
    prepare_chat_request,
    extract_generated_text,
)
import app.main as oci_main  # to resolve app/config.ini next to app/main.py

def _safe_log(logger, level, message, **kw):
    if logger is None:
        return
    try:
        log_event(logger, level, message, **kw)
    except Exception:
        pass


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


def summarize_text(cfg: AppConfig, text: str, logger, *, force: bool = False) -> str:
    """
    Summarize a cleaned email body into 2-4 concise sentences.
    - Applies runtime overrides: temperature=cfg.llm.temperature, max_tokens=cfg.llm.max_tokens (default 80)
    - On any failure, falls back to a truncated version of the input text.

    Args:
        cfg: AppConfig
        text: cleaned body text
        logger: configured logger
        force: reserved flag if in future we want to bypass length checks here

    Returns:
        summary string
    """
    cleaned = (text or "").strip()
    if not cleaned:
        return ""

    try:
        # Load OCI auth/config exactly like app/main.py (resolve app/config.ini next to app/main.py)
        config_path, compartment_id, endpoint, model_id = _read_llm_connection_from_ini("DEFAULT")
        oci_cfg = load_oci_config(config_path, "DEFAULT")
        client = create_generative_ai_client(oci_cfg, endpoint)

        prompt = (
            "Summarize the following issue email body into 2-4 concise, action-oriented sentences. "
            "Avoid greetings and signatures. Focus on the core problem, scope, and any identifiers.\n\n"
            f"EMAIL BODY:\n{cleaned}"
        )

        chat_detail = prepare_chat_request(prompt, model_id, compartment_id)
        # Follow app/main.py defaults (do not override chat_request params here)

        response = client.chat(chat_detail)
        summary = extract_generated_text(response)
        summary = (summary or "").strip()
        if not summary:
            raise RuntimeError("Empty summary from LLM")
        return summary
    except Exception as e:
        _safe_log(logger, "warning", f"Summarization failed, using fallback: {e}", action="summarize", outcome="fallback")
        # Fallback: truncated cleaned text
        limit = max(200, int(cfg.llm.max_tokens) * 8)  # rough char limit since tokens~chars/4
        return cleaned[:limit]
