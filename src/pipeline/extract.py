from __future__ import annotations

from typing import Tuple

from ..utils.regexes import extract_external_log_no as _extract_log_no


def extract_external_log_no(subject: str, body: str) -> Tuple[str | None, str]:
    """
    Wrapper that applies the primary + fallback regex strategies with guards.
    Returns (value, reason) where reason is "" on success.
    """
    return _extract_log_no(subject or "", body or "")
