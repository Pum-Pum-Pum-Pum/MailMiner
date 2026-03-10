from __future__ import annotations

import re
from typing import Pattern, Tuple

# Primary regex (keyword-guided) for External Log No
PRIMARY_EXTERNAL_LOG_NO_RE: Pattern[str] = re.compile(
    r"(?i)\b(?:ticket|ref(?:erence)?(?:\s*id)?)\s*(?:id|#|no\.?)?\s*[:\-]?\s*(\d{5,8})\b"
)

# Fallback regex: any 5-8 digit number
FALLBACK_EXTERNAL_LOG_NO_RE: Pattern[str] = re.compile(r"\b(\d{5,8})\b")

# Years to exclude commonly found in emails to avoid false positives
COMMON_YEAR_RE: Pattern[str] = re.compile(r"\b(201[8-9]|202[0-9]|2030)\b")

# Date-like contexts to avoid, loose heuristic (e.g., 2024-05-17, 17/05/2024, etc.)
DATE_LIKE_RE: Pattern[str] = re.compile(
    r"(?i)\b(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}[/-]\d{1,2}[/-]\d{1,2})\b"
)

# Subject/body skip keyword patterns may be compiled dynamically from config.
# This module only provides helpers to test guards.


def is_year_or_date_like(s: str) -> bool:
    """
    Return True if text looks like a year (2018–2030) or a date pattern.
    """
    return bool(COMMON_YEAR_RE.search(s) or DATE_LIKE_RE.search(s))


def extract_external_log_no(subject: str, body: str) -> Tuple[str | None, str]:
    """
    Try extracting External Log No. Prefer primary regex hits in subject first, then body,
    otherwise use fallback regex. Apply guards to avoid year/date-like matches.

    Returns (value, reason) where reason is empty string on success, else why it failed.
    """
    text_pairs = [("subject", subject or ""), ("body", body or "")]
    # Try primary first
    for where, text in text_pairs:
        m = PRIMARY_EXTERNAL_LOG_NO_RE.search(text)
        if m:
            candidate = m.group(1)
            if not is_year_or_date_like(candidate):
                return candidate, ""
    # Fallback
    for where, text in text_pairs:
        for m in FALLBACK_EXTERNAL_LOG_NO_RE.finditer(text):
            candidate = m.group(1)
            # Surrounding guard: skip numbers inside dates like 2024-05-17
            span_text = text[max(0, m.start() - 5) : m.end() + 5]
            if is_year_or_date_like(span_text):
                continue
            if not is_year_or_date_like(candidate):
                return candidate, ""
    return None, "not_found_or_guard_rejected"
