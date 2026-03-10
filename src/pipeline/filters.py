from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import List, Optional, Tuple
import re

from ..config_loader import AppConfig
from ..utils.text_clean import is_min_length


@dataclass
class FilterDecision:
    process: bool
    reason: str = ""


def _compile_patterns(patterns: List[str]) -> List[re.Pattern]:
    out: List[re.Pattern] = []
    for p in patterns or []:
        try:
            out.append(re.compile(p))
        except re.error:
            # Skip bad regex in config
            continue
    return out


def _match_any(text: str, patterns: List[re.Pattern]) -> bool:
    t = text or ""
    for pat in patterns:
        if pat.search(t):
            return True
    return False


def _sender_domain(sender: Optional[str]) -> str:
    s = (sender or "").strip().lower()
    if "@" in s:
        return s[s.index("@") :]
    return s

def extract_email(s: Optional[str]) -> str:
    """
    Extracts the email address from a string (e.g., 'John <john@foo.com>' -> 'john@foo.com').
    Returns a lowercased email or an empty string.
    """
    if not s:
        return ""
    match = re.search(r"[\w\.-]+@[\w\.-]+", s)
    return match.group(0).lower() if match else (s or "").strip().lower()

def should_process(
    cfg: AppConfig,
    *,
    sender: Optional[str],
    subject: Optional[str],
    cleaned_body: str,
    received_time: Optional[datetime],
) -> FilterDecision:
    """
    Apply filtering rules from config to decide if an email should be processed.
    """
    # Skip specific senders
    if sender:
        sender_email = extract_email(sender)
        skip_emails = [extract_email(x) for x in (cfg.filters.skip_senders or [])]
        if sender_email in skip_emails:
            return FilterDecision(False, "skip_sender")

    # Skip specific domains (substring match from '@domain')
    domain = _sender_domain(sender)
    for d in cfg.filters.skip_domains or []:
        if d.strip().lower() and d.strip().lower() in domain:
            return FilterDecision(False, "skip_domain")

    subj = subject or ""
    body = cleaned_body or ""

    # Regex-based skips
    subj_pats = _compile_patterns(cfg.filters.skip_subject_regex or [])
    body_pats = _compile_patterns(cfg.filters.skip_body_regex or [])

    if _match_any(subj, subj_pats):
        return FilterDecision(False, "skip_subject_regex")

    if _match_any(body, body_pats):
        return FilterDecision(False, "skip_body_regex")

    # Minimum body chars (after cleaning)
    if not is_min_length(body, cfg.filters.min_body_chars):
        return FilterDecision(False, "min_body_length")

    # Optional date cutoff (last N days)
    if cfg.filters.date_range_days is not None and isinstance(received_time, datetime):
        days = max(0, int(cfg.filters.date_range_days))
        cutoff = datetime.now() - timedelta(days=days)
        if received_time < cutoff:
            return FilterDecision(False, "date_cutoff")

    return FilterDecision(True, "")
