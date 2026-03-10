from __future__ import annotations

import re
from typing import Optional

from bs4 import BeautifulSoup
from email_reply_parser import EmailReplyParser


WHITESPACE_RE = re.compile(r"[ \t]+\n")
MULTI_NEWLINES_RE = re.compile(r"\n{3,}")
SIGNATURE_DELIMS = [
    "\n-- \n",          # common signature delimiter
    "\nRegards,\n",
    "\nBest regards,\n",
    "\nThanks,\n",
    "\nThank you,\n",
    "\nSent from my iPhone",
    "\nSent from my Android",
]


def html_to_text(html: str) -> str:
    """
    Convert HTML body to plaintext while preserving basic line breaks.
    """
    soup = BeautifulSoup(html or "", "lxml")
    # Ensure line breaks for block elements
    for br in soup.find_all(["br", "p", "div", "li"]):
        br.append(soup.new_string("\n"))
    text = soup.get_text()
    return text


def strip_quotes_and_signatures(text: str) -> str:
    """
    Attempt to remove quoted replies and signatures. Uses EmailReplyParser
    primarily, and then trims common signature delimiters.
    """
    if not text:
        return ""
    try:
        parsed = EmailReplyParser.parse_reply(text)
    except Exception:
        parsed = text

    # Trim any trailing signature blocks based on common delimiters
    cleaned = parsed
    for delim in SIGNATURE_DELIMS:
        idx = cleaned.rfind(delim)
        if idx != -1:
            cleaned = cleaned[:idx]
    return cleaned


def normalize(text: str) -> str:
    """
    Normalize whitespace: strip, collapse excessive newlines and trailing spaces.
    """
    if not text:
        return ""
    # Normalize newlines and trailing spaces before newline
    out = text.replace("\r\n", "\n").replace("\r", "\n")
    out = WHITESPACE_RE.sub("\n", out)
    out = MULTI_NEWLINES_RE.sub("\n\n", out)
    out = out.strip()
    return out


def prune_salutations_mentions_signoffs(text: str) -> str:
    """
    Remove greetings/salutations, @mentions lines, and signature/sign-off blocks.

    Rules:
    - Drop lines starting with 'Dear' (case-insensitive).
    - Drop lines starting with '@'.
    - If a line starts with a sign-off keyword near the end ('Thank you', 'Thanks', 'Regards', 'Best regards'),
      truncate from that line to the end (removes name/address/phone signature block).
    - Drop lines like 'PUBLIC' (exact match, case-insensitive) and lines starting with 'DL:' (telephone extension).
    """
    if not text:
        return ""

    lines = text.splitlines()

    # 1) Remove simple noise lines first
    cleaned = []
    prev_was_at = False
    for ln in lines:
        s = ln.strip()
        lower = s.lower()

        # Drop PUBLIC lines
        if s.upper() == "PUBLIC":
            prev_was_at = False
            continue

        # Drop DL: lines
        if lower.startswith("dl"):
            prev_was_at = False
            continue

        # Drop @mention lines
        if s.startswith("@"):
            prev_was_at = True
            continue

        # Drop 'Dear ...' lines
        if lower.startswith("dear"):
            prev_was_at = False
            continue

        # If previous was @mention and this looks like a short continuation (name line), drop it
        if prev_was_at:
            if len(s) <= 80 and s and ("," in s or " " in s) and s.isascii():
                # drop continuation name line following '@'
                prev_was_at = False
                continue
            prev_was_at = False

        cleaned.append(ln)

    # 2) Truncate trailing signature block starting from a sign-off trigger near the end
    triggers = ("thank you", "thanks", "regards", "best regards")
    cut_index = None
    # Scan from bottom to find last trigger
    for i in range(len(cleaned) - 1, -1, -1):
        s = cleaned[i].strip().lower()
        if any(s.startswith(t) for t in triggers):
            cut_index = i
            break

    if cut_index is not None:
        cleaned = cleaned[:cut_index]

    # Rebuild and normalize whitespace lightly (final normalize called by caller)
    return "\n".join(cleaned)


HEADER_PREFIXES = (
    "from:", "sent:", "to:", "cc:", "subject:", "attachments:", "date:"
)

HEADER_CUT_MARKERS = (
    "-----original message-----",
    "----- forwarded message -----",
)

ON_WROTE_RE = re.compile(r"^on .+ wrote:$", re.IGNORECASE)


def strip_email_headers_block(text: str) -> str:
    """
    Remove Outlook/Gmail-style header blocks from a quoted fragment, e.g.
    'From:', 'Sent:', 'To:', 'Cc:', 'Subject:', 'Date:', lines, as well as
    '-----Original Message-----' sections and 'On ... wrote:' delimiters.

    If a cut marker line is found, truncate from that line downward.
    """
    if not text:
        return ""
    lines = text.splitlines()
    out = []
    cut = False
    for ln in lines:
        s = ln.strip()
        low = s.lower()

        # Cut the rest from markers like '-----Original Message-----'
        if any(low.startswith(m) for m in HEADER_CUT_MARKERS) or ON_WROTE_RE.match(low):
            cut = True
            break

        # Skip header prefix lines
        if any(low.startswith(p) for p in HEADER_PREFIXES):
            continue

        out.append(ln)
    return "\n".join(out)


def strip_headers_inline(text: str) -> str:
    """
    Remove header-like lines inline WITHOUT truncating the rest of the content.
    Skips lines that look like headers, but keeps all following body lines.
    """
    if not text:
        return ""
    lines = text.splitlines()
    out = []
    for ln in lines:
        s = ln.strip()
        low = s.lower()
        # Skip header prefix lines and cut markers themselves
        if any(low.startswith(p) for p in HEADER_PREFIXES):
            continue
        if any(low.startswith(m) for m in HEADER_CUT_MARKERS):
            continue
        if ON_WROTE_RE.match(low):
            continue
        out.append(ln)
    return "\n".join(out)


def prune_salutations_mentions_signoffs_soft(text: str) -> str:
    """
    Soft pruning for full-thread cleaning:
    - Remove lines starting with 'Dear' (case-insensitive)
    - Remove lines starting with '@' and one short following name line
    - Remove 'PUBLIC' and 'DL:' lines
    - Remove sign-off trigger lines (Thanks/Thank you/Regards/Best regards) but DO NOT truncate the rest
      Optionally drop up to a few short lines that look like signature metadata until a blank line
    """
    if not text:
        return ""
    lines = text.splitlines()
    out = []
    prev_was_at = False
    skip_signature_mode = 0  # number of lines to potentially skip after a signoff trigger until blank
    
    triggers = ("thank you", "thanks", "regards", "best regards")

    for ln in lines:
        s = ln.strip()
        low = s.lower()

        # blank line resets signature mode
        if s == "":
            skip_signature_mode = 0
            prev_was_at = False
            out.append(ln)
            continue

        # Drop PUBLIC lines
        if s.upper() == "PUBLIC":
            prev_was_at = False
            continue

        # Drop DL: lines
        if low.startswith("dl"):
            prev_was_at = False
            continue

        # @mention lines and immediate short name continuation
        if s.startswith("@"):
            prev_was_at = True
            continue
        if prev_was_at:
            if len(s) <= 80 and ("," in s or " " in s) and s.isascii():
                prev_was_at = False
                continue
            prev_was_at = False

        # Drop 'Dear ...' lines
        if low.startswith("dear"):
            continue

        # Sign-off trigger: drop this line and start skipping a few signature-ish lines
        if any(low.startswith(t) for t in triggers):
            skip_signature_mode = 3  # drop up to 3 short signature lines after signoff
            continue

        if skip_signature_mode > 0:
            # Heuristics for short signature lines (name/role/address)
            if len(s) <= 80 and ("," in s or "level" in low or "menara" in low or "presint" in low or "kuala lumpur" in low or "phone" in low or "tel" in low or "dl" in low):
                skip_signature_mode -= 1
                continue
            # otherwise stop skipping
            skip_signature_mode = 0

        out.append(ln)

    return "\n".join(out)


# Email and disclaimer removal helpers

EMAIL_RE = re.compile(
    r"(?i)\b[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}\b"
)

ANGLE_EMAIL_RE = re.compile(
    r"<\s*[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}\s*>", re.IGNORECASE
)

CAUTION_RE = re.compile(r"^\s*CAUTION:.*", re.IGNORECASE)
DISCLAIMER_RE = re.compile(r"^\s*DISCLAIMER:.*", re.IGNORECASE)
ISO_RE = re.compile(r"^\s*ISO\s+20000.*", re.IGNORECASE)


def remove_emails_inline(text: str) -> str:
    """
    Remove all email addresses (e.g., name@domain.com) and angle-bracketed emails.
    """
    if not text:
        return ""
    out = ANGLE_EMAIL_RE.sub("", text)
    out = EMAIL_RE.sub("", out)
    return out


def strip_disclaimer_blocks(text: str) -> str:
    """
    Remove disclaimer/security notice blocks (starting with 'DISCLAIMER:' or 'CAUTION:'),
    and lines like 'ISO 20000 Certified – ...'.
    Heuristic: when a disclaimer trigger is seen, skip lines until a blank line, then resume.
    """
    if not text:
        return ""
    lines = text.splitlines()
    out = []
    skipping = False
    for ln in lines:
        s = ln.strip()
        # Always drop ISO certified lines
        if ISO_RE.match(s):
            continue
        # Trigger disclaimer/security skipping
        if DISCLAIMER_RE.match(s) or CAUTION_RE.match(s):
            skipping = True
            continue
        # If skipping, continue until a blank line
        if skipping:
            if s == "":
                skipping = False
            continue
        out.append(ln)
    return "\n".join(out)


def extract_latest_with_n_quotes(html_body: Optional[str], plain_body: Optional[str], n: int) -> str:
    """
    Build a full-thread cleaned body:
    - Convert HTML→text if HTML exists.
    - Remove header lines inline (From:/To:/Cc:/Subject:/Date:/Original Message/On ... wrote:).
    - Remove all email addresses.
    - Remove disclaimer/security blocks and ISO certified footers.
    - Soft-prune salutations, @mentions, PUBLIC/DL lines, sign-offs without truncating older content.
    - Normalize whitespace.
    Note: We now intentionally include the whole thread per requirement.
    """
    try:
        raw = html_body if (html_body and html_body.strip()) else (plain_body or "")
        text = html_to_text(raw) if html_body else (raw or "")
        text = strip_headers_inline(text)
        text = remove_emails_inline(text)
        text = strip_disclaimer_blocks(text)
        text = prune_salutations_mentions_signoffs_soft(text)
        return normalize(text)
    except Exception:
        return clean_body(html_body, plain_body)


def clean_body(html_body: Optional[str], plain_body: Optional[str]) -> str:
    """
    Convert HTML to text (if provided), strip quotes/signatures, email addresses,
    disclaimers/security notices, and normalize.
    Prefer HTML if present because it's richer.
    """
    raw = html_body if (html_body and html_body.strip()) else (plain_body or "")
    if html_body:
        text = html_to_text(raw)
    else:
        text = raw or ""
    text = strip_quotes_and_signatures(text)
    text = strip_headers_inline(text)
    text = remove_emails_inline(text)
    text = strip_disclaimer_blocks(text)
    text = prune_salutations_mentions_signoffs(text)
    text = normalize(text)
    return text


def is_min_length(text: str, min_chars: int) -> bool:
    """
    Check if text meets minimum non-whitespace character length.
    """
    return len((text or "").strip()) >= max(0, int(min_chars))
