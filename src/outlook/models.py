from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import Any, Optional


@dataclass
class EmailItem:
    entry_id: str
    sender: Optional[str]
    received_time: Optional[datetime]
    subject: Optional[str]
    body: Optional[str]
    html_body: Optional[str]
    raw_item: Any  # pywin32 COM MailItem for move operations

    @property
    def safe_subject(self) -> str:
        return (self.subject or "").strip()

    @property
    def safe_sender(self) -> str:
        return (self.sender or "").strip()

    @property
    def text_body(self) -> str:
        return (self.body or "").strip()

    @property
    def text_html(self) -> str:
        return (self.html_body or "").strip()
