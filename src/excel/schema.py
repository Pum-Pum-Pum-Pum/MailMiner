from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, List, Optional

from ..config_loader import AppConfig


@dataclass(frozen=True)
class ColumnMapping:
    """
    Holds canonical names to actual Excel header strings.
    """
    ofss_issue_no: str
    external_log_no: str
    subject: str
    description: str
    module: str
    submodule: str
    system_date: str

    @classmethod
    def from_config(cls, cfg: AppConfig) -> "ColumnMapping":
        c = cfg.excel.columns
        return cls(
            ofss_issue_no=c.ofss_issue_no,
            external_log_no=c.external_log_no,
            subject=c.subject,
            description=c.description,
            module=c.module,
            submodule=c.submodule,
            system_date=c.system_date,
        )


def header_index_map(headers: List[str]) -> Dict[str, int]:
    """
    Build a dict of header -> 1-based column index for quick lookup.
    """
    mapping: Dict[str, int] = {}
    for idx, h in enumerate(headers, start=1):
        mapping[str(h).strip()] = idx
    return mapping


def get_required_headers(mapping: ColumnMapping) -> List[str]:
    """
    Returns the list of required headers as they should appear in the sheet.
    """
    return [
        mapping.ofss_issue_no,
        mapping.external_log_no,
        mapping.subject,
        mapping.description,
        mapping.module,
        mapping.submodule,
        mapping.system_date,
    ]


def validate_headers_present(headers: List[str], mapping: ColumnMapping) -> Optional[str]:
    """
    Check that all required headers exist in the provided header row.
    Returns None if valid, else an error string listing missing headers.
    """
    present = set(str(h).strip() for h in headers)
    required = set(get_required_headers(mapping))
    missing = [h for h in get_required_headers(mapping) if h not in present]
    if missing:
        return f"Missing required columns: {', '.join(missing)}"
    return None
