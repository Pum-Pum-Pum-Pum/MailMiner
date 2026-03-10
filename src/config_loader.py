from __future__ import annotations

import os
from functools import lru_cache
from typing import List, Optional

from pydantic import BaseModel, Field, validator
from dotenv import load_dotenv
import yaml


class ExcelColumns(BaseModel):
    ofss_issue_no: str = Field(..., description="Column header for OFSS Issue No")
    external_log_no: str = Field(..., description="Column header for External Log No")
    subject: str = Field(..., description="Column header for Subject")
    description: str = Field(..., description="Column header for Issue Description")
    module: str = Field(..., description="Column header for Module")
    submodule: str = Field(..., description="Column header for Submodule")
    system_date: str = Field(..., description="Column header for System Date")


class ExcelConfig(BaseModel):
    path: str = Field(..., description="Full path to the Excel log file")
    password: str = Field(..., description="Excel workbook password")
    main_sheet: str = Field("Details", description="Sheet name for the main log entries")
    lov_sheet: str = Field("LOV", description="Sheet name containing LOV values")
    columns: ExcelColumns

    @validator("path")
    def expand_vars(cls, v: str) -> str:
        # Allow env var style usage in YAML if ever present
        return os.path.expandvars(v)


class OutlookConfig(BaseModel):
    pending_folder: str = Field(..., description="Inbox/Pending_Process")
    processed_folder: str = Field(..., description="Inbox/Processed")
    skipped_folder: str = Field(..., description="Inbox/Skipped")
    failed_folder: str = Field(..., description="Inbox/Failed")


class FiltersConfig(BaseModel):
    skip_senders: List[str] = Field(default_factory=list)
    skip_domains: List[str] = Field(default_factory=list)
    skip_subject_regex: List[str] = Field(default_factory=list)
    skip_body_regex: List[str] = Field(default_factory=list)
    min_body_chars: int = 50
    date_range_days: Optional[int] = None


class LLMConfig(BaseModel):
    provider: str = Field("oci", description="Provider identifier; using Oracle/OCI via app/main.py")
    app_config_ini: str = Field("app/config.ini", description="Path to app/config.ini")
    temperature: float = 0.1
    max_tokens: int = 80
    timeout_sec: int = 30
    prediction_threshold: float = 0.5


class SummarizationConfig(BaseModel):
    include_quoted_fragments: int = Field(0, description="Include latest N quoted fragments under the newest reply for summarization input")

class BackupsRetries(BaseModel):
    attempts: int = 5
    sleep_seconds: int = 3


class BackupsConfig(BaseModel):
    dir: str = Field(".\\log\\backup", description="Directory for daily backups")
    date_format: str = "%Y-%m-%d"
    retries: BackupsRetries = Field(default_factory=BackupsRetries)


class LoggingConfig(BaseModel):
    dir: str = Field("logs", description="Directory for log files")
    level: str = Field("INFO", description="Logging level")
    structured_json: bool = True
    rotate_when: str = Field("midnight", description="TimedRotatingWhen parameter")
    backup_count: int = 14


class RunConfig(BaseModel):
    dry_run: bool = False
    move_on_skip: bool = True
    fail_policy: str = Field("leave", description='"leave" or "move_failed"')
    on_duplicate: str = Field("update_selected", description='"update_selected" or "skip"')


class AppConfig(BaseModel):
    excel: ExcelConfig
    outlook: OutlookConfig
    filters: FiltersConfig
    llm: LLMConfig
    summarization: SummarizationConfig = Field(default_factory=SummarizationConfig)
    backups: BackupsConfig
    logging: LoggingConfig
    run: RunConfig


def _load_yaml(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def _load_env() -> None:
    # Load .env if present to populate environment variables (e.g., Oracle credentials, proxies)
    load_dotenv(override=False)


@lru_cache(maxsize=1)
def load_config(config_path: str = "config.yaml") -> AppConfig:
    """
    Load and validate the application configuration from YAML + .env.

    Returns a cached AppConfig instance for reuse across the application.
    """
    _load_env()
    data = _load_yaml(config_path)
    cfg = AppConfig(**data)
    return cfg


def resolve_path(path_str: str) -> str:
    """
    Normalize and return an absolute path for any given relative or absolute path.
    """
    expanded = os.path.expandvars(path_str)
    return os.path.abspath(expanded)


def ensure_directories(cfg: AppConfig) -> None:
    """
    Ensure key directories exist (logs, backups, diagnostics).
    """
    # Logging dir
    os.makedirs(resolve_path(cfg.logging.dir), exist_ok=True)
    # Backups dir
    os.makedirs(resolve_path(cfg.backups.dir), exist_ok=True)
    # Diagnostics
    diagnostics_errors = os.path.join("src", "diagnostics", "errors")
    diagnostics_summaries = os.path.join("src", "diagnostics", "summaries")
    os.makedirs(resolve_path(diagnostics_errors), exist_ok=True)
    os.makedirs(resolve_path(diagnostics_summaries), exist_ok=True)
