from __future__ import annotations

import json
import logging
import os
import sys
import time
import uuid
from dataclasses import dataclass, asdict
from datetime import datetime
from logging.handlers import TimedRotatingFileHandler
from typing import Any, Dict, Optional

from pythonjsonlogger import jsonlogger

from .config_loader import AppConfig, resolve_path


RUN_ID_KEY = "run_id"
ENTRY_ID_KEY = "entry_id"


class ContextFilter(logging.Filter):
    """
    Injects common contextual fields into every log record if present in extra.
    """

    def filter(self, record: logging.LogRecord) -> bool:
        # Ensure these fields exist to keep JSON schema consistent
        for key in (
            RUN_ID_KEY,
            ENTRY_ID_KEY,
            "sender",
            "subject",
            "external_log_no",
            "action",
            "outcome",
            "duration_ms",
        ):
            if not hasattr(record, key):
                setattr(record, key, None)
        return True


def _ensure_log_dir(path: str) -> None:
    os.makedirs(path, exist_ok=True)


def _build_json_formatter() -> logging.Formatter:
    # Timestamp in ISO format; include level and message
    fmt = jsonlogger.JsonFormatter(
        "%(asctime)s %(levelname)s %(name)s %(message)s "
        f"%({RUN_ID_KEY})s %({ENTRY_ID_KEY})s %(sender)s %(subject)s %(external_log_no)s "
        "%(action)s %(outcome)s %(duration_ms)s"
    )
    return fmt


def _build_plain_formatter() -> logging.Formatter:
    return logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s - %(message)s"
    )


def _to_logging_level(level_str: str) -> int:
    return getattr(logging, level_str.upper(), logging.INFO)


def _log_file_path(log_dir: str) -> str:
    return os.path.join(log_dir, "runner.log")


def setup_logger(cfg: AppConfig, run_id: Optional[str] = None) -> logging.Logger:
    """
    Configure root logger with TimedRotatingFileHandler and JSON/plain console handlers.
    """
    log_dir = resolve_path(cfg.logging.dir)
    _ensure_log_dir(log_dir)

    logger = logging.getLogger()  # root
    logger.setLevel(_to_logging_level(cfg.logging.level))

    # Avoid duplicate handlers when called multiple times
    if logger.handlers:
        return logger

    # File handler (daily rotation)
    file_handler = TimedRotatingFileHandler(
        _log_file_path(log_dir),
        when=cfg.logging.rotate_when,
        backupCount=cfg.logging.backup_count,
        encoding="utf-8",
        utc=False,
    )
    if cfg.logging.structured_json:
        file_handler.setFormatter(_build_json_formatter())
    else:
        file_handler.setFormatter(_build_plain_formatter())

    # Console handler (plain)
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(_build_plain_formatter())

    ctx_filter = ContextFilter()
    file_handler.addFilter(ctx_filter)
    console_handler.addFilter(ctx_filter)

    logger.addHandler(file_handler)
    logger.addHandler(console_handler)

    # Attach run_id to a child logger convenience
    _run_id = run_id or str(uuid.uuid4())
    logger = logging.getLogger("issue_pipeline")
    logger = logging.LoggerAdapter(logger, extra={RUN_ID_KEY: _run_id})

    logger.info("Logger initialized", extra={"action": "init", "outcome": "ok"})
    return logger


def log_event(
    logger: logging.LoggerAdapter,
    level: str,
    message: str,
    *,
    entry_id: Optional[str] = None,
    sender: Optional[str] = None,
    subject: Optional[str] = None,
    external_log_no: Optional[str] = None,
    action: Optional[str] = None,
    outcome: Optional[str] = None,
    duration_ms: Optional[int] = None,
    extra_fields: Optional[Dict[str, Any]] = None,
) -> None:
    """
    Convenience structured logging helper.
    """
    level = level.lower()
    extra = {
        ENTRY_ID_KEY: entry_id,
        "sender": sender,
        "subject": subject,
        "external_log_no": external_log_no,
        "action": action,
        "outcome": outcome,
        "duration_ms": duration_ms,
    }
    if extra_fields:
        extra.update(extra_fields)

    if level == "debug":
        logger.debug(message, extra=extra)
    elif level == "warning":
        logger.warning(message, extra=extra)
    elif level == "error":
        logger.error(message, extra=extra)
    elif level == "critical":
        logger.critical(message, extra=extra)
    else:
        logger.info(message, extra=extra)


@dataclass
class SummaryCounters:
    processed: int = 0
    updated: int = 0
    duplicates: int = 0
    skipped: int = 0
    failed: int = 0

    def to_dict(self) -> Dict[str, int]:
        return asdict(self)


def write_daily_summary(counters: SummaryCounters, output_dir: str) -> str:
    """
    Write daily summary JSON to diagnostics/summaries/YYYY-MM-DD.json.
    """
    os.makedirs(output_dir, exist_ok=True)
    today = datetime.now().strftime("%Y-%m-%d")
    path = os.path.join(output_dir, f"{today}.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(
            {
                "date": today,
                "counts": counters.to_dict(),
                "generated_at": datetime.now().isoformat(timespec="seconds"),
            },
            f,
            ensure_ascii=False,
            indent=2,
        )
    return path


class Duration:
    """
    Context manager to measure duration in ms for a block.
    """

    def __init__(self) -> None:
        self._start = 0.0
        self.ms = 0

    def __enter__(self) -> "Duration":
        self._start = time.perf_counter()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.ms = int((time.perf_counter() - self._start) * 1000)
