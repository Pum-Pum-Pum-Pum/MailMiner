from __future__ import annotations

import io
import os
import shutil
import time
from contextlib import contextmanager
from datetime import datetime
from typing import Dict, Optional, Tuple
import tempfile

import msoffcrypto
import pandas as pd
import pythoncom  # type: ignore
import win32com.client  # type: ignore

from ..config_loader import AppConfig, resolve_path
from ..logging_setup import log_event
from .schema import ColumnMapping, validate_headers_present


def _decrypt_excel_to_bytes(excel_path: str, password: str) -> bytes:
    """
    Decrypt a password-protected Excel file to bytes using msoffcrypto.
    """
    with open(excel_path, "rb") as f:
        office_file = msoffcrypto.OfficeFile(f)
        office_file.load_key(password=password)
        output = io.BytesIO()
        office_file.decrypt(output)
        return output.getvalue()


def read_sheets(cfg: AppConfig) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Read the Details and LOV sheets into DataFrames using in-memory decrypted bytes.
    Returns (details_df, lov_df).
    """
    excel_path = resolve_path(cfg.excel.path)
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Excel not found at: {excel_path}")

    decrypted = _decrypt_excel_to_bytes(excel_path, cfg.excel.password)
    bio = io.BytesIO(decrypted)
    details = pd.read_excel(bio, sheet_name=cfg.excel.main_sheet)
    bio.seek(0)
    lov = pd.read_excel(bio, sheet_name=cfg.excel.lov_sheet)

    # Basic header validation for Details sheet
    mapping = ColumnMapping.from_config(cfg)
    err = validate_headers_present(list(details.columns), mapping)
    if err:
        raise ValueError(err)

    return details, lov


def _today_string(format_str: str) -> str:
    return datetime.now().strftime(format_str)


def _existing_backup_path_for_today(backup_dir: str, base_name: str, date_fmt: str) -> Optional[str]:
    """
    Return the expected backup path for today if exists, else None.
    Use hyphenated date based on date_fmt, but accept legacy underscore files as already present.
    """
    today = _today_string(date_fmt)
    dest_name = f"{base_name}_{today}.xlsx"
    dest_path = os.path.join(backup_dir, dest_name)
    if os.path.exists(dest_path):
        return dest_path
    # Legacy underscore formats already on disk are okay to keep
    return None


def backup_if_needed(cfg: AppConfig, logger) -> Optional[str]:
    """
    Before the first write of the day, copy the live Excel to backups dir if today's copy not present.
    Retries on file locks. Returns backup path if created (or already exists), else None on failure.
    """
    src = resolve_path(cfg.excel.path)
    backup_dir = resolve_path(cfg.backups.dir)
    os.makedirs(backup_dir, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(src))[0]

    existing = _existing_backup_path_for_today(backup_dir, base_name, cfg.backups.date_format)
    if existing:
        return existing

    attempts = max(1, cfg.backups.retries.attempts)
    sleep_s = max(0, cfg.backups.retries.sleep_seconds)
    today = _today_string(cfg.backups.date_format)
    dest = os.path.join(backup_dir, f"{base_name}_{today}.xlsx")

    for i in range(1, attempts + 1):
        try:
            shutil.copy2(src, dest)
            log_event(logger, "info", f"Daily backup created at {dest}", action="backup", outcome="ok")
            return dest
        except Exception as e:
            log_event(
                logger,
                "warning",
                f"Backup attempt {i}/{attempts} failed: {e}",
                action="backup",
                outcome="retry",
            )
            if i < attempts:
                time.sleep(sleep_s)

    log_event(logger, "error", "Backup failed after retries; skipping write for this email", action="backup", outcome="failed")
    return None


@contextmanager
def _excel_app():
    """
    Context manager to create and quit an Excel.Application COM instance.
    """
    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("Excel.Application")
    # Harden Excel automation: hide UI, disable alerts & macros
    app.Visible = False
    app.DisplayAlerts = False
    try:
        # 3 = msoAutomationSecurityForceDisable (avoid macro/security prompts)
        try:
            app.AutomationSecurity = 3
        except Exception:
            pass
        yield app
    finally:
        try:
            app.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


@contextmanager
def _open_workbook_unprotected(app, path: str):
    """
    Open a workbook WITHOUT password (for decrypted temp copies) and ensure proper close.
    """
    wb = None
    try:
        wb = app.Workbooks.Open(
            Filename=path,
            UpdateLinks=False,
            ReadOnly=False,
            IgnoreReadOnlyRecommended=True,
            AddToMru=False,
            Local=True,
        )
        yield wb
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=True)
            except Exception:
                pass


@contextmanager
def _open_workbook(app, path: str, password: str):
    """
    Open a workbook with password via COM and ensure proper close.
    Strategy:
      1) If the workbook is already open in the same Excel instance, close it (no SaveChanges)
         to avoid UI prompts and read-only locks.
      2) Try to open with Password and blank WriteResPassword first.
      3) If that fails, try again with only Password (omit WriteResPassword entirely).
    """
    # Harden Excel prompts further
    try:
        app.AskToUpdateLinks = False
    except Exception:
        pass

    # 1) Close existing open instance of the same workbook (if any)
    try:
        cnt = int(app.Workbooks.Count)
    except Exception:
        cnt = 0
    to_close = []
    for i in range(1, cnt + 1):
        try:
            wb2 = app.Workbooks.Item(i)
            full = str(getattr(wb2, "FullName", "") or "")
            if full and full.lower() == path.lower():
                to_close.append(wb2)
        except Exception:
            continue
    for w in to_close:
        try:
            w.Close(SaveChanges=False)
        except Exception:
            pass

    wb = None
    try:
        # 2) Attempt open with blank write-reservation password
        try:
            wb = app.Workbooks.Open(
                Filename=path,
                UpdateLinks=False,
                ReadOnly=False,
                Password=password,
                WriteResPassword="",  # try blank modify password first
                IgnoreReadOnlyRecommended=True,
                AddToMru=False,
                Local=True,
            )
        except Exception:
            # 3) Fallback: open with only Password (omit WriteResPassword)
            wb = app.Workbooks.Open(
                Filename=path,
                UpdateLinks=False,
                ReadOnly=False,
                Password=password,
                IgnoreReadOnlyRecommended=True,
                AddToMru=False,
                Local=True,
            )
        yield wb
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=True)
            except Exception:
                pass


def _find_header_row_and_map(ws, headers_required) -> Tuple[int, Dict[str, int]]:
    """
    Locate the header row by scanning first 50 rows for matching required headers.
    Returns (header_row_index, header_to_col_index).
    """
    # Scan first 50 rows and first 100 columns to find a header row that contains all required headers
    for row in range(1, 51):
        row_values = [str(ws.Cells(row, col).Value).strip() if ws.Cells(row, col).Value is not None else "" for col in range(1, 101)]
        # Build map
        header_map = {}
        for idx, v in enumerate(row_values, start=1):
            if v:
                header_map[v] = idx
        if all(h in header_map for h in headers_required):
            return row, header_map
    raise RuntimeError("Could not locate header row with required columns")


def compute_next_ofss_issue_no(details_df: pd.DataFrame, mapping: ColumnMapping) -> int:
    """
    Compute next OFSS Issue No as max(existing numeric) + 1, or 1 if none.
    """
    col = mapping.ofss_issue_no
    if col not in details_df.columns:
        return 1
    ser = pd.to_numeric(details_df[col], errors="coerce").dropna()
    if ser.empty:
        return 1
    return int(ser.max()) + 1


def has_external_log_no(details_df: pd.DataFrame, mapping: ColumnMapping, value: str) -> bool:
    """
    Check if an External Log No exists in the Details DataFrame.
    """
    col = mapping.external_log_no
    if col not in details_df.columns:
        return False
    return details_df[col].astype(str).str.strip().eq(str(value).strip()).any()


def _find_row_by_external_log_no(ws, header_row: int, col_idx: int, target_value: str) -> Optional[int]:
    """
    Find the row index where the External Log No matches target_value. Returns row index or None.
    Searches down until an empty OFSS Issue cell is encountered for far bound.
    """
    # Determine last used row quickly
    last_row = ws.UsedRange.Rows.Count + ws.UsedRange.Row - 1
    for row in range(header_row + 1, last_row + 1):
        v = ws.Cells(row, col_idx).Value
        if v is None or str(v).strip() == "":
            # continue scanning; sheets may have blanks, so don't early break
            pass
        if str(v).strip() == str(target_value).strip():
            return row
    return None


def append_row_via_com(cfg: AppConfig, row_data: Dict[str, str], logger) -> Optional[int]:
    """
    Append a new row to the Details sheet.
    Strategy to avoid password prompts:
      - Decrypt the protected workbook to a temp unprotected copy
      - Open the temp copy via COM (no password), write changes
      - SaveAs back to the protected original path with the configured password
    Returns the row index appended (in the temp copy), or None on failure.
    """
    protected_path = resolve_path(cfg.excel.path)
    # Decrypt to temp
    try:
        decrypted_bytes = _decrypt_excel_to_bytes(protected_path, cfg.excel.password)
    except Exception as e:
        log_event(logger, "error", f"Decryption failed: {e}", action="excel_decrypt", outcome="failed")
        return None

    temp_dir = tempfile.mkdtemp(prefix="excel_write_")
    temp_path = os.path.join(temp_dir, "work.xlsx")
    with open(temp_path, "wb") as f:
        f.write(decrypted_bytes)

    with _excel_app() as app:
        with _open_workbook_unprotected(app, temp_path) as wb:
            ws = wb.Worksheets(cfg.excel.main_sheet)
            mapping = ColumnMapping.from_config(cfg)
            header_row, header_map = _find_header_row_and_map(ws, [
                mapping.ofss_issue_no, mapping.external_log_no, mapping.subject,
                mapping.description, mapping.module, mapping.submodule, mapping.system_date
            ])
            last_row = ws.UsedRange.Rows.Count + ws.UsedRange.Row - 1
            target_row = max(last_row + 1, header_row + 1)

            for key, value in row_data.items():
                excel_col_name = getattr(mapping, key)
                col_index = header_map[excel_col_name]
                ws.Cells(target_row, col_index).Value = value

            # SaveAs back to protected original path (overwriting)
            try:
                # Close any open instance of the protected workbook in this session to avoid SaveAs prompt
                try:
                    cnt = int(app.Workbooks.Count)
                except Exception:
                    cnt = 0
                for i in range(1, cnt + 1):
                    try:
                        wb2 = app.Workbooks.Item(i)
                        full = str(getattr(wb2, "FullName", "") or "")
                        if full and full.lower() == protected_path.lower():
                            wb2.Close(SaveChanges=False)
                    except Exception:
                        continue

                wb.SaveAs(
                    Filename=protected_path,
                    FileFormat=51,  # xlOpenXMLWorkbook
                    Password=cfg.excel.password,
                    WriteResPassword="",  # do not set write-reservation password
                    CreateBackup=False,
                    Local=True,
                )
            except Exception as e:
                log_event(logger, "error", f"SaveAs (protected) failed: {e}", action="excel_saveas", outcome="failed")
                return None

            return int(target_row)
    return None


def update_row_via_com(cfg: AppConfig, external_log_no: str, updates: Dict[str, str], logger) -> bool:
    """
    Update an existing row (by External Log No) with selected fields. Never change OFSS Issue No.
    Uses the decrypt->edit temp copy->SaveAs protected strategy to avoid password prompts.
    """
    protected_path = resolve_path(cfg.excel.path)
    try:
        decrypted_bytes = _decrypt_excel_to_bytes(protected_path, cfg.excel.password)
    except Exception as e:
        log_event(logger, "error", f"Decryption failed: {e}", action="excel_decrypt", outcome="failed")
        return False

    temp_dir = tempfile.mkdtemp(prefix="excel_write_")
    temp_path = os.path.join(temp_dir, "work.xlsx")
    with open(temp_path, "wb") as f:
        f.write(decrypted_bytes)

    with _excel_app() as app:
        with _open_workbook_unprotected(app, temp_path) as wb:
            ws = wb.Worksheets(cfg.excel.main_sheet)
            mapping = ColumnMapping.from_config(cfg)
            header_row, header_map = _find_header_row_and_map(ws, [
                mapping.ofss_issue_no, mapping.external_log_no, mapping.subject,
                mapping.description, mapping.module, mapping.submodule, mapping.system_date
            ])
            row_idx = _find_row_by_external_log_no(ws, header_row, header_map[mapping.external_log_no], external_log_no)
            if row_idx is None:
                return False

            for key, value in updates.items():
                if key == "ofss_issue_no":
                    continue
                excel_col_name = getattr(mapping, key)
                col_index = header_map[excel_col_name]
                ws.Cells(row_idx, col_index).Value = value

            try:
                # Ensure protected workbook not open in this session
                try:
                    cnt = int(app.Workbooks.Count)
                except Exception:
                    cnt = 0
                for i in range(1, cnt + 1):
                    try:
                        wb2 = app.Workbooks.Item(i)
                        full = str(getattr(wb2, "FullName", "") or "")
                        if full and full.lower() == protected_path.lower():
                            wb2.Close(SaveChanges=False)
                    except Exception:
                        continue

                wb.SaveAs(
                    Filename=protected_path,
                    FileFormat=51,
                    Password=cfg.excel.password,
                    WriteResPassword="",  # do not set write-reservation password
                    CreateBackup=False,
                    Local=True,
                )
            except Exception as e:
                log_event(logger, "error", f"SaveAs (protected) failed: {e}", action="excel_saveas", outcome="failed")
                return False

            return True
    return False


# Excel COM constants
XL_SHIFT_DOWN = -4121
XL_PASTE_FORMATS = -4122
XL_PASTE_FORMULAS = -4123
XL_PASTE_VALUES = -4163
XL_PASTE_VALIDATION = 6


def _cell_has_formula(cell) -> bool:
    try:
        # Prefer explicit HasFormula when available
        if hasattr(cell, "HasFormula"):
            return bool(getattr(cell, "HasFormula", False))
        f = getattr(cell, "Formula", None)
        return bool(f) and str(f).startswith("=")
    except Exception:
        try:
            f = getattr(cell, "Formula", None)
            return bool(f) and str(f).startswith("=")
        except Exception:
            return False


def _apply_row_defaults(
    header_map: Dict[str, int],
    row_dict_by_header: Dict[str, str],
    *,
    today_date,
    is_table: bool,
    get_prev_cell=None,
    get_cell_address=None,
) -> Dict[str, str]:
    """
    Fill defaults into row_dict_by_header (keyed by header text) without overwriting formula columns.
    - Only sets when value is missing/blank
    - Assigned To OFSS is written as a true Excel date (Python datetime/date)
    - Plan Fix Date is set as a formula dict: {"__formula__": "=..."} so caller can set .Formula
    - header_map: header text -> 1-based column index in the sheet/table
    - is_table: True when appending into a ListObject (structured refs available)
    - get_prev_cell(col_idx) -> prev row COM cell (fallback path formula detection)
    - get_cell_address(col_idx) -> address (like M2929 or $M$2929) for the new row cell (fallback path)
    """
    def wants_default(val) -> bool:
        return val is None or str(val).strip() == ""

    def skip_if_formula(col_idx: int) -> bool:
        # In table path, the writer will already avoid overwriting formula columns.
        if is_table:
            return False
        if get_prev_cell is None:
            return False
        try:
            cell = get_prev_cell(col_idx)
            return bool(cell) and _cell_has_formula(cell)
        except Exception:
            return False

    # Static defaults
    static_defaults = {
        "MOS Ref No": "NA",
        "Cycle": "Production",
        "Function ID": "NA",
        "Severity": 3,
        "Issue Status": "Open",
        "OFSS Status": "Pending Fix",
        "Baseline Date": "NA",
        "Remarks / Internal Analylsis": "",
        "Issue Category": "",
        "Assigned To": "",
        "Fix/ Reject/ ReAssign Date": "",        
    }

    # Apply static defaults
    for header_text, default_value in static_defaults.items():
        if header_text in header_map:
            col_idx = header_map[header_text]
            if wants_default(row_dict_by_header.get(header_text)) and not skip_if_formula(col_idx):
                row_dict_by_header[header_text] = default_value

    # Assigned To OFSS (true date)
    h_assigned = "Assigned To OFSS"
    if h_assigned in header_map:
        col_idx = header_map[h_assigned]
        if wants_default(row_dict_by_header.get(h_assigned)) and not skip_if_formula(col_idx):
            row_dict_by_header[h_assigned] = today_date

    # Plan Fix Date = WORKDAY(Assigned To OFSS,5)
    h_plan_fix = "Plan Fix Date"
    if h_plan_fix in header_map:
        col_idx = header_map[h_plan_fix]
        if wants_default(row_dict_by_header.get(h_plan_fix)) and not skip_if_formula(col_idx):
            if is_table:
                # Structured reference for table column
                row_dict_by_header[h_plan_fix] = {"__formula__": "=WORKDAY([@[Assigned To OFSS]],5)"}
            else:
                # Fallback: Use A1 reference to the new row cell in Assigned To OFSS column
                if get_cell_address is not None and h_assigned in header_map:
                    addr = get_cell_address(header_map[h_assigned])
                    if addr:
                        row_dict_by_header[h_plan_fix] = {"__formula__": f"=WORKDAY({addr},5)"}

    return row_dict_by_header


def _has_table_with_headers(ws, headers_required) -> Tuple[bool, Optional[object], Dict[str, int]]:
    """
    Detect a ListObject (Excel Table) whose header row contains all headers_required.
    Returns (found, list_object, header_map_in_table) where header_map_in_table maps header text -> 1-based column index in the table.
    """
    try:
        los = ws.ListObjects
    except Exception:
        return False, None, {}

    try:
        count = int(los.Count)
    except Exception:
        count = 0

    for i in range(1, count + 1):
        try:
            lo = los.Item(i)
            # HeaderRowRange.Value returns a 2D tuple (1 row x N columns)
            values = getattr(lo, "HeaderRowRange", None)
            if values is None:
                continue
            vals = values.Value
            if not isinstance(vals, tuple) or not vals:
                continue
            first_row = vals[0]
            headers = []
            if isinstance(first_row, tuple):
                headers = [str(v).strip() if v is not None else "" for v in first_row]
            else:
                headers = [str(first_row).strip()]

            header_map = {}
            for idx, h in enumerate(headers, start=1):
                if h:
                    header_map[h] = idx
            if all(h in header_map for h in headers_required):
                return True, lo, header_map
        except Exception:
            continue
    return False, None, {}


def _append_via_table(ws, list_obj, table_header_map: Dict[str, int], row_data: Dict[str, str]) -> int:
    """
    Append a row to the given ListObject (Excel Table) and write only non-formula columns.
    Returns the absolute worksheet row index of the appended row.
    """
    # Add the new table row at the bottom
    lr = list_obj.ListRows.Add()
    data = list_obj.DataBodyRange
    new_row_count = int(data.Rows.Count)
    new_row = data.Rows(new_row_count)

    # Detect formulas from the previous table row if it exists
    prev_row_idx = new_row_count - 1

    def is_formula_col(col_idx: int) -> bool:
        if prev_row_idx >= 1:
            try:
                prev_cell = data.Rows(prev_row_idx).Cells(1, col_idx)
                return _cell_has_formula(prev_cell)
            except Exception:
                return False
        return False

    # Write only non-formula columns present in row_data (keys are header names)
    for header_name, value in (row_data or {}).items():
        try:
            if header_name not in table_header_map:
                continue
            col_idx = table_header_map[header_name]
            # Support forced value payloads first: {"__force_value__": value}
            if isinstance(value, dict) and "__force_value__" in value:
                try:
                    new_row.Cells(1, col_idx).Value = value["__force_value__"]
                except Exception:
                    pass
                continue
            # Skip writing over formula columns unless forced
            if is_formula_col(col_idx):
                continue
            # Support formula payloads: {"__formula__": "=..."}
            if isinstance(value, dict) and "__formula__" in value:
                try:
                    new_row.Cells(1, col_idx).Formula = value["__formula__"]
                except Exception:
                    pass
                continue
            new_row.Cells(1, col_idx).Value = value
        except Exception:
            continue

    # Format Assigned To OFSS and Plan Fix Date as "DD-MMM-YYYY"
    try:
        for hdr in ["Assigned To OFSS", "Plan Fix Date"]:
            if hdr in table_header_map:
                list_obj.ListColumns(hdr).DataBodyRange.NumberFormat = "DD-MMM-YYYY"
    except Exception:
        pass

    # Return absolute sheet row
    try:
        return int(new_row.Row)
    except Exception:
        # Fallback: approximate using DataBodyRange top row + offset
        try:
            return int(data.Row) + (new_row_count - 1)
        except Exception:
            return 0


def _append_via_insert_copy(ws, header_row: int, header_map: Dict[str, int], last_data_row: int, row_data: Dict[str, str]) -> int:
    """
    Insert a new row after last_data_row and copy formats/validation/formulas from the previous row,
    then write values only to non-formula columns. Returns the absolute worksheet row index appended.
    """
    app = ws.Application
    target_row = max(last_data_row + 1, header_row + 1)
    prev_row = target_row - 1

    # Insert the new row
    try:
        ws.Rows(target_row).Insert(Shift=XL_SHIFT_DOWN)
    except Exception:
        # If insert fails, fallback to writing into the target_row directly
        pass

    # Copy from previous row if exists
    if prev_row >= header_row + 1:
        try:
            ws.Rows(prev_row).Copy()
            ws.Rows(target_row).PasteSpecial(Paste=XL_PASTE_FORMATS)
            ws.Rows(target_row).PasteSpecial(Paste=XL_PASTE_VALIDATION)
            ws.Rows(target_row).PasteSpecial(Paste=XL_PASTE_FORMULAS)
        except Exception:
            # best-effort; continue
            pass
        finally:
            try:
                app.CutCopyMode = False
            except Exception:
                pass

    # Write values to non-formula columns
    for header_name, value in (row_data or {}).items():
        try:
            if header_name not in header_map:
                continue
            col_idx = header_map[header_name]
            # Support forced value payloads first: {"__force_value__": value}
            if isinstance(value, dict) and "__force_value__" in value:
                try:
                    ws.Cells(target_row, col_idx).Value = value["__force_value__"]
                except Exception:
                    pass
                continue
            # Determine if previous row had formula in this column; if so, skip (unless forced above)
            try:
                prev_cell = ws.Cells(prev_row, col_idx) if prev_row >= header_row + 1 else None
                if prev_cell is not None and _cell_has_formula(prev_cell):
                    continue
            except Exception:
                pass
            # Support formula payloads: {"__formula__": "=..."}
            if isinstance(value, dict) and "__formula__" in value:
                try:
                    ws.Cells(target_row, col_idx).Formula = value["__formula__"]
                except Exception:
                    pass
                continue
            ws.Cells(target_row, col_idx).Value = value
        except Exception:
            continue

    # Set date number format for "Assigned To OFSS" and "Plan Fix Date" in the new row (plain worksheet)
    try:
        for hdr in ["Assigned To OFSS", "Plan Fix Date"]:
            if hdr in header_map:
                col_idx = header_map[hdr]
                ws.Cells(target_row, col_idx).NumberFormat = "DD-MMM-YYYY"
    except Exception:
        pass

    return target_row


def batch_apply_via_com(cfg: AppConfig, appends: list, updates: list, start_ofss_no: int, logger) -> Dict[str, object]:
    """
    Apply all queued updates and appends in a single COM session:
      - Decrypt protected workbook -> open temp unprotected copy
      - Apply updates (by External Log No)
      - Apply appends, assigning OFSS Issue Nos starting from start_ofss_no
      - SaveAs back to the protected original path with password (no UI)

    Params:
      appends: list of dicts: { "entry_id": str, "row_data": {external_log_no, subject, description, module, submodule, system_date} }
      updates: list of dicts: { "entry_id": str, "external_log_no": str, "updates": {subject, description, module, submodule} }
    Returns:
      {
        "appended": int,
        "updated": int,
        "appended_success_eids": list[str],
        "appended_failed_eids": list[str],
        "updated_success_eids": list[str],
        "updated_failed_eids": list[str],
      }
    """
    protected_path = resolve_path(cfg.excel.path)
    try:
        decrypted_bytes = _decrypt_excel_to_bytes(protected_path, cfg.excel.password)
    except Exception as e:
        log_event(logger, "error", f"Decryption failed: {e}", action="excel_decrypt", outcome="failed")
        return {"appended": 0, "updated": 0}

    temp_dir = tempfile.mkdtemp(prefix="excel_batch_")
    temp_path = os.path.join(temp_dir, "work.xlsx")
    with open(temp_path, "wb") as f:
        f.write(decrypted_bytes)

    appended = 0
    updated = 0
    appended_success_eids: list[str] = []
    appended_failed_eids: list[str] = []
    updated_success_eids: list[str] = []
    updated_failed_eids: list[str] = []

    with _excel_app() as app:
        with _open_workbook_unprotected(app, temp_path) as wb:
            ws = wb.Worksheets(cfg.excel.main_sheet)
            mapping = ColumnMapping.from_config(cfg)
            # Build header map once
            header_row, header_map = _find_header_row_and_map(ws, [
                mapping.ofss_issue_no, mapping.external_log_no, mapping.subject,
                mapping.description, mapping.module, mapping.submodule, mapping.system_date
            ])

            # 1) Updates
            for item in updates or []:
                try:
                    entry_id_for_update = str(item.get("entry_id", "") or "").strip()
                    ext_no = str(item.get("external_log_no", "")).strip()
                    if not ext_no:
                        if entry_id_for_update:
                            updated_failed_eids.append(entry_id_for_update)
                        continue
                    row_idx = _find_row_by_external_log_no(ws, header_row, header_map[mapping.external_log_no], ext_no)
                    if row_idx is None:
                        if entry_id_for_update:
                            updated_failed_eids.append(entry_id_for_update)
                        continue
                    upd = item.get("updates", {}) or {}

                    for key, value in upd.items():
                        if key == "ofss_issue_no":
                            continue
                        excel_col_name = getattr(mapping, key)
                        if excel_col_name not in header_map:
                            continue
                        col_index = header_map[excel_col_name]
                        # Never overwrite formula columns
                        try:
                            cell = ws.Cells(row_idx, col_index)
                            if _cell_has_formula(cell):
                                continue
                        except Exception:
                            pass
                        ws.Cells(row_idx, col_index).Value = value
                    updated += 1
                    if entry_id_for_update:
                        updated_success_eids.append(entry_id_for_update)
                except Exception:
                    # continue processing the rest
                    try:
                        if entry_id_for_update:
                            updated_failed_eids.append(entry_id_for_update)
                    except Exception:
                        pass
                    continue

            # Determine next row + assign OFSS numbers for appends
            current_ofss = int(max(1, int(start_ofss_no)))
            # Fast last row detection for non-table fallback
            last_row = ws.UsedRange.Rows.Count + ws.UsedRange.Row - 1

            # Detect a matching table (ListObject) once
            required_headers = [
                mapping.ofss_issue_no,
                mapping.external_log_no,
                mapping.subject,
                mapping.description,
                mapping.module,
                mapping.submodule,
                mapping.system_date,
            ]
            has_table, list_obj, table_header_map = _has_table_with_headers(ws, required_headers)

            # 2) Appends
            for item in appends or []:
                try:
                    entry_id_for_append = str(item.get("entry_id", "") or "").strip()
                    rd = item.get("row_data", {}) or {}
                    # Assign OFSS Issue No before writing
                    rd["ofss_issue_no"] = str(current_ofss)
                    current_ofss += 1

                    if has_table and list_obj is not None and table_header_map:
                        # Build payload keyed by header names, then apply defaults
                        payload = {
                            mapping.ofss_issue_no: rd.get("ofss_issue_no", ""),
                            mapping.external_log_no: rd.get("external_log_no", ""),
                            mapping.description: rd.get("description", ""),
                            # Force writing Module/Submodule even if previous row had formula in those columns
                            mapping.module: {"__force_value__": rd.get("module", "")},
                            mapping.submodule: {"__force_value__": rd.get("submodule", "")},
                        }
                        payload = _apply_row_defaults(
                            table_header_map,
                            payload,
                            today_date=datetime.now(),
                            is_table=True,
                            get_prev_cell=None,
                            get_cell_address=None,
                        )
                        _ = _append_via_table(ws, list_obj, table_header_map, payload)
                    else:
                        # Fallback: insert row and copy previous formats/validation/formulas
                        target_row = max(last_row + 1, header_row + 1)
                        prev_row = last_row

                        def _getter(col_idx: int):
                            try:
                                return ws.Cells(prev_row, col_idx) if prev_row >= header_row + 1 else None
                            except Exception:
                                return None

                        def _addr(col_idx: int):
                            try:
                                return ws.Cells(target_row, col_idx).Address(False, False)
                            except Exception:
                                return None

                        payload = {
                            mapping.ofss_issue_no: rd.get("ofss_issue_no", ""),
                            mapping.external_log_no: rd.get("external_log_no", ""),
                            mapping.description: rd.get("description", ""),
                            # Force writing Module/Submodule even if previous row had formula in those columns
                            mapping.module: {"__force_value__": rd.get("module", "")},
                            mapping.submodule: {"__force_value__": rd.get("submodule", "")},
                        }
                        payload = _apply_row_defaults(
                            header_map,
                            payload,
                            today_date=datetime.now(),
                            is_table=False,
                            get_prev_cell=_getter,
                            get_cell_address=_addr,
                        )
                        abs_row = _append_via_insert_copy(ws, header_row, header_map, last_row, payload)
                        # Update last_row tracker
                        try:
                            last_row = max(last_row, abs_row)
                        except Exception:
                            pass

                    appended += 1
                    if entry_id_for_append:
                        appended_success_eids.append(entry_id_for_append)
                except Exception:
                    try:
                        if entry_id_for_append:
                            appended_failed_eids.append(entry_id_for_append)
                    except Exception:
                        pass
                    continue

            # SaveAs back to protected original path (overwriting)
            try:
                # Ensure protected workbook not open in this session
                try:
                    cnt = int(app.Workbooks.Count)
                except Exception:
                    cnt = 0
                for i in range(1, cnt + 1):
                    try:
                        wb2 = app.Workbooks.Item(i)
                        full = str(getattr(wb2, "FullName", "") or "")
                        if full and full.lower() == protected_path.lower():
                            wb2.Close(SaveChanges=False)
                    except Exception:
                        continue

                wb.SaveAs(
                    Filename=protected_path,
                    FileFormat=51,  # xlOpenXMLWorkbook
                    Password=cfg.excel.password,
                    WriteResPassword="",  # do not set write-reservation password
                    CreateBackup=False,
                    Local=True,
                )
            except Exception as e:
                log_event(logger, "error", f"SaveAs (protected) failed: {e}", action="excel_saveas", outcome="failed")
                return {
                    "appended": appended,
                    "updated": updated,
                    "appended_success_eids": appended_success_eids,
                    "appended_failed_eids": appended_failed_eids,
                    "updated_success_eids": updated_success_eids,
                    "updated_failed_eids": updated_failed_eids,
                }

    return {
        "appended": appended,
        "updated": updated,
        "appended_success_eids": appended_success_eids,
        "appended_failed_eids": appended_failed_eids,
        "updated_success_eids": updated_success_eids,
        "updated_failed_eids": updated_failed_eids,
    }
