import io
import os
import shutil
import tempfile
from datetime import datetime

import pandas as pd
import streamlit as st

from src.config_loader import load_config, ensure_directories
from src.excel.io import read_sheets, append_row_via_com
from src.excel.schema import ColumnMapping
from src.pipeline.extract import extract_external_log_no
from src.pipeline.predict import predict_module_submodule, apply_threshold
from src.pipeline.summarize import summarize_text
from src.utils.text_clean import clean_body, extract_latest_with_n_quotes


st.set_page_config(page_title="Manual Test", layout="wide")
st.title("Manual Test")

with st.expander("Instructions", expanded=False):
    st.markdown(
        "- Paste a Subject and Body to simulate an incoming email.\n"
        "- Toggle summarization to force an LLM summary if the body is short.\n"
        "- The page shows the extracted External Log No, summary, and Module/Submodule predictions.\n"
        "- Use 'Dry-run write' to write the computed row into a TEMPORARY COPY of the Excel (original is untouched)."
    )

cfg = load_config("config.yaml")
ensure_directories(cfg)

# Load Excel sheets for LOV and schema
try:
    details_df, lov_df = read_sheets(cfg)
except Exception as e:
    st.error(f"Failed to read Excel sheets: {e}")
    st.stop()

mapping = ColumnMapping.from_config(cfg)

lov_modules = []
mod_col = cfg.excel.columns.module
if mod_col in lov_df.columns:
    lov_modules = (
        lov_df[mod_col]
        .dropna()
        .astype(str)
        .map(str.strip)
        .replace("", None)
        .dropna()
        .unique()
        .tolist()
    )

col_left, col_right = st.columns([2, 1])

with col_left:
    subject = st.text_input("Subject", value="", placeholder="Paste email subject")
    body = st.text_area("Body", value="", height=280, placeholder="Paste full email body (plain or HTML)")
    force_summarize = st.checkbox("Force LLM summarize (even if long)?", value=False)

with col_right:
    st.subheader("Config")
    st.write("Excel Path:", cfg.excel.path)
    st.write("Main Sheet:", cfg.excel.main_sheet)
    st.write("LOV Sheet:", cfg.excel.lov_sheet)
    st.write("Dry-run mode:", True)

# Clean body
cleaned = clean_body(None, body)  # user typically pastes plain text; cleaning is still useful

# Extract External Log No
ext_log_no, reason = extract_external_log_no(subject, cleaned)

st.markdown("### Extraction")
if ext_log_no:
    st.success(f"External Log No: {ext_log_no}")
else:
    st.warning(f"External Log No not found ({reason})")

# Summarize if short or forced
description_text = cleaned
if force_summarize or len(description_text.strip()) < max(0, int(cfg.filters.min_body_chars)):
    # Build summarization input as latest + N quoted fragments for context
    n = getattr(cfg.summarization, "include_quoted_fragments", 0)
    summary_input = extract_latest_with_n_quotes(None, body, n)
    with st.spinner("Summarizing with LLM..."):
        description_text = summarize_text(cfg, summary_input, logger=None)
    st.info(f"Used LLM summary (latest + {n} quoted fragments).")
else:
    st.info("Using cleaned body as description (meets length threshold).")

st.markdown("### Description")
st.text_area("Description used for prediction", value=description_text, height=150)

# Predict Module/Submodule via LLM
pred = None
if description_text.strip():
    with st.spinner("Predicting Module/Submodule..."):
        pred = predict_module_submodule(cfg, description=description_text, modules_lov=lov_modules, logger=None)
        pred = apply_threshold(cfg, pred)

st.markdown("### Prediction")
if pred:
    st.json({"module": pred.module, "submodule": pred.submodule, "confidence": pred.confidence})
else:
    st.warning("No prediction (description empty).")

# Compute OFSS Issue No next (preview)
def _compute_next(details_df: pd.DataFrame, col_name: str) -> int:
    ser = pd.to_numeric(details_df.get(col_name, pd.Series(dtype=object)), errors="coerce").dropna()
    if ser.empty:
        return 1
    return int(ser.max()) + 1

next_no_preview = _compute_next(details_df, mapping.ofss_issue_no)
st.markdown("### Row Preview")
row_preview = {
    mapping.ofss_issue_no: next_no_preview,
    mapping.external_log_no: ext_log_no or "",
    mapping.subject: subject or "",
    mapping.description: description_text or "",
    mapping.module: pred.module if pred else "",
    mapping.submodule: pred.submodule if pred else "",
    mapping.system_date: datetime.now().strftime("%Y-%m-%d"),
}
st.dataframe(pd.DataFrame([row_preview]))

st.markdown("### Dry-run Write to TEMP copy")
st.caption("Writes the row to a temporary copy of the Excel file (original is not changed).")

def _write_to_temp_copy():
    if not ext_log_no:
        st.error("Cannot write: External Log No not found.")
        return

    # Make a temp working copy of the protected Excel file
    temp_dir = tempfile.mkdtemp(prefix="issue_log_dryrun_")
    original = os.path.abspath(cfg.excel.path)
    temp_excel = os.path.join(temp_dir, os.path.basename(original))
    backup_dir = os.path.join(temp_dir, "backup")
    os.makedirs(backup_dir, exist_ok=True)

    try:
        shutil.copy2(original, temp_excel)
    except Exception as e:
        st.error(f"Failed to create temp copy: {e}")
        return

    # Prepare row data keyed by mapping attributes for our COM writer
    row_data = {
        "ofss_issue_no": str(next_no_preview),
        "external_log_no": ext_log_no,
        "subject": subject or "",
        "description": description_text or "",
        "module": pred.module if pred else "",
        "submodule": pred.submodule if pred else "",
        "system_date": datetime.now().strftime("%Y-%m-%d"),
    }

    # Build a temporary config-like structure to pass into append_row_via_com
    # We only need excel.path and excel.password and sheet names here
    class _ExcelShim:
        def __init__(self, path, password, main_sheet, columns, lov_sheet):
            self.path = path
            self.password = password
            self.main_sheet = main_sheet
            self.columns = columns
            self.lov_sheet = lov_sheet

    class _CfgShim:
        def __init__(self, excel):
            self.excel = excel

    temp_cfg = _CfgShim(_ExcelShim(temp_excel, cfg.excel.password, cfg.excel.main_sheet, cfg.excel.columns, cfg.excel.lov_sheet))

    with st.spinner("Writing to temp copy via COM..."):
        try:
            row_idx = append_row_via_com(temp_cfg, row_data, logger=None)
        except Exception as e:
            st.error(f"Write failed: {e}")
            return

    if row_idx:
        st.success(f"Wrote to temp copy at row {row_idx}.")
        st.write("Temp Excel path:", temp_excel)
    else:
        st.error("Write did not return a row index; check logs or COM permissions.")

if st.button("Dry-run write to TEMP copy"):
    _write_to_temp_copy()
