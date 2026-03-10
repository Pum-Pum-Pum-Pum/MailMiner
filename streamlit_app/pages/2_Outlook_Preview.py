from datetime import datetime

import pandas as pd
import streamlit as st

from src.config_loader import load_config, ensure_directories
from src.outlook.client import OutlookClient
from src.utils.text_clean import clean_body, extract_latest_with_n_quotes
from src.pipeline.extract import extract_external_log_no
from src.pipeline.summarize import summarize_text
from src.pipeline.predict import predict_module_submodule, apply_threshold
from src.excel.io import read_sheets
from src.excel.schema import ColumnMapping

st.set_page_config(page_title="Outlook Preview", layout="wide")
st.title("Outlook Preview (Dry-run Simulation)")

st.info(
    "This page lists the most recent items in the Pending_Process folder and lets you simulate the pipeline in dry-run. "
    "No emails will be moved and no Excel will be modified."
)

cfg = load_config("config.yaml")
ensure_directories(cfg)

col1, col2 = st.columns([2, 1])
with col2:
    max_items = st.number_input("Max items to list", min_value=1, max_value=100, value=20, step=1)

st.markdown("### Pending_Process Items")

items = []
try:
    client = OutlookClient()
    # Collect items in order oldest->newest; then keep last N
    for item in client.iter_items_sorted_oldest(cfg.outlook.pending_folder):
        items.append(item)
    if len(items) > max_items:
        items = items[-max_items:]
except Exception as e:
    st.error(f"Failed to access Outlook: {e}")
    st.stop()

if not items:
    st.warning("No items found in Pending_Process (or access failed).")
    st.stop()

# Show a small table
def _row(i, item):
    # Convert Received to a plain string to avoid Arrow tzinfo issues
    rec = getattr(item, "received_time", None)
    if rec is None:
        rec_str = ""
    else:
        try:
            # Prefer a readable timestamp; strip tz if present
            rec_str = rec.strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            rec_str = str(rec)
    return {
        "Index": i,
        "EntryID": item.entry_id,
        "Received": rec_str,
        "Sender": item.safe_sender,
        "Subject": item.safe_subject,
    }

table_df = pd.DataFrame([_row(i, it) for i, it in enumerate(items)])
st.dataframe(table_df, width="stretch")

st.markdown("### Simulate one item (dry-run)")
idx = st.number_input("Pick Index", min_value=0, max_value=len(items) - 1, value=len(items) - 1, step=1)
item = items[idx]

st.write("Selected EntryID:", item.entry_id)
st.write("Sender:", item.safe_sender)
st.write("Received:", getattr(item, "received_time", ""))
st.write("Subject:", item.safe_subject)

# Load Excel once for LOV + dedup check
try:
    details_df, lov_df = read_sheets(cfg)
except Exception as e:
    st.error(f"Excel read failed: {e}")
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

st.markdown("#### Cleaned body (latest + last N replies)")
n = getattr(cfg.summarization, "include_quoted_fragments", 0)
cleaned_body = extract_latest_with_n_quotes(item.text_html, item.text_body, n)
st.text_area(f"Cleaned body (latest + last {n} replies)", value=cleaned_body, height=220)

st.markdown("#### External Log No Extraction")
ext_log_no, reason = extract_external_log_no(item.safe_subject, cleaned_body)
if ext_log_no:
    st.success(f"External Log No: {ext_log_no}")
else:
    st.warning(f"Not found ({reason})")

st.markdown("#### Description (Summary if short)")
description_text = cleaned_body
if len(description_text.strip()) < max(0, int(cfg.filters.min_body_chars)):
    with st.spinner("Summarizing with LLM..."):
        # Use the combined multi-fragment body for summarization
        description_text = summarize_text(cfg, cleaned_body, logger=None)
    st.info(f"Used LLM summary (latest + last {n} replies).")
else:
    st.info("Using cleaned body as description.")
st.text_area("Description used", value=description_text, height=150)

st.markdown("#### Predict Module/Submodule (LLM)")
pred = None
if description_text.strip():
    with st.spinner("Predicting..."):
        pred = predict_module_submodule(cfg, description=description_text, modules_lov=lov_modules, logger=None)
        pred = apply_threshold(cfg, pred)
if pred:
    st.json({"module": pred.module, "submodule": pred.submodule, "confidence": pred.confidence})
else:
    st.warning("No prediction (empty description).")

st.markdown("#### Dedup Check (Preview Only)")
exists = False
if ext_log_no and mapping.external_log_no in details_df.columns:
    exists = details_df[mapping.external_log_no].astype(str).str.strip().eq(str(ext_log_no).strip()).any()
if exists:
    st.info("This External Log No already exists in Excel (duplicate). Policy may update selected fields or skip.")
else:
    st.success("Not a duplicate. Would append a new row if run in real mode.")

st.caption("Note: This page never writes to Excel and never moves emails. Use process_emails.py for real runs.")
