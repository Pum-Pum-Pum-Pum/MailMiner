import json
import os
from datetime import datetime

import streamlit as st

from src.config_loader import load_config, ensure_directories

st.set_page_config(page_title="Logs", layout="wide")
st.title("Logs (Tail and Filter)")

cfg = load_config("config.yaml")
ensure_directories(cfg)

log_dir = os.path.abspath(cfg.logging.dir)
log_file = os.path.join(log_dir, "runner.log")

st.write("Log directory:", log_dir)
st.write("Log file:", log_file)

filter_entry_id = st.text_input("Filter by EntryID (optional):", value="")
filter_subject = st.text_input("Filter by Subject contains (optional):", value="")
filter_action = st.text_input("Filter by Action (e.g., predict, write, excel_read) (optional):", value="")

max_lines = st.number_input("Max lines to show", min_value=50, max_value=10000, value=500, step=50)

def _tail_json_lines(path: str, limit: int):
    if not os.path.exists(path):
        return []
    # Read last ~N lines efficiently
    # For simplicity, read all then slice from end (files are small in dev, consider optimization later)
    try:
        with open(path, "r", encoding="utf-8") as f:
            lines = f.readlines()
    except Exception as e:
        st.error(f"Failed to read log file: {e}")
        return []
    lines = lines[-int(limit):]
    events = []
    for ln in lines:
        ln = ln.strip()
        if not ln:
            continue
        try:
            evt = json.loads(ln)
            events.append(evt)
        except Exception:
            # If not JSON (e.g., plain console format), wrap as message
            events.append({"message": ln})
    return events

events = _tail_json_lines(log_file, max_lines)

def _matches(evt: dict) -> bool:
    if filter_entry_id:
        if str(evt.get("entry_id", "")).strip() != filter_entry_id.strip():
            return False
    if filter_subject:
        subj = str(evt.get("subject", "")).lower()
        if filter_subject.lower() not in subj:
            return False
    if filter_action:
        if str(evt.get("action", "")).lower() != filter_action.lower():
            return False
    return True

filtered = [e for e in events if _matches(e)]

st.markdown("### Events")
st.caption("Newest are at the bottom (tail view).")
for e in filtered:
    st.json(e)
