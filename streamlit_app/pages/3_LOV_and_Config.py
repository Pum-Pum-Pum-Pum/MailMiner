import json
from dataclasses import asdict
from typing import Any

import pandas as pd
import streamlit as st

from src.config_loader import load_config, ensure_directories
from src.excel.io import read_sheets

st.set_page_config(page_title="LOV & Config", layout="wide")
st.title("LOV & Config")

cfg = load_config("config.yaml")
ensure_directories(cfg)

col1, col2 = st.columns([1, 2])

with col1:
    st.subheader("Configuration")
    # Convert pydantic model to dict for display
    cfg_dict = json.loads(cfg.model_dump_json(indent=2))
    st.json(cfg_dict)

with col2:
    st.subheader("LOV Modules (from Excel)")
    try:
        details_df, lov_df = read_sheets(cfg)
    except Exception as e:
        st.error(f"Failed to read Excel sheets: {e}")
        st.stop()

    mod_col = cfg.excel.columns.module
    if mod_col not in lov_df.columns:
        st.error(f"LOV sheet missing '{mod_col}' column.")
    else:
        modules = (
            lov_df[mod_col]
            .dropna()
            .astype(str)
            .map(str.strip)
            .replace("", None)
            .dropna()
            .unique()
            .tolist()
        )
        st.write(f"Count: {len(modules)}")
        st.dataframe(pd.DataFrame({"Module": modules}), use_container_width=True)

st.caption("Config is loaded from config.yaml. LOV values are read directly from the Excel file.")
