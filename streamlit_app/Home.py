import streamlit as st

st.set_page_config(page_title="Issue Log Pipeline Tester", layout="wide")

st.title("Issue Log Pipeline – Tester UI")
st.markdown(
    "- Manual Test: Try extraction, summarization (OCI LLM), and classification without touching Outlook.\n"
    "- Outlook Preview: List emails in Pending_Process and simulate the pipeline in dry-run.\n"
    "- LOV & Config: Inspect loaded LOV Modules and active config.\n"
    "- Logs: Tail and filter today's runner logs.\n"
)

with st.sidebar:
    st.header("Execution Modes")
    st.info(
        "This tester runs in dry-run by default and does not move emails or update the real Excel. "
        "Use the separate scheduler/CLI runner (process_emails.py) for real runs."
    )

st.success("Use the pages on the left to run diagnostics and simulations.")
