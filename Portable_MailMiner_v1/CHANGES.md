CHANGES

Overview
Key improvements relevant to the portable bundle and current pipeline behavior.

Early duplicate short-circuit
- Duplicate detection now happens immediately after extracting External Log No, before any LLM calls.
- If the External Log No already exists in Excel (existing_ext snapshot), the email is skipped and moved to Skipped.
- Impact: Saves OCI calls and time on duplicates. See process_emails.py (_process_one_email duplicate_check).

Batch-result-driven movement
- Emails are moved based on the batch write outcome, not on per-email best-effort guesses.
- After batch_apply_via_com returns, the runner moves successfully appended/updated items to Processed, and failed ones to Skipped.
- Impact: Accurate movement matching the true write results. See process_emails.py (post batch_write move phase).

Outlook COM robustness
- Rebuilds Outlook COM session when needed; verifies MAPI with a ping.
- Uses a fresh COM session for movement (move_item) and for Item fetches in worker threads to avoid stale COM pointers and apartment issues.
- Impact: Fewer hangs and more resilient runs. See src/outlook/client.py (_ensure_connected, _rebuild_outlook, get_item_by_id, move_item).

Backup at runner start
- Daily backup of the Excel file executed at start via backup_if_needed.
- If backup fails, batch writes are aborted for safety (emails won’t be moved to Processed).
- Impact: Protects data integrity prior to changes. See process_emails.py (backup_if_needed and guard).

Detailed logging and diagnostics
- Structured logging with action/outcome/duration and key fields (entry_id, external_log_no).
- Loop progress logs and explicit logs for summarize, predict, plan, batch_write, and move phases.
- Forensic dumps saved to src/diagnostics/errors/ on unhandled exceptions to aid troubleshooting.
- Impact: Easier observability and root-cause analysis.

Other notes
- LOV modules list is loaded once and provided to the predictor.
- Thresholding enforces “UserUpdateNeeded” when confidence is below llm.prediction_threshold.
- Streamlit utilities are available for manual testing.
- Portable bootstrap supports offline-first installs via wheelhouse + requirements.lock.txt and includes a sanity import check.

Files touched (high level)
- process_emails.py: duplicate short-circuit, batch-result-driven movement, backup guard, detailed logging.
- src/outlook/client.py: COM session rebuild, fresh per-move COM session, ping verification, debug traces.
- src/pipeline/predict.py: consistent Oracle LLM usage via app/main.py helpers, JSON strict parse with fallback + thresholding.
- Portable_MailMiner_v1/*: bootstrap.ps1 (venv and install flow), README_DEPLOY.md (deployment/run guide), samples for config and OCI config.
