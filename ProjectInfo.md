# ProjectInfo: Email-to-Issue-Log Pipeline (Final Draft)

## What this project does
- Reads emails from Outlook (oldest to newest) from a configured “Pending_Process” folder.
- Filters out emails you don’t want to process (sender/domain/regex/min length).
- Extracts an External Log No from each email’s subject/body.
- Skips duplicates early (before any LLM calls).
- For new entries, summarizes the body (LLM) and classifies Module/Submodule (LLM), then appends to a password-protected Excel “Issue Log”.
- For existing entries (non-duplicate policy: update), it can update selected fields.
- Moves emails to Processed/Skipped/Failed per the result.
- Logs structured JSON and writes a daily summary.

## Key entry points
- Real runner (scheduled/CLI): process_emails.py
  - Command: .venv\Scripts\python process_emails.py
  - Processes Outlook emails, performs Excel writes, and moves emails to folders.
- Tester UI (dry-run): streamlit_app/Home.py
  - Command: .venv\Scripts\python -m streamlit run streamlit_app/Home.py
  - Lets you preview logic and test transformations without modifying real emails/Excel.

## Configuration
- config.yaml is the source of truth for:
  - Excel location, password, sheet/column mappings
  - Outlook folders (Pending_Process, Processed, Skipped, Failed)
  - Filters (skip lists and regexes, min length)
  - LLM settings
  - Backups and logging policy
  - Run flags (dry_run, move_on_skip, fail_policy, on_duplicate)

Example (current):
- outlook.pending_folder: Inbox/Pending_Process
- outlook.processed_folder: Inbox/Processed
- outlook.skipped_folder: Inbox/Skipped
- backups.dir: .\log\backup

## High-level execution flow
1) process_emails.py starts:
   - load_config("config.yaml")
   - ensure_directories(cfg)
   - setup_logger(cfg)
   - OutlookClient() is created (robust COM handling)
   - backup_if_needed(cfg, logger) runs once at start of the run
   - Excel sheets are read (Details + LOV)
   - Build modules LOV and existing_ext set (External Log Nos present in Excel)
   - Compute the next starting OFSS Issue No
2) Enumerate emails (oldest → newest) from cfg.outlook.pending_folder.
3) For each email:
   - Clean body (prefer HTML), remove quoted threads/noise.
   - Apply filters (skip sender/domain/regex/min length, date cutoff).
     - If skipped: on_skipped() moves to Skipped (if move_on_skip=true) and continue.
   - Extract External Log No.
     - If not found: on_failed() per policy (leave or move to Failed) and continue.
   - Early duplicate short-circuit:
     - If External Log No is already in existing_ext:
       - Increment duplicates counter
       - Log duplicate_check outcome=exists
       - Move email to Skipped immediately
       - Continue (no LLM calls)
   - Summarization (LLM): Always summarize to produce a consistent “Issue Description”.
   - Classification (LLM): Predict Module (from LOV) and a concise Submodule with strict JSON parsing and a confidence threshold.
   - Plan a write (append or update) and queue a plan with the email’s EntryID (no Excel write happens here yet).
4) Batch apply planned appends/updates via Excel COM in a single session.
5) Move emails after the batch, based on actual write results:
   - Successes → Processed
   - Failures → Skipped
   - Duplicates were already moved to Skipped during duplicate short-circuit
   - Extraction failures may be moved to Failed per policy (handled at extraction step)

## Backup details (now at runner start)
- File: src/excel/io.py → backup_if_needed(cfg, logger)
- Called by: process_emails.py early in main()
  - Copies the live Excel to cfg.backups.dir with filename suffix YYYY-MM-DD on the first run of the day.
  - Retries on file locks.
  - If backup fails after retries, a warning is logged; Excel writes will be aborted for safety (you can adjust this policy as needed).

## Outlook automation (stability improvements)
- File: src/outlook/client.py
- Robust COM reconnection:
  - _ensure_connected: Actively rebinds to Outlook’s MAPI session; if stale/disconnected, rebuilds COM objects and verifies with a ping.
  - _rebuild_outlook: Binds to an existing Outlook, or attempts to start Outlook and then binds, acquiring the MAPI NameSpace and performing a non-interactive Logon.
- Safe move implementation across COM apartments:
  - move_item now creates a fresh COM session in the current thread, resolves the destination folder using a fresh NameSpace, re-fetches the MailItem by EntryID via that NameSpace, then calls Move. This avoids cross-thread COM pointer issues.
- Folder resolution helpers:
  - _resolve_folder_with_ns(ns, path) supports resolving “Inbox/Processed” or store-rooted paths using the provided NameSpace, not stale pointers.

## Excel reading and writing
- File: src/excel/io.py
- Read:
  - read_sheets(cfg): Decrypts the password-protected workbook to memory using msoffcrypto, reads Details and LOV sheets with pandas, validates headers.
- Write (batch):
  - batch_apply_via_com(cfg, appends, updates, start_ofss_no, logger)
    - One Excel COM session for the whole batch; opens a decrypted temp copy, writes updates first, then appends, SaveAs back to the protected original path (preserving password).
    - Returns:
      - appended, updated counts
      - appended_success_eids, appended_failed_eids
      - updated_success_eids, updated_failed_eids
    - These lists are used to decide how to move emails afterwards.
  - Column mapping comes from config.yaml (excel.columns).
- Append/update helpers:
  - Finds the header row and writes to correct columns; preserves formula columns; supports tables (ListObjects) or plain ranges.

## Duplicate handling and movement logic
- Early duplicate short-circuit (new):
  - After extracting External Log No, the pipeline checks it against existing_ext.
  - If found, the email is moved to Skipped immediately and LLM calls are skipped.
- Post-batch movement (new):
  - Only emails that actually succeeded in Excel writes move to Processed.
  - Any failed writes move to Skipped for manual review.
  - Failed extraction (no External Log No) is handled earlier (on_failed) per config policy.
- Config-driven movement:
  - outlook.processed_folder: Inbox/Processed
  - outlook.skipped_folder: Inbox/Skipped
  - outlook.failed_folder: Inbox/Failed
  - run.move_on_skip: true (move skipped emails)

## LLM calls
- Summarization:
  - File: src/pipeline/summarize.py → summarize_text(cfg, cleaned_body, logger)
  - Produces 2–4 concise sentences used as “Issue Description”
  - Falls back to truncated cleaned body on error
- Classification:
  - File: src/pipeline/predict.py → predict_module_submodule(cfg, description, modules_lov, logger)
  - Strict JSON output with module (from LOV), submodule (short free-text), and confidence
  - apply_threshold() switches module to “UserUpdateNeeded” if confidence is below threshold
- LLM infrastructure:
  - app/main.py provides OCI client setup and request helpers; model and credential config in app/config.ini

## Column mapping to Excel
From config.yaml:
- ofss_issue_no → “OFSS Issue No”
- external_log_no → “External Issue Ref No”
- subject → “Remarks / Internal Analylsis”
- description → “Issue Description”
- module → “Module”
- submodule → “Sub Module”
- system_date → “Baseline Date”

On append:
- OFSS Issue No is assigned as max(existing numeric)+1
- External Issue Ref No = extracted External Log No
- Subject/Description/Module/Submodule/Baseline Date written as described

On update (if run.on_duplicate = update_selected):
- Only selected fields (subject/description/module/submodule) are updated; OFSS Issue No is never changed

## Filters and cleaning
- Cleaning: src/utils/text_clean.py
  - Converts HTML to text, removes quoted threads, normalizes whitespace
- Filters: src/pipeline/filters.py
  - Skip senders/domains
  - Skip regex on subject/body
  - Minimum body length, optional date range

## Logging and diagnostics
- File: src/logging_setup.py
- Structured JSON logger to logs/runner.log with timed rotation
- Common fields: entry_id, sender, subject, external_log_no, action, outcome, duration_ms
- Daily summary JSON at src/diagnostics/summaries/YYYY-MM-DD.json
- Forensics: On failures, cleaned body can be dumped to src/diagnostics/errors/<EntryID>.txt

## Streamlit tester (dry-run)
- 1_Manual_Test.py: Paste subject/body; see extraction, summary, classification; dry-run write to a temp copy
- 2_Outlook_Preview.py: Preview Pending_Process items and simulate steps
- 3_LOV_and_Config.py: View config and LOV Modules
- 4_Logs.py: Tail and filter logs

## Setup and run
- Create/activate venv:
  - python -m venv .venv
  - PowerShell: .\.venv\Scripts\Activate.ps1
- Install dependencies:
  - .venv\Scripts\python -m pip install -r requirements.txt
- Configure OCI (app/config.ini) and Excel path/mappings (config.yaml)
- Dry-run UI:
  - .venv\Scripts\python -m streamlit run streamlit_app/Home.py
- Real run:
  - Set run.dry_run: false
  - .venv\Scripts\python process_emails.py

This final draft reflects the current architecture and behavior after all changes: early duplicate skipping, reliable Outlook COM operations, backup at run start, batch-result-driven movements, and comprehensive structured logging.
