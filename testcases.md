Test Plan: Email-to-Issue-Log Pipeline

Goal
Provide a comprehensive set of test scenarios to validate the pipeline’s behavior end-to-end and at key subsystems: configuration, backup, Outlook, Excel, LLM interactions, duplicate handling, movement decisions, logging, and diagnostics.

How to Use
- Before each run:
  - Ensure Outlook is open under the same user session as the Python process.
  - Verify config.yaml paths and Outlook folders exist.
  - Ensure the target Excel is accessible and not write-locked (unless testing lock scenarios).
- To run:
  - .venv\Scripts\python process_emails.py
- To dry-run with UI:
  - .venv\Scripts\python -m streamlit run streamlit_app/Home.py
- After each run:
  - Inspect logs/runner.log
  - Inspect src/diagnostics/summaries/YYYY-MM-DD.json
  - Inspect src/diagnostics/errors/ for forensic dumps when applicable
  - Verify Outlook folders for moved emails
  - Verify Excel content if applicable

Legend for Expected Result Abbreviations
- E: Email movement
- X: Excel write result
- L: Logging events expected
- D: Diagnostics/summary counters expected

Global Pre-checks
- Outlook folders configured: Inbox/Pending_Process, Inbox/Processed, Inbox/Skipped, Inbox/Failed.
- Excel path correct, with columns per config.yaml.
- backups.dir exists (will be auto-created if missing).
- Run flags in config.yaml reflect the test needs (dry_run, move_on_skip, on_duplicate, fail_policy).

Section A: Configuration & Startup

A1. Load valid configuration
- Pre: Valid config.yaml, valid Excel path, valid Outlook folders.
- Steps: Run process_emails.py.
- Expect:
  - L: Logger initialized; Runner start.
  - L: Excel sheets loaded.
  - No exceptions.

A2. Invalid Excel path
- Pre: Set excel.path to a non-existent file.
- Steps: Run process_emails.py.
- Expect:
  - L: Error on FileNotFoundError when reading Excel.
  - D: failed counter increments only if emails were attempted; otherwise runner should still end gracefully.
  - E: Emails remain in Pending (no movement) unless filtered early.

A3. Invalid Outlook folder names
- Pre: Set outlook.pending_folder to a non-existent folder.
- Steps: Run process_emails.py.
- Expect:
  - L: Error resolving folder; log shows failure near resolve_folder.
  - E: No email processed/moved.
  - D: no change, runner terminates gracefully if code bubbles error properly.

A4. Dry-run mode on
- Pre: run.dry_run = true.
- Steps: Run process_emails.py with at least one email present.
- Expect:
  - L: No Excel write attempts (no batch apply).
  - E: Movement functions in actions.py are no-ops in dry-run (verify by checking no movement took place).
  - D: Summary reflects skipped/processed as per flow, but no writes/moves.

Section B: Backups

B1. Daily backup on fresh day (none exists)
- Pre: Remove today’s backup from log/backup.
- Steps: Run process_emails.py.
- Expect:
  - L: Excel backup created at ...\log\backup\PNB_Hulk_Production_Issue_Log_YYYY-MM-DD.xlsx.
  - Backup file present.

B2. Daily backup when already exists
- Pre: Ensure a backup file for today exists.
- Steps: Run process_emails.py.
- Expect:
  - L: Backup step short-circuits (no duplicate copy).
  - No changes in backup dir.

B3. Backup lock/retry behavior
- Pre: Lock the Excel file (open in Excel), or set file to deny write temporarily to simulate lock.
- Steps: Run process_emails.py.
- Expect:
  - L: Backup attempt retries and then fails if lock persists; warning and then error logged.
  - X: Batch write should be aborted for safety.
  - E: Emails should not move due to aborted writes.

Section C: Filters & Extraction

C1. Sender/domain/regex skip
- Pre: Create emails that match:
  - skip_senders (alerts@domain.com)
  - skip_domains (@marketing.com)
  - skip_subject_regex, skip_body_regex
- Steps: Run process_emails.py.
- Expect:
  - L: action=filter outcome=reason; Email skipped.
  - E: If move_on_skip=true, emails move to Skipped; else remain in Pending.
  - D: skipped count increments.

C2. Minimum body length skip
- Pre: Email with body shorter than filters.min_body_chars.
- Steps: Run process_emails.py.
- Expect:
  - L: filter outcome; Email skipped.
  - E: Skipped movement per move_on_skip flag.
  - D: skipped count increments.

C3. Extraction success (typical)
- Pre: Email with a clear “External Log No” in subject/body that matches regex.
- Steps: Run.
- Expect:
  - L: extract_external_log_no outcome=ok.
  - Proceeds to duplicate check (see next section).

C4. Extraction failure
- Pre: Email without any numeric identifier matching regex.
- Steps: Run.
- Expect:
  - L: extract_external_log_no outcome=not_found.
  - E: on_failed per policy; by default leave in Pending or move to Failed if fail_policy=move_failed.
  - D: failed increments.

Section D: Early Duplicate Short-circuit (New)

D1. Duplicate found immediately
- Pre: External Log No already exists in Excel (existing_ext contains the value).
- Steps: Run; ensure one email with same External Log No.
- Expect:
  - L: duplicate_check outcome=exists.
  - L: on_skipped called; no LLM calls (no summarize/predict).
  - E: Email moved to Skipped.
  - D: duplicates increments (and skipped likely increments due to movement policy).

D2. Non-duplicate normal flow
- Pre: External Log No not in Excel.
- Steps: Run.
- Expect:
  - L: Pass duplicate_check.
  - Flow continues to LLM summarize/predict.

Section E: LLM Summarize & Predict

E1. Summarization normal
- Pre: Email requiring summarization (long body is okay; summarization still runs by design).
- Steps: Run.
- Expect:
  - L: summarize action outcome=ok.
  - Description text is produced.

E2. Summarization failure
- Pre: Simulate by disconnecting network / causing OCI failure.
- Steps: Run.
- Expect:
  - L: summarize failure logged.
  - Fallback to truncated cleaned body.
  - Flow continues.

E3. Classification normal
- Pre: Modules LOV available in Excel; typical description.
- Steps: Run.
- Expect:
  - L: predict action outcome=ok, with module/submodule/confidence.
  - Module must be in LOV list.

E4. Classification below threshold
- Pre: Force low-confidence scenario (e.g., ambiguous description).
- Steps: Run.
- Expect:
  - L: apply_threshold triggers; module set to “UserUpdateNeeded”.
  - Flow continues.

E5. Classification JSON parse failure
- Pre: Simulate LLM returning malformed JSON.
- Steps: Run.
- Expect:
  - L: predict parse failure; default Prediction (UserUpdateNeeded, empty submodule, confidence=0.0).
  - Flow continues.

Section F: Excel Batch Write

F1. Plain append success
- Pre: New External Log No (not in Excel).
- Steps: Run.
- Expect:
  - X: appended count increments by 1.
  - L: batch_write complete.
  - Excel row appended with mapped columns (OFSS Issue No auto-incremented).
  - Post-batch: E: Email moves to Processed.

F2. Update existing (run.on_duplicate = update_selected)
- Pre: existing_ext includes the External Log No; config run.on_duplicate=update_selected.
- Steps: Run with an email having same External Log No but new subject/description/module/submodule.
- Expect:
  - X: updated increments by 1.
  - L: batch_write complete.
  - Excel row updated in selected columns only; OFSS Issue No unchanged.
  - E: Email moves to Processed.

F3. Update policy = skip (run.on_duplicate = skip)
- Pre: same as F2 but set run.on_duplicate=skip.
- Steps: Run.
- Expect:
  - X: No updates done.
  - E: Email should be moved to Skipped due to explicit policy (decide per your policy integration; if handled via early duplicate short-circuit, test that path is used).

F4. Write failure: SaveAs failure
- Pre: Simulate Excel COM SaveAs error (e.g., file locked).
- Steps: Run.
- Expect:
  - L: excel_saveas outcome=failed.
  - Return includes appended_failed_eids/updated_failed_eids for affected emails.
  - E: Affected emails move to Skipped, not Processed.

F5. Table vs non-table append
- Pre: Test workbook with ListObject (table) and a workbook without a table.
- Steps: Run append in both modes.
- Expect:
  - X: Both paths append rows correctly.
  - Default values populated; formula columns not overwritten.
  - Dates formatted correctly (Assigned To OFSS, Plan Fix Date) when applicable.

F6. Formula columns not overwritten
- Pre: The previous row contains formulas in some columns.
- Steps: Append a row; ensure default logic avoids overwriting formula columns.
- Expect:
  - X: Formula columns remain formulas; other columns are written as values.

Section G: Outlook Movement

G1. Move to Processed on success
- Pre: One email that appends successfully.
- Steps: Run.
- Expect:
  - E: Email appears in Inbox/Processed.
  - L: move logs include new EntryID.

G2. Move to Skipped on write failure
- Pre: One email that fails to append/update (simulate SaveAs failure).
- Steps: Run.
- Expect:
  - E: Email moves to Inbox/Skipped.
  - L: move logs reflect move to Skipped.

G3. Duplicate moved to Skipped immediately
- Pre: Email with an External Log No already in Excel.
- Steps: Run.
- Expect:
  - E: Email moved to Inbox/Skipped immediately; no LLM.
  - L: duplicate_check outcome=exists.

G4. Extraction failure movement policy
- Pre: Email without extractable External Log No; config.fail_policy values.
- Steps: Run with fail_policy=leave then fail_policy=move_failed.
- Expect:
  - E: Leave in Pending (leave) or move to Failed (move_failed).
  - L: meaningful error logs.

G5. Outlook COM reconnection mid-run
- Pre: While run is in progress, restart Outlook to drop COM namespace.
- Steps: Observe move phase.
- Expect:
  - L: _ensure_connected ping fails → rebuild → verify ping successful.
  - E: Moves still succeed using fresh COM session.

Section H: Logging & Diagnostics

H1. Structured JSON logging content
- Pre: Normal end-to-end run with at least one processed email.
- Steps: Inspect logs/runner.log.
- Expect:
  - Each log line contains: run_id, entry_id, sender, subject, external_log_no, action, outcome, duration_ms.

H2. Daily summary counters
- Pre: Mixed outcomes (processed/updated/duplicates/skipped/failed).
- Steps: Inspect src/diagnostics/summaries/YYYY-MM-DD.json.
- Expect:
  - Counts reflect the actual run events.

H3. Forensic dump created
- Pre: Simulate unhandled exception during _process_one_email causing failure.
- Steps: Run and inspect src/diagnostics/errors/.
- Expect:
  - A file named by EntryID with the cleaned body dumped.

Section I: Configuration Flags & Policies

I1. move_on_skip = true vs false
- Pre: Emails that trigger skip filters.
- Steps: Run once with move_on_skip=true, then false.
- Expect:
  - true: skipped emails moved to Skipped.
  - false: skipped emails remain in Pending.

I2. run.dry_run = true
- Pre: Normal emails in Pending.
- Steps: Run with dry_run=true.
- Expect:
  - No Excel writes, no movement (on_success/on_skipped no-ops).
  - L: Shows planning and checks but no batch apply.

I3. run.on_duplicate = update_selected vs skip
- Pre: Email with existing External Log No.
- Steps: Test both settings.
- Expect:
  - update_selected: Row updated; email moved to Processed.
  - skip: Email moved to Skipped; Excel unchanged (ensure duplicate short-circuit aligns with policy).

Section J: Edge Cases

J1. Large batch of emails
- Pre: 50–200 emails in Pending_Process.
- Steps: Run and measure performance.
- Expect:
  - No hangs; reasonable time; batching reduces overhead.
  - D: summary reflects totals.

J2. Multiple emails with same External Log No in the same run
- Pre: Two emails with identical External Log No in Pending.
- Steps: Run.
- Expect:
  - First treated as new (append); second seen as duplicate (existing_ext updated intra-run) and short-circuited to Skipped.

J3. Unicode/encoding in subject/body
- Pre: Email with non-ASCII characters.
- Steps: Run.
- Expect:
  - Cleaned and summarized text preserved.
  - Written to Excel without encoding issues.
  - L: logs show content without encoding errors.

J4. Missing headers in Excel
- Pre: Corrupt/mismatched Details headers (remove a required column).
- Steps: Run.
- Expect:
  - read_sheets raises header validation error.
  - L: error; no writes; emails remain in Pending.

J5. LOV sheet missing/empty
- Pre: LOV sheet missing or Module column absent.
- Steps: Run.
- Expect:
  - modules_lov fallback to empty; classification still runs but threshold likely marks as UserUpdateNeeded.
  - L: warning around LOV build.

Section K: Streamlit (Manual Tester)

K1. 1_Manual_Test (dry-run Excel write)
- Pre: Provide sample subject/body in UI.
- Steps: Run via Streamlit; try dry-run write to temp copy.
- Expect:
  - Extracted External Log No, summary, classification shown.
  - No changes to the live Excel.

K2. 2_Outlook_Preview
- Pre: Emails in Pending_Process.
- Steps: Preview; simulate pipeline steps (no movement).
- Expect:
  - Items listed and basic pipeline outputs displayed.

K3. 3_LOV_and_Config
- Steps: Open page.
- Expect:
  - Shows active config and LOV Modules.

K4. 4_Logs
- Steps: Tail and filter logs.
- Expect:
  - live logs visible.

Suggested Test Data Construction
- External Log Nos: Create emails with explicit references like “External Issue Ref No: 123456”.
- Duplicate: Place a known External Log No (e.g., 123456) already in Excel before testing.
- Filters: Sender from alerts@domain.com and a subject “newsletter” to trigger regex skip.
- Extraction failure: Email with no digits in subject/body.
- LLM failures: Temporarily disconnect network or misconfigure OCI in app/config.ini to test fallbacks (restore after test).
- Excel locked: Open Excel file in edit mode to simulate lock during SaveAs.

Validation Checklist (per run)
- Before:
  - Outlook open under the same user/session.
  - Backup dir ready, Excel path correct.
- During:
  - Watch logs in terminal for backup, duplicate_check, summarize, predict, batch_write, move.
- After:
  - Verify Outlook folder movements (Processed/Skipped/Failed).
  - Verify Excel contents (appends/updates).
  - Review logs/runner.log and diagnostics summary.

Conclusion
This test plan covers the pipeline’s current architecture: early duplicate skipping (no LLM on duplicates), backup at run start, batch-result-driven movement (Processed on success, Skipped on failure), robust Outlook COM operations, and comprehensive structured logging.
