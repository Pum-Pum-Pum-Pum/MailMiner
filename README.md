## What this project does
- Reads emails from Outlook (oldest to newest) from a configured “Pending_Process” folder.
- Filters out emails you don’t want to process (sender/domain/regex/min length).
- Extracts an External Log No from each email’s subject/body.
- Skips duplicates early (before any LLM calls).
- For new entries, summarizes the body (LLM) and classifies Module/Submodule (LLM), then appends to a password-protected Excel “Issue Log”.
- For existing entries (non-duplicate policy: update), it can update selected fields.
- Moves emails to Processed/Skipped/Failed per the result.
- Logs structured JSON and writes a daily summary.
