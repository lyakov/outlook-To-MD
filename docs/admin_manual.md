# Outlook Export Tool — Administrator Manual

**Script:** `outlook_export.py`
**Version:** 1.7 (tool version 0.5.2)
**Audience:** IT administrators / power users responsible for installing, configuring, and scheduling this tool
**Last updated:** 2026-08-22

---

## 1. Purpose

Extracts email messages from a local Outlook profile (Inbox and/or Sent Items) into individual markdown files with YAML frontmatter metadata, suitable for downstream LLM ingestion. Supports date, sender, and subject filtering, optional body/attachment cleaning (signature, disclaimer, quoted-reply, signature-image, and tracking-pixel removal), and runs incrementally via a persisted watermark so repeated executions only process new mail.

---

## 2. System Requirements

| Requirement | Detail |
|---|---|
| Operating system | Windows only. Uses COM automation via `win32com`, not available on Linux/macOS. |
| Outlook | Desktop client (classic Outlook), installed, licensed, and signed into the target mailbox profile. Not compatible with Outlook web-only accounts or "new Outlook" if COM automation is disabled for that build. |
| Python | 3.9 or later (the version range tested in CI: 3.9 and 3.12). |
| Python packages | `pywin32` (required). `html2text` (optional, GPL-3.0-or-later, improves HTML-to-text quality for HTML-only mail). |
| Files | `outlook_export.py`, `outlook_adapter.py`, `body_cleaning.py` and `ops.py` must be kept in the same folder. `outlook_adapter.py` is the only file that talks to Outlook. |
| Permissions | The account running the script must be actively logged into Windows with the target Outlook profile open, or able to launch it. No support for shared mailboxes without a configured profile. |

### Installation

```bash
pip install -r requirements.txt
```

(`requirements.txt` installs `pywin32` on Windows.) For better conversion of HTML-only mail, also run `pip install -r requirements-html.txt`. That installs `html2text`, which is GPL-3.0-or-later and therefore opt-in; check that your organization's policy allows it before installing. Without it the tool uses a built-in converter, logs a one-line note at the start of each run, and works normally. After installing, run the pre-flight check once, interactively, as the user the scheduled task will run as:

```bash
python outlook_export.py --check
```

It connects to Outlook, reads the folders, and verifies that the output, state, log, run-manifest and lock locations are usable, without exporting anything. Run it interactively first so that any Outlook programmatic-access prompt can be approved (Section 9).

No additional registration step is required for `pywin32` on modern versions; if COM errors occur on first run, execute:

```bash
python -m pywin32_postinstall -install
```

---

## 3. Configuration Reference

All defaults live in the `CONFIG` dictionary at the top of the script. CLI arguments override these per-run without editing the file.

| Key | Type | Default | Description |
|---|---|---|---|
| `OUTPUT_DIR` | path | `C:\OutlookExport\markdown` | Where generated `.md` files are written. Created automatically if missing. |
| `STATE_FILE` | path | `C:\OutlookExport\state.json` | Persisted watermark and processed-ID tracking. |
| `FOLDERS` | list | `["inbox", "sent"]` | Which folders to scan by default. |
| `SENDER_FILTERS` | list | `[]` | Substrings matched case-insensitively against the sender's display name, resolved SMTP address and (when no SMTP address could be found) the raw Exchange address. A filter on an email address or domain cannot match a sender whose address could not be resolved; see Section 5.1. Empty = no filter. |
| `SUBJECT_FILTER` | string | `""` | Substring matched case-insensitively against subject line. Empty = no filter. |
| `DATE_START` / `DATE_END` | string or `None` | `None` | Fixed date bounds (`YYYY-MM-DD`). If `None`, the watermark or `DEFAULT_LOOKBACK_DAYS` governs the start. |
| `OVERLAP_BUFFER_MINUTES` | int | `180` | Re-scan window applied on incremental runs. Covers messages that reach the mailbox late (e.g. Cached Exchange Mode syncing after the message's received time). Deduped by EntryID, so a wide window only costs scan time. |
| `DEFAULT_LOOKBACK_DAYS` | int | `30` | Used only when no state file exists yet and no explicit start date is given (i.e., first run). |
| `STRIP_SIGNATURE` | bool | `False` | Truncates body at a detected signature opener. See Section 6. |
| `STRIP_DISCLAIMER` | bool | `False` | Removes trailing legal/confidentiality disclaimer paragraphs. See Section 6. |
| `STRIP_QUOTED_HEADER` | bool | `False` | Truncates body at a quoted-reply boundary. See Section 6. |
| `STRIP_SIGNATURE_IMAGES` | bool | `False` | Excludes hidden/inline embedded images from the attachments list. See Section 6. |
| `STRIP_TRACKING_PIXELS` | bool | `False` | Strips 1x1/hidden `<img>` tags from HTML before text conversion. See Section 6. |
| `LOG_DIR` | path | `C:\OutlookExport\logs` | Rotating `outlook_export.log` (5 files of 5 MB). See Section 8.2. |
| `LOG_LEVEL` | string | `"INFO"` | `DEBUG`, `INFO`, `WARNING` or `ERROR`. |
| `RUNS_DIR` | path | `C:\OutlookExport\runs` | One JSON manifest per run; the newest 200 are kept. See Section 8.3. |
| `LOCK_FILE` | path | `C:\OutlookExport\outlook_export.lock` | Stops two state-saving runs from overlapping. See Section 8.4. |
| `RUN_TIMEOUT_MINUTES` | number | `60` | A run still going after this long is stopped (exit code 4). `0` disables the limit. See Section 8.5. |
| `RESOLVE_RECIPIENTS` | bool | `False` | Also resolve each recipient to an SMTP address and add a `recipients` list to the frontmatter. Costs one Outlook lookup per distinct person per run. See Section 5.1. |
| `CLEANING_MODE` | string | `"conservative"` | `"conservative"` applies only high-confidence removals. `"aggressive"` also applies medium-confidence ones. See Section 6. |
| `KEEP_RAW` | string | `"on-warning"` | `"never"`, `"on-warning"` or `"always"`: whether to save the pre-cleaning body as `<file>.raw.txt`. See Section 6.4. |

**Recommendation:** narrow `DEFAULT_LOOKBACK_DAYS` before the first run on a large or long-tenured mailbox to avoid an unnecessarily wide initial scan.

**Note on CONFIG-level filters:** `SENDER_FILTERS`, `SUBJECT_FILTER`, `DATE_START` and `DATE_END` in `CONFIG` define the recurring job itself, so runs using them do update `state.json`. If you change them on an existing installation, mail that arrived while the old filters were active and was excluded is not re-scanned. Use `--reset-state` with an explicit `--start` to backfill.

**Note on CONFIG-level cleaning flags:** the CLI flags for these five options are enable-only. If a `STRIP_*` key is set to `True` in `CONFIG`, there is currently no CLI flag to force it off for a single run, the CONFIG default wins. Set these in `CONFIG` only if you want them on for every run by default.

---

## 4. Command-Line Reference

| Flag | Effect |
|---|---|
| `--start YYYY-MM-DD` | Overrides the effective start date. Bypasses the watermark for that run (see Section 6). |
| `--end YYYY-MM-DD` | Overrides the effective end date. The whole day is included (the window ends at the start of the following day). |
| `--sender TEXT` | Repeatable. Adds a sender substring filter for that run. |
| `--subject TEXT` | Sets the subject substring filter for that run. |
| `--folders inbox,sent` | Restricts which folders are scanned for that run. |
| `--reset-state` | Ignores the existing state file and starts from an empty one, forcing a full reprocess under the effective date bounds. The new state is saved only on runs that update state (not on ad hoc runs without `--update-state`). |
| `--check` | Pre-flight check (Section 2). Prints one `[OK]` or `[FAIL]` line per item to the console and records the same lines in the log file. Exports nothing, changes nothing, takes no lock. Gives up after 120 seconds if Outlook does not answer. Exit code 0 if everything passed, 1 otherwise. |
| `--version` | Prints the tool version. |
| `--update-state` | Lets an ad hoc run (`--start`, `--end`, `--sender`, `--subject`) save `state.json`. Without it, ad hoc runs leave state untouched. Use only when the run's scope covers everything the recurring job should have seen. |
| `--strip-signature` | Removes a signature block at the end of the message (see Section 6). |
| `--strip-disclaimer` | Removes detected legal/confidentiality disclaimer paragraphs (see Section 6). |
| `--strip-quoted-header` | Removes the quoted earlier thread below the new text (see Section 6). |
| `--strip-signature-images` | Excludes hidden/inline embedded images from the attachments list (see Section 6). |
| `--strip-tracking-pixels` | Strips 1x1/hidden `<img>` tags from HTML before text conversion (see Section 6). |
| `--strip-all` | Shorthand for enabling all five cleaning flags above in one run. |
| `--resolve-recipients` | Same as `RESOLVE_RECIPIENTS = True` for this run. |
| `--cleaning-mode MODE` | `conservative` (default) or `aggressive`. Overrides `CLEANING_MODE` for this run. |
| `--keep-raw POLICY` | `never`, `on-warning` or `always`. Overrides `KEEP_RAW` for this run. |

Example combined filter:

```bash
python outlook_export.py --start 2026-08-11 --end 2026-08-18 --folders inbox --sender morgan
```

Example with cleaning enabled:

```bash
python outlook_export.py --strip-signature --strip-disclaimer --strip-quoted-header
python outlook_export.py --strip-all
```

---

## 5. Output Structure

Each processed message produces one file:

```
{YYYYMMDD_HHMMSS}_{folder}_{subject-slug}_{entryid8}.md
```

`entryid8` is the first 8 characters of a hash of the message's Outlook EntryID. It guarantees that two messages with the same timestamp and subject (alert bursts, mailing-list copies) get separate files. Files are written atomically (temp file, then rename), so a crash never leaves a half-written `.md`.

File contents:

```markdown
---
date: "2026-08-15T09:12:00-04:00"
folder: "inbox"
sender: "taylor.morgan@example.com"
sender_name: "Taylor Morgan"
sender_smtp_source: "message_property"
to: "Alex Rivera"
cc: ""
bcc: ""
subject: "RE: Atlas blocker review"
conversation_id: "AAQkAG..."
conversation_topic: "Atlas blocker review"
entry_id: "00000000A1B2C3..."
attachments:
  - filename: "blocker_summary.docx"
    size_bytes: 48213
cleaning_applied:
  - strip_quoted_header
  - strip_signature
body_cleaning:
  mode: "conservative"
  rules_enabled:
    - strip_quoted_header
    - strip_signature
  removed_chars: 1893
  removals:
    - rule: "quoted_thread"
      confidence: "high"
      chars: 1741
      sha1: "9f2c41a7b0de"
      preview: "________________________________ From: Alex Rivera Sent: Monday"
    - rule: "signature"
      confidence: "high"
      chars: 152
      sha1: "03ab77c19e52"
      preview: "Thanks, Taylor Morgan Senior Analyst"
  warnings: []
---

[full message body]
```

`bcc` is only populated on messages sent from the mailbox, where Outlook exposes the BCC list. Every text field is written as a YAML double-quoted scalar and parses with a standard YAML parser, including subjects containing backslashes, quotes, or line breaks.

`conversation_id` is the stable value for programmatic thread grouping. `conversation_topic` is the human-readable equivalent and may not be unique across unrelated threads that share a subject. `cleaning_applied` lists which cleaning steps actually altered this specific message's content, not merely which were enabled for the run, an empty list (`[]`) means cleaning was enabled but found nothing to remove in that message. The `body_cleaning` block appears only when at least one text rule (`strip_quoted_header`, `strip_signature`, `strip_disclaimer`) is enabled; see Section 6.4. See Section 6 for full behavior of each option.

---

### 5.1 Sender and recipient fields

| Field | Meaning |
|---|---|
| `date` | When the message was received (Inbox) or sent (Sent Items), as the local clock time with the UTC offset of the machine that ran the export, for example `2026-10-06T19:05:33.386000-04:00`. The offset follows daylight saving for that date. Outlook's own timezone label, which `pywin32` attaches incorrectly, is ignored. If an offset cannot be computed, the clock time is written without one. |
| `sender` | The sender's SMTP address when one was found, otherwise the display name (same as earlier versions). |
| `sender_name` | The sender's display name. |
| `sender_smtp_source` | How the address was found (below). `unresolved` means `sender` holds the display name, not an address. Consumers that need an email address should check this field. |
| `sender_x500` | Only present when the address could not be resolved: the raw Exchange legacy address (`/O=...`), so the sender can still be identified or looked up later. |
| `to`, `cc`, `bcc` | Display names separated by `; ` (as Outlook shows them), because names are often written "Last, First" and a comma cannot separate them. Earlier versions (before 0.5.1) used `, `; files written then keep that format until re-exported. `bcc` is only populated on mail sent from the mailbox. |
| `recipients` | Only with `--resolve-recipients` / `RESOLVE_RECIPIENTS`: a list of `role` (`to`/`cc`/`bcc`), `name`, `smtp` (`null` when not resolved). |

`sender_smtp_source` values, in the order they are tried (the first that yields a valid address wins):

| Value | Source |
|---|---|
| `smtp_address` | `SenderEmailAddress`, for senders whose address type is SMTP (external senders). No extra Outlook call. |
| `message_property` | The `PR_SENDER_SMTP_ADDRESS` property on the message itself. |
| `exchange_user` | `Sender.GetExchangeUser().PrimarySmtpAddress` (Exchange directory lookup). |
| `address_entry_property` | `PR_SMTP_ADDRESS` on the sender's address entry. Covers senders `GetExchangeUser` cannot return, such as a mailbox that has since been deleted. |
| `unresolved` | None of the above worked. `sender_x500` is set when Outlook supplied an Exchange address. |

If a `--sender` filter (or `SENDER_FILTERS`) excludes messages whose sender is `unresolved`, the run logs a warning with the count (`filtered_unresolved_sender` in the summary line). A filter on an address or domain such as `@vendor.com` cannot match those senders; a filter on part of their name can.

Properties Outlook refuses to return (subject, date, recipients, attachments) do not stop the export. The message is still written with a safe default, and the run logs one warning naming the EntryID and each property that failed.

---

## 6. Body and Attachment Cleaning Options

All five options are off by default and must be explicitly enabled via CLI flag or `CONFIG`. The text rules live in `body_cleaning.py` (keep it next to `outlook_export.py`). They are heuristics, not a structured email parser, so review output on a sample batch before relying on them at scale.

### 6.1 How the text cleaning works

```
raw Outlook body (plain text, or HTML converted to text without hard line wrapping)
   -> quoted thread rule        (strip_quoted_header)
   -> signature rule            (strip_signature)
   -> disclaimer rule           (strip_disclaimer)
   -> safety check on every removal
   -> cleaned text + audit record (frontmatter `body_cleaning`)
```

The order is deliberate: dropping the quoted thread first means the signature and disclaimer rules only look at the current message.

Each rule **proposes** a removal with a confidence level. It does not truncate "from here to the end". The runner applies a proposal only if its confidence is allowed by the mode:

| Mode | Applies | Intended use |
|---|---|---|
| `conservative` (default) | `high` confidence removals only | Unattended runs. The usual error is leaving a bit too much text in, not deleting content. |
| `aggressive` | `high` and `medium` | Cleaner text, for mail you have reviewed. Medium removals set `review_recommended` and save a raw copy by default (Section 6.4). |

Anything not applied is kept, and the reason is recorded in `body_cleaning.warnings`. A removal that would leave the message with no text is never applied.

### 6.2 Rule details

| Option | Removes | High confidence when | Kept (with a warning) when |
|---|---|---|---|
| `strip_quoted_header` | The quoted earlier thread, from its marker to the end of the message. Markers: `-----Original Message-----`, an Outlook header block (`From:` plus at least two of `Sent/Date/To/Cc/Subject`, also German/French/Spanish/Italian/Swedish labels, also html2text bold style), `On ... wrote:` (also wrapped over two lines, and French/German/Spanish/Italian/Portuguese equivalents). A rule line directly above the marker is removed with it. | There is new text above the marker, and either the marker is a header block, or the `On ... wrote:` quote is `>`-prefixed through to the end. | The message is a forward (subject starts `FW:`/`Fwd:`/`WG:`/`TR:`/`RV:`/`ENC:`, or the body has a "Forwarded message" line). There is no new text above the marker. Non-quoted text follows the quote (bottom-posted or inline reply). |
| `strip_signature` | A sign-off line and what follows it: `--`, `Best regards,`, `Regards,`, `Thanks,`, `Cheers,` and similar (including a few French/German/Spanish/Italian closings), `Sent from my ...`, `Get Outlook for iOS/Android`. If a disclaimer follows the signature, the signature ends where the disclaimer starts. | There is text above the sign-off, at most 8 non-blank lines follow it, and none of them reads like a sentence (6+ words ending in punctuation, or 12+ words). | Sentences follow the sign-off (for example `Thanks,` as the first line of a body, or `Thanks,` followed by more content). A sign-off with no text above it. |
| `strip_disclaimer` | Paragraphs with 2+ disclaimer keywords and at least 12 words (`confidential`, `intended recipient`, `if you have received this email in error`, ...). | The paragraph is at the very end of the message (only more disclaimer text follows) and contains a boilerplate phrase. | Medium confidence (a keyword-dense paragraph elsewhere, such as legal discussion followed by more message text): applied only in `aggressive` mode. |
| `strip_signature_images` | Attachments that are MAPI-flagged hidden, or that carry a Content-ID and an image extension. | n/a | n/a. Attachments list only, never the body. |
| `strip_tracking_pixels` | `<img>` tags matching 1x1 dimensions, `display:none` styling, or open/track/pixel/beacon naming. | n/a | n/a. Only effective on the HTML path, which is used when the plain `Body` is empty. |

HTML conversion no longer hard-wraps lines at 78 characters, so line-based matching works on HTML-only mail. Without `html2text` installed, a built-in fallback drops `<style>`/`<script>`/`<head>` content, keeps paragraph breaks and decodes entities.

### 6.3 Deliberate limits

- The disclaimer keyword list and boilerplate phrases are constants at the top of the disclaimer section in `body_cleaning.py`. Add organization-specific wording there.
- A forward is only recognized from the subject line or a "Forwarded message" line. A forward sent with an edited subject and no such line, whose quoted block is the only text under a short note, is treated as a reply and the quoted part is removed (high confidence). If that matters for your mailbox, keep `strip_quoted_header` off or use `--keep-raw always` and review.
- Plain-text `On ... wrote:` quotes without `>` prefixes (some clients) cannot be told apart from a bottom-posted reply. They are medium confidence and are only removed in `aggressive` mode.
- Multilingual support covers the quote markers and sign-offs listed above. Other languages are left untouched (under-trimming, not data loss).

### 6.4 Auditability and the raw copy

`cleaning_applied` lists which steps changed the message (unchanged from earlier versions). When a text rule is enabled, a `body_cleaning` block is added:

| Field | Meaning |
|---|---|
| `mode` | `conservative` or `aggressive` for this message. |
| `rules_enabled` | The text options that were switched on. |
| `removed_chars` | Total characters removed. |
| `removals` | One entry per removal: `rule`, `confidence`, `chars`, `sha1` (first 12 hex characters of the removed text's SHA-1), `preview` (first 60 characters). |
| `warnings` | Things the rules saw but did not remove, and any safety-check refusals. |
| `raw_body_file` | Present only when a raw copy was saved. |

`KEEP_RAW` / `--keep-raw` controls the raw copy, a plain-text file named like the Markdown file with `.raw.txt` instead of `.md` containing the body exactly as extracted, before any text rule ran:

| Policy | Raw copy written when |
|---|---|
| `never` | Never. |
| `on-warning` (default) | A removal was medium confidence, or a removal was refused by a safety check. In conservative mode this is rare. |
| `always` | Any text removal happened. Useful during a pilot to compare cleaned and raw output. |

The raw copy is `.txt` on purpose: ingestion jobs that read `*.md` will not index the same message twice. It contains full message content, so apply the same access controls and retention as the Markdown files. Nothing is written when nothing was removed, because then the cleaned body is the original.

### 6.5 Known failure modes

- **Under-trimming:** a signature or disclaimer style not covered by the rules passes through. This is a silent miss, not an error. Review `cleaning_applied` and `body_cleaning.warnings` on early runs.
- **Retained candidates:** warnings such as `signature_retained_low_confidence` or `bottom_posted_or_inline_reply_retained` mean something looked like boilerplate but the evidence was not strong enough to delete it.
- **Forward without a forward subject:** see Section 6.3.
- **`strip_tracking_pixels` has no effect on most internal mail:** it only operates on the HTML path, which is only reached when a message has no plain-text body.
- **Not forensic copies:** with any text rule enabled the Markdown body is a processed representation. The raw copy and the original in Outlook are the references.

---

## 7. Incremental Sync Behavior (Important for Admins)

**Normal recurring run (no `--start`, `--end`, `--sender`, `--subject` on the command line):**

- Per folder, the scan starts at the saved watermark minus `OVERLAP_BUFFER_MINUTES` and runs to the current time.
- The tool applies the date window itself: it reads the folder newest first and stops at the first message older than the window start. It does not use Outlook's date filter, whose date strings depend on regional settings and which returned an empty result on a real mailbox that held matching mail. Dates are compared as the clock values Outlook returns; the timezone label that `pywin32` attaches to them is ignored because it does not describe the value.
- If a folder reports items but reading it returns none, that folder is reported as failed (exit code 2, watermark not advanced) instead of finishing as an empty, clean run.
- Messages already exported are skipped by EntryID, even though they fall inside the overlap window.
- The watermark is the point the scan reached, not the time of the newest message written. It advances only if the folder finished with zero failures, and it never moves backward.
- A message that cannot be exported (for example its body cannot be read) is logged as an error with its EntryID, is **not** recorded as processed, and holds the folder's watermark in place. It is retried on every following run until it succeeds. Other messages in the same run are still exported and recorded.
- If a folder cannot be scanned at all, its state is left unchanged and the other folders still run.
- Exit code: `0` clean, `1` fatal (bad arguments, unreadable state file, pywin32 missing), `2` run completed but at least one item or folder failed. Configure Task Scheduler alerting on non-zero.

**Ad hoc runs:** any run using `--start`, `--end`, `--sender` or `--subject` exports files but leaves `state.json` byte-for-byte unchanged, so a one-off sender or date pull cannot shift the baseline of the recurring sync. Add `--update-state` only when the ad hoc run covers everything the recurring job is meant to have seen.

**State file (`state.json`, version 2):** holds one watermark per folder and, per folder, the processed EntryIDs with their received times. IDs are pruned by age (older than the overlap window plus one day), not by count. Version 1 files are upgraded automatically on load. Every save is atomic and the previous good copy is kept as `state.json.bak`.

**Unreadable state file:** if `state.json` is empty, truncated, or malformed, the tool moves it to `state.json.corrupt-<timestamp>`, logs an error, and exits with code 1. It does not silently start over. Recover by copying `state.json.bak` back to `state.json`, or run with `--reset-state` (plus an explicit `--start` if you need more than `DEFAULT_LOOKBACK_DAYS`).

**Reprocessing:** output filenames are deterministic per message (timestamp, folder, slug, EntryID hash), so re-exporting a window overwrites the same files rather than creating duplicates. Files written before the EntryID suffix was introduced are not renamed, so a reprocessed window will contain a second copy of each of those messages under the new name. Clear the output folder first if that matters.

---

## 8. Scheduling and Unattended Operation

### 8.1 Task Scheduler setup

1. Run `python outlook_export.py --check` interactively first (Section 2).
2. Create a new task, triggered on your desired cadence (e.g., hourly).
3. Action: `Start a program`.
4. Program/script: path to `python.exe` (use the full path of the environment where you installed `requirements.txt`).
5. Arguments: path to `outlook_export.py`. No flags are needed for normal recurring operation; the watermark handles incrementality. Do not add `--start`, `--end`, `--sender` or `--subject` to the scheduled task: those make a run "ad hoc", which does not save state (Section 7).
6. Start in: the folder containing the scripts.
7. **Run only when user is logged on**, if Outlook requires an interactive session. Running as a service/background task without an active profile session will fail.
8. Leave **"Run with highest privileges" unticked**. Outlook runs as a regular user, and a program running elevated cannot connect to a non-elevated Outlook (the error is "Server execution failed" or "Operation unavailable"). The same applies when testing by hand: use a normal PowerShell window, not "Run as administrator".
9. On the Settings tab, set "If the task is already running, then the following rule applies" to **Do not start a new instance**. The tool also protects itself with a lock (Section 8.4), so this is a second layer.
10. Alerting: Task Scheduler records the last run result. Alert on any non-zero result using the exit codes below.

This tool implements scheduled *polling*, not a persistent listener. For near-real-time triggering instead of periodic polling, a different architecture is required (Outlook `NewMailEx` COM event handler running as a long-lived process, or Microsoft Graph API webhook subscriptions). Flag if that's a future requirement.

### 8.2 Exit codes

| Code | Meaning | What to do |
|---|---|---|
| 0 | Clean run. | Nothing. |
| 1 | Fatal: bad arguments or CONFIG value, unreadable `state.json`, Outlook unavailable or an unexpected error. | Read the log. For a corrupt state file see Section 7. |
| 2 | The run finished, but at least one message or folder failed. Failed messages are not marked as processed and the folder's watermark is held back, so the next run retries them. | Read the errors in the log (they name the EntryID and the reason). If the same message fails every run, inspect it in Outlook. |
| 3 | Another run holds the lock, so nothing was done. | Normal if a run was slow. If it repeats, see Section 11. |
| 4 | The run exceeded `RUN_TIMEOUT_MINUTES` and was stopped. State was not saved. | Usually an Outlook dialog waiting for approval. See Section 11. |

### 8.3 Logs and run manifests

- `LOG_DIR\outlook_export.log` receives every message, also shown on the console (stderr). It rotates at 5 MB and keeps 5 old files. Lines contain EntryIDs, property names, counts and error text. They do not contain subjects, senders, recipients or message bodies.
- `RUNS_DIR\<timestamp>_<pid>.json` is written at the end of every run, including failed, locked and timed-out runs. It records the tool version, the arguments, whether the run was ad hoc, whether state was saved, the status and exit code, the duration, and per folder the counts, the scanned window, whether the watermark advanced, and up to 50 failures (EntryID and reason). The newest 200 are kept. These are the files to read when asking "what did last night's run do?".

### 8.4 Run lock

State-saving runs take `LOCK_FILE` first (created exclusively, containing the process ID, host and start time). A second run exits with code 3 without touching anything. A lock left behind by a crashed run is released automatically when its process no longer exists on this machine, or when it is older than `RUN_TIMEOUT_MINUTES` plus 15 minutes (6 hours 15 minutes if the time limit is disabled). Ad hoc runs do not take the lock, because they do not save state. Delete the lock file by hand only if you are sure no run is active.

### 8.5 Time limit

If Outlook is waiting on a dialog (typically the "A program is trying to access your email" prompt), the COM call blocks and Python cannot interrupt it. A watchdog therefore ends the whole process after `RUN_TIMEOUT_MINUTES`: it logs a critical message, writes a manifest with status `timeout`, releases the lock and exits with code 4. State is not saved on a timeout. Files already written are safe, and the next run starts from the old watermark and skips messages already recorded.

---

### 8.6 Outlook closed or not yet started

The tool asks Windows for Outlook. If Outlook is not running, Windows starts it in the background for the length of the run and it normally closes again afterwards. Tested on a real mailbox: with Outlook closed (confirmed with `Get-Process OUTLOOK` before the run) the scheduled task finished cleanly in about 4 seconds with exit code 0 and no Outlook process left afterwards. A closed Outlook therefore does not stop the hourly job.

Limits of that result: it was tested with a profile that opens without prompts. If your Outlook profile asks for a password or a profile choice when it starts, a background start waits on that dialog, no mail is read until it is cleared, and the run ends only at `RUN_TIMEOUT_MINUTES` (exit code 4). Later hourly runs then report exit code 3 (lock held) until it ends. If you see this, open Outlook once, clear the dialog and keep Outlook open. Also note the task needs a logged-on user session (Section 8.1, step 7); with nobody logged on it will not run.

## 9. Security Considerations

| Risk | Mitigation |
|---|---|
| Outlook "A program is trying to access your email" prompt | Occurs if COM programmatic access is not trusted for this profile. Confirm your organization's Trust Center / antivirus configuration allows programmatic access before deploying as an unattended scheduled task, or the task will hang awaiting a dialog no one is present to dismiss. |
| Mailbox content on disk | Output markdown files contain full message bodies and sender/recipient identities in plaintext under `OUTPUT_DIR`. Apply the same access controls and retention policy to that directory as you would to mailbox exports generally. |
| Logs and manifests | They contain EntryIDs, counts and error text, not subjects, senders, recipients or bodies, but they do show when and how much mail was exported. Restrict them like other operational data. |
| State file exposure | `state.json` and `state.json.bak` contain EntryIDs and received timestamps, not message content, but should still be treated as internal operational data, not shared externally. |
| Attachment scope | Only filename and size are captured; attachment content is never extracted or saved by this script. If content extraction is later required, that is a separate, deliberate addition, not an accidental side effect of this tool. |
| Cleaning options alter the record | When any `strip_*` option is enabled, the exported markdown is no longer a verbatim copy of the original message, content has been deliberately removed. The `body_cleaning` frontmatter block documents what was removed per file (rule, size, hash, preview), and `--keep-raw always` saves the pre-cleaning body. If these exports could ever serve as a record-of-truth (e.g., in a dispute or audit context), keep cleaning options off, or retain the unmodified original in Outlook, which is unaffected by this script regardless of settings. `.raw.txt` files hold full message content: protect them like the `.md` files. |

---

## 10. Known Limitations

- Only the default Inbox and Sent Mail folders are supported. Auto-archived PST content, custom subfolders, and shared mailboxes are out of scope as currently built.
- Recipients are captured as display names by default, for performance. `--resolve-recipients` adds SMTP addresses, with one lookup per distinct person per run (cached), which can still be slow on a first run over a large mailbox.
- No in-run retry/backoff for transient COM failures. Failed items are retried automatically on the next run (they are not recorded as processed and the watermark is held back).
- Logging is a rotating file plus the console (Section 8.3). There is no central log shipping or alerting beyond the exit code; wire the exit code and the manifests into your own monitoring.
- The lock stops overlapping runs on one machine. It does not coordinate several machines exporting the same mailbox to the same output folder.
- A timed-out run loses its in-memory progress (state is only saved at the end of a run). The next run repeats that work; the output files are identical, so this costs time, not correctness.
- Cleaning options (`strip_signature`, `strip_disclaimer`, `strip_quoted_header`, `strip_signature_images`, `strip_tracking_pixels`) are heuristics, not a structured parser. The default conservative mode keeps content when unsure. See Section 6.5 for specific failure modes.

---

## 11. Troubleshooting

| Symptom | Likely Cause | Action |
|---|---|---|
| Exit code 3 on every scheduled run | The lock is held. Either a previous run is genuinely still going, or a lock file was left behind and its process ID now belongs to an unrelated program | Check `RUNS_DIR` for the last manifest and `LOCK_FILE` for the process ID and start time. If no export is running, delete the lock file. It is released automatically after `RUN_TIMEOUT_MINUTES` + 15 minutes |
| Exit code 4, or "Run exceeded RUN_TIMEOUT_MINUTES" in the log | Outlook did not answer, usually because of a security prompt nobody was there to approve | Run `python outlook_export.py --check` interactively as the same user and approve any prompt; confirm programmatic access is allowed by policy (Section 9) |
| "Could not connect to Outlook" (COM error 'Server execution failed' or 'Operation unavailable') | Outlook is still starting or waiting on a dialog (profile choice, password, update prompt), or this program and Outlook run at different privilege levels (for example an Administrator PowerShell, or a scheduled task with "Run with highest privileges") | Open classic Outlook, clear any dialog and wait for the Inbox to load; run from a normal, non-elevated window; untick "Run with highest privileges" on the task. The new Outlook has no COM support. A closed Outlook is not a cause: see Section 8.6 |
| `ImportError: No module named win32com` | `pywin32` not installed, or installed in a different Python environment than the one running the script | Reinstall in the correct environment; verify with `python -m pip show pywin32` |
| Script hangs indefinitely | Outlook security prompt awaiting user interaction, on a machine with no one present to click it | Pre-approve programmatic access in Trust Center, or run interactively the first time to grant trust |
| `sender` shows a name instead of an email address, or an address filter excludes mail it should match | The sender's SMTP address could not be resolved (`sender_smtp_source: "unresolved"`), typically a deleted Exchange mailbox or a restricted address book | Use `sender_x500` to identify the sender, filter on the display name, or check the warning count `filtered_unresolved_sender` in the run output |
| No files written, no error | Date range or sender/subject filters excluded everything, or no mail falls in the window. Read the folder summary line in the log or the latest run manifest: `scanned` is how many items were read, `newest_seen` is the received time of the newest message, and `written`, `filtered_out`, `dupes_skipped` and `non_mail_skipped` say what happened to them. `scanned=0` on a folder that has mail cannot occur silently: it is reported as a failure | If `newest_seen` is older than your window, there is no mail in it. Otherwise widen filters or check the `state.json` watermark manually |
| Duplicate-looking files after a `--reset-state` run | Files written by earlier versions have no EntryID suffix in their name, so re-exporting creates a second copy under the new name | Delete the old files (or the whole output folder) before a full re-export |
| Exit code 2, or `export failed for EntryID ...` in the output | One or more messages could not be exported (e.g. body unreadable). They are retried on the next run and the folder's watermark is held back | Fix the cause shown in the message; re-run. A message that fails every run needs inspection in Outlook |
| `State file ... is unreadable` and exit code 1 | `state.json` was corrupt; it was moved to `state.json.corrupt-<timestamp>` | Restore `state.json.bak` over `state.json`, or run with `--reset-state` |
| Garbled or empty body text | Message was HTML-only and `html2text` is not installed, so the built-in fallback converter ran | Install `html2text` for cleaner conversion |
| A message body looks shorter than expected with cleaning enabled | A text rule removed a quote, signature or disclaimer | Check `body_cleaning.removals` (rule, confidence, preview) in the file's frontmatter. Open the `.raw.txt` file if one was written, or re-export that message with `--keep-raw always`. Disable the specific flag if the removal is unwanted for that mail pattern |
| Signature or disclaimer text still present with the option enabled | The wording didn't match the rules, or the match was below the confidence needed in the current mode (look for a `..._retained...` entry in `body_cleaning.warnings`) | Expected for uncertain cases. Try `--cleaning-mode aggressive` on a sample and review the raw copies, or report the wording for a rule addition |
| `cleaning_applied` is `[]` even with options enabled | Cleaning ran but found nothing to remove in that particular message, this is normal, not a failure | No action needed |
