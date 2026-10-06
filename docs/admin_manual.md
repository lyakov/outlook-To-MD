# Outlook Export Tool — Administrator Manual

**Script:** `outlook_export.py`
**Version:** 1.2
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
| Python | 3.8 or later recommended. |
| Python packages | `pywin32` (required), `html2text` (optional, improves HTML-to-text fallback quality). |
| Permissions | The account running the script must be actively logged into Windows with the target Outlook profile open, or able to launch it. No support for shared mailboxes without a configured profile. |

### Installation

```bash
pip install pywin32
pip install html2text
```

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
| `SENDER_FILTERS` | list | `[]` | Substrings matched case-insensitively against sender display name and resolved SMTP address. Empty = no filter. |
| `SUBJECT_FILTER` | string | `""` | Substring matched case-insensitively against subject line. Empty = no filter. |
| `DATE_START` / `DATE_END` | string or `None` | `None` | Fixed date bounds (`YYYY-MM-DD`). If `None`, the watermark or `DEFAULT_LOOKBACK_DAYS` governs the start. |
| `OVERLAP_BUFFER_MINUTES` | int | `180` | Re-scan window applied on incremental runs. Covers messages that reach the mailbox late (e.g. Cached Exchange Mode syncing after the message's received time). Deduped by EntryID, so a wide window only costs scan time. |
| `DEFAULT_LOOKBACK_DAYS` | int | `30` | Used only when no state file exists yet and no explicit start date is given (i.e., first run). |
| `STRIP_SIGNATURE` | bool | `False` | Truncates body at a detected signature opener. See Section 6. |
| `STRIP_DISCLAIMER` | bool | `False` | Removes trailing legal/confidentiality disclaimer paragraphs. See Section 6. |
| `STRIP_QUOTED_HEADER` | bool | `False` | Truncates body at a quoted-reply boundary. See Section 6. |
| `STRIP_SIGNATURE_IMAGES` | bool | `False` | Excludes hidden/inline embedded images from the attachments list. See Section 6. |
| `STRIP_TRACKING_PIXELS` | bool | `False` | Strips 1x1/hidden `<img>` tags from HTML before text conversion. See Section 6. |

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
| `--update-state` | Lets an ad hoc run (`--start`, `--end`, `--sender`, `--subject`) save `state.json`. Without it, ad hoc runs leave state untouched. Use only when the run's scope covers everything the recurring job should have seen. |
| `--strip-signature` | Truncates body at a detected signature opener (see Section 6). |
| `--strip-disclaimer` | Removes detected legal/confidentiality disclaimer paragraphs (see Section 6). |
| `--strip-quoted-header` | Truncates body at a quoted-reply boundary (see Section 6). |
| `--strip-signature-images` | Excludes hidden/inline embedded images from the attachments list (see Section 6). |
| `--strip-tracking-pixels` | Strips 1x1/hidden `<img>` tags from HTML before text conversion (see Section 6). |
| `--strip-all` | Shorthand for enabling all five cleaning flags above in one run. |

Example combined filter:

```bash
python outlook_export.py --start 2026-08-11 --end 2026-08-18 --folders inbox --sender kordich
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
date: "2026-08-15T09:12:00"
folder: "inbox"
sender: "thomas.kordich@parks.nyc.gov"
to: "Alex Lyakhovich"
cc: ""
bcc: ""
subject: "RE: eComply blocker review"
conversation_id: "AAQkAG..."
conversation_topic: "eComply blocker review"
entry_id: "00000000A1B2C3..."
attachments:
  - filename: "blocker_summary.docx"
    size_bytes: 48213
cleaning_applied:
  - strip_quoted_header
  - strip_signature
---

[full message body]
```

`bcc` is only populated on messages sent from the mailbox, where Outlook exposes the BCC list. Every text field is written as a YAML double-quoted scalar and parses with a standard YAML parser, including subjects containing backslashes, quotes, or line breaks.

`conversation_id` is the stable value for programmatic thread grouping. `conversation_topic` is the human-readable equivalent and may not be unique across unrelated threads that share a subject. `cleaning_applied` lists which cleaning steps actually altered this specific message's content, not merely which were enabled for the run, an empty list (`[]`) means cleaning was enabled but found nothing to remove in that message. See Section 6 for full behavior of each option.

---

## 6. Body and Attachment Cleaning Options

All five options are off by default and must be explicitly enabled via CLI flag or `CONFIG`. They use heuristic pattern matching, not a structured parser, so review output on a sample batch before relying on them at scale.

### 6.1 Processing Order

When multiple options are enabled, they run in this fixed sequence:

1. **`strip_quoted_header`** runs first, truncating the body at the first quoted-reply boundary. This matters because it removes trailing quoted content before signature/disclaimer detection runs, so those steps only evaluate the current message rather than text buried inside an earlier quoted reply.
2. **`strip_signature`** runs against the (possibly already-truncated) body.
3. **`strip_disclaimer`** runs last, against the remaining body.

`strip_signature_images` and `strip_tracking_pixels` operate independently of the above, on the attachments list and raw HTML respectively, and are unaffected by this ordering.

### 6.2 Option Details

| Option | What It Removes | Detection Method | Applies To |
|---|---|---|---|
| `strip_quoted_header` | Everything from the first quoted-reply marker onward | Pattern match on `-----Original Message-----`, an Outlook `From:/Sent:/To:/Subject:` header block, `On ... wrote:`, or a long underscore separator line | Plain body text |
| `strip_signature` | Everything from the first signature opener onward | Pattern match on lines such as `--`, `Best regards,`, `Regards,`, `Sincerely,`, `Thanks,`, `Cheers,`, `Sent from my iPhone/Android`, `Get Outlook for iOS/Android` | Plain body text |
| `strip_disclaimer` | Paragraph blocks scoring 2 or more hits against a disclaimer-keyword list (confidentiality, "intended recipient," "if you have received this email in error," etc.) | Keyword density per paragraph, not a fixed template, since disclaimer wording varies by organization | Plain body text |
| `strip_signature_images` | Attachments that are MAPI-flagged hidden, or that carry a Content-ID (used for `cid:` references in HTML signature images) and have an image extension | MAPI `PropertyAccessor` lookup (`PR_ATTACHMENT_HIDDEN`, `PR_ATTACH_CONTENT_ID`) | Attachments list only, never the body |
| `strip_tracking_pixels` | `<img>` tags matching 1x1 dimensions, `display:none` styling, or open/track/pixel/beacon naming patterns | Regex against raw HTML | Only relevant when the plain `Body` is empty and the script falls back to `HTMLBody`; has no effect on messages with a populated plain-text body |

### 6.3 Why the 2-Keyword Threshold on Disclaimers

`strip_disclaimer` requires two or more distinct keyword hits within the same paragraph before removing it. A single incidental use of a word like "confidential" in an ordinary sentence (e.g., "please keep this confidential until the announcement") will not trigger removal. This was validated against a deliberate false-positive test case during development; see the script's inline comments for the keyword list if you need to tune it for organization-specific disclaimer wording.

### 6.4 Auditability

Every output file records which cleaning steps actually changed that message in the `cleaning_applied` frontmatter field (Section 5). This is the mechanism for confirming, after the fact, exactly what was altered on any given message, rather than only knowing which options were enabled for the run as a whole.

### 6.5 Known Failure Modes

- **Under-trimming:** a signature or disclaimer style not covered by the pattern list will pass through unchanged. This is a silent miss, not an error, review `cleaning_applied` on early runs to confirm the expected steps are actually firing on your typical mail.
- **Over-trimming risk on `strip_signature`:** a message that legitimately ends a sentence with a word like "Thanks" on its own line (uncommon, but possible in short replies) could be truncated earlier than intended. The 2-keyword threshold protects `strip_disclaimer` from this class of error; `strip_signature` and `strip_quoted_header` do not have an equivalent safeguard since their trigger patterns are structural (line-start anchored) rather than single-keyword based, which lowers but does not eliminate the risk.
- **`strip_tracking_pixels` has no effect on most internal Parks mail:** it only operates on the HTML fallback path, which is only reached when a message has no plain-text body. Most Outlook-originated internal mail populates plain text, so this option is most relevant for HTML-only external or marketing-style mail.

---

## 7. Incremental Sync Behavior (Important for Admins)

**Normal recurring run (no `--start`, `--end`, `--sender`, `--subject` on the command line):**

- Per folder, the scan starts at the saved watermark minus `OVERLAP_BUFFER_MINUTES` and runs to the current time.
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

## 8. Scheduling (Recurring Job Setup)

Use Windows Task Scheduler:

1. Create a new task, triggered on your desired cadence (e.g., daily, hourly).
2. Action: `Start a program`.
3. Program/script: path to `python.exe`.
4. Arguments: path to `outlook_export.py` (no flags needed for normal recurring operation, the watermark handles incrementality).
5. **Run only when user is logged on**, if Outlook requires an interactive session. Running as a service/background task without an active profile session will fail.
6. Confirm "Run with highest privileges" is not required unless your environment mandates it, since this is a user-context COM automation task, not a system service.

This script implements scheduled *polling*, not a persistent listener. For near-real-time triggering instead of periodic polling, a different architecture is required (Outlook `NewMailEx` COM event handler running as a long-lived process, or Microsoft Graph API webhook subscriptions). Flag if that's a future requirement.

---

## 9. Security Considerations

| Risk | Mitigation |
|---|---|
| Outlook "A program is trying to access your email" prompt | Occurs if COM programmatic access is not trusted for this profile. Confirm your organization's Trust Center / antivirus configuration allows programmatic access before deploying as an unattended scheduled task, or the task will hang awaiting a dialog no one is present to dismiss. |
| Mailbox content on disk | Output markdown files contain full message bodies and sender/recipient identities in plaintext under `OUTPUT_DIR`. Apply the same access controls and retention policy to that directory as you would to mailbox exports generally. |
| State file exposure | `state.json` and `state.json.bak` contain EntryIDs and received timestamps, not message content, but should still be treated as internal operational data, not shared externally. |
| Attachment scope | Only filename and size are captured; attachment content is never extracted or saved by this script. If content extraction is later required, that is a separate, deliberate addition, not an accidental side effect of this tool. |
| Cleaning options alter the record | When any `strip_*` option is enabled, the exported markdown is no longer a verbatim copy of the original message, content has been deliberately removed. The `cleaning_applied` frontmatter field documents what was removed per file, but if these exports could ever serve as a record-of-truth (e.g., in a dispute or audit context), keep cleaning options off, or retain the unmodified original in Outlook, which is unaffected by this script regardless of settings. |

---

## 10. Known Limitations

- Only the default Inbox and Sent Mail folders are supported. Auto-archived PST content, custom subfolders, and shared mailboxes are out of scope as currently built.
- Sent Items recipient capture uses display names, not resolved SMTP addresses, for performance. Resolving each recipient to SMTP is possible but adds a COM call per recipient per message.
- No in-run retry/backoff for transient COM failures. Failed items are retried automatically on the next run (they are not recorded as processed and the watermark is held back).
- No built-in log rotation or log file; messages go to the console (errors via the standard `logging` module on stderr). Redirect to a file if you need a persistent record per scheduled run. There is no lock file, so do not let two runs overlap.
- Cleaning options (`strip_signature`, `strip_disclaimer`, `strip_quoted_header`, `strip_signature_images`, `strip_tracking_pixels`) are heuristic pattern matches, not a structured parser. See Section 6.5 for specific failure modes.

---

## 11. Troubleshooting

| Symptom | Likely Cause | Action |
|---|---|---|
| `ImportError: No module named win32com` | `pywin32` not installed, or installed in a different Python environment than the one running the script | Reinstall in the correct environment; verify with `python -m pip show pywin32` |
| Script hangs indefinitely | Outlook security prompt awaiting user interaction, on a machine with no one present to click it | Pre-approve programmatic access in Trust Center, or run interactively the first time to grant trust |
| No files written, no error | Date range or sender/subject filters excluded everything; check the console summary line printed per folder (`written=`, `filtered_out=`, `dupes_skipped=`) | Widen filters or check `state.json` watermark manually |
| Duplicate-looking files after a `--reset-state` run | Files written by earlier versions have no EntryID suffix in their name, so re-exporting creates a second copy under the new name | Delete the old files (or the whole output folder) before a full re-export |
| Exit code 2, or `export failed for EntryID ...` in the output | One or more messages could not be exported (e.g. body unreadable). They are retried on the next run and the folder's watermark is held back | Fix the cause shown in the message; re-run. A message that fails every run needs inspection in Outlook |
| `State file ... is unreadable` and exit code 1 | `state.json` was corrupt; it was moved to `state.json.corrupt-<timestamp>` | Restore `state.json.bak` over `state.json`, or run with `--reset-state` |
| Garbled or empty body text | Message was HTML-only and `html2text` is not installed, so the crude tag-stripping fallback ran | Install `html2text` for cleaner conversion |
| A message body looks truncated with cleaning enabled | Expected behavior of `strip_quoted_header` or `strip_signature`, both intentionally cut the body at a detected boundary | Check `cleaning_applied` in that file's frontmatter to confirm which step fired; disable the specific flag if the trim is unwanted for that mail pattern |
| Signature or disclaimer text still present with the option enabled | The wording didn't match any pattern in the detection list (under-trim, not an error) | Expected limitation of pattern-based detection; report the specific wording if a pattern addition is needed |
| `cleaning_applied` is `[]` even with options enabled | Cleaning ran but found nothing to remove in that particular message, this is normal, not a failure | No action needed |
