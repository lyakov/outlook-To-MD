# SESSION HANDOFF RECORD

> Handling note: this file is committed on the working branch `claude/vigilant-mccarthy-rxubsu` only (one commit ahead of `master`, no pull request opened, not merged). It describes a history rewrite that removed real names from the repository, and it deliberately does not repeat those original strings. Do not add the original names back into any tracked file, commit message or PR text. Whether it should ever be merged to `master` is the user's decision. Credentials and secrets are not part of this record.

---

## 1. Session Identity

- **Date of session:** 2026-10-06 (all CI timestamps in the session fall between roughly 13:50 and 19:00 UTC)
- **Primary project / topic:** `outlook-To-MD`, a Python utility that exports Microsoft Outlook mail to Markdown files with YAML frontmatter for downstream LLM ingestion
- **Secondary topics:** repository code review; five approved engineering improvements; GitHub pull request workflow; MIT licensing; making a GPL dependency opt-in; rewriting git history to remove real names
- **Main objective of this session:** review the repository, then implement the five highest-value improvements so the tool can eventually run unattended and recurring on Windows through Task Scheduler
- **Current overall status:** Ready for next step. All code work approved by the user is merged to `master`. The remaining work needs a real Windows machine with Outlook and a few user decisions.
- **Recommended starting point for the next AI:** read sections 16 and 17, then ask the user whether the Windows validation (`python outlook_export.py --check`, then a manual run on a few days of mail) has been done and what it showed.

The session began with a request to review the whole repository and recommend exactly five improvements. The user then approved them in stages, and each was implemented, tested locally, pushed to a branch, opened as a pull request, watched through CI, and merged only when the user said so. After the five improvements, three follow-up changes were made at the user's request: an MIT license, an opt-in `html2text` dependency, and a history rewrite. No export has been run against a real mailbox by the assistant. After the main work, the user ran the read-only `--check` on their own Windows machine and it passed (section 25); real-mailbox exports are still untested.

---

## 2. Executive Summary

- **What the user wanted:** a reliable, maintainable Outlook-to-Markdown exporter that can run repeatedly and unattended, with trustworthy data, safe cleaning, and operational visibility.
- **What was completed:**
  1. Review of the original ~640-line single script and 8 cleaning tests, with evidence-backed findings.
  2. Improvement 1, write-path integrity, merged.
  3. Improvement 2, sync-state correctness and durability, merged.
  4. Improvement 3, staged conservative cleaning pipeline (`body_cleaning.py`), merged.
  5. Improvement 4, Outlook adapter and layered Exchange sender resolution (`outlook_adapter.py`), merged.
  6. Improvement 5, unattended-run operations (`ops.py`, logging, lock, watchdog, manifests, `--check`, CI, dependency files), merged.
  7. MIT license added and merged (pull request #2).
  8. `html2text` made opt-in and merged (pull request #3).
  9. Git history rewritten and force-pushed to remove real names (limits below).
- **Important decisions:** conservative cleaning by default; ad hoc CLI runs never change `state.json` unless `--update-state`; `sender` frontmatter field keeps its old meaning; MIT license with the user as holder; `html2text` opt-in because it is GPL-3.0-or-later; history rewritten with a fixed substitution list.
- **What remains:** real-world Windows validation (none was possible here), deciding what to do with the working branch (it now carries only this handoff file), deciding whether to pursue removal of old commits that GitHub still holds, confirming employer ownership for the license, and the user's go/no-go on scheduling.
- **Major risks:** unverified Outlook/Exchange behavior; cleaning heuristics tested only on constructed samples; old commits containing the real names still reachable on GitHub through two merged pull requests.

---

## 3. User's Intended Outcome

- **Business/technical objective:** a production-grade utility that exports Outlook Inbox and Sent Items to Markdown for LLM/RAG ingestion, runnable repeatedly through Windows Task Scheduler, with incremental sync and auditable cleaning.
- **Expected deliverable:** working, tested code and documentation in the GitHub repository, delivered through pull requests the user merges. A deliberately scoped set of five improvements was the agreed unit of work.
- **Audience:** the user (a Senior IT Project Manager) and administrators who install, schedule and operate the tool; downstream LLM ingestion pipelines consume the output.
- **Operating environment (intended):** Windows, classic Outlook desktop client, Python with `pywin32`, Task Scheduler, user-context COM automation. Exchange mailboxes are expected.
- **Quality expectations stated or implied:** data correctness and avoidance of silent content loss above all; conservative behavior when uncertain; auditability; testability off-Windows; no unnecessary frameworks or dependencies; exports are processed representations, not forensic originals.

---

## 4. Starting Context

All of this came from the user's opening prompt and the repository itself, not from earlier sessions.

- Repository `outlook-To-MD` (GitHub owner `lyakov`), described by the user as private. The session's GitHub scope was `lyakov/outlook-to-md`.
- Original state: one source file `outlook_export.py` (about 640 lines), `tests/test_cleaning.py` (8 tests), `README.md`, `docs/admin_manual.md`, `docs/user_manual.md`, `.gitignore`. Two commits (initial commit and "Rename repo to outlook-To-MD"). No CI, no dependency files, no license, no `.github/`.
- Original behavior: CLI filters (date, sender, subject, folders), watermark sync with `state.json` and EntryID dedupe, regex cleaning functions applied in the order quoted-header, signature, disclaimer, YAML frontmatter output.
- Design principles given by the user: processed exports are not originals; cleaning order matters; Exchange SMTP resolution needs defensive handling; keep platform-specific dependencies isolated so tests run off-Windows.
- User preferences (from standing configuration): see section 10.

---

## 5. Work Completed During This Session

### Item 1: Repository review and five-improvement recommendation

**What was done:** read the full repository, ran probes against the original cleaning functions, and produced a structured assessment with five improvements, a testing-gap list, a target architecture, an implementation order and a "do not change yet" list.
**Result:** the five improvements were (1) export write-path integrity, (2) sync state correctness and durability, (3) staged conservative cleaning pipeline, (4) Outlook adapter and Exchange address handling, (5) unattended-run operations and repository hygiene. The user approved 1 and 2 first, then asked for 3, 4 and 5 one at a time.
**Evidence:** see section 12 for findings and the probe outputs.
**Status:** Complete (analysis only; no files were changed during the review).

### Item 2: Improvement 1, write-path integrity

**What was done:** filenames gained an 8-character EntryID hash; unreadable bodies became failures instead of empty files; YAML escaping replaced with JSON-style double-quoted scalars; per-item exception isolation; atomic file writes; BCC recipients separated from CC.
**Result:** merged as part of pull request #1.
**Evidence:** `entry_id_suffix`, `yaml_escape`, `scrub_text`, `get_body_result`, `export_item` in `outlook_export.py`; tests in `tests/test_export_integrity.py`.
**Status:** Complete (tested with fakes only).

### Item 3: Improvement 2, sync state

**What was done:** `state.json` version 2 (`{"version":2,"watermarks":{folder: iso},"processed_ids":{folder:{entry_id: received_iso}}}`), version-1 auto-upgrade, atomic saves with `.bak`, corrupt-file quarantine (`state.json.corrupt-<timestamp>`, exit 1), ad hoc runs do not save state, watermark equals scan boundary and never moves backward and is held back when any item fails, time-based ID pruning, overlap default raised from 10 to 180 minutes, `--end` made inclusive of the whole day, Restrict date string changed to a 12-hour clock, exit code 2 for runs with failures.
**Result:** merged as part of pull request #1.
**Evidence:** `load_state`, `save_state`, `prune_processed_ids`, `is_adhoc_run`, `resolve_date_bounds`, `process_folder` in `outlook_export.py`; tests in `tests/test_state_sync.py`.
**Status:** Complete (tested with fakes; Outlook date-filter parsing unverified).

### Item 4: Improvement 3, cleaning pipeline

**What was done:** new `body_cleaning.py`. Rules propose removals with confidence `high` or `medium`; a runner applies them according to mode (`conservative` applies only high, `aggressive` also medium). Added HTML stage (`html_to_text` with `body_width=0`, built-in fallback converter), `CleaningResult`/`Removal` audit data, a `body_cleaning` frontmatter block, and an optional `<file>.raw.txt` pre-cleaning copy (`--keep-raw`). Old `strip_*_block` and `clean_body` names remain as compatibility wrappers.
**Result:** merged as part of pull request #1.
**Evidence:** section 9 and tests in `tests/test_cleaning_pipeline.py` (including false-positive regressions that were mutation-checked).
**Status:** Complete (constructed samples only; real-mail quality unknown).

### Item 5: Improvement 4, Outlook adapter

**What was done:** new `outlook_adapter.py`, the only module touching COM objects, returning plain `MailRecord`/`Person`/`AttachmentMeta`. Two-phase reads (`read_envelope`, `read_content`). Sender resolution order: SMTP-type address, message property `PR_SENDER_SMTP_ADDRESS`, `Sender.GetExchangeUser()`, address-entry property `PR_SMTP_ADDRESS`; unresolved senders keep the raw Exchange (X500) address. Optional recipient SMTP resolution with a per-run cache. Property read failures recorded as `read_problems` and logged by name and EntryID. A test enforces that no other module uses COM names.
**Result:** merged as part of pull request #1.
**Status:** Complete (fakes only; Exchange behavior unverified).

### Item 6: Improvement 5, operations

**What was done:** new `ops.py` (rotating log, run lock, watchdog, manifests, atomic write helper); exit codes 0 to 4; `--check` pre-flight; `--version`; CONFIG keys for logs, runs, lock and timeout; `requirements.txt`, `requirements-dev.txt`, `pyproject.toml` (version 0.5.0); GitHub Actions CI on Windows and Linux; tests isolated through `tests/conftest.py`; real names in docs and tests replaced with fictional examples.
**Result:** merged as part of pull request #1.
**Status:** Complete (watchdog never exercised against a real Outlook security prompt).

### Item 7: Pull request #1 flow

**What was done:** opened, subscribed to its activity, confirmed CI green on all four jobs, updated the description after CI ran, merged with a merge commit pinned to the head SHA when the user said so, then unsubscribed and deleted the check-in reminder.
**Result:** merged. Commit SHAs in the merge were later changed by the history rewrite (see Item 10).
**Status:** Complete.

### Item 8: MIT license (pull request #2)

**What was done:** the user asked for license options, chose MIT, and named the copyright holder when asked. Added `LICENSE`, a README license section (including a note about the GPL `html2text` dependency), `license`/`license-files` in `pyproject.toml`, and a consistency test.
**Result:** merged. `LICENSE` reads `Copyright (c) 2026 Alex Lyakhovich`.
**Status:** Complete. Employer ownership of the code was raised as a caveat and not answered (see Q-01).

### Item 9: html2text made opt-in (pull request #3)

**What was done:** removed `html2text` from `requirements.txt` and from `pyproject.toml` `dependencies`; added `requirements-html.txt` and a `html` extra; dev requirements and the `dev` extra still include it; the app logs one INFO line at start when it is absent; CI gained two jobs without it; docs updated; four new tests.
**Result:** merged as commit `db0770d` on `master`.
**Status:** Complete.

### Item 10: Git history rewrite

**What was done:** used `git filter-repo --replace-text` on a copy to replace real names across all historical file contents, verified the result, and force-pushed `master` and the working branch. Replacements used (old string classes on the left, replacement on the right): a third-party sender's surname, full name and email address mapped to `Morgan`, `Taylor Morgan` and `taylor.morgan@example.com`; the user's own name in example text mapped to `Alex Rivera`, **except** the copyright line in `LICENSE`, which was preserved on purpose; a project name mapped to `Atlas`; an agency name mapped to `Example Corp`; one phrase mentioning internal mail mapped to `most internal mail`.
**Verification performed:** a search of every commit on every branch of a fresh clone of GitHub found only the intentional `LICENSE` copyright line (and the license commit message that repeats it); the tip tree was byte-identical to the previous `master`; each historical commit differed from its original only by the substitutions, with authors and dates unchanged; 205 tests passed on the rewritten tip.
**What it did not achieve:** GitHub keeps `refs/pull/1/head` and `refs/pull/2/head` pointing at the old commits, and pull request #1's Files-changed view is expected to display removed lines containing the old names (inferred, not verified by viewing). GitHub Support or deleting and recreating the repository is needed to remove those. Commit authorship still shows the owner's own name and email addresses; that was left unchanged.
**Status:** Complete for branches and fresh clones; incomplete for GitHub-internal pull request refs.

### Item 11: `--check` duplicate-output fix (working branch only)

**What was done:** `ops.setup_logging` gained `console=True`; `--check` passes `console=False` so each result prints once on the console and the log file keeps the timestamped copy; the console handler returns if the log file cannot be opened.
**Result:** commit `3012a24` on `claude/vigilant-mccarthy-rxubsu`, not merged, no pull request. Five regression tests.
**Status:** Complete on the branch; not verified on Windows after the change.

### Item 12: Date window applied in Python; empty enumeration is a failure (working branch only; now verified on Windows)

**What was done:** after the user's first real-mailbox export returned zero messages (section 25.1), `adapter.query_folder` was rewritten to sort the folder newest first and apply the window in Python (start inclusive, end exclusive, stop at the first older item). Outlook's `Items.Restrict` date filter and `build_restrict` were removed. A folder that reports items but yields none raises `EmptyEnumeration`, counted as a failed scan (exit code 2, watermark held). Dates are compared as clock values and pywin32's timezone label is ignored. The folder summary line and manifest gained `scanned` and `newest_seen`.
**Result:** commit `c6e8ab6` on the working branch, not merged, no pull request; 223 tests pass locally. Reverting to `Restrict` fails 66 tests.
**Status:** Complete on the branch; verified on the user's Windows machine: the rerun exported 22 of 22 messages (section 25.4).

### Item 13: Frontmatter `date` offset and clearer Outlook connection errors (working branch only)

**What was done:** `local_iso()` writes the frontmatter `date` as the local clock value plus the machine's UTC offset instead of pywin32's wrong label (D-23). `adapter.connect()` translates common COM connection failures into an explained `AdapterUnavailable`; a run reports it without a traceback and `--check` as one `[FAIL]` line (D-24). The admin manual says the scheduled task must not use "Run with highest privileges", adds a troubleshooting row and describes the `date` field.
**Result:** commit `f89ad57` on `claude/vigilant-mccarthy-rxubsu`, not merged, no pull request; 235 tests pass locally; four mutations were each caught.
**Status:** Complete on the branch. The date offset is verified on Windows (section 25.7). The connection-error message was not retested on Windows (the user's shell was no longer elevated).

---

## 6. Decisions Made

| # | Decision | Rationale | Impact | Status |
|---|---|---|---|---|
| D-01 | Implement improvements in the user's chosen order: 1 and 2 first, then 3, 4, 5 as separately requested | User approved stepwise | Each improvement was a deliberate step | Confirmed |
| D-02 | Cleaning is conservative by default: apply only high-confidence removals, keep anything uncertain | Silent loss of meaning is worse than retaining extra text | Output keeps more text than the original tool | Confirmed (user accepted and merged) |
| D-03 | `--cleaning-mode aggressive` also applies medium-confidence removals | Gives a more thorough option for reviewed mail | Medium removals trigger raw-copy writing by default | Confirmed |
| D-04 | Raw pre-cleaning copy is `<file>.raw.txt`, not `.md`, written only when needed (`--keep-raw on-warning` default) | `.md` would be indexed twice by ingestion globs; full doubling of storage unnecessary | Raw copies are rare in conservative mode | Confirmed |
| D-05 | Ad hoc runs (`--start`, `--end`, `--sender`, `--subject` on the CLI) leave `state.json` unchanged unless `--update-state` | A filtered run would otherwise move the shared watermark and cause permanent skips | Behavior change from the original | Confirmed |
| D-06 | CONFIG-level filters (`SENDER_FILTERS`, `SUBJECT_FILTER`, `DATE_*`) are not "ad hoc" and do update state | They define the recurring job; treating them as ad hoc would stop state ever saving | Changing them on an existing install does not re-scan earlier excluded mail | Confirmed (a change from the initial proposal) |
| D-07 | Watermark is the scan boundary, never moves backward, held back if any item failed; failed items are not marked processed | Prevents silent loss and allows retry | Failed items are retried every run | Confirmed |
| D-08 | `sender` frontmatter keeps its old value (SMTP address if known, else display name); added `sender_name`, `sender_smtp_source`, optional `sender_x500` | Avoids breaking existing consumers | Consumers must check `sender_smtp_source` to know if `sender` is an address | Confirmed |
| D-09 | Property reads use broad `except Exception` but record failures (property name and EntryID) instead of narrowing to `pywintypes.com_error` | Cannot test narrowing on Windows; a wrong narrowing would turn a missing property into a blocking failed item | Visibility without the risk | Confirmed |
| D-10 | Recipient SMTP resolution is opt-in (`--resolve-recipients`, `RESOLVE_RECIPIENTS`) and cached per run | Cost of one lookup per distinct person | Default exports stay name-only | Confirmed |
| D-11 | Exit codes: 0 clean, 1 fatal, 2 finished with failures, 3 lock held, 4 time limit; argparse errors exit 1 | Task Scheduler alerting; avoid clash with argparse's default 2 | `main()` returns the code | Confirmed |
| D-12 | Ad hoc runs do not take the run lock; state-saving runs do | Ad hoc runs do not touch state | Ad hoc and scheduled runs may overlap | Confirmed |
| D-13 | Module layout stays flat: `outlook_export.py`, `outlook_adapter.py`, `body_cleaning.py`, `ops.py` | Smaller change than a package split; proposed package structure was not done | All four files must sit in the same folder | Confirmed |
| D-14 | Minimum Python 3.9 (CI runs 3.9 and 3.12) | 3.8 is end-of-life and untested | README/docs say 3.9+ | Tentative (set by the assistant, merged without objection, not discussed) |
| D-15 | MIT license, holder `Alex Lyakhovich`, year 2026 | User chose MIT and named the holder | `LICENSE` in repo | Confirmed (employer ownership not confirmed) |
| D-16 | `html2text` is opt-in because it is GPL-3.0-or-later | Keep the default install free of a GPL dependency | Default HTML-only conversion uses the built-in fallback | Confirmed |
| D-17 | Rewrite history with fixed substitutions and keep the `LICENSE` copyright line | User explicitly requested removal of old real names | All commit SHAs changed | Confirmed |
| D-18 | Merge pull requests with a merge commit, pinned to the verified head SHA | Keeps one commit per improvement; guards against unreviewed pushes | History has merge commits | Confirmed |
| D-20 | The date window is applied in Python over the newest-first folder; Outlook's `Items.Restrict` date filter is not used | A real mailbox returned zero items through the filtered path although Outlook held 22 matching messages; the unfiltered Python loop returned the right 22 on that machine | Locale-independent; scan cost is about the number of messages in the window plus one | Confirmed by the assistant on the evidence of the user's diagnostic; effect on the real machine unverified |
| D-21 | A folder that reports items but enumerates none is a failed scan, not an empty clean run | An empty read must never advance the sync baseline | Exit code 2; watermark held | Confirmed |
| D-22 | Outlook dates are compared as clock values, ignoring pywin32's timezone label | The label was observed as London time on an Eastern machine; the user confirmed the clock value is local time (Q-08) | Window comparison uses the local wall clock | Confirmed |
| D-25 | The first stateful export covers the last 7 days: `python outlook_export.py --start 2026-09-30 --update-state`, preceded by the same command without `--update-state` as a dry run, and followed by a normal run to confirm incremental behavior | User chose 7 days (Q-07). The Sent Items folder has not been exercised on the real mailbox, so a dry run before saving state is cheap insurance | State is saved only after both folders show `failed=0` and counts match Outlook | Confirmed by the user (7 days); the three-step sequence was run on 2026-10-08 with the 0.5.1 build and passed (section 25.10) |
| D-23 | The frontmatter `date` is the local clock value with the machine's own UTC offset (DST-aware), e.g. `2026-10-06T19:05:33.386000-04:00`; if no offset can be computed the bare clock value is written | The exported files carried a wrong `+00:00` although the clock value was local Eastern time | Consumers get a correct offset; the filename timestamp is unchanged | Implemented in commit `f89ad57` on the working branch; verified by tests and on the user's Windows machine (section 25.7) |
| D-24 | Common Outlook connection failures raise `AdapterUnavailable` with an explanation (not running, privilege mismatch, new Outlook); a scheduled task must not use "Run with highest privileges" | An Administrator shell against a non-elevated Outlook produced a raw COM traceback | Run exits 1 with a one-paragraph message; `--check` reports one `[FAIL]` line | Implemented in commit `f89ad57` on the working branch |
| D-19 | Fictional example data uses `Taylor Morgan`, `taylor.morgan@example.com`, `Alex Rivera`, `Atlas`, `Example Corp` | Replace real identifiers in docs and tests | Use the same set for new examples | Confirmed |

---

## 7. Technical State

### Architecture

```text
outlook_export.py   CLI, CONFIG, state handling, Markdown writer, folder loop, main(), run_check()
   |-- outlook_adapter.py   ONLY module that touches Outlook COM objects; returns plain MailRecord data
   |-- body_cleaning.py     HTML -> text, cleaning rules, CleaningResult (no Outlook dependency)
   |-- ops.py               logging, RunLock, Watchdog, manifests, atomic_write_text, exit codes
```

Execution path: CLI parse and CONFIG validation -> logging setup -> pywin32 check -> `--check` (read-only pre-flight) or `run_export` -> run lock (state-saving runs only) -> watchdog -> load state -> `adapter.connect()` -> per folder: `query_folder` (opens the folder, sorts newest first, applies the window in Python) -> per item: `is_mail_item`, `read_entry_id`, dedupe, `read_envelope`, filters, `read_content`, `get_body_result`, `clean_text`, `write_markdown` -> watermark and ID bookkeeping -> `save_state` (if saving) -> run manifest -> exit code.

### Environment

- **Intended runtime:** Windows, classic Outlook desktop (COM via `pywin32`), Python 3.9+, Task Scheduler in user context.
- **Session environment:** Linux cloud container, Python 3.13, no Outlook, no Windows. Nothing was run against a real mailbox in this container. (The user separately ran `--check` on a real Windows and Outlook machine, see section 25.)
- **GitHub access in the session:** MCP GitHub tools only (no `gh` CLI). Git over HTTPS worked for pushes. Branch deletion was refused with HTTP 403 (see P-01).
- **CI:** GitHub Actions, `ubuntu-latest` and `windows-latest`, Python 3.9 and 3.12, plus two jobs without `html2text`.

### Repository

- **Name / URL:** `outlook-To-MD`, `https://github.com/lyakov/outlook-To-MD` (owner `lyakov`)
- **Local path:** `/home/user/outlook-To-MD`
- **Branch state at end of session:** `master` is at `db0770d` on the remote (merge of PR #3). The working branch `claude/vigilant-mccarthy-rxubsu` was recreated from `master` and holds exactly one extra commit that adds this handoff file; it was pushed (fast-forward from its earlier tip `16c041d`) and has no pull request. Before that commit, the branch was fully merged and stale.
- **Commit history (after the rewrite, newest first):** `db0770d` merge of PR #3; `16c041d` html2text opt-in; `516852e` merge of PR #2; `b03dff2` MIT license; `0fcfc82` merge of PR #1; `2f95e23` operations; `c612228` adapter; `8b5dfc6` cleaning pipeline; `79bea6d` write path and sync state; `c457dae` rename; `e3dd607` initial commit.
- **Important files:** see section 8.
- **Dependencies:** runtime `pywin32>=306` (Windows only); optional `html2text>=2020.1.16`; dev `pytest>=7`, `pyyaml>=6`.

### Configuration

CONFIG dictionary in `outlook_export.py` (defaults):

| Key | Default |
|---|---|
| `OUTPUT_DIR` | `C:\OutlookExport\markdown` |
| `STATE_FILE` | `C:\OutlookExport\state.json` |
| `FOLDERS` | `["inbox", "sent"]` |
| `SENDER_FILTERS` / `SUBJECT_FILTER` | `[]` / `""` |
| `DATE_START` / `DATE_END` | `None` / `None` |
| `OVERLAP_BUFFER_MINUTES` | `180` |
| `DEFAULT_LOOKBACK_DAYS` | `30` |
| `STRIP_SIGNATURE`, `STRIP_DISCLAIMER`, `STRIP_QUOTED_HEADER`, `STRIP_SIGNATURE_IMAGES`, `STRIP_TRACKING_PIXELS` | all `False` |
| `CLEANING_MODE` | `"conservative"` |
| `KEEP_RAW` | `"on-warning"` |
| `RESOLVE_RECIPIENTS` | `False` |
| `LOG_DIR` | `C:\OutlookExport\logs` |
| `LOG_LEVEL` | `"INFO"` |
| `RUNS_DIR` | `C:\OutlookExport\runs` |
| `LOCK_FILE` | `C:\OutlookExport\outlook_export.lock` |
| `RUN_TIMEOUT_MINUTES` | `60` (0 disables) |

Module constants: `CHECK_TIMEOUT_SECONDS = 120`, `LOCK_STALE_MARGIN_MINUTES = 15`, `DEFAULT_LOCK_STALE_MINUTES = 360`, `STATE_VERSION = 2`, `STATE_ID_RETENTION = 1 day`, `__version__ = "0.5.0"`. In `ops.py`: log files rotate at 5 MB with 5 backups, newest 200 manifests kept.

CLI flags: `--start`, `--end` (inclusive of the whole day), `--sender` (repeatable), `--subject`, `--folders`, `--reset-state`, `--update-state`, `--check`, `--version`, `--strip-signature`, `--strip-disclaimer`, `--strip-quoted-header`, `--strip-signature-images`, `--strip-tracking-pixels`, `--strip-all`, `--resolve-recipients`, `--cleaning-mode {conservative,aggressive}`, `--keep-raw {never,on-warning,always}`.

### Data Model / File Format

- **Markdown filename:** `{YYYYMMDD_HHMMSS}_{folder}_{subject-slug}_{entryid8}.md`; optional raw copy has the same stem with `.raw.txt`. `entryid8` is the first 8 hex characters of a SHA-1 of the EntryID. Files written by the original version have no suffix and were not renamed.
- **Frontmatter fields:** `date`, `folder`, `sender`, `sender_name`, `sender_smtp_source` (`smtp_address` | `message_property` | `exchange_user` | `address_entry_property` | `unresolved`), optional `sender_x500`, `to`, `cc`, `bcc` (display names), optional `recipients` (list of `role`, `name`, `smtp`; only with recipient resolution), `subject`, `conversation_id`, `conversation_topic`, `entry_id`, `attachments` (`filename`, `size_bytes`), `cleaning_applied` (list of `strip_*` option names that changed the text), optional `body_cleaning` (`mode`, `rules_enabled`, `removed_chars`, `removals` with `rule`, `confidence`, `chars`, `sha1`, `preview`, `warnings`, optional `raw_body_file`). The `body_cleaning` block appears only when a text rule (`strip_quoted_header`, `strip_signature`, `strip_disclaimer`) is enabled.
- **State file:** `state.json` v2 as described in Item 3, plus `state.json.bak` and quarantined `state.json.corrupt-<timestamp>`.
- **Run manifest:** `RUNS_DIR\<YYYYMMDD_HHMMSS>_<pid>.json` with tool version, arguments, `adhoc`, `state_will_be_saved`, `state_saved`, `status` (`ok`, `completed_with_failures`, `fatal`, `locked`, `timeout`), `exit_code`, duration, per-folder counts and window, `watermark_advanced`, and up to 50 failures (EntryID and reason). Contains no message content.
- **Logs:** `LOG_DIR\outlook_export.log`; lines carry EntryIDs, property names, counts and error text, never subjects, senders, recipients or bodies (a test enforces this).

### Commands

```bash
# Pre-flight (run once, interactively, as the user that will run the scheduled task)
python outlook_export.py --check

# Normal recurring run (what Task Scheduler should run)
python outlook_export.py

# Ad hoc pull that does not change state
python outlook_export.py --start 2026-08-11 --end 2026-08-18 --folders inbox --sender morgan

# Ad hoc run that is allowed to save state
python outlook_export.py --start 2026-08-01 --update-state

# Install
pip install -r requirements.txt
pip install -r requirements-html.txt     # optional html2text (GPL-3.0-or-later)

# Tests
pip install -r requirements-dev.txt
python -m pytest -q
```

### Current Implementation Status

- **Works (verified with fakes and CI, no real Outlook):** everything described in section 5.
- **Real Windows and Outlook (user-reported, section 25):** `--check` passed: pywin32 import, Outlook connection, both folders read (inbox 4942 items, sent 1221 items), output, state, manifest and lock locations usable. No export has been run there yet.
- **Partially verified:** CI runs the full test suite on Windows with real `pywin32` installed, which also exercises the Windows process-check code in `ops.pid_alive`; nothing exercises a real Outlook.
- **Not merged:** this handoff file exists only on the working branch.
- **Not implemented / not done:** the proposed package split into `outlook_to_md/`; support for folders other than Inbox and Sent Items; attachment content extraction; any real-mailbox run; log shipping or alerting beyond exit codes.

---

## 8. Files and Artifacts

| File / Artifact | Type | Purpose | Current Status | Important Notes |
|---|---|---|---|---|
| `outlook_export.py` | Python source | CLI, CONFIG, state, writer, loop, `main()`, `run_check()` | On `master` | About 930 lines; `__version__` 0.5.0 |
| `outlook_adapter.py` | Python source | All Outlook COM access, `MailRecord`, address resolution | On `master` | Only module allowed to use COM names |
| `body_cleaning.py` | Python source | HTML conversion and cleaning rules | On `master` | No Outlook dependency |
| `ops.py` | Python source | Logging, `RunLock`, `Watchdog`, manifests, exit codes | On `master` | |
| `tests/conftest.py` | Test support | Isolates output/state/log/runs/lock paths per test | On `master` | Autouse fixture |
| `tests/fakes.py` | Test support | Fake Outlook objects (`FakeMailItem`, `FakeNamespace`, ...) | On `master` | Extend for new Outlook scenarios |
| `tests/test_cleaning.py` | Tests | Original 8 cleaning tests | On `master` | Uses sanitized example names |
| `tests/test_cleaning_pipeline.py` | Tests | False-positive regressions, removals, export integration | On `master` | |
| `tests/test_export_integrity.py` | Tests | Filenames, YAML validity, body failures, atomic writes | On `master` | |
| `tests/test_state_sync.py` | Tests | State, watermark, ad hoc runs, date bounds | On `master` | |
| `tests/test_adapter.py` | Tests | Sender/recipient resolution, boundary enforcement | On `master` | Includes AST check that only the adapter uses COM names |
| `tests/test_operations.py` | Tests | Logging, lock, watchdog, manifests, exit codes, `--check`, packaging, license, html2text opt-in | On `master` | |
| `requirements.txt` | Config | Runtime dependency (`pywin32` on Windows) | On `master` | No `html2text` by design |
| `requirements-html.txt` | Config | Opt-in `html2text` | On `master` | Comment states GPL-3.0-or-later |
| `requirements-dev.txt` | Config | Dev/test dependencies including `html2text` | On `master` | |
| `pyproject.toml` | Config | Metadata, version 0.5.0, `requires-python >=3.9`, extras `html` and `dev`, MIT license | On `master` | A test keeps it consistent with other files |
| `.github/workflows/ci.yml` | CI | Matrix test run | On `master` | Includes the two without-`html2text` jobs |
| `LICENSE` | License | MIT, holder `Alex Lyakhovich`, 2026 | On `master` | Holder line intentionally unchanged by the history rewrite |
| `README.md`, `docs/admin_manual.md`, `docs/user_manual.md` | Documentation | Usage, configuration, operations, security, troubleshooting | On `master` | Admin manual states version 1.5 (tool version 0.5.0) |
| `.gitignore` | Config | Ignores generated output, state, logs, locks, raw copies | On `master` | |
| `SESSION_HANDOFF_2026-10-06.md` | Handoff record | This file | Committed on branch `claude/vigilant-mccarthy-rxubsu` only; not on `master`; no PR | Intentionally omits the removed names |
| `original-history.bundle` | Git bundle | Backup of the pre-rewrite history | Exists only in the session's scratch area (`/tmp/claude-0/-home-user-outlook-To-MD/ef5cf384-9c17-566c-87c8-4b7959fafd20/scratchpad/`) | Ephemeral; contains the removed names; the next session cannot rely on it |

---

## 9. Important Content From Files or Artifacts

### `outlook_export.py`

**Purpose:** entry point and orchestration.
**Important contents:** CONFIG dictionary; `load_state`/`save_state` with quarantine and `.bak`; `is_adhoc_run`; `resolve_date_bounds` (`--end` inclusive); `export_item` (reads through the adapter, filters, cleans, writes); `process_folder` (counters, watermark rules, `failures` details); `validate_config`; `lock_stale_seconds`; `run_check`; `main(argv=None)` returns an exit code; `run_export` handles lock, watchdog, state and manifest.
**Decisions or facts derived from it:** see D-05 to D-07, D-11, D-12.
**What the next AI may need to inspect directly:** `process_folder` for exact counter keys (`written`, `dupes_skipped`, `filtered_out`, `filtered_unresolved_sender`, `non_mail_skipped`, `failed`, `failures`, `window`, `watermark_advanced`).

### `outlook_adapter.py`

**Purpose:** isolate Outlook.
**Important contents:** constants (`OUTLOOK_FOLDER_IDS` inbox 6, sent 5; `OL_MAIL_ITEM_CLASS` 43; recipient types To 1, CC 2, BCC 3; MAPI property tags `0x5D01001F` sender SMTP on the message, `0x39FE001E` SMTP on an address entry, `0x7FFE000B` attachment hidden, `0x3712001E` attachment Content-ID); `resolve_sender`, `resolve_recipient_smtp`, `read_recipients`, `read_body` (HTML read only when plain body is empty), `read_attachments`, `read_envelope`, `read_content`, `query_folder` (window applied in Python, stops at the first item older than the start, yields undatable items, raises `EmptyEnumeration` if a folder reports items but yields none), `clock_value`, `preflight`, `connect`.
**What the next AI may need to inspect directly:** the two property tags and `_SMTP_RE` validation, which are the parts most likely to need adjusting after real Exchange testing.

### `body_cleaning.py`

**Purpose:** HTML conversion and cleaning.
**Important contents:** `Removal`, `CleaningResult` (`review_recommended`), rules `find_quoted_thread`, `find_signature`, `find_disclaimer`; `clean_text(text, options, mode, subject)`; `html_to_text`; `HAVE_HTML2TEXT`. Quoted-thread logic: markers are Original Message lines, header blocks (From plus at least two more header lines, several languages), and `On ... wrote:` style attributions (several languages); forwards are retained (subject starting `FW:`, `Fwd:`, `WG:`, `TR:`, `RV:`, `ENC:`, or a "Forwarded message" line); bottom-posted or inline replies are retained; quote with no new text above is retained. Signature logic: sign-off line or `--` or mobile footer, high confidence only if at most 8 non-blank lines follow and none reads like prose (`SIG_MAX_LINES_HIGH = 8`, medium up to 15 lines and at most one prose line). Disclaimer logic: paragraph with at least 2 keyword hits and at least 12 words; high only if at the very end and containing a boilerplate phrase.
**Decisions or facts derived from it:** D-02, D-03, D-04.
**What the next AI may need to inspect directly:** the constants and marker lists, which are the place to add organization-specific wording.

### `ops.py`

**Purpose:** unattended-run plumbing.
**Important contents:** `EXIT_OK/FATAL/FAILURES/LOCKED/TIMEOUT` = 0/1/2/3/4; `RunLock` (O_CREAT|O_EXCL, stale when the process is gone on the same host or older than the stale limit, release only removes its own lock); `Watchdog` and `hard_exit` (`os._exit`); `setup_logging`/`teardown_logging`; `write_manifest`; `atomic_write_text`; `pid_alive` (ctypes path on Windows).
**What the next AI may need to inspect directly:** `pid_alive` on a real Windows machine (it errs toward "alive" when unsure).

### `docs/admin_manual.md`

**Purpose:** administrator reference.
**Important contents:** installation, configuration table, CLI table, output structure and sender/recipient fields (section 5.1), cleaning behavior (section 6), sync behavior (section 7), scheduling and unattended operation (section 8: Task Scheduler steps, exit codes, logs, manifests, lock, time limit), security, limitations, troubleshooting.
**What the next AI may need to inspect directly:** all of it before editing behavior, because docs and code are meant to stay in sync.

### `.github/workflows/ci.yml`

**Purpose:** CI matrix. Windows and Ubuntu, Python 3.9 and 3.12 with `html2text`, plus Ubuntu and Windows Python 3.12 without it (`include` entries). Includes a step that asserts `html2text` presence matches the job.

---

## 10. Requirements

### Functional Requirements

- FR-01: Export Inbox and Sent Items to one Markdown file per message with YAML frontmatter.
- FR-02: Incremental sync using a persisted watermark with EntryID deduplication and an overlap window.
- FR-03: Filters for date range, sender and subject; composable CLI flags.
- FR-04: Optional cleaning of quoted threads, signatures, disclaimers, inline signature images and tracking pixels, with an audit trail.
- FR-05: Resolve sender SMTP addresses through Exchange with defensive fallbacks.
- FR-06: Safe to run repeatedly and unattended, with visible failures and automatic retry of failed items.

### Non-Functional Requirements

- **Reliability and data integrity:** no silent loss of messages or body content; failed items retried; atomic writes.
- **Auditability:** every removal recorded; exports are processed representations, not forensic copies.
- **Maintainability and testability:** Outlook isolated so most logic runs on any platform; tests use fakes.
- **Security and privacy:** logs and manifests contain no message content; no mailbox content or state files committed.
- **Compatibility:** Windows with classic Outlook; Python 3.9+ (tentative).
- **Dependencies:** no unnecessary frameworks; a GPL package must not be a default install.

### User Preferences

From the user's standing configuration: Senior IT Project Manager; wants structured responses (headings, tables), an executive summary first for complex topics, explicit risks, trade-offs, and 2 to 3 options with a recommendation when asked for one; mid-to-senior technical depth with attention to governance and change management; targeted clarifying questions before deep analysis when requirements are ambiguous; professional, direct tone; no emojis; avoid the words "leverage", "optimize", "innovative", "transform", "seamless"; replace em dashes with a period or comma. Observed working pattern in this session: the user gives one explicit instruction at a time ("Start Improvement N", "Open a pull request", "subscribe to the PR", "merge the PR") and expects the assistant to wait for each.

---

## 11. Constraints

- **No real Outlook in the session environment:** all Outlook behavior was tested against fakes, apart from the single user-run `--check` reported in section 25. Practical effect: the Windows validation list in section 18 is mandatory before trusting the tool.
- **GitHub access limits:** the session could create and merge pull requests and push branches, but a branch deletion over Git returned HTTP 403, and the GitHub tool set has no branch deletion. Practical effect: the stale remote branch must be deleted by the user.
- **GitHub keeps pull request refs:** the old commits behind `refs/pull/1/head` and `refs/pull/2/head` cannot be changed by the assistant.
- **Outlook security prompt:** programmatic access may trigger a dialog that blocks COM calls; an unattended task would hang without the watchdog. Practical effect: run `--check` interactively first and confirm organizational trust settings.
- **Task Scheduler:** must run in the user's logged-on context because Outlook automation is interactive-session dependent.
- **Licensing:** `html2text` is GPL-3.0-or-later; an organization may restrict its use.

---

## 12. Findings and Analysis

### Finding F-01: Filename collisions silently overwrote messages
**Finding:** the original filename was `timestamp(seconds)_folder_slug.md` with no unique component, and every EntryID was marked processed after writing.
**Evidence:** `write_markdown` in the original `outlook_export.py`; two messages with the same second and subject produce one file.
**Why it matters:** permanent silent loss, no retry.
**Confidence:** High.

### Finding F-02: Unreadable bodies were exported as empty files and marked processed
**Finding:** `get_body_text` swallowed exceptions and returned an empty string.
**Evidence:** `except Exception: pass` blocks; `process_folder` marked the entry processed regardless.
**Why it matters:** permanent silent loss.
**Confidence:** High.

### Finding F-03: Invalid YAML for some subjects
**Finding:** `yaml_escape` escaped only double quotes. A backslash or newline in a subject produced invalid YAML.
**Evidence:** probe of the original function with a subject containing a backslash, quotes and a newline.
**Confidence:** High.

### Finding F-04: BCC recipients landed in `cc`
**Finding:** `r.Type == 1` went to To, everything else to CC.
**Confidence:** High.

### Finding F-05: Ad hoc runs corrupted the sync baseline; docs contradicted code
**Finding:** the manual said `--start` does not update `state.json`, but the code always saved state and set the watermark to the newest written message, possibly backward, with filtered-only data.
**Why it matters:** a `--sender` run could advance the baseline past unexported mail from other senders.
**Confidence:** High (code reading).

### Finding F-06: Original cleaning truncated to end-of-message on the first pattern match
**Finding:** probes of the original `clean_body` with all three text options: a message beginning with `Thanks,` followed by content became empty; a bottom-posted reply became empty; a forward with a four-line header kept content but one with a different header layout lost it; a lone `--` separator and an underscore rule cut the body; a keyword-dense legal paragraph in the middle was removed.
**Why it matters:** silent loss of meaningful content when cleaning is on.
**Confidence:** High (observed outputs).

### Finding F-07: Exchange senders became display names
**Finding:** `SenderEmailAddress` for Exchange senders is an X500 path with no `@`, so the original code fell through to the display name, which also broke address-based sender filters.
**Confidence:** High for the code path; frequency in a real tenant is Unknown.

### Finding F-08: Date-handling defects
**Finding:** `--end YYYY-MM-DD` resolved to midnight at the start of that day, excluding the whole day; the Restrict string used `%H:%M %p`, producing values like `14:30 PM`.
**Confidence:** High for `--end`; Medium for the Restrict string (Outlook's parsing is unverified).

### Finding F-09: Other defects
**Finding:** `processed_ids` was trimmed with `list(set)[-2000:]` (arbitrary eviction); a 10-minute overlap misses late-syncing cached-mode mail; no per-item error isolation; non-atomic state writes; no logging, exit codes, lock or timeout.
**Confidence:** High.

### Finding F-10: html2text is GPL-3.0-or-later
**Finding:** confirmed from the installed package's metadata (`License-Expression: GPL-3.0-or-later`) and its COPYING file.
**Confidence:** High.

### Finding F-11: A history rewrite cannot fully purge GitHub
**Finding:** GitHub holds pull request refs for merged pull requests.
**Evidence:** `git ls-remote origin` listed `refs/pull/1/head` and `refs/pull/2/head` at the old commits after the rewrite.
**Confidence:** High for the refs; the visible-diff consequence is inferred, not viewed.

### Finding F-12: An empty enumeration was reported as a clean run

**Finding:** on the user's real Windows mailbox the first ad hoc export returned zero items while Outlook held 22 messages for the same days, and the run logged `Run finished cleanly`.
**Evidence:** the folder summary line showed the correct window (`2026-10-05 00:00:00 -> 2026-10-07 00:00:00`) and `written=0 dupes_skipped=0 filtered_out=0 non_mail_skipped=0 failed=0`. A diagnostic script on the same machine showed `Items.Restrict` with the tool's exact date string reported `Count = 22`, and an unfiltered Python loop over the newest-first folder also found 22 (all class 43 mail). The user's tool run therefore never received those items from the filtered collection. See section 25.2.
**Why it matters:** with a stateful run this would have advanced the watermark over mail that was never exported (permanent skip). It is the silent-loss class the project exists to prevent.
**Confidence:** High for the symptom and for the fix path (the Python loop is verified on that machine); Low for the exact mechanism, because the diagnostic read only `Count` on the filtered collection and never enumerated it.

### Finding F-13: pywin32 mislabels Outlook date values

**Finding:** `ReceivedTime` values arrive as `pywintypes.datetime` with `tzinfo=TimeZoneInfo('GMT Standard Time', True)` (London) on a machine whose Python reports Eastern time.
**Evidence:** step 1 of the diagnostic (section 25.2): newest item `2026-10-06 19:05:33.386` labelled London time.
**Why it matters:** the tool wrote the label into the frontmatter `date` via `isoformat()`, so exported dates carried a wrong UTC offset.
**Confirmed:** the user's real export (section 25.5) showed every `date:` with `+00:00` while Outlook displayed the newest message as `Tue 10/6/2026 7:05 PM` and the file read `19:05:33`. The clock value is local Eastern time; only the label is wrong.
**Resolution:** D-23, commit `f89ad57` (working branch, not merged).
**Confidence:** High.

### Finding F-14: The Inbox item count changed between checks

**Finding:** `--check` reported inbox 4942 items and sent 1221 items at 2026-10-06 23:35 local time, and inbox 4891 and sent 1216 at 2026-10-07 00:12 (about 40 minutes later).
**Evidence:** section 25 and the user's log.
**Why it matters:** if the user did not delete or archive mail, an Exchange retention or auto-archive policy may be removing messages, and the tool cannot export mail that is gone before a run reaches it. The cause is not known.
**Confidence:** High for the count change; Unknown cause.

---

## 13. Problems Encountered

### Problem P-01: Remote branch deletion refused
**Description:** `git push origin --delete claude/vigilant-mccarthy-rxubsu` failed twice.
**Observed symptoms:** `HTTP 403`, `RPC failed`, "remote end hung up unexpectedly", while a push of normal commits worked. The proxy status showed no relay failures.
**Likely cause:** the session's Git credentials lack permission to delete branches. Not confirmed.
**Confirmed cause, if known:** Unknown beyond the 403.
**Attempts made:** one retry; read the access documentation (suggests reconnecting GitHub or adjusting app permissions).
**Current status:** unresolved. The branch was fully merged and harmless when this failed; it now also carries the handoff file commit.
**Recommended next diagnostic step:** the user deletes it from the GitHub pull request page or from their own clone.

### Problem P-02: Stop-hook warning about an unpushed commit
**Description:** a hook reported one unpushed commit on the working branch.
**Likely cause (confirmed):** a `git pull origin master` while still on the working branch fast-forwarded it to GitHub's merge commit, so the local branch was one commit ahead of its remote.
**Attempts made:** switched to `master` and reset the local branch ref to its remote tip; no push was needed.
**Current status:** resolved. Lesson: do not pull `master` into the working branch after a merge; check out `master` instead.

### Problem P-03: Old commits still reachable on GitHub
**Description:** see F-11.
**Current status:** unresolved by design (outside the assistant's reach).
**Recommended next diagnostic step:** the user decides between a GitHub Support sensitive-data removal request or recreating the repository.

### Problem P-04: A pull request creation failed once because of a mistyped owner name
**Description:** the first attempt used `lyakhov` instead of `lyakov` and was refused as an unconfigured repository.
**Current status:** resolved; the correct owner is `lyakov`.

### Problem P-05: Every `--check` line is printed twice

**Description:** in the user's Windows output (section 25) each `[OK]` line appears once plain and once with a timestamp and `INFO`.
**Observed symptoms:** duplicate console lines; the log file only has the timestamped copy.
**Likely cause (code reading, not yet fixed):** `run_check` in `outlook_export.py` prints each line and also logs it, and the console log handler writes the log line to stderr as well.
**Current status:** fixed in commit `3012a24` on the working branch `claude/vigilant-mccarthy-rxubsu` (not merged to `master`, no pull request yet). `ops.setup_logging` gained a `console` parameter; `--check` passes `console=False`, so the console shows one `[OK]`/`[FAIL]` line per item and the log file keeps the timestamped copy. If the log file cannot be opened the console handler is added anyway. Five regression tests were added (214 tests total).
**Recommended next step:** merge the fix only if the user asks. The fix commit is separate from the two handoff-record commits on the same branch, so it can be cherry-picked onto a fresh branch off `master` if a pull request without the handoff file is wanted (that needs a second branch name, which needs the user's permission).

### Problem P-06: First real-mailbox export returned zero messages

**Description:** see F-12.
**Observed symptoms:** `written=0 ... failed=0`, `Run finished cleanly`, 22 messages in Outlook for the window.
**Likely cause:** the filtered `Items.Restrict` collection yielded no items to the tool's `iter()`/`next()` loop even though its `Count` was 22. Not confirmed.
**Confirmed cause, if known:** Unknown. The date string, the regional format and the mailbox were ruled out by the diagnostic.
**Attempts made:** diagnostic script (section 25.2); fix in commit `c6e8ab6` (Python-side window, empty-enumeration guard).
**Current status:** resolved and verified on the user's Windows machine (2026-10-07 00:51 local): the rerun logged `scanned=23 newest_seen=2026-10-06T19:05:33.386000 ... written=22 ... failed=0` and produced 22 files, matching Outlook's count of 22 (section 25.4).
**Recommended next diagnostic step:** the user pulls the branch and reruns `python outlook_export.py --start 2026-10-05 --end 2026-10-06 --folders inbox`; expect `scanned` of at least 22, `written=22` (or fewer if filters apply) and no failures.

---

### Problem P-07: Connection to Outlook failed from an Administrator shell

**Description:** the first rerun on the fixed code failed before reading any mail.
**Observed symptoms:** `pywintypes.com_error (-2147221021, 'Operation unavailable')` then `(-2146959355, 'Server execution failed')` from `Dispatch("Outlook.Application")`, logged as `Run failed with an unexpected error` with a full traceback.
**Likely cause:** the program ran in an elevated (Administrator) PowerShell while Outlook runs as a regular user.
**Confirmed cause:** yes, by the user: opening a normal shell and rerunning succeeded (section 25.3).
**Attempts made:** the assistant suggested checking whether Outlook was running and whether the shell was elevated.
**Current status:** resolved for manual runs. For scheduled runs the Task Scheduler setting "Run with highest privileges" must stay off (documented). A clearer error message was added in commit `f89ad57` (D-24).
**Recommended next diagnostic step:** none; when scheduling, test the actual task and confirm it runs under the same user without elevation.

## 14. Open Questions

- **Q-01:** Does an employer or other party own this code or need to approve the MIT license? **CLOSED 2026-10-09: the user reported the employer approved.** (User statement; no document seen.)
  - Why it matters: copyright ownership determines who may license it.
  - Who may know: the user.
  - Current assumption: none; the user named themselves as holder.
- **Q-02:** Should the old commits retained behind pull requests #1 and #2 be removed (GitHub Support request or repository recreation)?
  - Why it matters: the real names remain reachable.
  - Who may know: the user.
  - Current assumption: not decided.
- **Q-03:** How do the exports behave on the real mailbox (date filter parsing, `ReceivedTime` timezone label, sender resolution rate)?
  - Why it matters: exports have never been exercised on a real mailbox. Only `--check` has run (section 25); it showed no security prompt in an interactive session.
  - Who may know: the user, after running on Windows.
  - Current assumption: the code is correct on the points listed in section 18.
- **Q-04:** Is Python 3.8 support needed?
  - Why it matters: the minimum was changed to 3.9 without discussion.
  - Current assumption: not needed.
- **Q-05:** Should commit authorship metadata (the user's own name and email addresses) be altered?
  - Why it matters: only relevant if the repository becomes public.
  - Current assumption: no; it was left unchanged because it is the owner's identity.
- **Q-06:** What cadence and scope will the scheduled task use (folders, filters, cleaning flags)?
  - Current assumption: default recurring run with no flags and cleaning off.
- **Q-08:** What time does Outlook display for the newest Inbox message that the diagnostic reported as `2026-10-06 19:05:33`?
  - Why it matters: it decides whether the clock value is local Eastern time (only the label is wrong) or real UTC, which changes how the frontmatter `date` must be corrected (F-13, D-22).
  - Who may know: the user (read the time in the Outlook UI). Asked on 2026-10-07.
  - **ANSWERED (2026-10-07):** Outlook displayed `Tue 10/6/2026 7:05 PM`, and the exported file read `19:05:33`, so the clock value is local Eastern time and only the label was wrong (F-13).
- **Q-07:** How far back should the first stateful export reach?
  - Why it matters: a normal first run (no ad hoc flags) uses `DEFAULT_LOOKBACK_DAYS = 30` for both folders and then saves state; older mail would need ad hoc backfill runs.
  - Who may know: the user. Asked on 2026-10-07.
  - **ANSWERED (2026-10-07):** the user chose 7 days. The first stateful run therefore starts at 2026-09-30 (session date 2026-10-07). Older mail, if wanted, is backfilled later with ad hoc `--start` runs that leave the scheduled sync's state untouched. `DEFAULT_LOOKBACK_DAYS` in `CONFIG` was NOT changed (still 30); it only applies to a stateful run with no `--start`, such as after `state.json` is deleted or reset.

---

## 15. Risks

| ID | Risk | Likelihood | Impact | Mitigation / Next Action |
|---|---|---|---|---|
| R-01 | Outlook's date filtering misses mail | Occurred (zero-result run, F-12); fixed and verified once on the user's mailbox | High | The window is applied in Python with an empty-enumeration failure (commit `c6e8ab6`). The rerun exported 22 of 22 expected messages. One window on one machine; repeat with a wider window and a stateful run |
| R-02 | `ReceivedTime` from `pywin32` carries a misleading timezone label | Confirmed (F-13); fixed in commit `f89ad57` | Medium | The clock value is local time (Q-08). The frontmatter `date` now carries the machine's offset. Verified on Windows (section 25.7): dates end in `-04:00`. The one hour a year when clocks go back is ambiguous (first occurrence used) |
| R-03 | The two MAPI properties for sender resolution behave differently on the real Exchange tenant; many senders stay `unresolved` | Low (22 of 22 resolved in the first sample: 16 `message_property`, 6 `smtp_address`, 0 `unresolved`) | Medium | A larger sample (including the Sent folder and departed users) is still needed |
| R-04 | Cleaning heuristics delete or retain the wrong text on real mail | Medium | High if enabled unattended | Keep cleaning off in the scheduled task until validated on a sample; use `--keep-raw always` during a pilot |
| R-05 | Outlook security prompt blocks the scheduled task | Medium (lower after the interactive `--check` showed no prompt) | High | The user's `--check` passed in an interactive session with no prompt; the Task Scheduler context has not been tested. Test the actual scheduled task; watchdog stops hung runs (exit 4) |
| R-06 | Watchdog or lock behaves differently on real Windows (process check via ctypes) | Low | Medium | Test overlapping runs and a killed run on Windows |
| R-07 | Old real names remain reachable on GitHub via pull request refs | High | Medium (depends on audience) | Decision on Q-02 |
| R-08 | Ownership or policy blocks the MIT license | Low (Q-01 closed 2026-10-09: employer approved, per the user) | High | Keep the approval on file |
| R-09 | Existing clones of the old history diverge after the force-push | Medium | Low | Re-clone any other copy |
| R-10 | `html2text` GPL question if the project is redistributed with it | Low | Medium | It is opt-in and unbundled; keep it that way |
| R-11 | Only Inbox and Sent Items are supported; custom folders, shared mailboxes and archives are out of scope | Certain | Medium | State clearly to users; extend the adapter if needed |
| R-12 | A timed-out run loses in-memory progress (state saved only at run end) | Medium | Low | The next run repeats work idempotently; consider periodic state saves later |

---

## 16. Outstanding Work

### Immediate Next Actions

1. Section 25 shows `--check` passing and a successful 22-message ad hoc export on the user's Windows machine. The `date:` offset check (`-04:00`) is done (section 25.7).
2. DONE on 2026-10-08 (section 25.10): the first stateful export (Q-07 answered: 7 days, D-25) from a regular, non-elevated shell, in three steps. (a) Dry run, state untouched: `python outlook_export.py --start 2026-09-30`; check both folder summary lines show `failed=0` and compare each count with Outlook (Inbox and Sent Items, 2026-09-30 through today) and the new `date:` offset. (b) Only if (a) is clean: `python outlook_export.py --start 2026-09-30 --update-state`; then `(Get-Content C:\OutlookExport\state.json | ConvertFrom-Json).watermarks` should show one watermark per folder (do not paste the file: it contains EntryIDs). (c) A normal run with no flags: expect `written=0` for old mail and `dupes_skipped` greater than 0 from the 180-minute overlap re-scan, proving incremental behavior and de-duplication. Date range for step (a) and (b) is relative to the session date; recompute the start date (today minus 7 days) if run on a later day.
3. Test the real Task Scheduler task (standard privileges, same user, "Run with highest privileges" off) before relying on it.
4. Ask the user what to do with the working branch `claude/vigilant-mccarthy-rxubsu`: it now holds the handoff file and several unmerged fixes (the `--check` output fix, the Python-side date window, the date offset and connection-error messages). Options: merge it through a pull request (only if the user asks; consider whether the handoff file should be included), or cherry-pick the code commits onto a fresh branch off `master` (needs the user's permission for a second branch name). Branch deletion over Git was refused with HTTP 403 in this session.
5. Get answers to Q-01 and Q-02.

### Later Actions

- Fix whatever the Windows validation reveals (date filter, timezone handling, sender resolution, prompt handling).
- Pilot the cleaning rules on real mail with `--cleaning-mode conservative --keep-raw always`, review warnings and raw copies, then decide whether to enable `--strip-*` in the scheduled task.
- Configure Task Scheduler as described in `docs/admin_manual.md` section 8 (alert on non-zero exit codes; "Do not start a new instance").
- Update the manual version and a changelog if behavior changes.

### Optional Improvements (discussed, not required)

- Periodic state saves during long runs (R-12).
- Package split into `outlook_to_md/` modules (proposed target architecture, deliberately not done).
- Folders beyond Inbox and Sent Items; attachment content extraction (explicitly out of scope and a separate security decision).
- Central log shipping or alerting.
- Handling forwards that have an edited subject and no "Forwarded message" line (documented limitation in the admin manual, section 6.3).

---

## 17. Recommended Next-Step Sequence

1. DONE (user-reported, section 25): the `--check` output was supplied.
2. DONE (user-reported, section 25): `python outlook_export.py --check` passed on Windows in an interactive session with no prompt; folder counts looked right. Still untested: running as the actual Task Scheduler task.
3. Run `python outlook_export.py --start <date> --end <date> --folders inbox` over a small known range (ad hoc, so state is untouched). DONE once (section 25.4): the first attempt returned zero (section 25.1); the rerun on commit `0882204` exported 22 of 22. Compare the exported file count with Outlook for the same range, including a message late in the end day (checks R-01 and `--end` inclusivity). Also check the new summary fields `scanned` and `newest_seen`.
4. Inspect several files: `date` values against Outlook (R-02), `sender` and `sender_smtp_source` for internal Exchange senders (R-03), `bcc` on sent mail, and YAML validity with a parser.
5. Run a normal `python outlook_export.py` (state-saving), then a second run; confirm the second run writes nothing new and the manifest shows `watermark_advanced: true`.
6. Optionally pilot cleaning on a sample: `--strip-all --keep-raw always`, review `body_cleaning.warnings` and `.raw.txt` files.
7. Patch `outlook_adapter.py` or `outlook_export.py` for any observed discrepancy, add fake-based regression tests in `tests/fakes.py` and the matching test file, run `python -m pytest -q` with and without `html2text`, and push a branch.
8. Ask the user before opening a pull request, before merging, and before any history or remote-branch operation.
9. Update `docs/admin_manual.md` and the README for any behavior change.

---

## 18. Validation and Testing

### Tests already performed

- **Local, latest:** 235 tests passed on the working branch (commit `f89ad57`) with `html2text` installed; the without-`html2text` run was not repeated for the later commits.
- **Local, on `master`:** 209 tests passed on `master` with `html2text` installed; 208 passed and 1 was skipped without it (the skipped test requires the package). After the `--check` output fix (commit `3012a24`, working branch only) the suite has 214 tests and all passed with `html2text` installed; the without-`html2text` run was not repeated for that commit.
- **Windows with real Outlook (user-reported, 2026-10-06 23:35 local time):** `--check` passed. Details in section 25.
- **CI:** all jobs passed on pull requests #1, #2 and #3, including Windows with real `pywin32` and the without-`html2text` jobs.
- **Mutation checks:** for each improvement, the code was deliberately broken in several ways and the tests confirmed to fail (for example: dropping the unresolved-filter counter, disabling the recipient cache, treating a dead PID as alive, removing the token check on lock release, returning exit 0 on failures, letting `--check` quarantine a corrupt state file, making ad hoc runs take the lock). One mutation (removing a guard already covered by a surrounding `try/except`) survived because it was behaviorally equivalent.
- **History rewrite verification:** see Item 10.
- **Performance probe:** cleaning a 2.4 MB body took about 0.3 seconds.

### Tests still required (need a Windows machine with Outlook)

- Date window correctness for a known range, including the whole end day and a non-US regional setting.
- Timezone label on `ReceivedTime` values.
- Sender resolution on internal Exchange mail, including a departed user, and the rate of `unresolved`.
- `--resolve-recipients` speed and correctness on a small range.
- Security-prompt behavior when run as a Task Scheduler task (no prompt appeared during the interactive `--check`) and the watchdog (exit code 4, manifest status `timeout`, lock released).
- Overlapping scheduled runs (exit code 3) and recovery from a killed run (lock taken over).
- Cleaning quality on real messages (replies, forwards, signatures, disclaimers, non-English mail).

### Acceptance criteria

- **Explicit (from the user's prompt and decisions):** no silent content loss; deterministic and auditable cleaning with conservative handling of uncertainty; incremental sync reliability; testability off Windows.
- **Inferred (label as such):** a clean `--check`; consecutive runs produce no duplicates; failed items appear in the manifest and are retried; exit codes are usable for Task Scheduler alerting.

---

## 19. Important Exact Values

- Repository: `lyakov/outlook-To-MD` (`https://github.com/lyakov/outlook-To-MD`); local path `/home/user/outlook-To-MD`
- Default branch: `master`; local `master` at `db0770d`
- Working branch: `claude/vigilant-mccarthy-rxubsu`, `master` plus one commit that adds this file (its earlier tip `16c041d` is an ancestor of `master`)
- Pull requests: #1 (hardening, merged), #2 (MIT license, merged), #3 (html2text opt-in, merged)
- Old GitHub refs still holding the pre-rewrite commits: `refs/pull/1/head`, `refs/pull/2/head`
- Tool version: `0.5.0` (`__version__` in `outlook_export.py`, `version` in `pyproject.toml`; a test keeps them equal)
- Python: `>=3.9`; CI matrix 3.9 and 3.12
- State file version: `2`; default state path `C:\OutlookExport\state.json`
- Output filename pattern: `{YYYYMMDD_HHMMSS}_{folder}_{slug}_{entryid8}.md`
- Raw copy suffix: `.raw.txt`
- Overlap default: `OVERLAP_BUFFER_MINUTES = 180`; lookback `DEFAULT_LOOKBACK_DAYS = 30`; run timeout `RUN_TIMEOUT_MINUTES = 60`; check timeout 120 s; lock stale margin 15 min
- Exit codes: 0 clean, 1 fatal, 2 finished with failures, 3 lock held, 4 time limit
- MAPI tags: `http://schemas.microsoft.com/mapi/proptag/0x5D01001F` (sender SMTP on message), `.../0x39FE001E` (SMTP on address entry), `.../0x7FFE000B` (attachment hidden), `.../0x3712001E` (attachment Content-ID)
- Outlook constants: Inbox folder 6, Sent Items 5, MailItem class 43, recipient types To 1 / CC 2 / BCC 3
- License: MIT, `Copyright (c) 2026 Alex Lyakhovich`
- Fictional example identities: `Taylor Morgan`, `taylor.morgan@example.com`, `Alex Rivera`, `Atlas`, `Example Corp`
- Dependency licensing: `html2text` GPL-3.0-or-later (opt-in); `pywin32` required on Windows

---

## 20. Terminology and Naming

| Term | Meaning |
|---|---|
| EntryID | Outlook's per-item identifier; used for deduplication and the filename hash. It can change if an item moves folders. |
| Watermark | Per-folder timestamp up to which a scan finished with no failures; stored in `state.json`. |
| Overlap window | Minutes subtracted from the watermark on the next run to catch late-arriving mail. |
| Ad hoc run | A run narrowed on the command line (`--start`, `--end`, `--sender`, `--subject`); does not save state unless `--update-state`. |
| X500 | Exchange legacy distinguished name (`/O=...`) that appears instead of an SMTP address for Exchange senders. |
| `sender_smtp_source` | Frontmatter field naming how the sender address was found, or `unresolved`. |
| Conservative / aggressive | Cleaning modes: high-confidence only / high and medium. |
| Raw copy | `<file>.raw.txt` containing the body before cleaning. |
| Manifest | One JSON file per run in `RUNS_DIR`. |
| Adapter | `outlook_adapter.py`, the sole module that touches Outlook COM objects. |
| `MailRecord` | Plain-data representation of one message returned by the adapter. |
| History rewrite | The `git filter-repo` operation that changed all commit SHAs to remove real names. |

---

## 21. Superseded or Rejected Approaches

**Approach:** truncate the body from the first signature, quote or disclaimer match to the end of the message (the original cleaning design).
**Why it was considered:** simple regexes.
**Why superseded:** deleted content in realistic cases (F-06).
**Do not reintroduce unless:** a replacement preserves the "propose, then decide, with confidence and audit" structure.

**Approach:** make `sender` null for unresolved senders.
**Why considered:** cleaner data for consumers.
**Why rejected:** breaks existing consumers; `sender_smtp_source` carries the information instead.
**Do not reintroduce unless:** the user agrees to a breaking schema change.

**Approach:** treat CONFIG-level filters as ad hoc (no state saving).
**Why rejected:** a permanently filtered recurring job would never save state.
**Do not reintroduce unless:** a separate state file per filter set is added.

**Approach:** narrow property-read exceptions to `pywintypes.com_error`.
**Why rejected:** cannot be validated off-Windows; risks making recoverable failures block the watermark (D-09).
**Do not reintroduce unless:** validated on a real machine.

**Approach:** save raw copies as `message.raw.md` for every message.
**Why rejected:** double indexing and storage; replaced by `.raw.txt` only when needed.

**Approach:** keep `html2text` as a default dependency.
**Why superseded:** GPL-3.0-or-later; made opt-in (D-16).

**Approach:** split into an `outlook_to_md/` package.
**Why not done:** larger change than needed; flat modules chosen (D-13).
**Do not reintroduce unless:** the project grows enough to justify it.

**Approach:** filter by date with Outlook's `Items.Restrict` and a formatted date string.
**Why it was considered:** it is the documented Outlook way and should be efficient.
**Why superseded:** the filtered collection produced nothing in the tool on a real mailbox, and date strings depend on regional settings (D-20).
**Do not reintroduce unless:** a replacement is shown on a real mailbox to enumerate correctly, and an empty enumeration is still treated as a failure.

**Approach:** squash-merge pull requests.
**Why not used:** merge commits keep one commit per improvement (D-18).

---

## 22. User Instructions for Continuing Work

- Do **not** open a pull request unless the user asks. Do **not** merge unless the user asks. In this session the user issued each of these separately.
- After a pull request is merged: unsubscribe from its activity and cancel any pending check-in reminder.
- Branch naming: develop on the designated working branch name `claude/vigilant-mccarthy-rxubsu`; since its pull requests are merged, restart it from the latest `master` for follow-up work instead of stacking commits on merged history (`git fetch origin master && git checkout -B claude/vigilant-mccarthy-rxubsu origin/master`). The remote branch currently holds `master` plus a single commit that adds this handoff file; to start fresh work, base the new work on `master` (use a new branch name, or reset this branch only if the user agrees to drop the handoff commit).
- Pull request bodies and commit messages carry the environment's attribution lines (a `Co-Authored-By` trailer and a "Generated with Claude Code" footer). Follow the instructions in the new environment for exact wording.
- Use the fictional example identities from section 19 for any new examples. Never write the original real names into tracked files.
- Respect the user's style preferences from section 10 (structured, direct, no emojis, no em dashes, avoid the listed words).
- Treat destructive or outward actions (force-push, history changes, deletions) as requiring the user's explicit instruction.

---

## 23. Information the Next AI Must Not Assume

- The next AI may not have access to the repository files, the scratch-area backup bundle, or the session's tools.
- The repository may have changed since `db0770d`; run `git fetch` and inspect before editing.
- Against a real Outlook (user-reported, section 25): `--check` passed; a first ad hoc export returned zero messages; a diagnostic script was run; a rerun on commit `0882204` exported 22 of 22 Inbox messages for 2026-10-05 and 2026-10-06 with 22 of 22 senders resolved. The later commit `f89ad57` (date offset, clearer connection errors) is unverified on Windows. No stateful run, no Sent Items export, no cleaning run, no attachments check and no Task Scheduler run has been verified. Do not describe Outlook, Exchange or Task Scheduler behavior as verified beyond that.
- The mechanism that made the filtered collection yield nothing is unexplained. Do not assume it was the date string.
- The cleaning rules have only been tested on constructed samples.
- The MIT license's ownership has not been confirmed (Q-01).
- Old commits containing the removed names may still be reachable on GitHub (Q-02).
- Any other clone made before the history rewrite has diverged history; do not push it.
- The working branch `claude/vigilant-mccarthy-rxubsu` has not been deleted and now carries the handoff file commit; it is not merged.
- Credentials, tokens and the owner's email addresses are intentionally not recorded here.
- The manual's version number (1.5) and the tool version (0.5.0) are not the same thing.

---

## 24. Continuation Prompt for the Next AI

> You are continuing work on **outlook-To-MD** (`github.com/lyakov/outlook-To-MD`), a Python tool that exports Microsoft Outlook Inbox and Sent Items to Markdown files with YAML frontmatter for LLM ingestion, intended to run unattended through Windows Task Scheduler.
>
> Read the entire Session Handoff Record before taking action.
>
> The current objective is to get the tool validated on a real Windows machine with Outlook and, if the user approves, ready for scheduled use.
>
> The work currently stands at: all five approved improvements, an MIT license and the opt-in `html2text` change are merged to `master` (local `master` was at `db0770d`), 209 tests pass locally and CI is green on Windows and Linux, and the user-reported `--check` passed on a real Windows and Outlook machine (inbox 4942 items, sent 1221 items), but no export has ever been run against a real mailbox.
>
> Your immediate task is to ask the user to update to commit `f89ad57` or later (their network blocks `git clone` from GitHub, so a zip of the branch was used before), rerun the small ad hoc export from a regular, non-elevated shell, and confirm the `date:` values now end in `-04:00` (they previously read `+00:00`); then settle Q-07 (how far back the first stateful export should reach), run the first stateful export, and test the real Task Scheduler task (section 17).
>
> Preserve the following confirmed decisions: cleaning is conservative by default; ad hoc CLI runs do not change `state.json` unless `--update-state`; `sender` keeps its old meaning and `sender_smtp_source` explains it; all Outlook access stays in `outlook_adapter.py`; `html2text` stays opt-in; exit codes are 0 clean, 1 fatal, 2 finished with failures, 3 lock held, 4 time limit; do not add original real names back into any tracked file; use merge commits and pin the head SHA when merging.
>
> Do not assume: that any Outlook, Exchange, regional-setting or Task Scheduler behavior is verified; that the license ownership is confirmed; that the old commits behind pull requests #1 and #2 are gone from GitHub; that the working branch `claude/vigilant-mccarthy-rxubsu` has been deleted or merged (it carries only this handoff file); or that you have the original session's files or tools.
>
> Before making major changes, verify: the current state of `master` with `git fetch` and `git log`; the Windows results from the user; and that tests pass with and without `html2text` (`python -m pytest -q`).
>
> Do not open a pull request, merge, force-push, delete a branch or rewrite history unless the user explicitly asks. Start new work from a fresh branch off `master`.
>
> Continue from the "Recommended Next-Step Sequence" unless the user gives different instructions.

---

## 25. Addendum: Windows `--check` result (user-reported)

- **Source:** pasted into the session by the user on 2026-10-07. The check ran on 2026-10-06 at about 23:35 local time (time zone of the user's machine not stated). The assistant did not observe the machine; treat this as user-reported.
- **Command (inferred from the output, not stated by the user):** `python outlook_export.py --check`, run interactively on Windows with classic Outlook.
- **Result:** `Check passed.`

Output, each line shown once (see P-05: every line appeared twice, once plain and once timestamped):

```text
[OK] outlook_export 0.5.0
[OK] Outlook connection; inbox: 4942 items, sent: 1221 items
[OK] output folder writable: C:\OutlookExport\markdown
[OK] state file readable: C:\OutlookExport\state.json (watermarks: none yet; remembered ids: none)
[OK] run manifests folder usable: C:\OutlookExport\runs
[OK] lock file folder usable: C:\OutlookExport
Check passed.
```

**What this establishes**
- `pywin32` imports and connects to Outlook on the user's machine; both default folders are readable (inbox 4942 items, sent 1221 items).
- The log timestamps show the Outlook connection and folder read took about 4 seconds (23:35:33 to 23:35:37). No security prompt blocked it, so programmatic access worked in that interactive session.
- All default paths under `C:\OutlookExport` are usable; no state file existed yet (`watermarks: none yet`), so the first stateful run starts fresh.
- Tool version 0.5.0 was the version running.

**What it does not establish**
- Nothing was exported, so date-window handling, `date:` timestamps and timezone labels, sender resolution, recipients, cleaning and `--end` inclusivity are all still unverified.
- It ran in an interactive session, not as a Task Scheduler task, so behavior under the scheduled-task user and logon settings is unverified.
- It does not show the Outlook version or whether the account is Exchange or something else.

**Observed defect:** duplicated output lines (P-05). Cosmetic.

**Recommended next step (given to the user on 2026-10-07, not yet confirmed done):** a small ad hoc export that leaves `state.json` untouched and takes no lock:

```powershell
python outlook_export.py --start 2026-10-05 --end 2026-10-06 --folders inbox
```

Then check: (1) file count against Outlook's count for those two days (non-mail items are reported as `non_mail_skipped`); (2) a message late on 2026-10-06 is present and nothing from 2026-10-07 is; (3) three files' `date:` values against Outlook's received times, with no odd `+00:00` suffix; (4) `sender_smtp_source` distribution; (5) the folder summary line (`written=... failed=...`) and the newest manifest in `C:\OutlookExport\runs`. Useful PowerShell:

```powershell
(Get-ChildItem C:\OutlookExport\markdown\*.md).Count
Get-ChildItem C:\OutlookExport\markdown\*.md | Select-String '^sender_smtp_source:' | Group-Object Line | Select-Object Count, Name
Get-Content (Get-ChildItem C:\OutlookExport\markdown\*.md | Select-Object -First 1) -TotalCount 20
Get-Content C:\OutlookExport\logs\outlook_export.log -Tail 20
Get-ChildItem C:\OutlookExport\runs | Sort-Object LastWriteTime | Select-Object -Last 1 | Get-Content
```

Related open question: Q-07 (how far back the first stateful export should reach).

### 25.1 First ad hoc export on Windows: zero messages (user-reported, 2026-10-06 about 23:55 local)

Log lines supplied by the user (the `--check` lines repeat section 25 and are omitted here):

```text
2026-10-06 23:55:26,162 INFO Starting outlook_export 0.5.0 (pid 8852) [ad hoc: state will not be saved]
2026-10-06 23:55:26,163 INFO Ad hoc run (--start/--end/--sender/--subject): state.json will not be changed. Add --update-state to save it.
2026-10-06 23:55:28,775 INFO [inbox] window 2026-10-05 00:00:00 -> 2026-10-07 00:00:00 | written=0 dupes_skipped=0 filtered_out=0 non_mail_skipped=0 failed=0
2026-10-06 23:55:28,775 INFO Markdown files written to C:\OutlookExport\markdown
2026-10-06 23:55:28,776 INFO Run finished cleanly.
```

The user reported 22 Inbox messages in Outlook for 2026-10-05 and 2026-10-06. The command line was not quoted; the log shows an ad hoc inbox run for that window. Result: zero exported, reported as clean. See F-12, P-06, D-20, D-21.

### 25.2 Diagnostic script output (user-reported, 2026-10-07)

The assistant supplied a read-only script (`diag_restrict.py`, not committed) that prints folder info, the newest five items, item counts for several `Items.Restrict` variants, and a Python-side window count. The user ran it on the same machine. The mailbox address and folder path were in the output and are intentionally omitted here.

| Observation | Value |
|---|---|
| Folder | the user's default Inbox, 4891 items at that time |
| Machine date/time format sample | `10/5/2026 2:30:00 PM` (month/day/year, 12-hour); Python timezone names Eastern Standard / Eastern Daylight |
| Newest 5 items read directly | all `2026-10-06`, times 19:05:33 down to 15:03:40, class 43, `tzinfo=TimeZoneInfo('GMT Standard Time', True)` (London) |
| `Restrict` with `'10/05/2026 12:00 AM'` to `'10/07/2026 12:00 AM'` (the tool's format) | `Count = 22` |
| `Restrict` with date only (`'10/05/2026'`, `'10/07/2026'`) | `Count = 21` (unexplained one-off difference) |
| `Restrict` day-first (`'05/10/2026 12:00 AM'` to `'07/10/2026 12:00 AM'`) | `Count = 903` (consistent with a month/day machine reading it as 10 May to 10 July) |
| `Restrict` ISO `'2026-10-05 00:00'` to `'2026-10-07 00:00'` | `Count = 22` |
| `Restrict` DASL ISO on `urn:schemas:httpmail:datereceived` | `Count = 22` |
| Unfiltered Python loop, dates compared with tzinfo stripped, window 2026-10-05 up to 2026-10-07 | 22 items, all mail (class 43) |

Interpretation: the mailbox, regional format and date string were fine; the tool's run received no items from the filtered collection although Outlook counted 22. The diagnostic never enumerated the filtered collection, so the exact mechanism remains unconfirmed (F-12). The timezone label is wrong for this machine (F-13).

**Recommended next step (given to the user on 2026-10-07):** pull the working branch, rerun `python outlook_export.py --start 2026-10-05 --end 2026-10-06 --folders inbox`, and send back the new folder summary line (now with `scanned` and `newest_seen`) plus the answer to Q-08. Then check dates, `sender_smtp_source` counts and the manifest as listed above.

### 25.3 Rerun from an Administrator shell failed to connect (user-reported, 2026-10-07 00:42 local)

The first rerun on the fixed code (unzipped to `C:\code\test\fix\outlook-To-MD`; a `Select-String` check showed `EmptyEnumeration` present at the expected lines) failed before any mail was read: `pywintypes.com_error (-2147221021, 'Operation unavailable')`, then `(-2146959355, 'Server execution failed')` from `win32com.client.Dispatch("Outlook.Application")`. The user's Python was 3.14 (CI covers 3.9 and 3.12; no problem seen so far). The user then confirmed the cause: they had been running in an Administrator shell. See P-07, D-24.

### 25.4 Successful ad hoc rerun (user-reported, 2026-10-07 00:51 local)

After opening a regular (non-elevated) shell and rerunning `python outlook_export.py --start 2026-10-05 --end 2026-10-06 --folders inbox` on commit `0882204`, the log showed:

```text
2026-10-07 00:50:59,916 INFO Starting outlook_export 0.5.0 (pid 17260) [ad hoc: state will not be saved]
2026-10-07 00:51:01,279 INFO [inbox] window 2026-10-05 00:00:00 -> 2026-10-07 00:00:00 | scanned=23 newest_seen=2026-10-06T19:05:33.386000 | written=22 dupes_skipped=0 filtered_out=0 non_mail_skipped=0 failed=0
2026-10-07 00:51:01,280 INFO Run finished cleanly.
```

22 files were written, matching Outlook's 22 messages for the two days. `scanned=23` is the 22 in-window messages plus the one older message that ended the scan. The run took about 1.4 seconds. The same log also shows two `--check` runs at 00:12 and 00:13 (inbox 4891, sent 1216; see F-14). The user's `--check` runs on the fixed code logged each line once.

### 25.5 Exported files: dates and sender sources (user-reported, 2026-10-07)

The assistant supplied a PowerShell table command that prints only the filename prefix, the `date:` line and the `sender_smtp_source:` line per file, so no subjects, names or addresses were shared. Results for all 22 files:

- Every `date:` ended in `+00:00` (for example `"2026-10-06T19:05:33.386000+00:00"`), which is wrong for an Eastern machine (F-13).
- The filename timestamps matched the clock values (for example `20261006_190533_inbox`).
- Messages ranged from `2026-10-05T06:20:25` to `2026-10-06T19:05:33`.
- `sender_smtp_source`: 16 `message_property`, 6 `smtp_address`, 0 `exchange_user`, 0 `address_entry_property`, 0 `unresolved`.
- The user reported Outlook displaying the newest message as `Tue 10/6/2026 7:05 PM`, answering Q-08.

**Recommended next step (given to the user on 2026-10-07):** an updated zip containing commit `f89ad57` or later; after unzipping it, rerun the same ad hoc export and confirm `date:` ends in `-04:00`. Then settle Q-07 and run the first stateful export from a regular shell.

### 25.6 Decision: first stateful run covers 7 days (2026-10-07)

The user answered Q-07 with "go with 7 days". Plan recorded in D-25 and section 16: dry run (`--start 2026-09-30`), then the same with `--update-state`, then a flag-less run to confirm incremental behavior. Not yet run when this record was updated. The `-04:00` date check from the updated zip was reported afterwards (section 25.7).

### 25.7 Date offset verified on Windows (user-reported, 2026-10-07)

The user unzipped commit `de071b1` (which contains `f89ad57`) into a new folder, reran `python outlook_export.py --start 2026-10-05 --end 2026-10-06 --folders inbox` from a regular shell, and ran `Get-ChildItem C:\OutlookExport\markdown\*.md | Select-String '^date:' | Select-Object -First 3`. The three values were `2026-10-05T06:20:25.315000-04:00`, `2026-10-05T08:25:41.115000-04:00` and `2026-10-05T08:45:06.880000-04:00`: the same clock times as before, now with the correct Eastern daylight offset instead of `+00:00`. The rerun overwrote the same files (filenames include the message ID hash). Filenames in the paste contained real email subject slugs and are intentionally not reproduced here. Files and paths remained under `C:\OutlookExport\markdown`. The 7-day dry run (D-25 step 1) had not been reported when this record was updated.

### 25.8 Seven-day dry run on Windows (user-reported, 2026-10-08 about 18:48 local)

The user ran `python outlook_export.py --start 2026-10-01` (the 7-day start for 2026-10-08) from a regular shell. Results:

| Folder | scanned | written | non_mail_skipped | failed | Outlook count |
|---|---|---|---|---|---|
| inbox | 111 | 102 | 8 | 0 | 110 |
| sent | 28 | 17 | 10 | 0 | 27 |

written + non_mail_skipped equals the Outlook count in both folders; `scanned` is one higher because the first item older than the start date is counted before the scan stops. The Sent Items folder was exercised on the real mailbox for the first time. The user confirmed the 10 skipped sent items are meeting invitations; they stay excluded (a separate scope decision if agendas are wanted later).

Correction recorded: an ad hoc run does not save `state.json`, but it does write the Markdown files. The assistant had called the dry run "saves nothing"; the 119 files it wrote are overwritten identically by the stateful run (filenames are deterministic), which only changes their modified times.

BCC capture was verified on a real message: the user sent a test message with one BCC recipient and the file contained `bcc:` with that recipient's display name. (Names and addresses are not reproduced here.)

### 25.9 Change: recipient names joined with `; ` (version 0.5.1, working branch only)

Finding F-15: `to`, `cc` and `bcc` were written as display names joined with `, `. Exchange display names are commonly "Last, First", so a message with several recipients could not be split reliably. Decision D-26 (user approved): join with `; `, as Outlook does. Files already written keep the old format until re-exported; the frontmatter format of those three fields therefore differs across the first 0.5.1 run if the same files are not regenerated. A new test uses "Last, First" names for all three roles and fails if the separator is reverted (mutation-checked). The admin manual (version 1.6) documents the change. 236 tests pass. Not yet confirmed on Windows.

The stateful run steps (D-25 steps b and c) had not been reported when this section was written.

### 25.10 First stateful export and incremental run on Windows (user-reported, 2026-10-08 about 20:43 local, tool 0.5.1)

The user unzipped the 0.5.1 build (commit `a42dcca`) into a new folder and ran, from a regular shell: step 2 `python outlook_export.py --start 2026-10-01 --update-state`, step 3 a read of the saved watermarks, step 4 a flag-less `python outlook_export.py`, and step 5 a count of `to:` lines containing `; `.

| Run | Folder | window start | scanned | written | dupes_skipped | non_mail_skipped | failed |
|---|---|---|---|---|---|---|---|
| Step 2 (stateful) | inbox | 2026-10-01 00:00 | 113 | 104 | 0 | 8 | 0 |
| Step 2 (stateful) | sent | 2026-10-01 00:00 | 29 | 18 | 0 | 10 | 0 |
| Step 4 (incremental) | inbox | 2026-10-08 17:43 | 4 | 0 | 3 | 0 | 0 |
| Step 4 (incremental) | sent | 2026-10-08 17:43 | 2 | 0 | 1 | 0 | 0 |

Findings:
- Step 2 counts are the dry-run counts (section 25.8) plus the user's test message and one more received inbox message; written + non_mail_skipped + 1 boundary item equals scanned in both folders. Both runs ended "Run finished cleanly" and logged "State saved".
- The saved watermarks were one per folder, each equal to the scan end time of that folder's run (inbox 20:43:00, sent 20:43:05).
- Step 4 started each window 180 minutes before the saved watermark (17:43), found the same messages again (3 inbox, 1 sent), skipped all of them as already processed, and wrote nothing. This confirms incremental behavior, de-duplication and the overlap window on the real mailbox.
- Step 5 returned 80: 80 exported files have a `to:` line with `; `, so multi-recipient messages use the new separator (D-26). The count does not show how many multi-recipient messages exist in total.
- Not yet verified: Task Scheduler running the tool unattended, a failure case against real Outlook, the watchdog against a real security prompt, cleaning on real mail, attachments.
- Files from before 2026-10-01 (for example from the 2026-09-30 test run) were outside this window and keep the old comma-joined format.

### 25.11 First run through Task Scheduler (user-reported, 2026-10-08 21:04 local)

The user created the task per the admin manual section 8.1 (same user, "Run only when user is logged on", highest privileges unticked, no arguments beyond the script path, hourly trigger, do not start a new instance) and started it once manually with "Run". `Get-ScheduledTaskInfo` reported `LastTaskResult` 0. The log showed a clean run of tool 0.5.1: inbox and sent each `written=0`, `dupes_skipped` 3 and 1, `failed=0`, state saved. Each window started 180 minutes before the previous run's watermark (17:46), as designed.

This confirms the tool runs under Task Scheduler's non-elevated user session against the real Outlook. Not yet verified: runs started by the trigger itself (not the manual Run), behavior with Outlook closed, a locked screen or a sleeping machine, and a failure case (exit code 1 or 2) as Task Scheduler reports it. The user was asked to wait for at least two trigger-started hourly runs and then report `LastRunTime`, `LastTaskResult` and the log's start/finish/warning lines.

### 25.12 Trigger-started hourly runs verified (user-reported, 2026-10-08 to 2026-10-09 00:00 local)

After the manual task run (section 25.11), the user reported three consecutive runs started by the hourly trigger at 21:56:54, 22:56:55 and 23:56:54 local, each logging "Starting outlook_export 0.5.1" and "Run finished cleanly" in 4 to 5 seconds. `Get-ScheduledTaskInfo` showed `LastRunTime` 23:56:53, `NextRunTime` 00:56:52, `LastTaskResult` 0 and `NumberOfMissedRuns` 0. The log excerpt was filtered to start, finish, warning and error lines, so it showed no warnings or errors but also did not show per-folder counts for those runs.

Conclusion: the hourly trigger fires on schedule, the tool runs non-elevated under Task Scheduler, and Task Scheduler records exit code 0 for clean runs. Still not verified: that a trigger-started run exports a newly arrived message (no new mail may have arrived in those hours; the user was asked for a one-message test), a run with Outlook closed, a run after sleep or lock, and an exit code 1 or 2 as Task Scheduler reports it.

Repository state to decide on: `master` (at `db0770d`) does not contain the code the user is running (0.5.1). The fixes since the last merge (`3012a24`, `c6e8ab6`, `f89ad57`, and the `; ` recipient change in `a42dcca`) exist only on the working branch, together with this handoff file. A pull request needs the user's instruction.

### 25.13 Scheduled run exported new mail (user-reported, 2026-10-09 00:56 local)

The user sent themselves a test message after the 23:56 run. The trigger-started run at 00:56:55 wrote one new Sent Items file (message time 00:08:56) and one new Inbox file (message time 00:10:21); both files had a last-write time of 00:56:55, and the next newest file was from the 2026-10-08 20:43 stateful run. The log lines for that run:

| Folder | window start | scanned | written | dupes_skipped | non_mail_skipped | failed |
|---|---|---|---|---|---|---|
| inbox | 2026-10-08 20:56:58 | 3 | 1 | 0 | 1 | 0 |
| sent | 2026-10-08 20:56:58 | 2 | 1 | 0 | 0 | 0 |

The window start is the previous run's watermark (23:56:58) minus 180 minutes, as designed. `scanned` equals written + non-mail + the one boundary item in each folder. No message was written twice or missed. The Inbox non-mail item is unidentified (probably a meeting message).

Conclusion: unattended hourly operation is verified end to end on the real mailbox for the normal case: trigger fires, Outlook connects non-elevated, new mail in both folders is exported once, state advances, exit code 0. Still not verified: Outlook closed or locked or asleep, a deliberate failure (exit 1 or 2) as Task Scheduler shows it, the watchdog against a real security prompt, text cleaning on real mail, attachments.

Pull request: the code and docs (without this file) were opened as PR 4 from `claude/vigilant-mccarthy-rxubsu-code` into `master` on 2026-10-09 (one commit, 236 tests pass). Not merged at the time of this entry. A real display name used in an early version of the separator test was replaced with a fictitious one; the earlier commit `a42dcca` on this branch still contains it in history.

### 25.14 PR 4 merged (2026-10-09)

PR 4 (code and docs for 0.5.1, without this file) passed all 12 CI jobs (Windows and Ubuntu, Python 3.9 and 3.12, with and without html2text) and was merged into `master` with a merge commit, `29bf2c9`. `master` now matches the code running on the user's machine. The working branch `claude/vigilant-mccarthy-rxubsu` still holds this handoff file (not on `master`), and the branch `claude/vigilant-mccarthy-rxubsu-code` is now merged and can be deleted from GitHub's branch list by the user (deleting remote branches from this session has returned HTTP 403). Open items are unchanged: Q-01 (employer approval of the MIT license), Q-02 (old real names still reachable through pull-request refs 1 and 2, plus one test name in commit `a42dcca` on the working branch), the failure test with Outlook closed, and cleaning/attachment checks on real mail.

### 25.15 Q-01 closed; code branch deleted; failure-test plan (2026-10-09)

The user reported that Q-01 is closed (employer approved the MIT license) and that the merged branch `claude/vigilant-mccarthy-rxubsu-code` is deleted. The stale branch from the earlier PR was not mentioned. Q-02 stays open.

Finding F-16 (from code review while planning the "Outlook closed" test): `outlook_adapter.connect()` uses `win32com.client.Dispatch("Outlook.Application")`, which starts Outlook if it is not running instead of failing. So closing Outlook may not produce an error at all: Outlook may start hidden and the run succeed, may stop on a profile dialog, or may hang. The connection-error text (CONNECT_HELP) says "classic Outlook is not running", which may then be wrong. Outcome to be reported by the user; adjust the text and docs only after seeing the real behavior.

Failure-test plan given to the user: (A) tick "Run with highest privileges" on the task, run it once. Expected: the elevated task cannot reach the normal Outlook, so the log shows the explained connection error, `LastTaskResult` 1, `state.json` watermarks unchanged. Then untick, send a test message while the task was failing, run again: expected exit 0 and the message written once (recovery). (B) With Outlook closed, run the task once and report what happens (result code, log, whether an OUTLOOK process was started). End the task if it runs more than a few minutes; the tool's own watchdog (RUN_TIMEOUT_MINUTES, 60) would otherwise block hourly runs for up to an hour.

### 25.16 Failure test A passed on Windows: forced connection failure, then recovery (user-reported, 2026-10-09 21:26 to 21:38 local)

Setup: the user ticked "Run with highest privileges" on the scheduled task, so it could not reach the normal-privilege Outlook, and ran it once from Task Scheduler.

Failed run (21:26:31, tool 0.5.1):
- `LastTaskResult` was 1.
- The log showed "Starting outlook_export" then one ERROR line: "Could not connect to Outlook (server execution failed)" followed by the three listed causes (Outlook not running or showing a dialog; different privilege levels, including "do not tick Run with highest privileges"; new Outlook has no COM support) and `[COM error -2146959355 ...]`. No Python traceback.
- The saved watermarks were identical before and after (inbox `20:56:54.591357`, sent `20:56:54.626777`).

Recovery: the user sent themselves one email, unticked the setting, and ran the task again (21:37:47). `LastTaskResult` was 0. The window started 180 minutes before the old watermark (inbox `17:56:54.591357`, sent `17:56:54.626777`), so the whole gap was covered. Inbox: scanned 3, written 1, dupes_skipped 1, failed 0. Sent: scanned 2, written 1, dupes_skipped 0, failed 0. The one written message in each folder is the test email. The watermarks moved forward to `21:37:48.287814` (inbox) and `21:37:48.343197` (sent).

Conclusion: a failed run exits 1, explains the cause, and leaves state untouched; the next run re-covers the period and writes each missed message once. Exit code 1 as Task Scheduler reports it is verified. Test B (Outlook closed) is not yet done; see F-16 (Dispatch may start Outlook instead of failing).

### 25.17 Failure test B passed: Outlook closed (user-reported, 2026-10-09 21:43 local)

The user chose File > Exit in Outlook and confirmed `Get-Process OUTLOOK` printed nothing, then ran the scheduled task from Task Scheduler. Result: `LastTaskResult` 0, task state Ready, log "Starting outlook_export 0.5.1" at 21:43:06 and "Run finished cleanly" at 21:43:10; no OUTLOOK process was present about two minutes later. The user saw no dialog (no report of one). The per-folder log lines of that run were not pasted.

F-16 resolved: Windows starts Outlook in the background when the tool calls `Dispatch("Outlook.Application")`, the run completes, and Outlook exits again. A closed Outlook is not a failure for the hourly job, with an untested limit: a profile that prompts for a password or profile at startup would block a background start until the 60-minute time limit (exit 4, later runs exit 3).

Change (version 0.5.2, working branch only, not yet in a PR): `CONNECT_HELP` no longer lists "Outlook is not running" as a cause (now: still starting or waiting on a dialog) and says a closed Outlook is not itself a problem; admin manual 1.7 gets Section 8.6 "Outlook closed or not yet started" and a corrected troubleshooting row. 236 tests pass. The wording change has no new test (the existing connection-error tests do not assert the old sentence).

Failure testing status: forced connection failure and recovery (25.16) and Outlook closed (this section) both verified. Not verified: sleep or lock, a profile that prompts, watchdog against a real dialog, cleaning on real mail, attachments.

### 25.18 Scheduled task power and time settings (user-reported, 2026-10-10)

`(Get-ScheduledTask ...).Settings` for the user's task returned: `DisallowStartIfOnBatteries` True, `StopIfGoingOnBatteries` True, `WakeToRun` False, `StartWhenAvailable` False, `ExecutionTimeLimit` PT72H, `MultipleInstances` IgnoreNew. These are Task Scheduler defaults, except that the task was created by the user.

Assessment given to the user: (1) on a laptop on battery, hourly runs are skipped and a running export is killed when unplugged; both should be switched off (the tool is light and a killed run is safe, because files and state are written atomically and the next run re-covers the window, but it is pointless); (2) `WakeToRun` False is right (no waking the machine overnight); (3) `StartWhenAvailable` False means a run missed during sleep is not made up at wake; the next :56 trigger does it, which also avoids a run at the moment of waking before the network is back; leave as is until the sleep test shows otherwise; (4) `ExecutionTimeLimit` PT72H is far above the tool's own 60-minute watchdog (`RUN_TIMEOUT_MINUTES`); set the task limit to 2 hours as a second layer; (5) `MultipleInstances` IgnoreNew is correct.

Open design risk R-04 (not yet observed): after a long sleep, a run that fires before the network and Outlook's cached-mode sync have caught up scans an incomplete local mailbox, finishes cleanly and advances the watermark; mail that arrived earlier than (that run's start minus the 180-minute overlap) but synced afterwards would never be exported. Mitigations if the sleep test shows it: raise `OVERLAP_BUFFER_MINUTES` (for example to 720 or 1440, at the cost of scanning more already-exported mail per run), or make the tool widen the window after a long gap. Lock test C and sleep test D were sent to the user with Step 0 results pending their decision on the settings.

Follow-up (2026-10-10): the user changed the task settings. Confirmed by `Get-ScheduledTask ... .Settings`: `DisallowStartIfOnBatteries` False, `StopIfGoingOnBatteries` False (needed a second change: the Conditions-tab box keeps its value while greyed out), `WakeToRun` False, `StartWhenAvailable` False, `ExecutionTimeLimit` PT2H, `MultipleInstances` IgnoreNew. Recommended settings for the task are now in place; the admin manual's Task Scheduler section (8.1) does not yet list the battery and time-limit settings (candidate doc change).

### 25.19 Lock test C passed (user-reported, 2026-10-09 evening, local time)

The user locked the screen (Windows key + L) before the 22:56 trigger, left Outlook open, and unlocked after it. `Get-ScheduledTaskInfo`: `LastRunTime` 22:56:53, `LastTaskResult` 0, `NumberOfMissedRuns` 0. Log: "Starting outlook_export 0.5.1" at 22:56:54.438 and "Run finished cleanly" at 22:56:54.506 (the 21:56 run before it was also clean). The user's message did not state the lock and unlock times, so the report relies on their saying this was the lock test. The log excerpt was filtered to start and finish lines, so the per-folder counts of that run were not shown.

Conclusion: a locked session (still logged on) does not stop the hourly run; Outlook COM works in a locked session. Remaining untested: sleep (test D, overnight, with a phone email sent while asleep to check late-synced mail; risk R-04) and a profile that prompts at startup.
