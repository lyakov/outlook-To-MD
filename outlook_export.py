"""
Outlook to Markdown Export Script
-----------------------------------
Extracts emails from Outlook (Inbox and/or Sent Items), filtered by date range,
sender, and subject, and writes one markdown file per message with YAML
frontmatter metadata (date, sender, subject, conversation ID, attachments).

Supports incremental/recurring runs via a persisted watermark state file.

REQUIREMENTS
    - Windows OS with Outlook desktop client installed and configured
    - pip install pywin32
    - Optional: pip install html2text   (better HTML->text conversion; GPL-3.0-or-later, so
      opt-in. Without it a built-in converter is used. See requirements-html.txt)
    - outlook_adapter.py (all Outlook access), body_cleaning.py (text cleaning) and ops.py
      (logging, lock, time limit, run manifest) must sit in the same folder as this script
    - pip install -r requirements.txt

USAGE
    python outlook_export.py --check        (once, interactively: verifies Outlook access and paths)
    python outlook_export.py
    python outlook_export.py --start 2026-08-01 --end 2026-08-18
    python outlook_export.py --sender morgan --subject Atlas
    python outlook_export.py --folders inbox
    python outlook_export.py --reset-state
    python outlook_export.py --sender morgan --start 2026-08-01 --update-state
    python outlook_export.py --strip-signature --strip-disclaimer --strip-quoted-header
    python outlook_export.py --strip-all

CLEANING OPTIONS (all off by default, enable via flag or CONFIG)
    --strip-signature          Remove a signature block at the end of the message
                                (e.g. "Best regards," + name/title, "Sent from my iPhone")
    --strip-disclaimer         Remove trailing legal/confidentiality disclaimer paragraphs
    --strip-quoted-header      Remove the quoted earlier thread below the new text
                                ("-----Original Message-----", "On ... wrote:")
    --strip-signature-images   Exclude hidden/inline embedded images (logos, sig graphics)
                                from the attachments list in frontmatter
    --strip-tracking-pixels    Strip 1x1/hidden <img> tags from HTML before text conversion
    --strip-all                Shorthand for enabling all five options above

    --resolve-recipients       Also resolve recipients to SMTP addresses (adds a `recipients` list)
    --cleaning-mode MODE       conservative (default): remove only high-confidence matches and
                                keep anything uncertain; aggressive: also remove medium ones
    --keep-raw POLICY          never | on-warning (default) | always: save the pre-cleaning body
                                as <file>.raw.txt next to the cleaned .md

    Each output file's frontmatter includes a `cleaning_applied` list recording which
    steps actually changed that message's content, and (when a text step is enabled) a
    `body_cleaning` block listing each removal with its rule, confidence, size and hash.
    The cleaning logic lives in body_cleaning.py, which must sit next to this script.

NOTES
    - First run with no state file processes the full configured date range.
    - Subsequent runs process only messages newer than the last watermark,
      with an overlap buffer to avoid boundary misses, deduped by EntryID.
    - Runs that narrow scope on the command line (--start, --end, --sender, --subject) are
      "ad hoc": they export files but do NOT change state.json unless --update-state is given.
    - A message that cannot be exported (e.g. unreadable body) is logged, left out of state, and
      retried on the next run; the watermark is held back until the folder scans cleanly.
    - Exit codes: 0 clean; 1 fatal (bad arguments/CONFIG, unreadable state, Outlook
      unavailable); 2 finished but some item or folder failed; 3 another run holds the
      lock; 4 the run exceeded RUN_TIMEOUT_MINUTES and was stopped.
    - Logs go to LOG_DIR (rotating) and the console; each run writes a JSON manifest to
      RUNS_DIR. Neither contains message content.
    - This script must be run on a Windows machine with Outlook configured.
      It will not run in a Linux sandbox or without Outlook installed.
    - Cleaning options use heuristics, not a parser. In the default conservative mode
      they keep content when unsure, so the usual error is leaving a little extra text in,
      not deleting message content. Spot-check output after first enabling any strip_*
      option against your typical mail patterns.
"""

import argparse
import copy
import hashlib
import json
import logging
import os
import re
import shutil
import sys
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Optional

import ops
import outlook_adapter as adapter
from ops import EXIT_FAILURES, EXIT_FATAL, EXIT_LOCKED, EXIT_OK, EXIT_TIMEOUT, atomic_write_text
from outlook_adapter import ReadOptions
from body_cleaning import (  # noqa: E402  (re-exported: tests and docs import these from here)
    DEFAULT_MODE, HAVE_HTML2TEXT, MODES, CleaningResult, clean_body, clean_text, html_to_text,
    strip_disclaimer_block, strip_quoted_header_block, strip_signature_block,
    strip_tracking_pixels_html,
)

__version__ = "0.5.1"

log = logging.getLogger("outlook_export")


# ----------------------------------------------------------------------------
# CONFIG - adjust defaults here, or override at runtime via CLI args
# ----------------------------------------------------------------------------

CONFIG = {
    "OUTPUT_DIR": r"C:\OutlookExport\markdown",
    "STATE_FILE": r"C:\OutlookExport\state.json",
    "FOLDERS": ["inbox", "sent"],       # subset allowed: ["inbox"], ["sent"], or both
    "SENDER_FILTERS": [],               # substrings matched against email/name, case-insensitive; [] = no filter
    "SUBJECT_FILTER": "",               # substring, case-insensitive; "" = no filter
    "DATE_START": None,                 # "YYYY-MM-DD" or None (None = use watermark or 30 days back on first run)
    "DATE_END": None,                   # "YYYY-MM-DD" or None (None = now)
    "OVERLAP_BUFFER_MINUTES": 180,      # re-scan window on incremental runs; covers late-synced (cached mode) mail, deduped by EntryID
    "DEFAULT_LOOKBACK_DAYS": 30,        # used only if no state file and no DATE_START given

    # Body/attachment cleaning toggles (all off by default; enable via CONFIG or CLI flags)
    "STRIP_SIGNATURE": False,           # truncate body at detected signature block (e.g. "Best regards," + name/title)
    "STRIP_DISCLAIMER": False,          # remove detected legal/confidentiality disclaimer paragraphs
    "STRIP_QUOTED_HEADER": False,       # truncate body at "-----Original Message-----" / "On ... wrote:" boundary
    "STRIP_SIGNATURE_IMAGES": False,    # exclude hidden/inline embedded images (logos, sig graphics) from attachments list
    "STRIP_TRACKING_PIXELS": False,     # strip 1x1 / hidden <img> tags from HTML before text conversion

    # How text cleaning behaves (see docs/admin_manual.md section 6)
    "CLEANING_MODE": "conservative",    # "conservative": apply only high-confidence removals; "aggressive": also medium
    "KEEP_RAW": "on-warning",           # write <file>.raw.txt with the pre-cleaning body: "never" | "on-warning" | "always"

    # Recipients are exported as display names. True also resolves each to an SMTP address
    # (one extra Outlook lookup per distinct person per run) and adds a `recipients` list to the frontmatter.
    "RESOLVE_RECIPIENTS": False,

    # Unattended-run support (see docs/admin_manual.md section 8)
    "LOG_DIR": r"C:\OutlookExport\logs",                   # rotating outlook_export.log (5 x 5 MB)
    "LOG_LEVEL": "INFO",                                    # DEBUG | INFO | WARNING | ERROR
    "RUNS_DIR": r"C:\OutlookExport\runs",                  # one JSON manifest per run (last 200 kept)
    "LOCK_FILE": r"C:\OutlookExport\outlook_export.lock",  # prevents overlapping runs that save state
    "RUN_TIMEOUT_MINUTES": 60,                              # stop a hung run (e.g. Outlook security prompt); 0 = no limit
}

CHECK_TIMEOUT_SECONDS = 120   # limit for --check
LOCK_STALE_MARGIN_MINUTES = 15
DEFAULT_LOCK_STALE_MINUTES = 360   # when RUN_TIMEOUT_MINUTES is 0

KEEP_RAW_CHOICES = ("never", "on-warning", "always")

STATE_VERSION = 2
# How long processed EntryIDs are kept beyond the overlap window before being pruned.
STATE_ID_RETENTION = timedelta(days=1)

# ----------------------------------------------------------------------------
# STATE / WATERMARK HANDLING
# ----------------------------------------------------------------------------
#
# state.json (version 2):
#   {"version": 2,
#    "watermarks":    {"inbox": "2026-08-18T09:12:00", ...},   # scan boundary reached, per folder
#    "processed_ids": {"inbox": {"<EntryID>": "<received iso>", ...}, ...}}
#
# The watermark is the point in time up to which a folder has been fully scanned without
# per-item failures (NOT the timestamp of the newest written message). It never moves backward.

class StateError(Exception):
    """state.json exists but cannot be used. The run must stop rather than silently start over."""


def new_state():
    return {"version": STATE_VERSION, "watermarks": {}, "processed_ids": {}}


def _naive(dt):
    return dt.replace(tzinfo=None) if dt.tzinfo is not None else dt


def _parse_dt(value):
    return _naive(datetime.fromisoformat(value))


def _upgrade_state(raw):
    """Validates a loaded state dict and upgrades version-1 layouts. Raises ValueError/TypeError
    on anything malformed."""
    if not isinstance(raw, dict):
        raise ValueError("top-level JSON value is not an object")
    watermarks = raw.get("watermarks", {})
    processed = raw.get("processed_ids", {})
    if not isinstance(watermarks, dict) or not isinstance(processed, dict):
        raise ValueError("'watermarks' and 'processed_ids' must be objects")
    for folder, value in watermarks.items():
        _parse_dt(value)  # raises on garbage
    upgraded = {}
    for folder, ids in processed.items():
        if isinstance(ids, list):  # v1: plain list with no timestamps
            stamp = watermarks.get(folder) or datetime.now().isoformat()
            ids = {entry_id: stamp for entry_id in ids}
        if not isinstance(ids, dict):
            raise ValueError(f"processed_ids[{folder!r}] must be an object or list")
        upgraded[folder] = {str(k): str(v) for k, v in ids.items()}
    return {"version": STATE_VERSION, "watermarks": dict(watermarks), "processed_ids": upgraded}


def load_state(state_file, quarantine=True):
    """Returns the saved state, or a fresh state if no file exists. A corrupt file is moved
    aside (state.json.corrupt-<timestamp>) and StateError is raised: silently restarting from a
    30-day lookback could re-export or, worse, hide what had been processed. With
    quarantine=False (read-only checks) the file is left where it is."""
    if not os.path.exists(state_file):
        return new_state()
    try:
        with open(state_file, "r", encoding="utf-8") as f:
            return _upgrade_state(json.load(f))
    except (ValueError, TypeError, AttributeError) as e:  # includes JSONDecodeError
        if quarantine:
            target = f"{state_file}.corrupt-{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            try:
                os.replace(state_file, target)
                moved = f"moved to {target}"
            except OSError:
                moved = "could not be moved aside"
        else:
            moved = "left in place"
        raise StateError(
            f"State file {state_file} is unreadable ({e}); {moved}. "
            f"Restore from {state_file}.bak or re-run with --reset-state."
        ) from e
    except OSError as e:
        raise StateError(f"State file {state_file} could not be read: {e}") from e


def save_state(state_file, state):
    """Atomic save; keeps the previous good copy as state.json.bak."""
    if os.path.exists(state_file):
        try:
            shutil.copy2(state_file, state_file + ".bak")
        except OSError as e:
            log.warning("could not refresh state backup: %s", e)
    atomic_write_text(state_file, json.dumps(state, indent=2, default=str))


def prune_processed_ids(ids, watermark):
    """Drops EntryIDs whose received time is older than anything a future run can rescan
    (watermark - overlap - retention). Time-based, so recent IDs are never evicted."""
    cutoff = watermark - timedelta(minutes=CONFIG["OVERLAP_BUFFER_MINUTES"]) - STATE_ID_RETENTION
    kept = {}
    for entry_id, received in ids.items():
        try:
            if _parse_dt(received) < cutoff:
                continue
        except (ValueError, TypeError):
            pass  # unparseable timestamp: keep the ID, it is cheap and safe
        kept[entry_id] = received
    return kept


def is_adhoc_run(args):
    """True when CLI flags narrow this run's scope (dates, sender, subject). Such a run must not
    move the shared baseline: a --sender run would otherwise advance the watermark past mail from
    other senders that was never exported. CONFIG-level filters define the recurring job itself,
    so they do not count as ad hoc."""
    return bool(args.start or args.end or args.sender_filters or args.subject is not None)


# ----------------------------------------------------------------------------
# HELPERS
# ----------------------------------------------------------------------------

def slugify(text, max_len=60):
    text = re.sub(r"[^\w\s-]", "", text or "no_subject").strip().lower()
    text = re.sub(r"[\s]+", "_", text)
    return text[:max_len] if text else "no_subject"


@dataclass
class BodyResult:
    text: str
    source: str                  # "plain" | "html2text" | "html_fallback" | "none"
    error: Optional[str] = None  # set when the body could not be read at all


def get_body_result(record, options=None):
    """Chooses the body text from a MailRecord: plain body first; if that is empty, the HTML body
    converted to text. Applies strip_tracking_pixels to the raw HTML before conversion, if enabled,
    since tracking pixels are only meaningful as HTML <img> tags.

    An empty result with no error means the message genuinely has no body. If every attempt to
    read the body raised, `error` is set and the caller must NOT treat the message as exported."""
    options = options or {}
    if record.body_plain and record.body_plain.strip():
        return BodyResult(record.body_plain.strip(), "plain")
    errors = list(record.body_errors)
    if record.body_html and record.body_html.strip():
        try:
            text, source = html_to_text(record.body_html,
                                        strip_tracking=bool(options.get("strip_tracking_pixels")))
            return BodyResult(text, source)
        except Exception as e:
            errors.append(f"HTML conversion: {e!r}")
    if errors:
        return BodyResult("", "none", "; ".join(errors))
    return BodyResult("", "none")


def matches_sender(sender_text, sender_filters):
    if not sender_filters:
        return True
    haystack = (sender_text or "").lower()
    return any(sf.lower() in haystack for sf in sender_filters)


def matches_subject(subject, subject_filter):
    if not subject_filter:
        return True
    return subject_filter.lower() in (subject or "").lower()


def matches_filters(sender_text, subject, sender_filters, subject_filter):
    return matches_sender(sender_text, sender_filters) and matches_subject(subject, subject_filter)


_YAML_UNSAFE_CHARS = re.compile("[\x7f-\x9f\u2028\u2029\ufeff\ufffe\uffff]")


def scrub_text(value):
    """Replaces characters that cannot be encoded as UTF-8 (e.g. lone surrogates from damaged
    messages) so one bad character cannot abort an export."""
    return str(value).encode("utf-8", "replace").decode("utf-8")


def yaml_escape(value):
    """Returns a YAML double-quoted scalar. JSON string syntax is valid YAML, and unlike a
    hand-rolled replace it escapes backslashes, quotes, newlines and other control characters.
    Non-ASCII text is kept readable; characters YAML treats as line breaks or disallows are
    written as \\uXXXX escapes."""
    if value is None:
        return '""'
    dumped = json.dumps(scrub_text(value), ensure_ascii=False)
    return _YAML_UNSAFE_CHARS.sub(lambda m: "\\u%04x" % ord(m.group()), dumped)


def entry_id_suffix(entry_id):
    """Short stable hash of the EntryID, appended to filenames so two messages with the same
    timestamp and subject can never overwrite each other."""
    return hashlib.sha1(entry_id.encode("utf-8", "replace")).hexdigest()[:8]


def _attach_local_offset(naive):
    """Interprets a naive datetime as this machine's local time and attaches its UTC offset
    (DST-aware for that date). In the one hour a year that occurs twice (clocks going back),
    the first occurrence is used."""
    return naive.astimezone()


def local_iso(dt, tz=None):
    """ISO-8601 text for an Outlook date: the local clock value with the correct local UTC
    offset, e.g. '2026-10-06T19:05:33.386000-04:00'.

    Outlook returns local wall-clock values, and pywin32 attaches a timezone label that does not
    describe them (observed: London time on an Eastern machine, giving a wrong '+00:00'). The
    label is dropped and the local offset is attached instead. `tz` overrides the machine's
    zone (used by tests). If an offset cannot be computed (for example Outlook's placeholder
    year 4501 on Windows), the clock value is written without an offset rather than failing."""
    naive = adapter.clock_value(dt)
    try:
        aware = naive.replace(tzinfo=tz) if tz is not None else _attach_local_offset(naive)
    except (OverflowError, OSError, ValueError):
        return naive.isoformat()
    return aware.isoformat()


def should_keep_raw(result, keep_raw):
    """Whether the pre-cleaning body should be saved next to the cleaned file."""
    if result is None or not result.removals:
        return False   # nothing was removed, so the cleaned body already is the original
    if keep_raw == "always":
        return True
    if keep_raw == "on-warning":
        return result.review_recommended
    return False


def render_body_cleaning(result, raw_filename):
    """YAML lines for the `body_cleaning` frontmatter block (audit trail for text cleaning)."""
    lines = [
        "body_cleaning:",
        f"  mode: {yaml_escape(result.mode)}",
        "  rules_enabled:" if result.rules_enabled else "  rules_enabled: []",
    ]
    lines += [f"    - {rule}" for rule in result.rules_enabled]
    lines.append(f"  removed_chars: {result.removed_chars}")
    if result.removals:
        lines.append("  removals:")
        for r in result.removals:
            lines += [
                f"    - rule: {yaml_escape(r.rule)}",
                f"      confidence: {yaml_escape(r.confidence)}",
                f"      chars: {r.chars}",
                f"      sha1: {yaml_escape(r.sha1)}",
                f"      preview: {yaml_escape(r.preview)}",
            ]
    else:
        lines.append("  removals: []")
    if result.warnings:
        lines.append("  warnings:")
        lines += [f"    - {yaml_escape(w)}" for w in result.warnings]
    else:
        lines.append("  warnings: []")
    if raw_filename:
        lines.append(f"  raw_body_file: {yaml_escape(raw_filename)}")
    return "\n".join(lines)


def render_sender_lines(record):
    lines = [
        f"sender: {yaml_escape(record.sender_display)}",
        f"sender_name: {yaml_escape(record.sender_name)}",
        f"sender_smtp_source: {yaml_escape(record.sender_smtp_source)}",
    ]
    if record.sender_x500:
        lines.append(f"sender_x500: {yaml_escape(record.sender_x500)}")
    return "\n".join(lines)


def render_recipients_block(record):
    """Structured recipient list, written only when recipients were resolved to SMTP addresses."""
    if not record.recipients_resolved:
        return ""
    rows = [("to", record.to), ("cc", record.cc), ("bcc", record.bcc)]
    entries = []
    for role, people in rows:
        for person in people:
            smtp = yaml_escape(person.smtp) if person.smtp else "null"
            entries.append(f"  - role: {yaml_escape(role)}\n    name: {yaml_escape(person.name)}\n    smtp: {smtp}")
    return "\nrecipients:\n" + "\n".join(entries) if entries else "\nrecipients: []"


def write_markdown(output_dir, record, body, cleaning_applied=None, cleaning_result=None,
                   keep_raw="on-warning"):
    """Writes one message atomically and returns (filepath, received_datetime).

    `record` is a MailRecord (plain data, no Outlook objects). If `cleaning_result` is given and
    text cleaning was enabled, a `body_cleaning` block is added to the frontmatter. When
    should_keep_raw() says so, the pre-cleaning body is written first to '<name>.raw.txt'
    (deliberately not .md, so ingestion globs do not index it twice)."""
    cleaning_applied = cleaning_applied or []
    entry_id = record.entry_id
    if not entry_id:
        raise ValueError("refusing to write a message without an EntryID")
    subject = record.subject or "(no subject)"
    date_field = record.received if record.received is not None else datetime.now()

    timestamp_str = adapter.clock_value(date_field).strftime("%Y%m%d_%H%M%S")
    slug = slugify(subject)
    filename = f"{timestamp_str}_{record.folder}_{slug}_{entry_id_suffix(entry_id)}.md"
    filepath = os.path.join(output_dir, filename)
    raw_filename = filename[:-3] + ".raw.txt"

    if record.attachments:
        attachment_lines = "\n".join(
            f"  - filename: {yaml_escape(a.filename)}\n    size_bytes: {int(a.size_bytes or 0)}"
            for a in record.attachments
        )
    else:
        attachment_lines = "  []"

    if cleaning_applied:
        cleaning_lines = "\n".join(f"  - {step}" for step in cleaning_applied)
    else:
        cleaning_lines = "  []"

    # Outlook bodies use CRLF; normalize so files have one consistent line ending.
    body = scrub_text(body).replace("\r\n", "\n").replace("\r", "\n")

    body_cleaning_block = ""
    keep_raw_file = bool(cleaning_result is not None and should_keep_raw(cleaning_result, keep_raw))
    if cleaning_result is not None and cleaning_result.rules_enabled:
        body_cleaning_block = "\n" + render_body_cleaning(cleaning_result, raw_filename if keep_raw_file else None)

    # "; " as Outlook does: display names are often "Last, First", so a comma cannot separate them.
    to_names = "; ".join(p.name for p in record.to)
    cc_names = "; ".join(p.name for p in record.cc)
    bcc_names = "; ".join(p.name for p in record.bcc)

    frontmatter = f"""---
date: {yaml_escape(local_iso(date_field))}
folder: {yaml_escape(record.folder)}
{render_sender_lines(record)}
to: {yaml_escape(to_names)}
cc: {yaml_escape(cc_names)}
bcc: {yaml_escape(bcc_names)}{render_recipients_block(record)}
subject: {yaml_escape(subject)}
conversation_id: {yaml_escape(record.conversation_id)}
conversation_topic: {yaml_escape(record.conversation_topic)}
entry_id: {yaml_escape(entry_id)}
attachments:
{attachment_lines}
cleaning_applied:
{cleaning_lines}{body_cleaning_block}
---

{body}
"""

    if keep_raw_file:
        atomic_write_text(os.path.join(output_dir, raw_filename), cleaning_result.original_text)
    atomic_write_text(filepath, frontmatter)
    return filepath, date_field


# ----------------------------------------------------------------------------
# MAIN PROCESSING
# ----------------------------------------------------------------------------

def parse_day(value):
    return datetime.strptime(value, "%Y-%m-%d")


def resolve_date_bounds(folder_label, args, state, now=None):
    """Determines the effective [start, end) datetime window for this run. An explicit end date
    (CLI or CONFIG) is inclusive of that whole day, so it resolves to the start of the next day."""
    now = now or datetime.now()

    if args.end:
        end_dt = parse_day(args.end) + timedelta(days=1)
    elif CONFIG["DATE_END"]:
        end_dt = parse_day(CONFIG["DATE_END"]) + timedelta(days=1)
    else:
        end_dt = now

    if args.start:
        start_dt = parse_day(args.start)
    elif CONFIG["DATE_START"]:
        start_dt = parse_day(CONFIG["DATE_START"])
    else:
        watermark = state.get("watermarks", {}).get(folder_label)
        if watermark:
            start_dt = _parse_dt(watermark) - timedelta(minutes=CONFIG["OVERLAP_BUFFER_MINUTES"])
        else:
            start_dt = now - timedelta(days=CONFIG["DEFAULT_LOOKBACK_DAYS"])

    return start_dt, end_dt


class ExportError(Exception):
    """A message could not be exported faithfully; it must not be marked as processed."""


def export_item(item, entry_id, folder_label, sender_filters, subject_filter, cleaning_options,
                read_options, address_cache):
    """Reads one message through the adapter and exports it. Returns (outcome, record) where
    outcome is 'written', 'filtered' or 'filtered_unresolved' (excluded by a sender filter while
    the sender's SMTP address could not be resolved, so only the display name was matched).
    Raises on any failure, including an unreadable body."""
    record = adapter.read_envelope(item, folder_label, entry_id)
    if not matches_sender(record.sender_filter_text, sender_filters):
        return ("filtered_unresolved" if record.sender_smtp is None else "filtered"), record
    if not matches_subject(record.subject, subject_filter):
        return "filtered", record

    adapter.read_content(item, record, read_options, address_cache)
    if record.read_problems:
        log.warning("[%s] EntryID %s: could not read %s", folder_label, entry_id,
                    "; ".join(record.read_problems))
    body_result = get_body_result(record, cleaning_options)
    if body_result.error:
        raise ExportError(f"body could not be read ({body_result.error})")
    result = clean_text(body_result.text, cleaning_options,
                        mode=cleaning_options.get("cleaning_mode", DEFAULT_MODE),
                        subject=record.subject)

    write_markdown(CONFIG["OUTPUT_DIR"], record, result.text, result.applied_steps,
                   cleaning_result=result, keep_raw=cleaning_options.get("keep_raw", "on-warning"))
    return "written", record


MAX_FAILURE_DETAILS = 50


def _record_failure(counts, entry_id, error):
    if len(counts["failures"]) < MAX_FAILURE_DETAILS:
        counts["failures"].append({"entry_id": entry_id, "error": error[:300]})


def process_folder(outlook_ns, folder_label, args, state):
    """Scans one folder and updates `state` in memory. Returns a dict of counters.

    State rules: processed EntryIDs are always recorded (so a retry never re-exports them), but
    the watermark only advances, never backward, and only when the whole folder scan finished
    with zero failures."""
    now = datetime.now()
    start_dt, end_dt = resolve_date_bounds(folder_label, args, state, now)
    scan_stats = {}
    restricted = adapter.query_folder(outlook_ns, folder_label, start_dt, end_dt, scan_stats)

    sender_filters = args.sender_filters if args.sender_filters else CONFIG["SENDER_FILTERS"]
    subject_filter = args.subject if args.subject is not None else CONFIG["SUBJECT_FILTER"]

    # CLI flags are enable-only (store_true); a flag or CONFIG=True turns a cleaning step on
    cleaning_options = {
        "strip_signature": bool(args.strip_signature or CONFIG["STRIP_SIGNATURE"]),
        "strip_disclaimer": bool(args.strip_disclaimer or CONFIG["STRIP_DISCLAIMER"]),
        "strip_quoted_header": bool(args.strip_quoted_header or CONFIG["STRIP_QUOTED_HEADER"]),
        "strip_signature_images": bool(args.strip_signature_images or CONFIG["STRIP_SIGNATURE_IMAGES"]),
        "strip_tracking_pixels": bool(args.strip_tracking_pixels or CONFIG["STRIP_TRACKING_PIXELS"]),
        "cleaning_mode": args.cleaning_mode or CONFIG["CLEANING_MODE"],
        "keep_raw": args.keep_raw or CONFIG["KEEP_RAW"],
    }
    read_options = ReadOptions(
        resolve_recipients=bool(args.resolve_recipients or CONFIG["RESOLVE_RECIPIENTS"]),
        exclude_inline_attachments=cleaning_options["strip_signature_images"],
    )
    address_cache = {}

    processed_ids = dict(state.get("processed_ids", {}).get(folder_label, {}))
    counts = {"written": 0, "dupes_skipped": 0, "filtered_out": 0, "filtered_unresolved_sender": 0,
              "non_mail_skipped": 0, "failed": 0, "failures": []}

    iterator = iter(restricted)
    while True:
        try:
            item = next(iterator)
        except StopIteration:
            break
        except Exception as e:
            log.error("[%s] folder enumeration failed, scan incomplete: %r", folder_label, e)
            counts["failed"] += 1
            _record_failure(counts, None, f"folder enumeration failed: {e!r}")
            break

        if not adapter.is_mail_item(item):
            counts["non_mail_skipped"] += 1
            continue

        entry_id = adapter.read_entry_id(item)
        if not entry_id:
            log.error("[%s] item with unreadable EntryID", folder_label)
            counts["failed"] += 1
            _record_failure(counts, None, "EntryID unreadable")
            continue

        if entry_id in processed_ids:
            counts["dupes_skipped"] += 1
            continue

        try:
            outcome, record = export_item(item, entry_id, folder_label, sender_filters,
                                          subject_filter, cleaning_options, read_options,
                                          address_cache)
        except Exception as e:
            counts["failed"] += 1
            log.error("[%s] export failed for EntryID %s: %s", folder_label, entry_id, e)
            _record_failure(counts, entry_id, str(e))
            continue

        if outcome != "written":
            counts["filtered_out"] += 1
            if outcome == "filtered_unresolved":
                counts["filtered_unresolved_sender"] += 1
            continue

        try:
            processed_ids[entry_id] = _naive(record.received).isoformat()
        except Exception:
            processed_ids[entry_id] = now.isoformat()
        counts["written"] += 1

    # Watermark = how far this scan reached, not the newest written message. `end_dt` is `now`
    # on normal runs; anything arriving after `now` falls inside the next run's overlap window.
    boundary = min(end_dt, now)
    old_watermark = state.get("watermarks", {}).get(folder_label)
    if counts["failed"] == 0:
        new_watermark = max(_parse_dt(old_watermark), boundary) if old_watermark else boundary
        state.setdefault("watermarks", {})[folder_label] = new_watermark.isoformat()
    else:
        new_watermark = _parse_dt(old_watermark) if old_watermark else None
        log.warning("[%s] %d item(s) failed; watermark not advanced, they will be retried next run",
                    folder_label, counts["failed"])

    if new_watermark is not None:
        processed_ids = prune_processed_ids(processed_ids, new_watermark)
    state.setdefault("processed_ids", {})[folder_label] = processed_ids

    counts["scanned"] = scan_stats.get("scanned", 0)
    newest = scan_stats.get("newest")
    counts["newest_seen"] = newest.isoformat() if newest else None
    log.info("[%s] window %s -> %s | scanned=%d newest_seen=%s | written=%d dupes_skipped=%d "
             "filtered_out=%d non_mail_skipped=%d failed=%d", folder_label, start_dt, end_dt,
             counts["scanned"], counts["newest_seen"], counts["written"],
             counts["dupes_skipped"], counts["filtered_out"], counts["non_mail_skipped"],
             counts["failed"])
    if counts["filtered_unresolved_sender"]:
        log.warning("[%s] %d message(s) were excluded by the sender filter but their sender's SMTP "
                    "address could not be resolved, so only the display name was matched. A filter "
                    "on an email address or domain cannot match them.",
                    folder_label, counts["filtered_unresolved_sender"])
    counts["window"] = [start_dt.isoformat(), end_dt.isoformat()]
    counts["watermark_advanced"] = counts["failed"] == 0
    return counts


class _ArgumentParser(argparse.ArgumentParser):
    def error(self, message):
        # argparse exits with 2 by default; 2 is reserved here for "ran, but with failures"
        self.print_usage(sys.stderr)
        self.exit(EXIT_FATAL, f"{self.prog}: error: {message}\n")


def build_parser():
    parser = _ArgumentParser(description="Export Outlook mail to markdown with YAML frontmatter.")
    parser.add_argument("--start", help="Start date YYYY-MM-DD (overrides watermark/config)")
    parser.add_argument("--end", help="End date YYYY-MM-DD (inclusive: the whole day is exported)")
    parser.add_argument("--sender", dest="sender_filters", action="append",
                         help="Sender substring filter, repeatable")
    parser.add_argument("--subject", help="Subject substring filter")
    parser.add_argument("--folders", help="Comma list: inbox,sent (default from CONFIG)")
    parser.add_argument("--reset-state", action="store_true",
                         help="Ignore the existing state file and start from an empty one "
                              "(saved only on runs that update state)")
    parser.add_argument("--update-state", action="store_true",
                         help="Let a run with --start/--end/--sender/--subject save state. "
                              "By default such ad hoc runs leave state.json untouched")
    parser.add_argument("--check", action="store_true",
                         help="Pre-flight check: connect to Outlook, read the folders, and verify the "
                              "output, state, log and lock locations. Exports nothing")
    parser.add_argument("--version", action="version", version=f"outlook_export {__version__}")
    parser.add_argument("--strip-signature", action="store_true",
                         help="Remove a signature block at the end of the message")
    parser.add_argument("--strip-disclaimer", action="store_true",
                         help="Remove trailing legal/confidentiality disclaimer paragraphs")
    parser.add_argument("--strip-quoted-header", action="store_true",
                         help="Remove the quoted earlier thread below the new text")
    parser.add_argument("--strip-signature-images", action="store_true",
                         help="Exclude hidden/inline embedded images (logos, sig graphics) from attachments list")
    parser.add_argument("--strip-tracking-pixels", action="store_true",
                         help="Strip 1x1/hidden <img> tags from HTML before text conversion")
    parser.add_argument("--strip-all", action="store_true",
                         help="Shorthand for enabling all five strip_* options above")
    parser.add_argument("--resolve-recipients", action="store_true",
                         help="Resolve each recipient to an SMTP address and add a `recipients` list "
                              "to the frontmatter (slower: one Outlook lookup per distinct person)")
    parser.add_argument("--cleaning-mode", choices=sorted(MODES),
                         help="conservative (default): remove only high-confidence matches and keep "
                              "anything uncertain; aggressive: also remove medium-confidence matches")
    parser.add_argument("--keep-raw", choices=KEEP_RAW_CHOICES,
                         help="Save the pre-cleaning body as <file>.raw.txt: never | on-warning "
                              "(default: only when a removal needs review) | always")
    return parser


def validate_config():
    """Returns a list of problems with CONFIG values that would otherwise fail mid-run."""
    problems = []
    for key, choices in (("CLEANING_MODE", MODES), ("KEEP_RAW", KEEP_RAW_CHOICES)):
        if CONFIG[key] not in choices:
            problems.append(f"CONFIG[{key!r}] = {CONFIG[key]!r} is invalid. Valid options: {sorted(choices)}")
    if str(CONFIG["LOG_LEVEL"]).upper() not in ("DEBUG", "INFO", "WARNING", "ERROR"):
        problems.append(f"CONFIG['LOG_LEVEL'] = {CONFIG['LOG_LEVEL']!r} is invalid. "
                        "Valid options: DEBUG, INFO, WARNING, ERROR")
    try:
        if float(CONFIG["RUN_TIMEOUT_MINUTES"]) < 0:
            raise ValueError
    except (TypeError, ValueError):
        problems.append("CONFIG['RUN_TIMEOUT_MINUTES'] must be a number of minutes, 0 or more")
    return problems


def lock_stale_seconds():
    timeout = float(CONFIG["RUN_TIMEOUT_MINUTES"] or 0)
    base = timeout if timeout > 0 else DEFAULT_LOCK_STALE_MINUTES
    return (base + LOCK_STALE_MARGIN_MINUTES) * 60


def run_check(folders):
    """--check: reports on every prerequisite, exports nothing. Returns an exit code."""
    problems = 0

    def report(ok, text):
        nonlocal problems
        problems += 0 if ok else 1
        line = f"[{'OK' if ok else 'FAIL'}] {text}"
        print(line)
        log.info(line) if ok else log.error(line)

    report(True, f"outlook_export {__version__}")
    timer = ops.Watchdog(CHECK_TIMEOUT_SECONDS, lambda: (
        print(f"[FAIL] no response from Outlook within {CHECK_TIMEOUT_SECONDS}s. "
              "A security prompt may be waiting for approval on this machine."),
        ops.hard_exit(EXIT_TIMEOUT)))
    with timer:
        try:
            ns = adapter.connect()
            counts = adapter.preflight(ns, folders)
            report(True, "Outlook connection; " + ", ".join(f"{k}: {v} items" for k, v in counts.items()))
        except Exception as e:
            report(False, f"Outlook connection or folder read failed: "
                          f"{e if isinstance(e, adapter.AdapterUnavailable) else repr(e)}")

    try:
        os.makedirs(CONFIG["OUTPUT_DIR"], exist_ok=True)
        probe = os.path.join(CONFIG["OUTPUT_DIR"], ".write_check.tmp")
        atomic_write_text(probe, "ok")
        os.remove(probe)
        report(True, f"output folder writable: {CONFIG['OUTPUT_DIR']}")
    except Exception as e:
        report(False, f"output folder not writable ({CONFIG['OUTPUT_DIR']}): {e!r}")
    try:
        state = load_state(CONFIG["STATE_FILE"], quarantine=False)
        known = {k: len(v) for k, v in state["processed_ids"].items()}
        report(True, f"state file readable: {CONFIG['STATE_FILE']} (watermarks: "
                     f"{state['watermarks'] or 'none yet'}; remembered ids: {known or 'none'})")
    except StateError as e:
        report(False, str(e))
    for label, path in (("run manifests", CONFIG["RUNS_DIR"]), ("lock file", os.path.dirname(CONFIG["LOCK_FILE"]))):
        try:
            os.makedirs(path, exist_ok=True)
            report(True, f"{label} folder usable: {path}")
        except OSError as e:
            report(False, f"{label} folder not usable ({path}): {e!r}")
    lock_info = ops.RunLock(CONFIG["LOCK_FILE"], lock_stale_seconds())._read()
    if lock_info and os.path.exists(CONFIG["LOCK_FILE"]):
        report(True, f"note: a lock file exists ({ops.LockHeld(lock_info).describe()})")
    print("Check passed." if not problems else f"Check found {problems} problem(s).")
    return EXIT_OK if not problems else EXIT_FATAL


def main(argv=None):
    """Runs one export. Returns the process exit code (see ops.py for the meaning of each)."""
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.strip_all:
        args.strip_signature = True
        args.strip_disclaimer = True
        args.strip_quoted_header = True
        args.strip_signature_images = True
        args.strip_tracking_pixels = True

    config_problems = validate_config()
    if config_problems:
        for problem in config_problems:
            print(f"ERROR: {problem}", file=sys.stderr)
        return EXIT_FATAL

    folders = (
        [f.strip().lower() for f in args.folders.split(",")]
        if args.folders else CONFIG["FOLDERS"]
    )
    invalid = [f for f in folders if f not in adapter.OUTLOOK_FOLDER_IDS]
    if invalid:
        print(f"ERROR: unknown folder(s) {invalid}. Valid options: {list(adapter.OUTLOOK_FOLDER_IDS)}",
              file=sys.stderr)
        return EXIT_FATAL

    # --check prints its own readable report, so the log file gets the lines but the console
    # does not repeat them.
    ops.setup_logging(CONFIG["LOG_DIR"], CONFIG["LOG_LEVEL"], console=not args.check)
    try:
        if not adapter.HAVE_WIN32COM:
            log.error("pywin32 is required to run this tool. Install with: pip install pywin32 "
                      "(Windows only; it cannot run on Linux/macOS)")
            return EXIT_FATAL
        if args.check:
            return run_check(folders)
        return run_export(args, folders)
    finally:
        ops.teardown_logging()


def run_export(args, folders):
    started = datetime.now()
    manifest = {
        "tool_version": __version__,
        "started": started.isoformat(timespec="seconds"),
        "argv": sys.argv[1:],
        "folders_requested": folders,
        "adhoc": is_adhoc_run(args),
        "cleaning": {
            "rules": [name for name, flag in (
                ("strip_signature", args.strip_signature or CONFIG["STRIP_SIGNATURE"]),
                ("strip_disclaimer", args.strip_disclaimer or CONFIG["STRIP_DISCLAIMER"]),
                ("strip_quoted_header", args.strip_quoted_header or CONFIG["STRIP_QUOTED_HEADER"]),
                ("strip_signature_images", args.strip_signature_images or CONFIG["STRIP_SIGNATURE_IMAGES"]),
                ("strip_tracking_pixels", args.strip_tracking_pixels or CONFIG["STRIP_TRACKING_PIXELS"]),
            ) if flag],
            "mode": args.cleaning_mode or CONFIG["CLEANING_MODE"],
            "keep_raw": args.keep_raw or CONFIG["KEEP_RAW"],
        },
        "resolve_recipients": bool(args.resolve_recipients or CONFIG["RESOLVE_RECIPIENTS"]),
        "folders": {},
        "state_saved": False,
        "status": "fatal",
        "exit_code": EXIT_FATAL,
    }
    save = args.update_state or not manifest["adhoc"]
    manifest["state_will_be_saved"] = save
    lock = ops.RunLock(CONFIG["LOCK_FILE"], lock_stale_seconds()) if save else None
    watchdog = None
    exit_code, status = EXIT_FATAL, "fatal"

    def finish(code, stat):
        manifest["exit_code"], manifest["status"] = code, stat
        finished = datetime.now()
        manifest["finished"] = finished.isoformat(timespec="seconds")
        manifest["duration_seconds"] = round((finished - started).total_seconds(), 1)
        ops.write_manifest(CONFIG["RUNS_DIR"], manifest, started)

    def on_timeout():
        minutes = CONFIG["RUN_TIMEOUT_MINUTES"]
        log.critical("Run exceeded RUN_TIMEOUT_MINUTES (%s) and is being stopped. Outlook is probably "
                     "waiting on a dialog (security prompt) or is unresponsive. State was not saved; "
                     "files already written are safe and the next run will pick up where this one "
                     "left off.", minutes)
        finish(EXIT_TIMEOUT, "timeout")
        if lock is not None:
            lock.release()
        ops.hard_exit(EXIT_TIMEOUT)

    log.info("Starting outlook_export %s (pid %d)%s", __version__, os.getpid(),
             "" if save else " [ad hoc: state will not be saved]")
    if not HAVE_HTML2TEXT:
        log.info("html2text is not installed; HTML-only mail is converted with the built-in "
                 "converter. Install html2text for higher quality (optional).")
    try:
        if lock is not None:
            try:
                lock.acquire()
            except ops.LockHeld as e:
                log.error("Not starting: %s. If that run is gone, the lock is released automatically "
                          "once its process has ended or %d minutes have passed.", e.describe(),
                          lock_stale_seconds() // 60)
                finish(EXIT_LOCKED, "locked")
                return EXIT_LOCKED

        watchdog = ops.Watchdog(float(CONFIG["RUN_TIMEOUT_MINUTES"] or 0) * 60, on_timeout).start()

        try:
            state = new_state() if args.reset_state else load_state(CONFIG["STATE_FILE"])
        except StateError as e:
            log.error("%s", e)
            finish(EXIT_FATAL, "fatal")
            return EXIT_FATAL
        if not save:
            log.info("Ad hoc run (--start/--end/--sender/--subject): state.json will not be changed. "
                     "Add --update-state to save it.")
            state = copy.deepcopy(state)

        ns = adapter.connect()

        failed = False
        for folder_label in folders:
            try:
                counts = process_folder(ns, folder_label, args, state)
                manifest["folders"][folder_label] = counts
                failed = failed or bool(counts["failed"])
            except Exception as e:
                log.exception("[%s] folder scan aborted; its state is unchanged", folder_label)
                manifest["folders"][folder_label] = {"error": repr(e)}
                failed = True

        if save:
            save_state(CONFIG["STATE_FILE"], state)
            manifest["state_saved"] = True
            log.info("State saved to %s", CONFIG["STATE_FILE"])
        log.info("Markdown files written to %s", CONFIG["OUTPUT_DIR"])

        if failed:
            log.error("Run finished with failures (exit code %d); see messages above. Failed items are "
                      "retried on the next run.", EXIT_FAILURES)
            exit_code, status = EXIT_FAILURES, "completed_with_failures"
        else:
            log.info("Run finished cleanly.")
            exit_code, status = EXIT_OK, "ok"
        finish(exit_code, status)
        return exit_code
    except adapter.AdapterUnavailable as e:
        log.error("%s", e)       # an explained setup problem: no traceback needed
        finish(EXIT_FATAL, "fatal")
        return EXIT_FATAL
    except Exception:
        log.exception("Run failed with an unexpected error")
        finish(EXIT_FATAL, "fatal")
        return EXIT_FATAL
    finally:
        if watchdog is not None:
            watchdog.cancel()
        if lock is not None:
            lock.release()


if __name__ == "__main__":
    sys.exit(main())
