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
    - Optional: pip install html2text   (improves HTML->text fallback quality)

USAGE
    python outlook_export.py
    python outlook_export.py --start 2026-08-01 --end 2026-08-18
    python outlook_export.py --sender kordich --subject eComply
    python outlook_export.py --folders inbox
    python outlook_export.py --reset-state
    python outlook_export.py --sender kordich --start 2026-08-01 --update-state
    python outlook_export.py --strip-signature --strip-disclaimer --strip-quoted-header
    python outlook_export.py --strip-all

CLEANING OPTIONS (all off by default, enable via flag or CONFIG)
    --strip-signature          Truncate body at a detected signature block
                                (e.g. "Best regards," + name/title, "Sent from my iPhone")
    --strip-disclaimer         Remove trailing legal/confidentiality disclaimer paragraphs
    --strip-quoted-header      Truncate body at a quoted-reply boundary
                                ("-----Original Message-----", "On ... wrote:")
    --strip-signature-images   Exclude hidden/inline embedded images (logos, sig graphics)
                                from the attachments list in frontmatter
    --strip-tracking-pixels    Strip 1x1/hidden <img> tags from HTML before text conversion
    --strip-all                Shorthand for enabling all five options above

    Each output file's frontmatter includes a `cleaning_applied` list recording which
    steps actually changed that message's content, for auditability.

NOTES
    - First run with no state file processes the full configured date range.
    - Subsequent runs process only messages newer than the last watermark,
      with an overlap buffer to avoid boundary misses, deduped by EntryID.
    - Runs that narrow scope on the command line (--start, --end, --sender, --subject) are
      "ad hoc": they export files but do NOT change state.json unless --update-state is given.
    - A message that cannot be exported (e.g. unreadable body) is logged, left out of state, and
      retried on the next run; the watermark is held back until the folder scans cleanly.
      The exit code is 2 when any item or folder failed, 1 for fatal errors, 0 otherwise.
    - This script must be run on a Windows machine with Outlook configured.
      It will not run in a Linux sandbox or without Outlook installed.
    - Cleaning options use heuristic pattern matching, not a parser, and can
      occasionally over- or under-trim on unusual formatting. Spot-check output
      after first enabling any strip_* option against your typical mail patterns.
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

# win32com is Windows-only and required at RUNTIME, but importing it unconditionally at module
# load time breaks importing this module on non-Windows platforms (e.g. for unit tests or CI).
# We defer the hard failure to main() instead, so pure-logic functions (cleaning, filtering,
# slugify, etc.) remain importable and testable anywhere.
try:
    import win32com.client
    HAVE_WIN32COM = True
except ImportError:
    win32com = None
    HAVE_WIN32COM = False

try:
    import html2text
    HAVE_HTML2TEXT = True
except ImportError:
    HAVE_HTML2TEXT = False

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
}

OUTLOOK_FOLDER_IDS = {
    "inbox": 6,   # olFolderInbox
    "sent": 5,    # olFolderSentMail
}

OL_MAIL_ITEM_CLASS = 43

# Recipient.Type values
OL_TO, OL_CC, OL_BCC = 1, 2, 3

STATE_VERSION = 2
# How long processed EntryIDs are kept beyond the overlap window before being pruned.
STATE_ID_RETENTION = timedelta(days=1)

# MAPI property tags used to detect hidden/inline attachments (signature logos, etc.)
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001E"
INLINE_IMAGE_EXTENSIONS = (".png", ".jpg", ".jpeg", ".gif", ".bmp")


# ----------------------------------------------------------------------------
# CLEANING PATTERNS (used by strip_* options below)
# ----------------------------------------------------------------------------

# Boundary markers indicating a quoted prior message begins (Outlook/Gmail/Apple Mail styles)
QUOTED_HEADER_PATTERNS = [
    re.compile(r"^-{5,}\s*Original Message\s*-{5,}", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^_{10,}\s*$", re.MULTILINE),
    re.compile(r"^From:\s.+\r?\nSent:\s.+\r?\nTo:\s.+\r?\nSubject:\s.+", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^On .{0,120} wrote:\s*$", re.IGNORECASE | re.MULTILINE),
]

# Lines that typically open a signature block; everything from this line onward is dropped
SIGNATURE_START_PATTERNS = [
    re.compile(r"^--\s*$", re.MULTILINE),
    re.compile(r"^(best|kind|warm)\s+regards,?\s*$", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^regards,?\s*$", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^sincerely,?\s*$", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^(many\s+)?thanks,?\s*$", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^best,?\s*$", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^cheers,?\s*$", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^sent from my (iphone|ipad|android|mobile device|samsung.*)\s*$", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^get outlook for (ios|android)\s*$", re.IGNORECASE | re.MULTILINE),
]

# Phrases characteristic of legal/confidentiality disclaimer paragraphs
DISCLAIMER_KEYWORDS = [
    "confidential", "intended recipient", "intended solely", "if you have received this email in error",
    "this email and any files transmitted", "may contain confidential", "please notify the sender",
    "this message is intended only for", "unauthorized use", "delete this email", "disclaimer",
    "do not represent the views of", "privileged information",
]

# HTML <img> patterns characteristic of tracking pixels
TRACKING_PIXEL_PATTERNS = [
    re.compile(r'<img[^>]*\bwidth\s*=\s*["\']?0?1["\']?[^>]*\bheight\s*=\s*["\']?0?1["\']?[^>]*>', re.IGNORECASE),
    re.compile(r'<img[^>]*\bheight\s*=\s*["\']?0?1["\']?[^>]*\bwidth\s*=\s*["\']?0?1["\']?[^>]*>', re.IGNORECASE),
    re.compile(r'<img[^>]*style\s*=\s*["\'][^"\']*display\s*:\s*none[^"\']*["\'][^>]*>', re.IGNORECASE),
    re.compile(r'<img[^>]*(open|track|pixel|beacon)[^>]*\.(gif|png)[^>]*>', re.IGNORECASE),
]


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


def load_state(state_file):
    """Returns the saved state, or a fresh state if no file exists. A corrupt file is moved
    aside (state.json.corrupt-<timestamp>) and StateError is raised: silently restarting from a
    30-day lookback could re-export or, worse, hide what had been processed."""
    if not os.path.exists(state_file):
        return new_state()
    try:
        with open(state_file, "r", encoding="utf-8") as f:
            return _upgrade_state(json.load(f))
    except (ValueError, TypeError, AttributeError) as e:  # includes JSONDecodeError
        quarantine = f"{state_file}.corrupt-{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        try:
            os.replace(state_file, quarantine)
            moved = f"moved to {quarantine}"
        except OSError:
            moved = "could not be moved aside"
        raise StateError(
            f"State file {state_file} is unreadable ({e}); {moved}. "
            f"Restore from {state_file}.bak or re-run with --reset-state."
        ) from e
    except OSError as e:
        raise StateError(f"State file {state_file} could not be read: {e}") from e


def atomic_write_text(path, text):
    """Writes via a temp file in the same directory and os.replace, so readers and crashes
    never see a partially written file."""
    directory = os.path.dirname(path) or "."
    os.makedirs(directory, exist_ok=True)
    tmp_path = path + ".tmp"
    try:
        with open(tmp_path, "w", encoding="utf-8", errors="replace", newline="\n") as f:
            f.write(text)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_path, path)
    except BaseException:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        raise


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


def get_sender_smtp(mail_item):
    """Best-effort resolution of a usable sender email address."""
    try:
        exch_user = mail_item.Sender.GetExchangeUser()
        if exch_user:
            return exch_user.PrimarySmtpAddress
    except Exception:
        pass
    try:
        addr = mail_item.SenderEmailAddress
        if addr and "@" in addr:
            return addr
    except Exception:
        pass
    try:
        return mail_item.SenderName or "unknown_sender"
    except Exception:
        return "unknown_sender"


def get_recipients(mail_item):
    """Returns (to, cc, bcc) lists of display names, since resolving each to SMTP individually
    is slow at scale; display names are sufficient for LLM context. BCC is only populated on
    messages the mailbox owner sent, and is kept in its own list rather than merged into CC."""
    buckets = {OL_TO: [], OL_CC: [], OL_BCC: []}
    try:
        for r in mail_item.Recipients:
            try:
                target = buckets.get(r.Type)
                if target is not None:
                    target.append(r.Name)
            except Exception:
                continue
    except Exception:
        pass
    return buckets[OL_TO], buckets[OL_CC], buckets[OL_BCC]


def strip_tracking_pixels_html(html_body):
    """Removes 1x1 / hidden / known-tracking <img> tags from raw HTML before text conversion."""
    cleaned = html_body
    for pattern in TRACKING_PIXEL_PATTERNS:
        cleaned = pattern.sub("", cleaned)
    return cleaned


def strip_quoted_header_block(body):
    """Truncates the body at the first quoted-reply boundary (Outlook/Gmail/Apple Mail styles).
    Everything from that marker onward, i.e. the quoted prior message, is dropped, since it is
    redundant with the earlier message already captured as its own export and linked via
    conversation_id."""
    earliest_cut = None
    for pattern in QUOTED_HEADER_PATTERNS:
        match = pattern.search(body)
        if match and (earliest_cut is None or match.start() < earliest_cut):
            earliest_cut = match.start()
    if earliest_cut is not None:
        return body[:earliest_cut].rstrip()
    return body


def strip_signature_block(body):
    """Truncates the body at the first detected signature opener (e.g. '--', 'Best regards,',
    'Sent from my iPhone'). Signatures are assumed to run to the end of the message."""
    earliest_cut = None
    for pattern in SIGNATURE_START_PATTERNS:
        match = pattern.search(body)
        if match and (earliest_cut is None or match.start() < earliest_cut):
            earliest_cut = match.start()
    if earliest_cut is not None:
        return body[:earliest_cut].rstrip()
    return body


def strip_disclaimer_block(body):
    """Removes trailing paragraph(s) that read as legal/confidentiality disclaimers, identified
    by keyword density rather than a fixed template, since disclaimer wording varies by org."""
    paragraphs = re.split(r"\n\s*\n", body)
    kept = []
    for para in paragraphs:
        lower = para.lower()
        hits = sum(1 for kw in DISCLAIMER_KEYWORDS if kw in lower)
        # require 2+ distinct keyword hits to avoid false-positives on ordinary sentences
        if hits >= 2:
            continue
        kept.append(para)
    return "\n\n".join(kept).strip()


def clean_body(body, options):
    """Applies enabled cleaning steps in a fixed, deliberate order:
    1. quoted-header truncation (drops trailing quoted thread first, so signature/disclaimer
       detection below only looks at the current message, not earlier quoted ones)
    2. signature stripping
    3. disclaimer stripping
    Returns (cleaned_body, list_of_steps_applied) for frontmatter auditability."""
    applied = []
    if options.get("strip_quoted_header"):
        new_body = strip_quoted_header_block(body)
        if new_body != body:
            applied.append("strip_quoted_header")
        body = new_body
    if options.get("strip_signature"):
        new_body = strip_signature_block(body)
        if new_body != body:
            applied.append("strip_signature")
        body = new_body
    if options.get("strip_disclaimer"):
        new_body = strip_disclaimer_block(body)
        if new_body != body:
            applied.append("strip_disclaimer")
        body = new_body
    return body, applied


@dataclass
class BodyResult:
    text: str
    source: str                  # "plain" | "html2text" | "html_fallback" | "none"
    error: Optional[str] = None  # set when the body could not be read at all


def get_body_result(mail_item, options=None):
    """Plain body first; fall back to HTML body converted to text if empty.
    Applies strip_tracking_pixels to raw HTML before conversion, if enabled, since tracking
    pixels are only meaningful as HTML <img> tags and would not survive to plain Body text.

    An empty result with no error means the message genuinely has no body. If every attempt to
    read the body raised, `error` is set and the caller must NOT treat the message as exported."""
    options = options or {}
    errors = []
    try:
        body = mail_item.Body
        if body and body.strip():
            return BodyResult(body.strip(), "plain")
    except Exception as e:
        errors.append(f"Body: {e!r}")
    try:
        html_body = mail_item.HTMLBody
        if html_body and html_body.strip():
            if options.get("strip_tracking_pixels"):
                html_body = strip_tracking_pixels_html(html_body)
            if HAVE_HTML2TEXT:
                h = html2text.HTML2Text()
                h.ignore_images = True
                h.ignore_links = False
                return BodyResult(h.handle(html_body).strip(), "html2text")
            # crude fallback: strip tags
            text = re.sub(r"<[^>]+>", " ", html_body)
            text = re.sub(r"\s+", " ", text)
            return BodyResult(text.strip(), "html_fallback")
    except Exception as e:
        errors.append(f"HTMLBody: {e!r}")
    if errors:
        return BodyResult("", "none", "; ".join(errors))
    return BodyResult("", "none")


def is_hidden_or_inline_attachment(att):
    """Best-effort detection of embedded/inline images (signature logos, banners) as distinct
    from attachments the sender intentionally included. Flags an attachment as inline if Outlook
    marks it hidden, or if it carries a Content-ID (used for HTML <img src="cid:...">
    references) and has an image extension."""
    try:
        pa = att.PropertyAccessor
    except Exception:
        return False

    try:
        if pa.GetProperty(PR_ATTACHMENT_HIDDEN):
            return True
    except Exception:
        pass

    try:
        content_id = pa.GetProperty(PR_ATTACH_CONTENT_ID)
        if content_id:
            filename = (att.FileName or "").lower()
            if filename.endswith(INLINE_IMAGE_EXTENSIONS):
                return True
    except Exception:
        pass

    return False


def get_attachments_meta(mail_item, options=None):
    options = options or {}
    strip_signature_images = options.get("strip_signature_images", False)
    attachments = []
    try:
        for att in mail_item.Attachments:
            try:
                if strip_signature_images and is_hidden_or_inline_attachment(att):
                    continue
                attachments.append({
                    "filename": att.FileName,
                    "size_bytes": att.Size,
                })
            except Exception:
                continue
    except Exception:
        pass
    return attachments


def matches_filters(sender_display, sender_email, subject, sender_filters, subject_filter):
    if sender_filters:
        haystack = f"{sender_display} {sender_email}".lower()
        if not any(sf.lower() in haystack for sf in sender_filters):
            return False
    if subject_filter:
        if subject_filter.lower() not in (subject or "").lower():
            return False
    return True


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


def write_markdown(output_dir, folder_label, mail_item, entry_id, sender_email, to_list, cc_list,
                   bcc_list, body, attachments, cleaning_applied=None):
    """Writes one message atomically and returns (filepath, received_datetime)."""
    cleaning_applied = cleaning_applied or []
    if not entry_id:
        raise ValueError("refusing to write a message without an EntryID")
    try:
        subject = mail_item.Subject or "(no subject)"
    except Exception:
        subject = "(no subject)"
    try:
        date_field = mail_item.ReceivedTime if folder_label == "inbox" else mail_item.SentOn
    except Exception:
        date_field = datetime.now()

    timestamp_str = date_field.strftime("%Y%m%d_%H%M%S")
    slug = slugify(subject)
    filename = f"{timestamp_str}_{folder_label}_{slug}_{entry_id_suffix(entry_id)}.md"
    filepath = os.path.join(output_dir, filename)

    conversation_id = ""
    conversation_topic = ""
    try:
        conversation_id = mail_item.ConversationID or ""
    except Exception:
        pass
    try:
        conversation_topic = mail_item.ConversationTopic or ""
    except Exception:
        pass

    if attachments:
        attachment_lines = "\n".join(
            f'  - filename: {yaml_escape(a["filename"])}\n    size_bytes: {int(a.get("size_bytes") or 0)}'
            for a in attachments
        )
    else:
        attachment_lines = "  []"

    if cleaning_applied:
        cleaning_lines = "\n".join(f"  - {step}" for step in cleaning_applied)
    else:
        cleaning_lines = "  []"

    # Outlook bodies use CRLF; normalize so files have one consistent line ending.
    body = scrub_text(body).replace("\r\n", "\n").replace("\r", "\n")

    frontmatter = f"""---
date: {yaml_escape(date_field.isoformat())}
folder: {yaml_escape(folder_label)}
sender: {yaml_escape(sender_email)}
to: {yaml_escape(", ".join(to_list))}
cc: {yaml_escape(", ".join(cc_list))}
bcc: {yaml_escape(", ".join(bcc_list))}
subject: {yaml_escape(subject)}
conversation_id: {yaml_escape(conversation_id)}
conversation_topic: {yaml_escape(conversation_topic)}
entry_id: {yaml_escape(entry_id)}
attachments:
{attachment_lines}
cleaning_applied:
{cleaning_lines}
---

{body}
"""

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


def build_restrict(date_prop, start_dt, end_dt):
    """Outlook Items.Restrict filter. Uses a 12-hour clock to match the AM/PM marker; the
    previous 24-hour + AM/PM mix produced strings like '14:30 PM'. Resolution is one minute."""
    fmt = "%m/%d/%Y %I:%M %p"
    return f"{date_prop} >= '{start_dt.strftime(fmt)}' AND {date_prop} < '{end_dt.strftime(fmt)}'"


class ExportError(Exception):
    """A message could not be exported faithfully; it must not be marked as processed."""


def export_item(item, entry_id, folder_label, sender_filters, subject_filter, cleaning_options):
    """Exports one message. Returns the received datetime, or None if a filter excluded it.
    Raises on any failure, including an unreadable body."""
    sender_email = get_sender_smtp(item)
    try:
        sender_display = item.SenderName or ""
    except Exception:
        sender_display = ""
    try:
        subject = item.Subject or ""
    except Exception:
        subject = ""

    if not matches_filters(sender_display, sender_email, subject, sender_filters, subject_filter):
        return None

    to_list, cc_list, bcc_list = get_recipients(item)
    body_result = get_body_result(item, cleaning_options)
    if body_result.error:
        raise ExportError(f"body could not be read ({body_result.error})")
    body, cleaning_applied = clean_body(body_result.text, cleaning_options)
    attachments = get_attachments_meta(item, cleaning_options)

    _, received = write_markdown(
        CONFIG["OUTPUT_DIR"], folder_label, item, entry_id, sender_email, to_list, cc_list,
        bcc_list, body, attachments, cleaning_applied
    )
    return received


def process_folder(outlook_ns, folder_label, args, state):
    """Scans one folder and updates `state` in memory. Returns a dict of counters.

    State rules: processed EntryIDs are always recorded (so a retry never re-exports them), but
    the watermark only advances, never backward, and only when the whole folder scan finished
    with zero failures."""
    folder_id = OUTLOOK_FOLDER_IDS[folder_label]
    folder = outlook_ns.GetDefaultFolder(folder_id)
    items = folder.Items
    date_prop = "[ReceivedTime]" if folder_label == "inbox" else "[SentOn]"
    items.Sort(date_prop, True)  # descending

    now = datetime.now()
    start_dt, end_dt = resolve_date_bounds(folder_label, args, state, now)
    restricted = items.Restrict(build_restrict(date_prop, start_dt, end_dt))

    sender_filters = args.sender_filters if args.sender_filters else CONFIG["SENDER_FILTERS"]
    subject_filter = args.subject if args.subject is not None else CONFIG["SUBJECT_FILTER"]

    # CLI flags are enable-only (store_true); a flag or CONFIG=True turns a cleaning step on
    cleaning_options = {
        "strip_signature": bool(args.strip_signature or CONFIG["STRIP_SIGNATURE"]),
        "strip_disclaimer": bool(args.strip_disclaimer or CONFIG["STRIP_DISCLAIMER"]),
        "strip_quoted_header": bool(args.strip_quoted_header or CONFIG["STRIP_QUOTED_HEADER"]),
        "strip_signature_images": bool(args.strip_signature_images or CONFIG["STRIP_SIGNATURE_IMAGES"]),
        "strip_tracking_pixels": bool(args.strip_tracking_pixels or CONFIG["STRIP_TRACKING_PIXELS"]),
    }

    processed_ids = dict(state.get("processed_ids", {}).get(folder_label, {}))
    counts = {"written": 0, "dupes_skipped": 0, "filtered_out": 0, "non_mail_skipped": 0, "failed": 0}

    iterator = iter(restricted)
    while True:
        try:
            item = next(iterator)
        except StopIteration:
            break
        except Exception as e:
            log.error("[%s] folder enumeration failed, scan incomplete: %r", folder_label, e)
            counts["failed"] += 1
            break

        try:
            if item.Class != OL_MAIL_ITEM_CLASS:
                counts["non_mail_skipped"] += 1
                continue
        except Exception:
            counts["non_mail_skipped"] += 1
            continue

        try:
            entry_id = item.EntryID
        except Exception as e:
            entry_id = None
            log.error("[%s] item with unreadable EntryID: %r", folder_label, e)
        if not entry_id:
            counts["failed"] += 1
            continue

        if entry_id in processed_ids:
            counts["dupes_skipped"] += 1
            continue

        try:
            received = export_item(item, entry_id, folder_label, sender_filters, subject_filter,
                                   cleaning_options)
        except Exception as e:
            counts["failed"] += 1
            log.error("[%s] export failed for EntryID %s: %s", folder_label, entry_id, e)
            continue

        if received is None:
            counts["filtered_out"] += 1
            continue

        try:
            processed_ids[entry_id] = _naive(received).isoformat()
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

    print(f"[{folder_label}] window {start_dt} -> {end_dt} | "
          f"written={counts['written']} dupes_skipped={counts['dupes_skipped']} "
          f"filtered_out={counts['filtered_out']} non_mail_skipped={counts['non_mail_skipped']} "
          f"failed={counts['failed']}")
    return counts


def main():
    if not HAVE_WIN32COM:
        print("ERROR: pywin32 is required to run this tool. Install with: pip install pywin32")
        print("Note: pywin32 is Windows-only. This script cannot run on Linux/macOS.")
        sys.exit(1)

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

    parser = argparse.ArgumentParser(description="Export Outlook mail to markdown with YAML frontmatter.")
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
    parser.add_argument("--strip-signature", action="store_true",
                         help="Truncate body at detected signature block (e.g. 'Best regards,' + name)")
    parser.add_argument("--strip-disclaimer", action="store_true",
                         help="Remove detected legal/confidentiality disclaimer paragraphs")
    parser.add_argument("--strip-quoted-header", action="store_true",
                         help="Truncate body at quoted-reply boundary ('-----Original Message-----', 'On ... wrote:')")
    parser.add_argument("--strip-signature-images", action="store_true",
                         help="Exclude hidden/inline embedded images (logos, sig graphics) from attachments list")
    parser.add_argument("--strip-tracking-pixels", action="store_true",
                         help="Strip 1x1/hidden <img> tags from HTML before text conversion")
    parser.add_argument("--strip-all", action="store_true",
                         help="Shorthand for enabling all five strip_* options above")
    args = parser.parse_args()

    if args.strip_all:
        args.strip_signature = True
        args.strip_disclaimer = True
        args.strip_quoted_header = True
        args.strip_signature_images = True
        args.strip_tracking_pixels = True

    folders = (
        [f.strip().lower() for f in args.folders.split(",")]
        if args.folders else CONFIG["FOLDERS"]
    )
    invalid = [f for f in folders if f not in OUTLOOK_FOLDER_IDS]
    if invalid:
        print(f"ERROR: unknown folder(s) {invalid}. Valid options: {list(OUTLOOK_FOLDER_IDS)}")
        sys.exit(1)

    try:
        state = new_state() if args.reset_state else load_state(CONFIG["STATE_FILE"])
    except StateError as e:
        log.error("%s", e)
        sys.exit(1)

    save = args.update_state or not is_adhoc_run(args)
    if not save:
        log.info("Ad hoc run (--start/--end/--sender/--subject): state.json will not be changed. "
                 "Add --update-state to save it.")
        state = copy.deepcopy(state)

    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")

    exit_code = 0
    for folder_label in folders:
        try:
            counts = process_folder(ns, folder_label, args, state)
            if counts["failed"]:
                exit_code = 2
        except Exception:
            log.exception("[%s] folder scan aborted; its state is unchanged", folder_label)
            exit_code = 2

    if save:
        save_state(CONFIG["STATE_FILE"], state)
        print(f"State saved to {CONFIG['STATE_FILE']}")
    print(f"Markdown files written to {CONFIG['OUTPUT_DIR']}")
    if exit_code:
        log.error("Run finished with failures (exit code %d); see messages above.", exit_code)
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
