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
      with a small overlap buffer to avoid boundary misses, deduped by EntryID.
    - This script must be run on a Windows machine with Outlook configured.
      It will not run in a Linux sandbox or without Outlook installed.
    - Cleaning options use heuristic pattern matching, not a parser, and can
      occasionally over- or under-trim on unusual formatting. Spot-check output
      after first enabling any strip_* option against your typical mail patterns.
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime, timedelta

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
    "OVERLAP_BUFFER_MINUTES": 10,       # re-scan window on incremental runs to avoid boundary misses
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

def load_state(state_file):
    if os.path.exists(state_file):
        with open(state_file, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"watermarks": {}, "processed_ids": {}}


def save_state(state_file, state):
    os.makedirs(os.path.dirname(state_file), exist_ok=True)
    with open(state_file, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2, default=str)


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
    """Returns dict of To / CC display names, since resolving each to SMTP
    individually is slow at scale; display names are sufficient for LLM context."""
    to_list, cc_list = [], []
    try:
        for r in mail_item.Recipients:
            try:
                target = to_list if r.Type == 1 else cc_list  # 1 = olTo, 2 = olCC
                target.append(r.Name)
            except Exception:
                continue
    except Exception:
        pass
    return to_list, cc_list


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


def get_body_text(mail_item, options=None):
    """Plain body first; fall back to HTML body converted to text if empty.
    Applies strip_tracking_pixels to raw HTML before conversion, if enabled, since tracking
    pixels are only meaningful as HTML <img> tags and would not survive to plain Body text."""
    options = options or {}
    try:
        body = mail_item.Body
        if body and body.strip():
            return body.strip()
    except Exception:
        pass
    try:
        html_body = mail_item.HTMLBody
        if html_body:
            if options.get("strip_tracking_pixels"):
                html_body = strip_tracking_pixels_html(html_body)
            if HAVE_HTML2TEXT:
                h = html2text.HTML2Text()
                h.ignore_images = True
                h.ignore_links = False
                return h.handle(html_body).strip()
            else:
                # crude fallback: strip tags
                text = re.sub(r"<[^>]+>", " ", html_body)
                text = re.sub(r"\s+", " ", text)
                return text.strip()
    except Exception:
        pass
    return ""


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


def yaml_escape(value):
    if value is None:
        return '""'
    value = str(value).replace('"', '\\"')
    return f'"{value}"'


def write_markdown(output_dir, folder_label, mail_item, sender_email, to_list, cc_list, body, attachments,
                    cleaning_applied=None):
    cleaning_applied = cleaning_applied or []
    subject = mail_item.Subject or "(no subject)"
    try:
        date_field = mail_item.ReceivedTime if folder_label == "inbox" else mail_item.SentOn
    except Exception:
        date_field = datetime.now()

    timestamp_str = date_field.strftime("%Y%m%d_%H%M%S")
    slug = slugify(subject)
    filename = f"{timestamp_str}_{folder_label}_{slug}.md"
    filepath = os.path.join(output_dir, filename)

    conversation_id = ""
    conversation_topic = ""
    entry_id = ""
    try:
        conversation_id = mail_item.ConversationID or ""
    except Exception:
        pass
    try:
        conversation_topic = mail_item.ConversationTopic or ""
    except Exception:
        pass
    try:
        entry_id = mail_item.EntryID or ""
    except Exception:
        pass

    attachment_lines = ""
    if attachments:
        attachment_lines = "\n".join(
            f'  - filename: {yaml_escape(a["filename"])}\n    size_bytes: {a["size_bytes"]}'
            for a in attachments
        )
    else:
        attachment_lines = "  []"

    if cleaning_applied:
        cleaning_lines = "\n".join(f"  - {step}" for step in cleaning_applied)
    else:
        cleaning_lines = "  []"

    frontmatter = f"""---
date: {yaml_escape(date_field.isoformat())}
folder: {yaml_escape(folder_label)}
sender: {yaml_escape(sender_email)}
to: {yaml_escape(", ".join(to_list))}
cc: {yaml_escape(", ".join(cc_list))}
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

    os.makedirs(output_dir, exist_ok=True)
    with open(filepath, "w", encoding="utf-8") as f:
        f.write(frontmatter)

    return filepath, entry_id


# ----------------------------------------------------------------------------
# MAIN PROCESSING
# ----------------------------------------------------------------------------

def resolve_date_bounds(folder_label, args, state):
    """Determines the effective start/end datetime for this run."""
    now = datetime.now()

    if args.end:
        end_dt = datetime.strptime(args.end, "%Y-%m-%d")
    elif CONFIG["DATE_END"]:
        end_dt = datetime.strptime(CONFIG["DATE_END"], "%Y-%m-%d")
    else:
        end_dt = now

    if args.start:
        start_dt = datetime.strptime(args.start, "%Y-%m-%d")
    elif CONFIG["DATE_START"]:
        start_dt = datetime.strptime(CONFIG["DATE_START"], "%Y-%m-%d")
    else:
        watermark = state.get("watermarks", {}).get(folder_label)
        if watermark:
            start_dt = datetime.fromisoformat(watermark) - timedelta(
                minutes=CONFIG["OVERLAP_BUFFER_MINUTES"]
            )
        else:
            start_dt = now - timedelta(days=CONFIG["DEFAULT_LOOKBACK_DAYS"])

    return start_dt, end_dt


def process_folder(outlook_ns, folder_label, args, state):
    folder_id = OUTLOOK_FOLDER_IDS[folder_label]
    folder = outlook_ns.GetDefaultFolder(folder_id)
    items = folder.Items
    date_prop = "[ReceivedTime]" if folder_label == "inbox" else "[SentOn]"
    items.Sort(date_prop, True)  # descending

    start_dt, end_dt = resolve_date_bounds(folder_label, args, state)
    restrict_str = (
        f"{date_prop} >= '{start_dt.strftime('%m/%d/%Y %H:%M %p')}' "
        f"AND {date_prop} <= '{end_dt.strftime('%m/%d/%Y %H:%M %p')}'"
    )
    restricted = items.Restrict(restrict_str)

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

    processed_ids = set(state.get("processed_ids", {}).get(folder_label, []))
    new_processed_ids = set(processed_ids)
    max_date_seen = None
    written = 0
    skipped_dupe = 0
    skipped_filter = 0
    skipped_nonmail = 0

    for item in restricted:
        try:
            if item.Class != OL_MAIL_ITEM_CLASS:
                skipped_nonmail += 1
                continue
        except Exception:
            skipped_nonmail += 1
            continue

        try:
            entry_id = item.EntryID
        except Exception:
            continue

        if entry_id in processed_ids:
            skipped_dupe += 1
            continue

        sender_email = get_sender_smtp(item)
        try:
            sender_display = item.SenderName or ""
        except Exception:
            sender_display = ""
        subject = item.Subject or ""

        if not matches_filters(sender_display, sender_email, subject, sender_filters, subject_filter):
            skipped_filter += 1
            continue

        to_list, cc_list = get_recipients(item)
        body = get_body_text(item, cleaning_options)
        body, cleaning_applied = clean_body(body, cleaning_options)
        attachments = get_attachments_meta(item, cleaning_options)

        filepath, entry_id = write_markdown(
            CONFIG["OUTPUT_DIR"], folder_label, item, sender_email, to_list, cc_list, body, attachments,
            cleaning_applied
        )
        new_processed_ids.add(entry_id)
        written += 1

        try:
            item_date = item.ReceivedTime if folder_label == "inbox" else item.SentOn
            if max_date_seen is None or item_date > max_date_seen:
                max_date_seen = item_date
        except Exception:
            pass

    if max_date_seen:
        state.setdefault("watermarks", {})[folder_label] = max_date_seen.isoformat()

    # trim processed_ids to only those within the overlap window to keep state file small
    state.setdefault("processed_ids", {})[folder_label] = list(new_processed_ids)[-2000:]

    print(f"[{folder_label}] window {start_dt} -> {end_dt} | "
          f"written={written} dupes_skipped={skipped_dupe} "
          f"filtered_out={skipped_filter} non_mail_skipped={skipped_nonmail}")


def main():
    if not HAVE_WIN32COM:
        print("ERROR: pywin32 is required to run this tool. Install with: pip install pywin32")
        print("Note: pywin32 is Windows-only. This script cannot run on Linux/macOS.")
        sys.exit(1)

    parser = argparse.ArgumentParser(description="Export Outlook mail to markdown with YAML frontmatter.")
    parser.add_argument("--start", help="Start date YYYY-MM-DD (overrides watermark/config)")
    parser.add_argument("--end", help="End date YYYY-MM-DD")
    parser.add_argument("--sender", dest="sender_filters", action="append",
                         help="Sender substring filter, repeatable")
    parser.add_argument("--subject", help="Subject substring filter")
    parser.add_argument("--folders", help="Comma list: inbox,sent (default from CONFIG)")
    parser.add_argument("--reset-state", action="store_true", help="Ignore and overwrite existing state file")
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

    state = {"watermarks": {}, "processed_ids": {}} if args.reset_state else load_state(CONFIG["STATE_FILE"])

    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")

    for folder_label in folders:
        process_folder(ns, folder_label, args, state)

    save_state(CONFIG["STATE_FILE"], state)
    print(f"State saved to {CONFIG['STATE_FILE']}")
    print(f"Markdown files written to {CONFIG['OUTPUT_DIR']}")


if __name__ == "__main__":
    main()
