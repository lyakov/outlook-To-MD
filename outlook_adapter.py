"""
Outlook adapter: the only module that touches Outlook COM objects.

Everything it returns is plain Python (`MailRecord`, `Person`, `AttachmentMeta`), so the export
loop, filters, cleaning, Markdown writer and state handling can be tested on any platform with
simple fakes (see tests/fakes.py) and never see a COM object.

Reading is split in two so filtered-out mail stays cheap:
    read_envelope()  sender, subject, date, conversation ids          (cheap, used for filtering)
    read_content()   recipients, body, attachments                    (only for mail being exported)

Property reads never raise. A property that cannot be read gets a safe default and a line in
`MailRecord.read_problems` (property name + error) so the caller can log which property failed on
which message, instead of the failure disappearing.
"""

import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional

# win32com is Windows-only and required at RUNTIME, but importing it unconditionally at module
# load time breaks importing this module on non-Windows platforms (e.g. for unit tests or CI).
# connect() raises AdapterUnavailable instead, so everything else stays importable anywhere.
try:
    import win32com.client
    HAVE_WIN32COM = True
except ImportError:
    win32com = None
    HAVE_WIN32COM = False


OUTLOOK_FOLDER_IDS = {
    "inbox": 6,   # olFolderInbox
    "sent": 5,    # olFolderSentMail
}

OL_MAIL_ITEM_CLASS = 43

# Recipient.Type values
OL_TO, OL_CC, OL_BCC = 1, 2, 3

# MAPI property tags (via PropertyAccessor)
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001E"
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"          # on an AddressEntry / Recipient
PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"   # on the message itself
INLINE_IMAGE_EXTENSIONS = (".png", ".jpg", ".jpeg", ".gif", ".bmp")

# How a sender's SMTP address was obtained (recorded in the export's frontmatter)
SOURCE_SMTP_ADDRESS = "smtp_address"                  # SenderEmailAddress of an SMTP-type sender
SOURCE_MESSAGE_PROPERTY = "message_property"          # PR_SENDER_SMTP_ADDRESS on the message
SOURCE_EXCHANGE_USER = "exchange_user"                # Sender.GetExchangeUser().PrimarySmtpAddress
SOURCE_ADDRESS_ENTRY_PROPERTY = "address_entry_property"  # PR_SMTP_ADDRESS on the sender's AddressEntry
SOURCE_UNRESOLVED = "unresolved"                      # no SMTP address found

_SMTP_RE = re.compile(r"^[^@\s<>]+@[^@\s<>]+$")


class AdapterUnavailable(Exception):
    """pywin32 / Outlook is not available on this machine."""


# ----------------------------------------------------------------------------
# PLAIN DATA
# ----------------------------------------------------------------------------

@dataclass
class Person:
    name: str
    smtp: Optional[str] = None   # None = not resolved (or resolution not requested)


@dataclass
class AttachmentMeta:
    filename: str
    size_bytes: int


@dataclass
class MailRecord:
    entry_id: str
    folder: str
    received: object = None                 # datetime of ReceivedTime (inbox) / SentOn (sent)
    subject: str = ""
    sender_name: str = ""
    sender_smtp: Optional[str] = None
    sender_smtp_source: str = SOURCE_UNRESOLVED
    sender_x500: Optional[str] = None       # raw Exchange legacy DN, kept when SMTP is unknown
    to: List[Person] = field(default_factory=list)
    cc: List[Person] = field(default_factory=list)
    bcc: List[Person] = field(default_factory=list)
    recipients_resolved: bool = False
    conversation_id: str = ""
    conversation_topic: str = ""
    body_plain: str = ""
    body_html: Optional[str] = None         # only read when the plain body is empty
    body_errors: List[str] = field(default_factory=list)
    attachments: List[AttachmentMeta] = field(default_factory=list)
    read_problems: List[str] = field(default_factory=list)

    @property
    def sender_display(self):
        """What the `sender` field shows: the SMTP address if known, otherwise the display name
        (unchanged behaviour from before address resolution was layered)."""
        return self.sender_smtp or self.sender_name or "unknown_sender"

    @property
    def sender_filter_text(self):
        """Text that `--sender` filters are matched against."""
        return " ".join(p for p in (self.sender_name, self.sender_smtp, self.sender_x500) if p)


@dataclass
class ReadOptions:
    resolve_recipients: bool = False          # resolve each recipient to an SMTP address
    exclude_inline_attachments: bool = False  # drop hidden / Content-ID image attachments


# ----------------------------------------------------------------------------
# CONNECTION AND FOLDER ACCESS
# ----------------------------------------------------------------------------

# COM error codes seen when Outlook cannot be reached, with a short description
_CONNECT_ERRORS = {
    -2147221021: "operation unavailable",      # 0x800401E3: no usable running Outlook to attach to
    -2146959355: "server execution failed",    # 0x80080005: Outlook could not be started for this program
    -2147221005: "invalid class string",       # 0x800401F3: Outlook is not installed or registered
    -2147023174: "RPC server unavailable",     # 0x800706BA: Outlook is closing or crashed
}

CONNECT_HELP = (
    "Could not connect to Outlook ({what}). Common causes: "
    "(1) Outlook is still starting or is waiting on a dialog (profile choice, password, update "
    "prompt): open it, wait until the Inbox has loaded, and retry. (A closed Outlook is not "
    "itself a problem: Windows starts it in the background when this program asks for it.) "
    "(2) This program and Outlook run at different privilege levels. Outlook normally runs as a "
    "regular user, so run this from a normal (non-elevated) window, and do not tick 'Run with "
    "highest privileges' on a scheduled task. "
    "(3) The 'new Outlook' has no COM support: use classic Outlook.")


def _com_code(error):
    """The HRESULT of a pywintypes.com_error (its first argument), or None."""
    args = getattr(error, "args", ())
    return args[0] if args and isinstance(args[0], int) else None


def connect():
    """Returns the MAPI namespace of the running (or newly started) Outlook. The common
    'cannot reach Outlook' failures raise AdapterUnavailable with an explanation; anything else
    is raised unchanged."""
    if not HAVE_WIN32COM:
        raise AdapterUnavailable(
            "pywin32 is required to run this tool. Install with: pip install pywin32 "
            "(Windows only)")
    try:
        return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    except Exception as e:
        code = _com_code(e)
        if code in _CONNECT_ERRORS:
            raise AdapterUnavailable(
                CONNECT_HELP.format(what=_CONNECT_ERRORS[code]) + f" [COM error {code}: {e}]") from e
        raise


class EmptyEnumeration(Exception):
    """A folder reports items but enumerating it returned none. Treated as a failed scan, never
    as 'no new mail', so an empty read cannot silently advance the sync."""


def clock_value(dt):
    """The wall-clock value of an Outlook date, without its tzinfo. pywin32 labels Outlook dates
    with a timezone (observed: 'GMT Standard Time' on a machine set to Eastern) that does not
    describe the value, so the label is ignored and the value is compared as local time."""
    return dt.replace(tzinfo=None) if getattr(dt, "tzinfo", None) is not None else dt


def query_folder(namespace, folder_label, start_dt, end_dt, stats=None):
    """Returns an iterator over the folder's items received (Inbox) or sent (Sent Items) in
    [start_dt, end_dt), newest first. Naive local datetimes in, naive local wall-clock compared.

    The window is applied here, in Python, over the folder sorted newest first, stopping at the
    first item older than `start_dt`. Outlook's own date filter (Items.Restrict with a date
    string) is deliberately not used: its date strings depend on regional settings, and on the
    reference machine the filtered collection reported a correct Count but enumerating it
    produced nothing. Items whose date cannot be read are still yielded, so the caller records
    the problem instead of the item vanishing.

    `stats` (a dict, optional) is filled in as the iterator runs: `scanned` (items read from the
    folder, including the one that ended the scan) and `newest` (received time of the newest
    readable item). The folder is opened immediately, so access errors surface at the call."""
    stats = stats if stats is not None else {}
    stats.update(scanned=0, newest=None)
    folder = namespace.GetDefaultFolder(OUTLOOK_FOLDER_IDS[folder_label])
    items = folder.Items
    date_name = "ReceivedTime" if folder_label == "inbox" else "SentOn"
    items.Sort(f"[{date_name}]", True)  # newest first
    return _iterate_window(items, date_name, start_dt, end_dt, stats)


def _iterate_window(items, date_name, start_dt, end_dt, stats):
    for item in items:
        stats["scanned"] += 1
        try:
            when = clock_value(getattr(item, date_name))
        except Exception:
            yield item          # cannot be dated: let the caller report it
            continue
        if stats["newest"] is None:
            stats["newest"] = when
        if when >= end_dt:
            continue            # newer than the window
        if when < start_dt:
            break               # sorted newest first: everything after this is older too
        yield item
    if stats["scanned"] == 0:
        try:
            reported = int(items.Count)
        except Exception:
            reported = 0
        if reported > 0:
            raise EmptyEnumeration(
                f"the folder reports {reported} items but enumerating it returned none")


def preflight(namespace, folder_labels):
    """Cheap read-only probe used by --check: returns {folder: item_count}. Touching a folder's
    Items is also what triggers Outlook's programmatic-access prompt, if one is going to appear."""
    return {label: int(namespace.GetDefaultFolder(OUTLOOK_FOLDER_IDS[label]).Items.Count)
            for label in folder_labels}


def is_mail_item(item):
    """True for ordinary mail (MailItem). Meeting requests, reports and other item types in the
    same folder are excluded."""
    try:
        return item.Class == OL_MAIL_ITEM_CLASS
    except Exception:
        return False


def read_entry_id(item):
    """The item's EntryID, or None if it cannot be read."""
    try:
        return item.EntryID or None
    except Exception:
        return None


# ----------------------------------------------------------------------------
# SAFE PROPERTY ACCESS
# ----------------------------------------------------------------------------

def _get(obj, name, default=None, problems=None, quiet=False):
    """obj.<name>, or `default` if the read fails. Failures are appended to `problems` unless
    `quiet` (used for lookups where failure is an expected part of a fallback chain)."""
    try:
        value = getattr(obj, name)
    except Exception as e:
        if problems is not None and not quiet:
            problems.append(f"{name}: {e!r}")
        return default
    return default if value is None else value


def _text(value):
    return value.strip() if isinstance(value, str) else ""


def is_smtp_address(value):
    return isinstance(value, str) and bool(_SMTP_RE.match(value.strip()))


def _property(accessor_owner, tag):
    """PropertyAccessor.GetProperty(tag) as text, or '' if unavailable (expected on many items)."""
    try:
        return _text(accessor_owner.PropertyAccessor.GetProperty(tag))
    except Exception:
        return ""


# ----------------------------------------------------------------------------
# ADDRESS RESOLUTION
# ----------------------------------------------------------------------------

def resolve_sender(item):
    """Resolves the sender, trying cheap local sources before server lookups.

    Order:
      1. SenderEmailAddress when the sender is an SMTP-type address        (no extra COM call)
      2. PR_SENDER_SMTP_ADDRESS on the message                             (message-local)
      3. Sender.GetExchangeUser().PrimarySmtpAddress                       (Exchange lookup)
      4. PR_SMTP_ADDRESS on the sender's AddressEntry                      (covers users/contacts
                                                                            GetExchangeUser misses)
    If none yields an address, the raw Exchange legacy DN (X500) is kept in `sender_x500` and the
    source is 'unresolved'. Returns (name, smtp, source, x500, problems)."""
    problems = []
    name = _text(_get(item, "SenderName", "", problems))
    address = _text(_get(item, "SenderEmailAddress", "", problems, quiet=True))
    address_type = _text(_get(item, "SenderEmailType", "", problems, quiet=True)).upper()

    if is_smtp_address(address) and address_type != "EX":
        return name, address, SOURCE_SMTP_ADDRESS, None, problems

    smtp = _property(item, PR_SENDER_SMTP_ADDRESS)
    if is_smtp_address(smtp):
        return name, smtp, SOURCE_MESSAGE_PROPERTY, None, problems

    sender = _get(item, "Sender", None, problems, quiet=True)
    if sender is not None:
        try:
            exchange_user = sender.GetExchangeUser()
            smtp = _text(getattr(exchange_user, "PrimarySmtpAddress", "")) if exchange_user else ""
        except Exception:
            smtp = ""
        if is_smtp_address(smtp):
            return name, smtp, SOURCE_EXCHANGE_USER, None, problems

        smtp = _property(sender, PR_SMTP_ADDRESS)
        if is_smtp_address(smtp):
            return name, smtp, SOURCE_ADDRESS_ENTRY_PROPERTY, None, problems

    x500 = address if address and not is_smtp_address(address) else None
    return name, None, SOURCE_UNRESOLVED, x500, problems


def resolve_recipient_smtp(recipient):
    """SMTP address of one Recipient, or None. Recipient.Address is already SMTP for internet
    recipients; Exchange recipients need a lookup."""
    address = _text(_get(recipient, "Address", "", quiet=True))
    if is_smtp_address(address):
        return address
    entry = _get(recipient, "AddressEntry", None, quiet=True)
    if entry is not None:
        try:
            exchange_user = entry.GetExchangeUser()
            smtp = _text(getattr(exchange_user, "PrimarySmtpAddress", "")) if exchange_user else ""
        except Exception:
            smtp = ""
        if is_smtp_address(smtp):
            return smtp
    smtp = _property(recipient, PR_SMTP_ADDRESS)
    return smtp if is_smtp_address(smtp) else None


def read_recipients(item, resolve=False, cache=None, problems=None):
    """Returns (to, cc, bcc) as lists of Person. Without `resolve` only display names are read
    (one cheap property per recipient). With `resolve`, each recipient is looked up once per run
    via `cache` (keyed by the recipient's address string) so repeated people cost no extra calls.
    BCC is only populated on mail the mailbox owner sent."""
    buckets: Dict[int, List[Person]] = {OL_TO: [], OL_CC: [], OL_BCC: []}
    cache = cache if cache is not None else {}
    try:
        recipients = list(item.Recipients)
    except Exception as e:
        if problems is not None:
            problems.append(f"Recipients: {e!r}")
        return buckets[OL_TO], buckets[OL_CC], buckets[OL_BCC]
    for r in recipients:
        rtype = _get(r, "Type", None, quiet=True)
        bucket = buckets.get(rtype)
        if bucket is None:
            continue
        name = _text(_get(r, "Name", "", quiet=True))
        smtp = None
        if resolve:
            key = _text(_get(r, "Address", "", quiet=True)) or name
            if key in cache:
                smtp = cache[key]
            else:
                smtp = cache[key] = resolve_recipient_smtp(r)
        bucket.append(Person(name=name, smtp=smtp))
    return buckets[OL_TO], buckets[OL_CC], buckets[OL_BCC]


# ----------------------------------------------------------------------------
# BODY AND ATTACHMENTS
# ----------------------------------------------------------------------------

def read_body(item):
    """Returns (plain, html, errors). HTML is only read when the plain body is empty, because
    HTMLBody can be large. `errors` lists every read that raised."""
    errors = []
    try:
        plain = item.Body
        if plain and plain.strip():
            return plain, None, errors
    except Exception as e:
        errors.append(f"Body: {e!r}")
    html = None
    try:
        html = item.HTMLBody
    except Exception as e:
        errors.append(f"HTMLBody: {e!r}")
    return "", html, errors


def is_hidden_or_inline_attachment(att):
    """Best-effort detection of embedded/inline images (signature logos, banners) as distinct
    from attachments the sender intentionally included. Flags an attachment as inline if Outlook
    marks it hidden, or if it carries a Content-ID (used for HTML <img src="cid:...">
    references) and has an image extension."""
    try:
        accessor = att.PropertyAccessor
    except Exception:
        return False
    try:
        if accessor.GetProperty(PR_ATTACHMENT_HIDDEN):
            return True
    except Exception:
        pass
    try:
        if accessor.GetProperty(PR_ATTACH_CONTENT_ID):
            filename = (att.FileName or "").lower()
            if filename.endswith(INLINE_IMAGE_EXTENSIONS):
                return True
    except Exception:
        pass
    return False


def read_attachments(item, exclude_inline=False, problems=None):
    attachments = []
    try:
        collection = list(item.Attachments)
    except Exception as e:
        if problems is not None:
            problems.append(f"Attachments: {e!r}")
        return attachments
    for att in collection:
        try:
            if exclude_inline and is_hidden_or_inline_attachment(att):
                continue
            try:
                size = int(att.Size or 0)
            except Exception:
                size = 0
            attachments.append(AttachmentMeta(filename=att.FileName or "", size_bytes=size))
        except Exception as e:
            if problems is not None:
                problems.append(f"Attachment: {e!r}")
    return attachments


# ----------------------------------------------------------------------------
# RECORD CONSTRUCTION
# ----------------------------------------------------------------------------

def read_envelope(item, folder_label, entry_id):
    """Cheap fields needed for filtering and dating: sender (resolved), subject, date,
    conversation ids."""
    record = MailRecord(entry_id=entry_id, folder=folder_label)
    problems = record.read_problems

    name, smtp, source, x500, sender_problems = resolve_sender(item)
    record.sender_name, record.sender_smtp = name, smtp
    record.sender_smtp_source, record.sender_x500 = source, x500
    problems.extend(sender_problems)

    record.subject = _text(_get(item, "Subject", "", problems))
    date_name = "ReceivedTime" if folder_label == "inbox" else "SentOn"
    record.received = _get(item, date_name, None, problems)
    record.conversation_id = _text(_get(item, "ConversationID", "", problems, quiet=True))
    record.conversation_topic = _text(_get(item, "ConversationTopic", "", problems, quiet=True))
    return record


def read_content(item, record, options=None, address_cache=None):
    """Fills in recipients, body and attachments on `record` (mutates and returns it)."""
    options = options or ReadOptions()
    record.to, record.cc, record.bcc = read_recipients(
        item, resolve=options.resolve_recipients, cache=address_cache, problems=record.read_problems)
    record.recipients_resolved = options.resolve_recipients
    record.body_plain, record.body_html, record.body_errors = read_body(item)
    record.attachments = read_attachments(
        item, exclude_inline=options.exclude_inline_attachments, problems=record.read_problems)
    return record
