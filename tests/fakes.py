"""
Plain-Python stand-ins for the Outlook COM objects used by outlook_adapter.py, so the adapter,
export loop, state handling and Markdown writer can be tested on any platform without Outlook.
"""

import argparse
from datetime import datetime, timedelta

_UNSET = object()


class FakePropertyAccessor:
    """GetProperty(tag) returns props[tag]; unknown tags raise, like Outlook for missing props.
    A value that is an Exception instance is raised instead of returned."""

    def __init__(self, props=None):
        self.props = props or {}

    def GetProperty(self, tag):
        if tag not in self.props:
            raise RuntimeError(f"property {tag} not found")
        value = self.props[tag]
        if isinstance(value, Exception):
            raise value
        return value


class FakeExchangeUser:
    def __init__(self, smtp):
        self.PrimarySmtpAddress = smtp


class FakeSender:
    """The sender's AddressEntry. `smtp` is what GetExchangeUser() reports (None = not an
    Exchange user, as for external senders); `raises` makes GetExchangeUser() fail."""

    def __init__(self, smtp=None, props=None, raises=False):
        self._smtp = smtp
        self._raises = raises
        self.PropertyAccessor = FakePropertyAccessor(props)
        self.lookups = 0

    def GetExchangeUser(self):
        self.lookups += 1
        if self._raises:
            raise RuntimeError("Exchange lookup failed")
        return FakeExchangeUser(self._smtp) if self._smtp is not None else None


class FakeRecipient:
    lookups = 0   # class-wide count of AddressEntry.GetExchangeUser calls, for cache tests

    def __init__(self, name, rtype, address="", exchange_smtp=None, props=None, entry_raises=False,
                 fail=()):
        self._fail = set()
        self.Name = name
        self.Type = rtype
        self.Address = address
        self._exchange_smtp = exchange_smtp
        self._entry_raises = entry_raises
        self.PropertyAccessor = FakePropertyAccessor(props)
        self._fail = set(fail)

    def __getattribute__(self, name):
        if name in object.__getattribute__(self, "_fail"):
            raise RuntimeError(f"{name} unavailable")
        return object.__getattribute__(self, name)

    @property
    def AddressEntry(self):
        if self._entry_raises:
            raise RuntimeError("AddressEntry unavailable")
        outer = self

        class Entry:
            def GetExchangeUser(self):
                FakeRecipient.lookups += 1
                return FakeExchangeUser(outer._exchange_smtp) if outer._exchange_smtp else None

        return Entry()


class FakeAttachment:
    def __init__(self, filename, size=100, hidden=False, content_id=None):
        self.FileName = filename
        self.Size = size
        props = {}
        if hidden:
            props["http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"] = True
        if content_id:
            props["http://schemas.microsoft.com/mapi/proptag/0x3712001E"] = content_id
        self.PropertyAccessor = FakePropertyAccessor(props)


class FakeMailItem:
    """A MailItem. By default the sender is an SMTP-type address (the simplest case). Use
    sender_type="EX" with sender_address="/O=..." (and sender_obj/props) for Exchange senders;
    sender_obj=None for a message with no Sender object; `fail` names properties that raise."""

    def __init__(self, entry_id, subject="Status", received=None, body="Hello there.",
                 html=None, sender_name="Alice", sender_smtp="alice@example.com",
                 recipients=(), body_error=False, item_class=43, attachments=(),
                 sender_type="SMTP", sender_address=_UNSET, sender_obj=_UNSET, props=None,
                 fail=()):
        self._fail = set()   # must exist before any attribute is read
        self.EntryID = entry_id
        self.Subject = subject
        self.ReceivedTime = received or (datetime.now() - timedelta(minutes=5))
        self.SentOn = self.ReceivedTime
        self._body = body
        self._html = html
        self._body_error = body_error
        self.SenderName = sender_name
        self.SenderEmailType = sender_type
        self.SenderEmailAddress = sender_smtp if sender_address is _UNSET else sender_address
        self.Sender = FakeSender(sender_smtp) if sender_obj is _UNSET else sender_obj
        self.PropertyAccessor = FakePropertyAccessor(props)
        self.Recipients = [r if isinstance(r, FakeRecipient) else FakeRecipient(*r) for r in recipients]
        self.Class = item_class
        self.ConversationID = "CONV1"
        self.ConversationTopic = subject
        self.Attachments = list(attachments)
        self._fail = set(fail)   # armed last so setup above is unaffected

    def __getattribute__(self, name):
        if name in object.__getattribute__(self, "_fail"):
            raise RuntimeError(f"{name} unavailable")
        return object.__getattribute__(self, name)

    @property
    def Body(self):
        if self._body_error:
            raise RuntimeError("RPC server unavailable")
        return self._body

    @property
    def HTMLBody(self):
        if self._body_error:
            raise RuntimeError("RPC server unavailable")
        return self._html


class RaisingItem:
    """An item whose EntryID access fails at the COM level."""
    Class = 43

    @property
    def EntryID(self):
        raise RuntimeError("object has moved")


class FakeItems:
    """An Outlook Items collection. Sort() really sorts (undatable items go last), iteration and
    Count work, and Restrict() always returns an EMPTY collection: the tool must not depend on
    Outlook's date filter, so any code that used it would find nothing and fail the tests."""

    def __init__(self, items, enumerates=True):
        self._items = list(items)
        self._enumerates = enumerates
        self.Count = len(self._items)       # tests may override, e.g. a folder that reports items
        self.restrict_calls = []            # but enumerates none

    def Sort(self, prop, descending):
        name = prop.strip("[]")

        def key(item):
            try:
                value = getattr(item, name)
                return value.replace(tzinfo=None) if getattr(value, "tzinfo", None) else value
            except Exception:
                return datetime.min

        self._items.sort(key=key, reverse=bool(descending))

    def __iter__(self):
        return iter(self._items if self._enumerates else [])

    def Restrict(self, restriction):
        self.restrict_calls.append(restriction)
        return []


class FakeFolder:
    def __init__(self, items, enumerates=True):
        self.Items = FakeItems(items, enumerates)


class FakeNamespace:
    """GetDefaultFolder(6) = Inbox, GetDefaultFolder(5) = Sent Items."""

    def __init__(self, inbox=(), sent=(), inbox_enumerates=True):
        self.folders = {6: FakeFolder(list(inbox), inbox_enumerates), 5: FakeFolder(list(sent))}

    def GetDefaultFolder(self, folder_id):
        return self.folders[folder_id]

    # Allows a fake to double as the Outlook.Application object in main() tests.
    def GetNamespace(self, name):
        return self


def make_args(**overrides):
    values = dict(
        start=None, end=None, sender_filters=None, subject=None, folders=None,
        reset_state=False, update_state=False, strip_signature=False, strip_disclaimer=False,
        strip_quoted_header=False, strip_signature_images=False, strip_tracking_pixels=False,
        strip_all=False, cleaning_mode=None, keep_raw=None, resolve_recipients=False,
    )
    values.update(overrides)
    return argparse.Namespace(**values)
