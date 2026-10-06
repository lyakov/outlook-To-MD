"""
Plain-Python stand-ins for the Outlook COM objects used by outlook_export.py, so the export loop,
state handling and Markdown writer can be tested on any platform without Outlook.
"""

import argparse
from datetime import datetime, timedelta


class FakeExchangeUser:
    def __init__(self, smtp):
        self.PrimarySmtpAddress = smtp


class FakeSender:
    def __init__(self, smtp):
        self._smtp = smtp

    def GetExchangeUser(self):
        return FakeExchangeUser(self._smtp)


class FakeRecipient:
    def __init__(self, name, rtype):
        self.Name = name
        self.Type = rtype


class FakeMailItem:
    def __init__(self, entry_id, subject="Status", received=None, body="Hello there.",
                 html=None, sender_name="Alice", sender_smtp="alice@example.com",
                 recipients=(), body_error=False, item_class=43, attachments=()):
        self.EntryID = entry_id
        self.Subject = subject
        self.ReceivedTime = received or (datetime.now() - timedelta(minutes=5))
        self.SentOn = self.ReceivedTime
        self._body = body
        self._html = html
        self._body_error = body_error
        self.SenderName = sender_name
        self.Sender = FakeSender(sender_smtp)
        self.SenderEmailAddress = sender_smtp
        self.Recipients = [FakeRecipient(n, t) for n, t in recipients]
        self.Class = item_class
        self.ConversationID = "CONV1"
        self.ConversationTopic = subject
        self.Attachments = list(attachments)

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
    def __init__(self, items):
        self._items = items
        self.restrict_calls = []

    def Sort(self, prop, descending):
        pass

    def Restrict(self, restriction):
        self.restrict_calls.append(restriction)
        return list(self._items)


class FakeFolder:
    def __init__(self, items):
        self.Items = FakeItems(items)


class FakeNamespace:
    """GetDefaultFolder(6) = Inbox, GetDefaultFolder(5) = Sent Items."""

    def __init__(self, inbox=(), sent=()):
        self.folders = {6: FakeFolder(list(inbox)), 5: FakeFolder(list(sent))}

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
        strip_all=False, cleaning_mode=None, keep_raw=None,
    )
    values.update(overrides)
    return argparse.Namespace(**values)
