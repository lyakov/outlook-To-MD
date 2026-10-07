"""
Tests for outlook_adapter.py: layered sender/recipient address resolution, safe property reads,
body and attachment reading, the plain-data boundary, and how the export uses the results.
All with fake Outlook objects.
"""

import dataclasses
import logging
import os
import re
import subprocess
import sys
from datetime import datetime, timedelta

import pytest

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.dirname(__file__))

import outlook_adapter as adapter
import outlook_export as oe
from fakes import (FakeAttachment, FakeMailItem, FakeNamespace, FakeRecipient, FakeSender,
                   RaisingItem, make_args)

X500 = "/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=jane.doe-8f3a"
PR_SENDER_SMTP = adapter.PR_SENDER_SMTP_ADDRESS
PR_SMTP = adapter.PR_SMTP_ADDRESS


def exchange_item(**kw):
    """A message from an Exchange-type sender (SenderEmailAddress is an X500 path)."""
    defaults = dict(sender_name="Jane Doe", sender_type="EX", sender_address=X500)
    defaults.update(kw)
    return FakeMailItem("E1", **defaults)


def envelope(item, folder="inbox"):
    return adapter.read_envelope(item, folder, "E1")


# --------------------------------------------------------------------------------------------
# Sender resolution
# --------------------------------------------------------------------------------------------

def test_smtp_type_sender_needs_no_exchange_lookup():
    sender = FakeSender("should-not-be-used@example.com")
    item = FakeMailItem("E1", sender_smtp="alice@example.com", sender_obj=sender)
    rec = envelope(item)
    assert (rec.sender_smtp, rec.sender_smtp_source) == ("alice@example.com", adapter.SOURCE_SMTP_ADDRESS)
    assert sender.lookups == 0
    assert rec.sender_x500 is None


def test_exchange_sender_uses_message_property_first():
    sender = FakeSender("lookup@example.com")
    item = exchange_item(sender_obj=sender, props={PR_SENDER_SMTP: "jane.doe@example.com"})
    rec = envelope(item)
    assert (rec.sender_smtp, rec.sender_smtp_source) == ("jane.doe@example.com", adapter.SOURCE_MESSAGE_PROPERTY)
    assert sender.lookups == 0


def test_exchange_sender_falls_back_to_exchange_user():
    item = exchange_item(sender_obj=FakeSender("jane.doe@example.com"))
    rec = envelope(item)
    assert (rec.sender_smtp, rec.sender_smtp_source) == ("jane.doe@example.com", adapter.SOURCE_EXCHANGE_USER)
    assert rec.sender_x500 is None


def test_departed_user_resolves_through_address_entry_property():
    # GetExchangeUser() returns None for a mailbox that no longer exists
    item = exchange_item(sender_obj=FakeSender(None, props={PR_SMTP: "jane.doe@example.com"}))
    rec = envelope(item)
    assert (rec.sender_smtp, rec.sender_smtp_source) == (
        "jane.doe@example.com", adapter.SOURCE_ADDRESS_ENTRY_PROPERTY)


def test_exchange_lookup_failure_does_not_stop_later_fallbacks():
    item = exchange_item(sender_obj=FakeSender(None, props={PR_SMTP: "jane.doe@example.com"}, raises=True))
    assert envelope(item).sender_smtp == "jane.doe@example.com"


@pytest.mark.parametrize("bad", ["", "   ", None, "not an address", "a@b@c", "<a@b.com>", "@example.com"])
def test_invalid_smtp_values_are_rejected_at_every_step(bad):
    item = exchange_item(sender_obj=FakeSender(bad, props={PR_SMTP: bad or ""}),
                         props={PR_SENDER_SMTP: bad or ""})
    rec = envelope(item)
    assert rec.sender_smtp is None and rec.sender_smtp_source == adapter.SOURCE_UNRESOLVED


def test_unresolvable_exchange_sender_keeps_x500_and_display_name():
    item = exchange_item(sender_obj=FakeSender(None))
    rec = envelope(item)
    assert rec.sender_smtp is None
    assert rec.sender_smtp_source == adapter.SOURCE_UNRESOLVED
    assert rec.sender_x500 == X500
    assert rec.sender_display == "Jane Doe"          # same value the old code exported
    assert X500 in rec.sender_filter_text and "Jane Doe" in rec.sender_filter_text


def test_exchange_type_with_at_sign_in_address_is_not_trusted_as_smtp():
    item = exchange_item(sender_address="weird@legacy", sender_obj=FakeSender("real@example.com"))
    rec = envelope(item)
    assert (rec.sender_smtp, rec.sender_smtp_source) == ("real@example.com", adapter.SOURCE_EXCHANGE_USER)


def test_missing_sender_object_is_handled():
    smtp_item = FakeMailItem("E1", sender_obj=None)
    assert envelope(smtp_item).sender_smtp == "alice@example.com"
    ex_item = exchange_item(sender_obj=None)
    rec = envelope(ex_item)
    assert rec.sender_smtp is None and rec.sender_x500 == X500


def test_missing_sender_email_type_still_accepts_valid_address():
    item = FakeMailItem("E1", sender_type="")
    assert envelope(item).sender_smtp_source == adapter.SOURCE_SMTP_ADDRESS


def test_unknown_sender_has_a_display_value():
    item = FakeMailItem("E1", sender_name="", sender_smtp="", sender_address="", sender_obj=None)
    rec = envelope(item)
    assert rec.sender_display == "unknown_sender" and rec.sender_smtp is None


# --------------------------------------------------------------------------------------------
# Safe property reads
# --------------------------------------------------------------------------------------------

def test_unreadable_subject_and_date_are_recorded_not_raised():
    item = FakeMailItem("E1", fail=("Subject", "ReceivedTime"))
    rec = envelope(item)
    assert rec.subject == "" and rec.received is None
    assert any(p.startswith("Subject:") for p in rec.read_problems)
    assert any(p.startswith("ReceivedTime:") for p in rec.read_problems)


def test_failed_sender_name_is_recorded():
    rec = envelope(FakeMailItem("E1", fail=("SenderName",)))
    assert rec.sender_name == "" and any(p.startswith("SenderName:") for p in rec.read_problems)
    assert rec.sender_smtp == "alice@example.com"


def test_expected_fallback_misses_are_not_reported_as_problems():
    # Exchange sender whose lookups all fail is "unresolved", which is reported through
    # sender_smtp_source, not as a read problem.
    rec = envelope(exchange_item(sender_obj=FakeSender(None, raises=True)))
    assert rec.read_problems == []


def test_sent_folder_uses_sent_time():
    item = FakeMailItem("E1")
    item.ReceivedTime = datetime(2020, 1, 1)
    item.SentOn = datetime(2026, 1, 2, 3, 4, 5)
    assert envelope(item, folder="sent").received == datetime(2026, 1, 2, 3, 4, 5)
    assert envelope(item, folder="inbox").received == datetime(2020, 1, 1)


def test_is_mail_item_and_read_entry_id():
    assert adapter.is_mail_item(FakeMailItem("E1"))
    assert not adapter.is_mail_item(FakeMailItem("E1", item_class=53))   # meeting request
    assert not adapter.is_mail_item(object())
    assert adapter.read_entry_id(FakeMailItem("E1")) == "E1"
    assert adapter.read_entry_id(RaisingItem()) is None
    assert adapter.read_entry_id(FakeMailItem("")) is None


# --------------------------------------------------------------------------------------------
# Recipients
# --------------------------------------------------------------------------------------------

def test_recipients_default_to_names_only_without_lookups():
    FakeRecipient.lookups = 0
    item = FakeMailItem("E1", recipients=[
        FakeRecipient("To Person", adapter.OL_TO, exchange_smtp="to@example.com"),
        FakeRecipient("Cc Person", adapter.OL_CC),
        FakeRecipient("Bcc Person", adapter.OL_BCC),
    ])
    to, cc, bcc = adapter.read_recipients(item)
    assert [p.name for p in to] == ["To Person"] and to[0].smtp is None
    assert [p.name for p in cc] == ["Cc Person"] and [p.name for p in bcc] == ["Bcc Person"]
    assert FakeRecipient.lookups == 0


def test_recipient_resolution_chain():
    item = FakeMailItem("E1", recipients=[
        FakeRecipient("Internet", adapter.OL_TO, address="ext@example.org"),
        FakeRecipient("Exchange", adapter.OL_TO, address="/O=X/CN=1", exchange_smtp="ex@example.com"),
        FakeRecipient("Property", adapter.OL_CC, address="/O=X/CN=2", props={PR_SMTP: "prop@example.com"}),
        FakeRecipient("Entry fails", adapter.OL_CC, address="/O=X/CN=3", entry_raises=True,
                      props={PR_SMTP: "after-failure@example.com"}),
        FakeRecipient("Nothing", adapter.OL_BCC, address="/O=X/CN=4"),
    ])
    to, cc, bcc = adapter.read_recipients(item, resolve=True)
    assert [p.smtp for p in to] == ["ext@example.org", "ex@example.com"]
    assert [p.smtp for p in cc] == ["prop@example.com", "after-failure@example.com"]
    assert [p.smtp for p in bcc] == [None]


def test_recipient_lookups_are_cached_across_messages():
    FakeRecipient.lookups = 0
    cache = {}

    def message(n):
        return FakeMailItem(f"E{n}", recipients=[
            FakeRecipient("Boss", adapter.OL_TO, address="/O=X/CN=boss", exchange_smtp="boss@example.com")])

    for n in range(5):
        to, _, _ = adapter.read_recipients(message(n), resolve=True, cache=cache)
        assert to[0].smtp == "boss@example.com"
    assert FakeRecipient.lookups == 1


def test_unknown_recipient_type_is_ignored_and_bad_recipient_does_not_abort():
    item = FakeMailItem("E1", recipients=[
        FakeRecipient("Weird", 9),
        FakeRecipient("Broken", adapter.OL_TO, fail=("Name",)),
        FakeRecipient("Fine", adapter.OL_TO),
    ])
    to, cc, bcc = adapter.read_recipients(item)
    assert [p.name for p in to] == ["", "Fine"] and cc == [] and bcc == []


def test_unreadable_recipient_collection_is_recorded():
    item = FakeMailItem("E1", fail=("Recipients",))
    problems = []
    assert adapter.read_recipients(item, problems=problems) == ([], [], [])
    assert problems and problems[0].startswith("Recipients:")


# --------------------------------------------------------------------------------------------
# Body and attachments
# --------------------------------------------------------------------------------------------

def test_html_body_is_not_read_when_plain_body_exists():
    item = FakeMailItem("E1", body="plain text", html="<p>html</p>", fail=("HTMLBody",))
    plain, html, errors = adapter.read_body(item)
    assert plain == "plain text" and html is None and errors == []


def test_html_read_when_plain_empty_and_errors_collected():
    item = FakeMailItem("E1", body="", html="<p>x</p>")
    assert adapter.read_body(item) == ("", "<p>x</p>", [])
    broken = FakeMailItem("E1", body="", fail=("Body", "HTMLBody"))
    plain, html, errors = adapter.read_body(broken)
    assert plain == "" and html is None and len(errors) == 2


def test_body_failure_with_working_html_is_a_success():
    item = FakeMailItem("E1", html="<p>from html</p>", fail=("Body",))
    rec = adapter.read_content(item, envelope(item))
    result = oe.get_body_result(rec)
    assert result.error is None and "from html" in result.text


def test_attachment_metadata_and_inline_filtering():
    atts = [FakeAttachment("report.docx", 4821),
            FakeAttachment("logo.png", 900, content_id="cid123"),
            FakeAttachment("hidden.dat", 5, hidden=True),
            FakeAttachment("nosize.txt", None)]
    item = FakeMailItem("E1", attachments=atts)
    everything = adapter.read_attachments(item)
    assert [(a.filename, a.size_bytes) for a in everything] == [
        ("report.docx", 4821), ("logo.png", 900), ("hidden.dat", 5), ("nosize.txt", 0)]
    kept = adapter.read_attachments(item, exclude_inline=True)
    assert [a.filename for a in kept] == ["report.docx", "nosize.txt"]


def test_unreadable_attachments_are_recorded():
    problems = []
    assert adapter.read_attachments(FakeMailItem("E1", fail=("Attachments",)), problems=problems) == []
    assert problems and problems[0].startswith("Attachments:")


# --------------------------------------------------------------------------------------------
# The boundary: records are plain data, and only the adapter touches COM
# --------------------------------------------------------------------------------------------

def _walk(value):
    if dataclasses.is_dataclass(value):
        for f in dataclasses.fields(value):
            yield from _walk(getattr(value, f.name))
    elif isinstance(value, (list, tuple)):
        for v in value:
            yield from _walk(v)
    else:
        yield value


def test_record_contains_only_plain_data():
    item = exchange_item(
        sender_obj=FakeSender("jane@example.com"),
        recipients=[FakeRecipient("Boss", adapter.OL_TO, address="/O=X", exchange_smtp="b@example.com")],
        attachments=[FakeAttachment("a.txt", 3)])
    rec = adapter.read_content(item, envelope(item), adapter.ReadOptions(resolve_recipients=True))
    allowed = (str, int, bool, type(None), datetime)
    assert all(isinstance(v, allowed) for v in _walk(rec))


def test_only_the_adapter_touches_outlook_objects():
    """Outlook COM attribute names and win32com imports may not appear in the rest of the app."""
    import ast
    com_attributes = {
        "GetNamespace", "GetDefaultFolder", "Restrict", "Sort", "GetExchangeUser", "PropertyAccessor",
        "Recipients", "Attachments", "SenderEmailAddress", "SenderEmailType", "SenderName",
        "PrimarySmtpAddress", "HTMLBody", "ReceivedTime", "SentOn", "EntryID", "ConversationID",
    }
    for name in ("outlook_export.py", "body_cleaning.py"):
        tree = ast.parse(open(os.path.join(ROOT, name), encoding="utf-8").read())
        for node in ast.walk(tree):
            if isinstance(node, ast.Attribute):
                assert node.attr not in com_attributes, f"{name}:{node.lineno} uses .{node.attr}"
            if isinstance(node, (ast.Import, ast.ImportFrom)):
                modules = [a.name for a in node.names] + [getattr(node, "module", None) or ""]
                assert not any("win32com" in m or "pywintypes" in m for m in modules), \
                    f"{name}:{node.lineno} imports COM"


def test_adapter_imports_without_the_rest_of_the_app():
    code = ("import sys, outlook_adapter; "
            "assert 'outlook_export' not in sys.modules and 'body_cleaning' not in sys.modules")
    subprocess.run([sys.executable, "-c", code], cwd=ROOT, check=True)


def test_connect_reports_missing_pywin32(monkeypatch):
    monkeypatch.setattr(adapter, "HAVE_WIN32COM", False)
    with pytest.raises(adapter.AdapterUnavailable):
        adapter.connect()


def test_main_exits_cleanly_without_pywin32(monkeypatch):
    monkeypatch.setattr(adapter, "HAVE_WIN32COM", False)
    monkeypatch.setattr(sys, "argv", ["outlook_export.py"])
    assert oe.main() == 1


WIN_START, WIN_END = datetime(2026, 10, 5, 0, 0), datetime(2026, 10, 7, 0, 0)


def _ids(iterable):
    return [item.EntryID for item in iterable]


def test_window_is_applied_in_python_start_inclusive_end_exclusive():
    items = [
        FakeMailItem("AFTER", received=datetime(2026, 10, 7, 0, 0, 1)),
        FakeMailItem("AT_END", received=datetime(2026, 10, 7, 0, 0, 0)),         # excluded
        FakeMailItem("LATE_END_DAY", received=datetime(2026, 10, 6, 23, 59, 59)),
        FakeMailItem("MID", received=datetime(2026, 10, 6, 9, 0)),
        FakeMailItem("AT_START", received=datetime(2026, 10, 5, 0, 0, 0)),       # included
        FakeMailItem("BEFORE", received=datetime(2026, 10, 4, 23, 59, 59)),
    ]
    ns = FakeNamespace(inbox=items)
    stats = {}
    got = _ids(adapter.query_folder(ns, "inbox", WIN_START, WIN_END, stats))
    assert got == ["LATE_END_DAY", "MID", "AT_START"]                            # newest first
    assert stats["scanned"] == 6 and stats["newest"] == datetime(2026, 10, 7, 0, 0, 1)


def test_scan_stops_at_the_first_item_older_than_the_window():
    items = [FakeMailItem(f"OLD{i}", received=datetime(2026, 9, 1) - timedelta(days=i)) for i in range(50)]
    items.append(FakeMailItem("IN", received=datetime(2026, 10, 6, 12, 0)))
    stats = {}
    assert _ids(adapter.query_folder(FakeNamespace(inbox=items), "inbox", WIN_START, WIN_END, stats)) == ["IN"]
    assert stats["scanned"] == 2                    # IN, then the first old one; the other 49 never read


def test_outlook_date_filter_is_never_used_and_cannot_hide_mail():
    ns = FakeNamespace(inbox=[FakeMailItem("E1", received=datetime(2026, 10, 6, 8, 0))])
    assert _ids(adapter.query_folder(ns, "inbox", WIN_START, WIN_END)) == ["E1"]
    assert ns.folders[6].Items.restrict_calls == []   # the fake's Restrict returns nothing at all


def test_sent_folder_window_uses_sent_time():
    item = FakeMailItem("S1", received=datetime(2020, 1, 1))
    item.SentOn = datetime(2026, 10, 6, 10, 0)
    ns = FakeNamespace(sent=[item])
    assert _ids(adapter.query_folder(ns, "sent", WIN_START, WIN_END)) == ["S1"]
    assert _ids(adapter.query_folder(ns, "sent", datetime(2020, 1, 1), datetime(2020, 1, 2))) == []


def test_timezone_label_is_ignored_and_the_clock_value_is_compared():
    # pywin32 labelled a local 19:05 as London time. The value is compared as the local clock.
    from datetime import timezone
    labelled = datetime(2026, 10, 6, 19, 5, 33, tzinfo=timezone.utc)
    assert adapter.clock_value(labelled) == datetime(2026, 10, 6, 19, 5, 33)
    assert adapter.clock_value(datetime(2026, 10, 6, 19, 5)) == datetime(2026, 10, 6, 19, 5)
    ns = FakeNamespace(inbox=[FakeMailItem("TZ", received=labelled)])
    assert _ids(adapter.query_folder(ns, "inbox", WIN_START, WIN_END)) == ["TZ"]
    assert _ids(adapter.query_folder(ns, "inbox", datetime(2026, 10, 6, 19, 6), WIN_END)) == []


def test_undatable_items_are_yielded_not_dropped():
    ns = FakeNamespace(inbox=[FakeMailItem("OK", received=datetime(2026, 10, 6, 9, 0)),
                              FakeMailItem("NODATE", fail=("ReceivedTime",))])
    assert sorted(_ids(adapter.query_folder(ns, "inbox", WIN_START, WIN_END))) == ["NODATE", "OK"]


def test_folder_that_reports_items_but_enumerates_none_is_an_error_not_an_empty_result():
    ns = FakeNamespace(inbox=[FakeMailItem("E1"), FakeMailItem("E2")], inbox_enumerates=False)
    with pytest.raises(adapter.EmptyEnumeration):
        list(adapter.query_folder(ns, "inbox", WIN_START, WIN_END))
    empty = FakeNamespace()                           # a genuinely empty folder is fine
    assert list(adapter.query_folder(empty, "inbox", WIN_START, WIN_END)) == []


def test_access_errors_surface_when_the_folder_is_opened():
    class Broken(FakeNamespace):
        def GetDefaultFolder(self, folder_id):
            raise RuntimeError("store offline")

    with pytest.raises(RuntimeError):
        adapter.query_folder(Broken(), "inbox", WIN_START, WIN_END)


# --------------------------------------------------------------------------------------------
# Export integration
# --------------------------------------------------------------------------------------------

@pytest.fixture
def cfg(tmp_path, monkeypatch):
    out = tmp_path / "out"
    monkeypatch.setitem(oe.CONFIG, "OUTPUT_DIR", str(out))
    monkeypatch.setitem(oe.CONFIG, "STATE_FILE", str(tmp_path / "state.json"))
    return out


def export(items, **arg_overrides):
    return oe.process_folder(FakeNamespace(inbox=items), "inbox", make_args(**arg_overrides), oe.new_state())


def frontmatter(out, index=0):
    yaml = pytest.importorskip("yaml")
    name = sorted(f for f in os.listdir(out) if f.endswith(".md"))[index]
    _, fm, body = open(out / name, encoding="utf-8").read().split("---\n", 2)
    return yaml.safe_load(fm), body


def test_frontmatter_for_resolved_sender(cfg):
    export([FakeMailItem("E1")])
    meta, _ = frontmatter(cfg)
    assert meta["sender"] == "alice@example.com"
    assert meta["sender_name"] == "Alice"
    assert meta["sender_smtp_source"] == "smtp_address"
    assert "sender_x500" not in meta and "recipients" not in meta


def test_frontmatter_for_unresolved_exchange_sender(cfg):
    export([exchange_item(sender_obj=FakeSender(None))])
    meta, _ = frontmatter(cfg)
    assert meta["sender"] == "Jane Doe"                       # compatible with earlier exports
    assert meta["sender_smtp_source"] == "unresolved"
    assert meta["sender_x500"] == X500                        # backslash-free, but valid YAML
    assert meta["sender_name"] == "Jane Doe"


def test_recipients_block_only_when_resolution_requested(cfg):
    item = FakeMailItem("E1", recipients=[
        FakeRecipient("Boss", adapter.OL_TO, address="/O=X/CN=1", exchange_smtp="boss@example.com"),
        FakeRecipient("Ghost", adapter.OL_CC, address="/O=X/CN=2"),
        FakeRecipient("Hidden", adapter.OL_BCC, address="hidden@example.com"),
    ])
    export([item], resolve_recipients=True)
    meta, _ = frontmatter(cfg)
    assert meta["to"] == "Boss" and meta["cc"] == "Ghost" and meta["bcc"] == "Hidden"
    assert meta["recipients"] == [
        {"role": "to", "name": "Boss", "smtp": "boss@example.com"},
        {"role": "cc", "name": "Ghost", "smtp": None},
        {"role": "bcc", "name": "Hidden", "smtp": "hidden@example.com"},
    ]


def test_recipients_block_empty_list_when_no_recipients(cfg):
    export([FakeMailItem("E1")], resolve_recipients=True)
    meta, _ = frontmatter(cfg)
    assert meta["recipients"] == []


def test_resolve_recipients_from_config(cfg, monkeypatch):
    monkeypatch.setitem(oe.CONFIG, "RESOLVE_RECIPIENTS", True)
    export([FakeMailItem("E1", recipients=[("P", adapter.OL_TO, "p@example.com")])])
    meta, _ = frontmatter(cfg)
    assert meta["recipients"][0]["smtp"] == "p@example.com"


def test_sender_filter_matches_resolved_address_and_name(cfg):
    items = [FakeMailItem("E1", sender_name="Taylor Morgan", sender_smtp="tom@vendor.com"),
             FakeMailItem("E2", sender_name="Other", sender_smtp="other@example.com")]
    counts = export(items, sender_filters=["@vendor.com"])
    assert counts["written"] == 1 and counts["filtered_out"] == 1
    assert counts["filtered_unresolved_sender"] == 0


def test_address_filter_cannot_match_unresolved_sender_and_is_reported(cfg, caplog):
    caplog.set_level(logging.WARNING)
    items = [exchange_item(sender_obj=FakeSender(None)),
             FakeMailItem("E2", sender_name="Other", sender_smtp="other@example.com")]
    items[0].EntryID = "E1"
    counts = export(items, sender_filters=["@example.com"])
    assert counts["filtered_unresolved_sender"] == 1
    assert counts["written"] == 1                              # the resolved example.com sender
    assert any("could not be resolved" in r.getMessage() for r in caplog.records)


def test_name_filter_still_matches_unresolved_sender(cfg):
    counts = export([exchange_item(sender_obj=FakeSender(None))], sender_filters=["jane"])
    assert counts["written"] == 1 and counts["filtered_unresolved_sender"] == 0


def test_subject_filter_exclusion_is_not_counted_as_unresolved(cfg):
    counts = export([exchange_item(sender_obj=FakeSender(None))], subject="nomatch")
    assert counts["filtered_out"] == 1 and counts["filtered_unresolved_sender"] == 0


def test_filtered_out_mail_is_never_read_in_full(cfg):
    # Body reads would fail, but a mail excluded by the subject filter must not be read that far.
    item = FakeMailItem("E1", subject="Newsletter", body_error=True, fail=("Recipients", "Attachments"))
    counts = export([item], subject="invoice")
    assert counts["filtered_out"] == 1 and counts["failed"] == 0


def test_unreadable_properties_are_logged_with_entry_id_and_property_name(cfg, caplog):
    caplog.set_level(logging.WARNING)
    counts = export([FakeMailItem("ENTRY-XYZ", fail=("Attachments", "Recipients"))])
    assert counts["written"] == 1
    messages = " ".join(r.getMessage() for r in caplog.records)
    assert "ENTRY-XYZ" in messages and "Attachments" in messages and "Recipients" in messages


def test_missing_received_time_still_exports_and_is_logged(cfg, caplog):
    caplog.set_level(logging.WARNING)
    counts = export([FakeMailItem("E1", fail=("ReceivedTime",))])
    assert counts["written"] == 1
    assert any("ReceivedTime" in r.getMessage() for r in caplog.records)


def test_inline_attachments_excluded_end_to_end(cfg):
    atts = [FakeAttachment("report.docx", 10), FakeAttachment("logo.png", 5, content_id="c1")]
    export([FakeMailItem("E1", attachments=atts)], strip_signature_images=True)
    meta, _ = frontmatter(cfg)
    assert [a["filename"] for a in meta["attachments"]] == ["report.docx"]


# --------------------------------------------------------------------------------------------
# Connection errors are explained instead of dumped as a traceback
# --------------------------------------------------------------------------------------------

class FakeComError(Exception):
    """Stands in for pywintypes.com_error, whose first argument is the HRESULT."""


def _dispatch_failing_with(monkeypatch, error):
    from types import SimpleNamespace

    def dispatch(name):
        raise error

    monkeypatch.setattr(adapter, "HAVE_WIN32COM", True)
    monkeypatch.setattr(adapter, "win32com", SimpleNamespace(client=SimpleNamespace(Dispatch=dispatch)))


@pytest.mark.parametrize("code,what", [
    (-2146959355, "server execution failed"),
    (-2147221021, "operation unavailable"),
    (-2147221005, "invalid class string"),
    (-2147023174, "RPC server unavailable"),
])
def test_known_outlook_connection_failures_get_an_explanation(monkeypatch, code, what):
    _dispatch_failing_with(monkeypatch, FakeComError(code, "raw text", None, None))
    with pytest.raises(adapter.AdapterUnavailable) as exc:
        adapter.connect()
    message = str(exc.value)
    assert what in message and f"COM error {code}" in message
    assert "privilege" in message and "highest privileges" in message and "classic Outlook" in message


def test_unknown_connection_errors_are_not_masked(monkeypatch):
    _dispatch_failing_with(monkeypatch, FakeComError(-1, "something else", None, None))
    with pytest.raises(FakeComError):
        adapter.connect()
    _dispatch_failing_with(monkeypatch, RuntimeError("no hresult"))
    with pytest.raises(RuntimeError):
        adapter.connect()


def test_run_reports_a_connection_problem_without_a_traceback(monkeypatch, caplog, capsys):
    _dispatch_failing_with(monkeypatch, FakeComError(-2146959355, "Server execution failed", None, None))
    monkeypatch.setattr(sys, "argv", ["outlook_export.py", "--folders", "inbox"])
    assert oe.main() == 1
    log_text = open(os.path.join(oe.CONFIG["LOG_DIR"], "outlook_export.log"), encoding="utf-8").read()
    assert "Could not connect to Outlook" in log_text and "Traceback" not in log_text
    assert not os.path.exists(oe.CONFIG["LOCK_FILE"])                    # lock released
    runs = os.listdir(oe.CONFIG["RUNS_DIR"])
    assert len(runs) == 1 and '"status": "fatal"' in open(os.path.join(oe.CONFIG["RUNS_DIR"], runs[0])).read()


def test_check_reports_the_connection_problem_once_with_the_explanation(monkeypatch, capsys):
    _dispatch_failing_with(monkeypatch, FakeComError(-2146959355, "Server execution failed", None, None))
    monkeypatch.setattr(sys, "argv", ["outlook_export.py", "--check"])
    assert oe.main() == 1
    out = capsys.readouterr().out
    assert out.count("[FAIL] Outlook connection or folder read failed") == 1
    assert "privilege" in out and "AdapterUnavailable" not in out
