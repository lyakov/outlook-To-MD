"""
Write-path integrity tests: unique filenames, valid YAML, body-read failures, BCC handling,
atomic writes. Uses fake Outlook objects, so it runs on any platform.
"""

import os
import sys
from datetime import datetime, timedelta

import pytest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))
sys.path.insert(0, os.path.dirname(__file__))

import outlook_adapter as adapter
import outlook_export as oe
from fakes import FakeMailItem, FakeNamespace, make_args


@pytest.fixture
def cfg(tmp_path, monkeypatch):
    out = tmp_path / "out"
    monkeypatch.setitem(oe.CONFIG, "OUTPUT_DIR", str(out))
    monkeypatch.setitem(oe.CONFIG, "STATE_FILE", str(tmp_path / "state.json"))
    return out


def md_files(out):
    return sorted(p for p in os.listdir(out) if p.endswith(".md"))


def run_inbox(items, state=None):
    state = state if state is not None else oe.new_state()
    counts = oe.process_folder(FakeNamespace(inbox=items), "inbox", make_args(), state)
    return counts, state


def read_frontmatter(path):
    yaml = pytest.importorskip("yaml")
    text = open(path, encoding="utf-8").read()
    _, fm, body = text.split("---\n", 2)
    return yaml.safe_load(fm), body


def test_same_second_same_subject_produces_two_files(cfg):
    ts = (datetime.now() - timedelta(minutes=5)).replace(microsecond=0)
    a = FakeMailItem("ENTRY-A", subject="Disk alert", received=ts, body="disk 91%")
    b = FakeMailItem("ENTRY-B", subject="Disk alert", received=ts, body="disk 95%")
    counts, state = run_inbox([a, b])
    assert counts["written"] == 2
    files = md_files(cfg)
    assert len(files) == 2
    contents = " ".join(open(cfg / f, encoding="utf-8").read() for f in files)
    assert "disk 91%" in contents and "disk 95%" in contents
    assert set(state["processed_ids"]["inbox"]) == {"ENTRY-A", "ENTRY-B"}


def test_filename_is_stable_for_same_entry_id(cfg):
    item = FakeMailItem("ENTRY-A", subject="Hello")
    run_inbox([item])
    run_inbox([item])  # fresh state: re-export overwrites rather than duplicating
    assert len(md_files(cfg)) == 1


NASTY_SUBJECTS = [
    r"Re: C:\Reports\Q3 \new\table",
    'He said "approve" today',
    "Line one\nLine two",
    "Colon: and # hash and - dash",
    "- leading dash",
    "Привет, отчёт за квартал \U0001F600",
    "ends with backslash \\",
    "separator\u2028here\x85and\x7f",
    "lone surrogate \ud800 survives",
    "---",
    "null",
]


@pytest.mark.parametrize("subject", NASTY_SUBJECTS)
def test_frontmatter_is_valid_yaml_for_awkward_subjects(cfg, subject):
    item = FakeMailItem("ENTRY-1", subject=subject, body="body text")
    counts, _ = run_inbox([item])
    assert counts["written"] == 1
    meta, body = read_frontmatter(cfg / md_files(cfg)[0])
    expected = oe.scrub_text(subject)
    # YAML folds the escaped line separators back into the same characters
    assert meta["subject"] == expected
    assert meta["entry_id"] == "ENTRY-1"
    assert "body text" in body


def test_attachment_filename_with_backslash_and_quote_is_valid_yaml(cfg):
    class Att:
        FileName = 'C:\\tmp\\"weird".docx'
        Size = 12

    item = FakeMailItem("ENTRY-1", attachments=[Att()])
    run_inbox([item])
    meta, _ = read_frontmatter(cfg / md_files(cfg)[0])
    assert meta["attachments"] == [{"filename": 'C:\\tmp\\"weird".docx', "size_bytes": 12}]


def test_unreadable_body_is_a_failure_not_an_empty_file(cfg):
    bad = FakeMailItem("ENTRY-BAD", body_error=True)
    good = FakeMailItem("ENTRY-GOOD", subject="Fine")
    counts, state = run_inbox([bad, good])
    assert counts["failed"] == 1
    assert counts["written"] == 1
    assert len(md_files(cfg)) == 1
    assert "ENTRY-BAD" not in state["processed_ids"]["inbox"]
    assert "ENTRY-GOOD" in state["processed_ids"]["inbox"]


def test_genuinely_empty_body_is_exported(cfg):
    item = FakeMailItem("ENTRY-EMPTY", body="", html=None)
    counts, state = run_inbox([item])
    assert counts["failed"] == 0 and counts["written"] == 1
    assert "ENTRY-EMPTY" in state["processed_ids"]["inbox"]


def test_html_fallback_used_when_plain_body_empty(cfg):
    item = FakeMailItem("ENTRY-H", body="", html="<p>Hello <b>world</b></p>")
    record = adapter.read_content(item, adapter.read_envelope(item, "inbox", "ENTRY-H"))
    result = oe.get_body_result(record)
    assert result.error is None
    assert "Hello" in result.text and "world" in result.text


def test_one_exception_does_not_abort_the_run(cfg, monkeypatch):
    real = oe.write_markdown

    def flaky(output_dir, record, *a, **k):
        if record.entry_id == "ENTRY-2":
            raise OSError("disk full")
        return real(output_dir, record, *a, **k)

    monkeypatch.setattr(oe, "write_markdown", flaky)
    items = [FakeMailItem(f"ENTRY-{i}", subject=f"S{i}") for i in (1, 2, 3)]
    counts, state = run_inbox(items)
    assert counts["written"] == 2 and counts["failed"] == 1
    assert set(state["processed_ids"]["inbox"]) == {"ENTRY-1", "ENTRY-3"}


def test_bcc_is_not_merged_into_cc(cfg):
    item = FakeMailItem(
        "ENTRY-1",
        recipients=[("To Person", adapter.OL_TO), ("Cc Person", adapter.OL_CC), ("Secret Person", adapter.OL_BCC)],
    )
    run_inbox([item])
    meta, _ = read_frontmatter(cfg / md_files(cfg)[0])
    assert meta["to"] == "To Person"
    assert meta["cc"] == "Cc Person"
    assert meta["bcc"] == "Secret Person"


def test_failed_write_leaves_no_partial_or_temp_file(cfg, monkeypatch):
    def boom(src, dst):
        raise OSError("simulated crash before rename")

    monkeypatch.setattr(oe.os, "replace", boom)
    counts, _ = run_inbox([FakeMailItem("ENTRY-1")])
    assert counts["failed"] == 1
    assert [f for f in os.listdir(cfg)] == []


def test_item_without_entry_id_is_counted_as_failure(cfg):
    from fakes import RaisingItem
    counts, _ = run_inbox([RaisingItem()])
    assert counts["failed"] == 1 and counts["written"] == 0


# --------------------------------------------------------------------------------------------
# Frontmatter `date`: local clock time with the correct UTC offset (pywin32's label is wrong)
# --------------------------------------------------------------------------------------------

from datetime import timezone  # noqa: E402

EDT = timezone(timedelta(hours=-4))


def test_local_iso_attaches_the_given_offset_to_the_clock_value():
    value = datetime(2026, 10, 6, 19, 5, 33, 386000)
    assert oe.local_iso(value, tz=EDT) == "2026-10-06T19:05:33.386000-04:00"


def test_local_iso_ignores_a_wrong_timezone_label():
    labelled_as_london = datetime(2026, 10, 6, 19, 5, 33, 386000, tzinfo=timezone(timedelta(hours=1)))
    assert oe.local_iso(labelled_as_london, tz=EDT) == "2026-10-06T19:05:33.386000-04:00"


def test_local_iso_uses_the_machines_own_offset_by_default():
    value = datetime(2026, 10, 6, 19, 5, 33, 386000)
    parsed = datetime.fromisoformat(oe.local_iso(value))
    assert parsed.replace(tzinfo=None) == value                 # the clock value is untouched
    assert parsed.utcoffset() == value.astimezone().utcoffset()   # and the machine's offset is used


def test_local_iso_falls_back_to_the_bare_clock_value_when_no_offset_can_be_computed(monkeypatch):
    def refuse(naive):
        raise OSError("timestamp out of range")

    monkeypatch.setattr(oe, "_attach_local_offset", refuse)
    assert oe.local_iso(datetime(4501, 1, 1)) == "4501-01-01T00:00:00"


def test_exported_date_has_an_offset_and_the_filename_keeps_the_clock_time(cfg):
    wrong_label = timezone(timedelta(hours=5, minutes=45))      # no real machine here: cannot match by luck
    received = datetime(2026, 10, 6, 19, 5, 33, 386000, tzinfo=wrong_label)
    run_inbox([FakeMailItem("E1", received=received)])
    name = md_files(cfg)[0]
    assert name.startswith("20261006_190533_inbox_")
    meta, _ = read_frontmatter(cfg / name)
    parsed = datetime.fromisoformat(meta["date"])
    assert parsed.utcoffset() is not None
    assert parsed.replace(tzinfo=None) == datetime(2026, 10, 6, 19, 5, 33, 386000)
    assert parsed.utcoffset() == datetime(2026, 10, 6, 19, 5, 33).astimezone().utcoffset()


def test_multiple_recipients_use_semicolon_so_last_first_names_stay_whole(cfg):
    item = FakeMailItem(
        "ENTRY-1",
        recipients=[("Kelleher, John (Parks)", adapter.OL_TO), ("Rivera, Alex", adapter.OL_TO),
                    ("Cc, One", adapter.OL_CC), ("Cc, Two", adapter.OL_CC),
                    ("Hidden, A", adapter.OL_BCC), ("Hidden, B", adapter.OL_BCC)],
    )
    run_inbox([item])
    meta, _ = read_frontmatter(cfg / md_files(cfg)[0])
    assert meta["to"] == "Kelleher, John (Parks); Rivera, Alex"
    assert meta["cc"] == "Cc, One; Cc, Two"
    assert meta["bcc"] == "Hidden, A; Hidden, B"
    assert [n.strip() for n in meta["to"].split(";")] == ["Kelleher, John (Parks)", "Rivera, Alex"]
