"""
Sync-state tests: durable state file, corrupt-file handling, ad hoc runs not moving the baseline,
watermark rules, overlap window, date bounds. Uses fake Outlook objects (no Windows needed).
"""

import json
import os
import sys
from datetime import datetime, timedelta
from types import SimpleNamespace

import pytest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))
sys.path.insert(0, os.path.dirname(__file__))

import outlook_adapter as adapter
import outlook_export as oe
from fakes import FakeMailItem, FakeNamespace, make_args


@pytest.fixture
def cfg(tmp_path, monkeypatch):
    monkeypatch.setitem(oe.CONFIG, "OUTPUT_DIR", str(tmp_path / "out"))
    monkeypatch.setitem(oe.CONFIG, "STATE_FILE", str(tmp_path / "state.json"))
    return tmp_path


def iso(dt):
    return dt.isoformat()


# ---------------------------------------------------------------- state file durability

def test_missing_state_file_gives_fresh_state(cfg):
    assert oe.load_state(str(cfg / "nope.json")) == oe.new_state()


@pytest.mark.parametrize("content", ["", "{", '{"watermarks": {"inbox": "garbage"}}', "[1, 2]",
                                     '{"watermarks": []}', '{"processed_ids": {"inbox": 5}}'])
def test_corrupt_state_is_quarantined_and_raises(cfg, content):
    path = cfg / "state.json"
    path.write_text(content, encoding="utf-8")
    with pytest.raises(oe.StateError):
        oe.load_state(str(path))
    assert not path.exists()
    assert any(n.startswith("state.json.corrupt-") for n in os.listdir(cfg))


def test_save_is_atomic_and_keeps_backup(cfg):
    path = str(cfg / "state.json")
    first = oe.new_state()
    first["watermarks"]["inbox"] = "2026-08-18T09:00:00"
    oe.save_state(path, first)
    second = oe.new_state()
    second["watermarks"]["inbox"] = "2026-08-19T09:00:00"
    oe.save_state(path, second)
    assert json.load(open(path))["watermarks"]["inbox"] == "2026-08-19T09:00:00"
    assert json.load(open(path + ".bak"))["watermarks"]["inbox"] == "2026-08-18T09:00:00"
    assert not os.path.exists(path + ".tmp")


def test_crash_during_save_keeps_previous_state(cfg, monkeypatch):
    path = str(cfg / "state.json")
    good = oe.new_state()
    good["watermarks"]["inbox"] = "2026-08-18T09:00:00"
    oe.save_state(path, good)

    def boom(src, dst):
        raise OSError("power loss")

    monkeypatch.setattr(oe.os, "replace", boom)
    with pytest.raises(OSError):
        oe.save_state(path, oe.new_state())
    monkeypatch.undo()
    assert oe.load_state(path)["watermarks"]["inbox"] == "2026-08-18T09:00:00"


def test_version1_state_is_upgraded(cfg):
    path = cfg / "state.json"
    path.write_text(json.dumps({
        "watermarks": {"inbox": "2026-08-18T09:12:00"},
        "processed_ids": {"inbox": ["A", "B"]},
    }), encoding="utf-8")
    state = oe.load_state(str(path))
    assert state["version"] == oe.STATE_VERSION
    assert set(state["processed_ids"]["inbox"]) == {"A", "B"}
    assert state["watermarks"]["inbox"] == "2026-08-18T09:12:00"


# ---------------------------------------------------------------- watermark rules

def test_watermark_is_scan_boundary_and_never_moves_backward(cfg):
    now = datetime.now()
    future = now + timedelta(hours=5)
    state = oe.new_state()
    state["watermarks"]["inbox"] = iso(future)
    oe.process_folder(FakeNamespace(inbox=[]), "inbox", make_args(), state)
    assert oe._parse_dt(state["watermarks"]["inbox"]) == future

    state = oe.new_state()
    oe.process_folder(FakeNamespace(inbox=[]), "inbox", make_args(), state)
    wm = oe._parse_dt(state["watermarks"]["inbox"])
    assert abs((datetime.now() - wm).total_seconds()) < 60  # advanced even with zero mail


def test_failed_item_blocks_watermark_and_is_retried(cfg):
    old = datetime.now() - timedelta(hours=2)
    state = oe.new_state()
    state["watermarks"]["inbox"] = iso(old)
    bad = FakeMailItem("BAD", body_error=True, received=datetime.now() - timedelta(minutes=30))
    good = FakeMailItem("GOOD", received=datetime.now() - timedelta(minutes=20))
    counts = oe.process_folder(FakeNamespace(inbox=[bad, good]), "inbox", make_args(), state)
    assert counts["failed"] == 1
    assert oe._parse_dt(state["watermarks"]["inbox"]) == old
    assert "GOOD" in state["processed_ids"]["inbox"]

    # Next run: Outlook recovered. GOOD is skipped as a dupe, BAD is exported, watermark moves.
    bad_fixed = FakeMailItem("BAD", received=bad.ReceivedTime)
    counts = oe.process_folder(FakeNamespace(inbox=[bad_fixed, good]), "inbox", make_args(), state)
    assert counts["written"] == 1 and counts["dupes_skipped"] == 1 and counts["failed"] == 0
    assert oe._parse_dt(state["watermarks"]["inbox"]) > old


def test_overlap_window_exports_late_arriving_older_message(cfg):
    now = datetime.now()
    state = oe.new_state()
    state["watermarks"]["inbox"] = iso(now - timedelta(minutes=30))
    late = FakeMailItem("LATE", received=now - timedelta(minutes=100))  # older than watermark
    ns = FakeNamespace(inbox=[late])
    counts = oe.process_folder(ns, "inbox", make_args(), state)
    assert counts["written"] == 1
    # The scan really did reach back past the watermark
    restrict = ns.folders[6].Items.restrict_calls[0]
    start = datetime.strptime(restrict.split("'")[1], "%m/%d/%Y %I:%M %p")
    assert start <= now - timedelta(minutes=30 + oe.CONFIG["OVERLAP_BUFFER_MINUTES"] - 1)


def test_pruning_is_time_based_and_keeps_recent_ids(cfg):
    now = datetime.now()
    ids = {f"new{i}": iso(now - timedelta(seconds=20 * i)) for i in range(2500)}
    ids["ancient"] = iso(now - timedelta(days=30))
    kept = oe.prune_processed_ids(ids, now)
    assert "ancient" not in kept
    assert all(f"new{i}" in kept for i in range(2500))  # no arbitrary 2000 cap


# ---------------------------------------------------------------- date bounds

def test_end_date_is_inclusive_of_the_whole_day(cfg):
    late_on_end_day = FakeMailItem("E", received=datetime(2026, 8, 18, 17, 0))
    state = oe.new_state()
    args = make_args(start="2026-08-18", end="2026-08-18")
    _, end_dt = oe.resolve_date_bounds("inbox", args, state)
    assert end_dt == datetime(2026, 8, 19, 0, 0)
    assert late_on_end_day.ReceivedTime < end_dt


def test_restrict_uses_twelve_hour_clock_with_am_pm():
    s = adapter.build_restrict("[ReceivedTime]", datetime(2026, 8, 18, 14, 30), datetime(2026, 8, 19, 0, 5))
    assert "08/18/2026 02:30 PM" in s
    assert "08/19/2026 12:05 AM" in s
    assert "14:30" not in s
    assert "< '" in s  # end bound is exclusive


# ---------------------------------------------------------------- ad hoc runs vs. state

@pytest.mark.parametrize("kwargs", [
    {"start": "2026-08-01"}, {"end": "2026-08-18"}, {"sender_filters": ["kordich"]}, {"subject": "x"},
])
def test_cli_scoping_flags_make_a_run_adhoc(kwargs):
    assert oe.is_adhoc_run(make_args(**kwargs))


def test_plain_run_is_not_adhoc():
    assert not oe.is_adhoc_run(make_args())
    assert not oe.is_adhoc_run(make_args(folders="inbox", strip_signature=True))


def _run_main(monkeypatch, ns, argv):
    monkeypatch.setattr(adapter, "HAVE_WIN32COM", True)
    fake_client = SimpleNamespace(Dispatch=lambda name: ns)
    monkeypatch.setattr(adapter, "win32com", SimpleNamespace(client=fake_client))
    monkeypatch.setattr(sys, "argv", ["outlook_export.py"] + argv)
    return oe.main()


def test_adhoc_run_leaves_state_file_byte_identical(cfg, monkeypatch):
    state_path = cfg / "state.json"
    base = oe.new_state()
    base["watermarks"]["inbox"] = iso(datetime.now() - timedelta(hours=1))
    base["processed_ids"]["inbox"] = {"X": iso(datetime.now() - timedelta(hours=2))}
    oe.save_state(str(state_path), base)
    before = state_path.read_bytes()

    item = FakeMailItem("KORDICH-1", sender_name="Tom Kordich", sender_smtp="tom@example.com",
                        received=datetime.now() - timedelta(minutes=5))
    ns = FakeNamespace(inbox=[item])
    code = _run_main(monkeypatch, ns, ["--folders", "inbox", "--sender", "kordich",
                                        "--start", "2026-01-01"])
    assert code == 0
    assert state_path.read_bytes() == before
    assert not os.path.exists(str(state_path) + ".bak")
    assert len(os.listdir(cfg / "out")) == 1  # but the files were written


def test_update_state_flag_lets_adhoc_run_save(cfg, monkeypatch):
    item = FakeMailItem("K1", received=datetime.now() - timedelta(minutes=5))
    code = _run_main(monkeypatch, FakeNamespace(inbox=[item]),
                     ["--folders", "inbox", "--start", "2026-01-01", "--update-state"])
    assert code == 0
    assert "K1" in oe.load_state(str(cfg / "state.json"))["processed_ids"]["inbox"]


def test_normal_run_saves_state_and_second_run_dedupes(cfg, monkeypatch):
    item = FakeMailItem("N1", received=datetime.now() - timedelta(minutes=5))
    ns = FakeNamespace(inbox=[item])
    assert _run_main(monkeypatch, ns, ["--folders", "inbox"]) == 0
    state = oe.load_state(str(cfg / "state.json"))
    assert "N1" in state["processed_ids"]["inbox"]
    out_before = os.listdir(cfg / "out")
    assert _run_main(monkeypatch, ns, ["--folders", "inbox"]) == 0
    assert os.listdir(cfg / "out") == out_before


def test_main_exits_nonzero_on_corrupt_state(cfg, monkeypatch):
    (cfg / "state.json").write_text("{not json", encoding="utf-8")
    with pytest.raises(SystemExit) as exc:
        _run_main(monkeypatch, FakeNamespace(), ["--folders", "inbox"])
    assert exc.value.code == 1


def test_main_returns_2_when_an_item_fails_and_still_saves_progress(cfg, monkeypatch):
    now = datetime.now()
    items = [FakeMailItem("BAD", body_error=True, received=now - timedelta(minutes=10)),
             FakeMailItem("OK", received=now - timedelta(minutes=9))]
    code = _run_main(monkeypatch, FakeNamespace(inbox=items), ["--folders", "inbox"])
    assert code == 2
    state = oe.load_state(str(cfg / "state.json"))
    assert set(state["processed_ids"]["inbox"]) == {"OK"}
    assert "inbox" not in state["watermarks"]  # first-ever run failed: no baseline claimed


def test_folder_level_failure_does_not_stop_other_folders(cfg, monkeypatch):
    class BrokenNS(FakeNamespace):
        def GetDefaultFolder(self, folder_id):
            if folder_id == 6:
                raise RuntimeError("store offline")
            return super().GetDefaultFolder(folder_id)

    item = FakeMailItem("S1", received=datetime.now() - timedelta(minutes=5))
    ns = BrokenNS(sent=[item])
    code = _run_main(monkeypatch, ns, ["--folders", "inbox,sent"])
    assert code == 2
    state = oe.load_state(str(cfg / "state.json"))
    assert "S1" in state["processed_ids"]["sent"]
    assert "inbox" not in state["watermarks"]
