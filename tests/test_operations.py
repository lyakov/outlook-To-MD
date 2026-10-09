"""
Operations tests: logging, run lock, watchdog, run manifest, exit codes, --check.
Uses fake Outlook objects; nothing here needs Windows or Outlook.
"""

import json
import logging
import os
import subprocess
import sys
import threading
import time
from datetime import datetime, timedelta
from types import SimpleNamespace

import pytest

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))

import ops
import outlook_adapter as adapter
import outlook_export as oe
from fakes import FakeMailItem, FakeNamespace


def cfg_path(key):
    return oe.CONFIG[key]


def manifests():
    runs = cfg_path("RUNS_DIR")
    if not os.path.isdir(runs):
        return []
    return [json.load(open(os.path.join(runs, n), encoding="utf-8"))
            for n in sorted(os.listdir(runs)) if n.endswith(".json")]


def run_main(monkeypatch, ns, argv):
    monkeypatch.setattr(adapter, "HAVE_WIN32COM", True)
    monkeypatch.setattr(adapter, "win32com", SimpleNamespace(client=SimpleNamespace(Dispatch=lambda name: ns)))
    monkeypatch.setattr(sys, "argv", ["outlook_export.py"] + argv)
    return oe.main()


def fresh_item(entry_id="E1", **kw):
    return FakeMailItem(entry_id, received=datetime.now() - timedelta(minutes=5), **kw)


def dead_pid():
    proc = subprocess.Popen([sys.executable, "-c", "pass"])
    proc.wait()
    return proc.pid


def write_lock(path, **overrides):
    info = {"pid": os.getpid(), "host": ops.socket.gethostname(), "token": "other",
            "started": time.time(), "started_iso": "now"}
    info.update(overrides)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(info, f)


# --------------------------------------------------------------------------------------------
# Logging
# --------------------------------------------------------------------------------------------

def test_logging_writes_a_file_and_is_not_duplicated_by_repeated_setup(tmp_path):
    log_dir = str(tmp_path / "logs")
    ops.setup_logging(log_dir)
    ops.setup_logging(log_dir)
    ops.log.info("hello once")
    ops.flush_logging()
    text = open(os.path.join(log_dir, ops.LOG_FILE_NAME), encoding="utf-8").read()
    assert text.count("hello once") == 1
    assert len([h for h in ops.log.handlers if getattr(h, ops._HANDLER_TAG, False)]) == 2
    ops.teardown_logging()
    assert not [h for h in ops.log.handlers if getattr(h, ops._HANDLER_TAG, False)]


def test_unusable_log_directory_falls_back_to_console(tmp_path, caplog):
    blocker = tmp_path / "file"
    blocker.write_text("x")
    caplog.set_level(logging.WARNING)
    assert ops.setup_logging(str(blocker / "logs")) is None
    assert any("console only" in r.getMessage() for r in caplog.records)


def test_log_and_manifest_contain_no_message_content(monkeypatch):
    item = fresh_item("E1", subject="SECRET-SUBJECT", body="SECRET-BODY-TEXT",
                      sender_name="SECRET-SENDER", sender_smtp="secret@example.com",
                      recipients=[("SECRET-RECIPIENT", adapter.OL_TO)])
    bad = fresh_item("E2", subject="SECRET-SUBJECT-2", body_error=True)
    assert run_main(monkeypatch, FakeNamespace(inbox=[item, bad]), ["--folders", "inbox"]) == 2
    log_text = open(os.path.join(cfg_path("LOG_DIR"), ops.LOG_FILE_NAME), encoding="utf-8").read()
    manifest_text = json.dumps(manifests())
    for secret in ("SECRET-SUBJECT", "SECRET-BODY-TEXT", "SECRET-SENDER", "secret@example.com", "SECRET-RECIPIENT"):
        assert secret not in log_text and secret not in manifest_text
    assert "E2" in log_text            # the failed EntryID is logged


def test_run_summary_is_logged_to_the_file(monkeypatch):
    run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]), ["--folders", "inbox"])
    text = open(os.path.join(cfg_path("LOG_DIR"), ops.LOG_FILE_NAME), encoding="utf-8").read()
    assert "[inbox] window" in text and "written=1" in text and "Run finished cleanly" in text


# --------------------------------------------------------------------------------------------
# Run lock
# --------------------------------------------------------------------------------------------

def test_lock_acquire_release_and_exclusion(tmp_path):
    path = str(tmp_path / "run.lock")
    first = ops.RunLock(path, 3600).acquire()
    assert json.load(open(path))["pid"] == os.getpid()
    with pytest.raises(ops.LockHeld) as exc:
        ops.RunLock(path, 3600).acquire()
    assert str(os.getpid()) in str(exc.value)
    first.release()
    assert not os.path.exists(path)
    ops.RunLock(path, 3600).acquire().release()


def test_release_never_removes_someone_elses_lock(tmp_path):
    path = str(tmp_path / "run.lock")
    mine = ops.RunLock(path, 3600).acquire()
    write_lock(path, token="someone-else")        # our lock was replaced (e.g. judged stale)
    mine.release()
    assert os.path.exists(path)


def test_context_manager_releases_on_error(tmp_path):
    path = str(tmp_path / "run.lock")
    with pytest.raises(RuntimeError):
        with ops.RunLock(path, 3600):
            raise RuntimeError("boom")
    assert not os.path.exists(path)


def test_old_lock_is_taken_over(tmp_path, caplog):
    path = str(tmp_path / "run.lock")
    write_lock(path, started=time.time() - 7200, host="some-other-host")
    caplog.set_level(logging.WARNING)
    lock = ops.RunLock(path, 3600).acquire()
    assert lock.held and any("stale lock" in r.getMessage() for r in caplog.records)


def test_lock_from_a_dead_process_on_this_machine_is_taken_over_immediately(tmp_path):
    path = str(tmp_path / "run.lock")
    write_lock(path, pid=dead_pid())
    assert ops.RunLock(path, 3600).acquire().held


def test_recent_lock_from_a_live_process_is_respected(tmp_path):
    path = str(tmp_path / "run.lock")
    write_lock(path)
    with pytest.raises(ops.LockHeld):
        ops.RunLock(path, 3600).acquire()


def test_recent_lock_from_another_host_is_respected_even_if_pid_unknown(tmp_path):
    path = str(tmp_path / "run.lock")
    write_lock(path, host="other-machine", pid=dead_pid())
    with pytest.raises(ops.LockHeld):
        ops.RunLock(path, 3600).acquire()


def test_unreadable_lock_file_uses_its_modification_time(tmp_path):
    path = tmp_path / "run.lock"
    path.write_text("not json")
    with pytest.raises(ops.LockHeld):
        ops.RunLock(str(path), 3600).acquire()            # fresh: respected
    old = time.time() - 7200
    os.utime(path, (old, old))
    assert ops.RunLock(str(path), 3600).acquire().held     # old: taken over


def test_only_one_of_many_simultaneous_starters_gets_the_lock(tmp_path):
    path = str(tmp_path / "run.lock")
    results, barrier = [], threading.Barrier(12)

    def attempt():
        barrier.wait()
        try:
            ops.RunLock(path, 3600).acquire()
            results.append("won")
        except ops.LockHeld:
            results.append("held")

    threads = [threading.Thread(target=attempt) for _ in range(12)]
    [t.start() for t in threads]
    [t.join() for t in threads]
    assert results.count("won") == 1 and results.count("held") == 11


# --------------------------------------------------------------------------------------------
# Watchdog
# --------------------------------------------------------------------------------------------

def test_watchdog_fires_when_not_cancelled():
    fired = threading.Event()
    with ops.Watchdog(0.1, fired.set):
        assert fired.wait(2)


def test_watchdog_cancel_and_disabled():
    fired = threading.Event()
    with ops.Watchdog(0.2, fired.set):
        pass
    time.sleep(0.4)
    assert not fired.is_set()
    ops.Watchdog(0, fired.set).start()
    ops.Watchdog(None, fired.set).start()
    time.sleep(0.2)
    assert not fired.is_set()


def test_watchdog_really_terminates_a_hung_process():
    code = ("import sys, time; sys.path.insert(0, %r); import ops\n"
            "ops.Watchdog(0.5, lambda: ops.hard_exit(ops.EXIT_TIMEOUT)).start()\n"
            "time.sleep(30)\n" % ROOT)
    started = time.time()
    proc = subprocess.run([sys.executable, "-c", code], timeout=20)
    assert proc.returncode == ops.EXIT_TIMEOUT
    assert time.time() - started < 15


# --------------------------------------------------------------------------------------------
# Manifest
# --------------------------------------------------------------------------------------------

def test_manifest_is_pruned_to_the_newest(tmp_path):
    runs = str(tmp_path / "runs")
    base = datetime(2026, 1, 1)
    for i in range(6):
        ops.write_manifest(runs, {"n": i}, base + timedelta(seconds=i), keep=3)
    kept = sorted(os.listdir(runs))
    assert len(kept) == 3 and [json.load(open(os.path.join(runs, k)))["n"] for k in kept] == [3, 4, 5]


def test_manifest_write_failure_is_logged_not_raised(tmp_path, caplog):
    blocker = tmp_path / "runs"
    blocker.write_text("a file where a folder should be")
    caplog.set_level(logging.WARNING)
    assert ops.write_manifest(str(blocker), {}, datetime.now()) is None
    assert any("run manifest" in r.getMessage() for r in caplog.records)


def test_manifest_content_for_a_clean_run(monkeypatch):
    items = [fresh_item("E1"), fresh_item("E2", subject="Other")]
    assert run_main(monkeypatch, FakeNamespace(inbox=items), ["--folders", "inbox", "--strip-signature"]) == 0
    (m,) = manifests()
    assert m["status"] == "ok" and m["exit_code"] == 0
    assert m["tool_version"] == oe.__version__
    assert m["argv"] == ["--folders", "inbox", "--strip-signature"]
    assert m["adhoc"] is False and m["state_saved"] is True
    assert m["cleaning"] == {"rules": ["strip_signature"], "mode": "conservative", "keep_raw": "on-warning"}
    inbox = m["folders"]["inbox"]
    assert inbox["written"] == 2 and inbox["failed"] == 0 and inbox["watermark_advanced"] is True
    assert len(inbox["window"]) == 2 and inbox["failures"] == []
    assert m["duration_seconds"] >= 0 and m["finished"] >= m["started"]


def test_manifest_records_failures_and_unadvanced_watermark(monkeypatch):
    items = [fresh_item("GOOD"), fresh_item("BAD", body_error=True)]
    assert run_main(monkeypatch, FakeNamespace(inbox=items), ["--folders", "inbox"]) == 2
    (m,) = manifests()
    assert m["status"] == "completed_with_failures" and m["exit_code"] == 2
    inbox = m["folders"]["inbox"]
    assert inbox["watermark_advanced"] is False
    assert inbox["failures"][0]["entry_id"] == "BAD" and "body" in inbox["failures"][0]["error"]


def test_adhoc_run_manifest_says_state_was_not_saved(monkeypatch):
    assert run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]),
                    ["--folders", "inbox", "--sender", "alice"]) == 0
    (m,) = manifests()
    assert m["adhoc"] is True and m["state_saved"] is False
    assert not os.path.exists(cfg_path("STATE_FILE"))


# --------------------------------------------------------------------------------------------
# Exit codes
# --------------------------------------------------------------------------------------------

def test_exit_0_clean_and_2_with_failures(monkeypatch):
    assert run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]), ["--folders", "inbox"]) == ops.EXIT_OK
    items = [fresh_item("E2", body_error=True)]
    assert run_main(monkeypatch, FakeNamespace(inbox=items), ["--folders", "inbox"]) == ops.EXIT_FAILURES


def test_exit_3_when_another_run_holds_the_lock(monkeypatch):
    write_lock(cfg_path("LOCK_FILE"))
    code = run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]), ["--folders", "inbox"])
    assert code == ops.EXIT_LOCKED
    assert not os.path.exists(cfg_path("OUTPUT_DIR")) or not os.listdir(cfg_path("OUTPUT_DIR"))
    assert not os.path.exists(cfg_path("STATE_FILE"))
    (m,) = manifests()
    assert m["status"] == "locked" and m["exit_code"] == 3
    assert os.path.exists(cfg_path("LOCK_FILE"))           # the other run's lock is untouched


def test_stale_lock_does_not_block_a_run(monkeypatch):
    write_lock(cfg_path("LOCK_FILE"), pid=dead_pid())
    assert run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]), ["--folders", "inbox"]) == 0
    assert not os.path.exists(cfg_path("LOCK_FILE"))


def test_lock_is_released_after_every_kind_of_finish(monkeypatch):
    run_main(monkeypatch, FakeNamespace(inbox=[fresh_item("E", body_error=True)]), ["--folders", "inbox"])
    assert not os.path.exists(cfg_path("LOCK_FILE"))
    (open(cfg_path("STATE_FILE"), "w")).write("{broken")
    assert run_main(monkeypatch, FakeNamespace(), ["--folders", "inbox"]) == 1
    assert not os.path.exists(cfg_path("LOCK_FILE"))


def test_adhoc_runs_do_not_take_the_lock(monkeypatch):
    write_lock(cfg_path("LOCK_FILE"))
    code = run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]),
                    ["--folders", "inbox", "--subject", "status"])
    assert code == 0 and os.path.exists(cfg_path("LOCK_FILE"))


def test_unexpected_error_is_exit_1_and_still_recorded(monkeypatch):
    def boom():
        raise RuntimeError("Outlook is not running")

    monkeypatch.setattr(adapter, "HAVE_WIN32COM", True)
    monkeypatch.setattr(adapter, "win32com", SimpleNamespace(client=SimpleNamespace(
        Dispatch=lambda name: boom())))
    monkeypatch.setattr(sys, "argv", ["outlook_export.py", "--folders", "inbox"])
    assert oe.main() == 1
    (m,) = manifests()
    assert m["status"] == "fatal" and not os.path.exists(cfg_path("LOCK_FILE"))
    assert "Outlook is not running" in open(os.path.join(cfg_path("LOG_DIR"), ops.LOG_FILE_NAME)).read()


def test_bad_arguments_and_config_exit_1(monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["outlook_export.py", "--no-such-flag"])
    with pytest.raises(SystemExit) as exc:
        oe.main()
    assert exc.value.code == 1                    # not argparse's default 2
    assert run_main(monkeypatch, FakeNamespace(), ["--folders", "drafts"]) == 1
    monkeypatch.setitem(oe.CONFIG, "LOG_LEVEL", "LOUD")
    assert run_main(monkeypatch, FakeNamespace(), []) == 1
    monkeypatch.setitem(oe.CONFIG, "LOG_LEVEL", "INFO")
    monkeypatch.setitem(oe.CONFIG, "RUN_TIMEOUT_MINUTES", -5)
    assert run_main(monkeypatch, FakeNamespace(), []) == 1
    assert "ERROR" in capsys.readouterr().err


def test_version_flag(monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["outlook_export.py", "--version"])
    with pytest.raises(SystemExit) as exc:
        oe.main()
    assert exc.value.code == 0 and oe.__version__ in capsys.readouterr().out


# --------------------------------------------------------------------------------------------
# Time limit
# --------------------------------------------------------------------------------------------

def test_hung_run_is_stopped_recorded_and_unlocked(monkeypatch):
    monkeypatch.setitem(oe.CONFIG, "RUN_TIMEOUT_MINUTES", 0.01)        # 0.6 s
    seen = {}
    fired = threading.Event()

    def fake_hard_exit(code):
        seen["code"] = code
        seen["manifests"] = manifests()
        seen["lock_present"] = os.path.exists(cfg_path("LOCK_FILE"))
        seen["state_present"] = os.path.exists(cfg_path("STATE_FILE"))
        fired.set()

    monkeypatch.setattr(ops, "hard_exit", fake_hard_exit)

    class HangingNamespace(FakeNamespace):
        def GetDefaultFolder(self, folder_id):
            fired.wait(10)                                             # an Outlook call stuck on a dialog
            return super().GetDefaultFolder(folder_id)

    run_main(monkeypatch, HangingNamespace(), ["--folders", "inbox"])
    assert fired.is_set()
    assert seen["code"] == ops.EXIT_TIMEOUT
    assert [m["status"] for m in seen["manifests"]] == ["timeout"]
    assert seen["lock_present"] is False and seen["state_present"] is False


def test_lock_staleness_follows_the_run_timeout(monkeypatch):
    monkeypatch.setitem(oe.CONFIG, "RUN_TIMEOUT_MINUTES", 60)
    assert oe.lock_stale_seconds() == (60 + oe.LOCK_STALE_MARGIN_MINUTES) * 60
    monkeypatch.setitem(oe.CONFIG, "RUN_TIMEOUT_MINUTES", 0)
    assert oe.lock_stale_seconds() == (oe.DEFAULT_LOCK_STALE_MINUTES + oe.LOCK_STALE_MARGIN_MINUTES) * 60


# --------------------------------------------------------------------------------------------
# --check
# --------------------------------------------------------------------------------------------

def test_check_passes_and_exports_nothing(monkeypatch, capsys):
    ns = FakeNamespace(inbox=[fresh_item("E1"), fresh_item("E2")])
    ns.folders[6].Items.Count = 2
    ns.folders[5].Items.Count = 0
    assert run_main(monkeypatch, ns, ["--check"]) == 0
    out = capsys.readouterr().out
    assert "Check passed." in out and "inbox: 2 items" in out and "sent: 0 items" in out
    assert not [f for f in os.listdir(cfg_path("OUTPUT_DIR"))]     # only the probe, removed again
    assert not os.path.exists(cfg_path("STATE_FILE"))
    assert manifests() == [] and not os.path.exists(cfg_path("LOCK_FILE"))


def test_check_reports_connection_failure(monkeypatch, capsys):
    class Broken(FakeNamespace):
        def GetDefaultFolder(self, folder_id):
            raise RuntimeError("Outlook not reachable")

    assert run_main(monkeypatch, Broken(), ["--check"]) == 1
    out = capsys.readouterr().out
    assert "[FAIL] Outlook connection" in out and "Check found 1 problem" in out


def test_check_does_not_move_a_corrupt_state_file(monkeypatch, capsys):
    ns = FakeNamespace()
    ns.folders[6].Items.Count = ns.folders[5].Items.Count = 0
    os.makedirs(os.path.dirname(cfg_path("STATE_FILE")), exist_ok=True)
    open(cfg_path("STATE_FILE"), "w").write("{broken")
    assert run_main(monkeypatch, ns, ["--check"]) == 1
    assert "[FAIL]" in capsys.readouterr().out
    assert open(cfg_path("STATE_FILE")).read() == "{broken"
    assert not [n for n in os.listdir(os.path.dirname(cfg_path("STATE_FILE"))) if "corrupt" in n]


def test_check_reports_unwritable_output_folder(monkeypatch, capsys, tmp_path):
    blocker = tmp_path / "blocker"
    blocker.write_text("x")
    monkeypatch.setitem(oe.CONFIG, "OUTPUT_DIR", str(blocker / "markdown"))
    ns = FakeNamespace()
    ns.folders[6].Items.Count = ns.folders[5].Items.Count = 0
    assert run_main(monkeypatch, ns, ["--check"]) == 1
    assert "output folder not writable" in capsys.readouterr().out


def test_check_gives_up_on_a_hung_outlook(monkeypatch, capsys):
    monkeypatch.setattr(oe, "CHECK_TIMEOUT_SECONDS", 0.2)
    exited = threading.Event()
    codes = []
    monkeypatch.setattr(ops, "hard_exit", lambda code: (codes.append(code), exited.set()))

    class Hanging(FakeNamespace):
        def GetDefaultFolder(self, folder_id):
            exited.wait(10)
            raise RuntimeError("gave up")

    run_main(monkeypatch, Hanging(), ["--check"])
    assert codes == [ops.EXIT_TIMEOUT]
    assert "security prompt" in capsys.readouterr().out


# --------------------------------------------------------------------------------------------
# Packaging consistency
# --------------------------------------------------------------------------------------------

def _read(name):
    return open(os.path.join(ROOT, name), encoding="utf-8").read()


def test_version_matches_pyproject():
    import re
    declared = re.search(r'^version\s*=\s*"([^"]+)"', _read("pyproject.toml"), re.M).group(1)
    assert declared == oe.__version__


def test_pyproject_lists_every_module_and_the_dependency_files_agree():
    import re
    modules = {f[:-3] for f in os.listdir(ROOT) if f.endswith(".py")}
    listed = set(re.search(r"py-modules\s*=\s*\[([^\]]*)\]", _read("pyproject.toml")).group(1)
                 .replace('"', "").replace(" ", "").split(","))
    assert listed == modules
    assert "pywin32" in _read("requirements.txt") and "pywin32" in _read("pyproject.toml")
    assert "pytest" in _read("requirements-dev.txt") and "pyyaml" in _read("requirements-dev.txt")


def _toml_list(name):
    import re
    match = re.search(r"^%s\s*=\s*\[(.*?)\]\s*$" % re.escape(name), _read("pyproject.toml"), re.M | re.S)
    assert match, f"{name} not found in pyproject.toml"
    return match.group(1)


def test_html2text_is_opt_in_everywhere():
    """html2text is GPL-3.0-or-later, so it must not be a default install."""
    assert "html2text" not in _toml_list("dependencies")
    assert "html2text" in _toml_list("html")                      # extra: pip install .[html]
    assert "html2text" not in _read("requirements.txt").replace("requirements-html.txt", "")
    assert "html2text" in _read("requirements-html.txt")
    assert "GPL" in _read("requirements-html.txt")
    assert "requirements-html.txt" in _read("requirements-dev.txt")   # tests exercise it


def test_app_imports_and_converts_html_without_html2text():
    code = (
        "import sys; sys.modules['html2text'] = None\n"           # makes 'import html2text' fail
        "import body_cleaning, outlook_export\n"
        "assert not body_cleaning.HAVE_HTML2TEXT and not outlook_export.HAVE_HTML2TEXT\n"
        "text, source = body_cleaning.html_to_text('<p>Fish &amp; chips</p><style>p{}</style>')\n"
        "assert source == 'html_fallback' and text == 'Fish & chips', (source, text)\n"
    )
    subprocess.run([sys.executable, "-c", code], cwd=ROOT, check=True)


def test_missing_html2text_is_mentioned_once_at_startup(monkeypatch, caplog):
    monkeypatch.setattr(oe, "HAVE_HTML2TEXT", False)
    caplog.set_level(logging.INFO)
    assert run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]), ["--folders", "inbox"]) == 0
    hints = [r.getMessage() for r in caplog.records if "html2text is not installed" in r.getMessage()]
    assert len(hints) == 1 and "optional" in hints[0]


def test_no_hint_when_html2text_is_installed(monkeypatch, caplog):
    monkeypatch.setattr(oe, "HAVE_HTML2TEXT", True)
    caplog.set_level(logging.INFO)
    run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]), ["--folders", "inbox"])
    assert not [r for r in caplog.records if "html2text is not installed" in r.getMessage()]


def test_license_is_mit_and_declared_consistently():
    import re
    text = _read("LICENSE")
    assert text.startswith("MIT License\n")
    assert re.search(r"^Copyright \(c\) \d{4} \S.+$", text, re.M)
    assert 'license = "MIT"' in _read("pyproject.toml")
    assert "LICENSE" in _read("README.md") and "unlicensed" not in _read("README.md").lower()


# --------------------------------------------------------------------------------------------
# --check output appears once (regression: each line used to appear twice on the console)
# --------------------------------------------------------------------------------------------

def _check_namespace(inbox=2, sent=0):
    ns = FakeNamespace()
    ns.folders[6].Items.Count = inbox
    ns.folders[5].Items.Count = sent
    return ns


def _log_text():
    return open(os.path.join(cfg_path("LOG_DIR"), ops.LOG_FILE_NAME), encoding="utf-8").read()


def test_check_prints_each_line_once_and_logs_it_once(monkeypatch, capsys):
    assert run_main(monkeypatch, _check_namespace(), ["--check"]) == 0
    captured = capsys.readouterr()
    screen = captured.out + captured.err
    for fragment in ("outlook_export " + oe.__version__, "Outlook connection", "output folder writable",
                     "state file readable", "run manifests folder usable", "lock file folder usable"):
        assert screen.count(fragment) == 1, f"{fragment!r} shown {screen.count(fragment)} times"
    assert screen.count("Check passed.") == 1
    assert " INFO " not in screen                       # no timestamped log echo on the screen
    log = _log_text()
    assert log.count("[OK] Outlook connection") == 1 and " INFO [OK]" in log   # the file keeps its copy


def test_check_failure_line_is_shown_once_and_logged_once(monkeypatch, capsys):
    class Broken(FakeNamespace):
        def GetDefaultFolder(self, folder_id):
            raise RuntimeError("Outlook not reachable")

    assert run_main(monkeypatch, Broken(), ["--check"]) == 1
    captured = capsys.readouterr()
    screen = captured.out + captured.err
    assert screen.count("[FAIL] Outlook connection") == 1
    assert " ERROR " not in screen
    assert _log_text().count("[FAIL] Outlook connection") == 1


def test_normal_run_still_logs_to_the_console(monkeypatch, capsys):
    assert run_main(monkeypatch, FakeNamespace(inbox=[fresh_item()]), ["--folders", "inbox"]) == 0
    err = capsys.readouterr().err
    assert err.count("Starting outlook_export") == 1 and err.count("Run finished cleanly") == 1
    assert " INFO " in err


def test_setup_logging_without_console_writes_only_the_file(tmp_path, capsys):
    log_dir = str(tmp_path / "logs")
    assert ops.setup_logging(log_dir, console=False) is not None
    kinds = sorted(type(h).__name__ for h in ops.log.handlers if getattr(h, ops._HANDLER_TAG, False))
    assert kinds == ["RotatingFileHandler"]
    ops.log.info("file only")
    ops.flush_logging()
    assert "file only" not in capsys.readouterr().err
    assert "file only" in open(os.path.join(log_dir, ops.LOG_FILE_NAME), encoding="utf-8").read()


def test_console_comes_back_when_the_log_file_is_unusable_even_without_console(tmp_path, capsys):
    blocker = tmp_path / "file"
    blocker.write_text("x")
    assert ops.setup_logging(str(blocker / "logs"), console=False) is None
    assert "console only" in capsys.readouterr().err        # the problem is never silent
    kinds = [type(h).__name__ for h in ops.log.handlers if getattr(h, ops._HANDLER_TAG, False)]
    assert kinds == ["StreamHandler"]


# --------------------------------------------------------------------------------------------
# Regression: a run that found nothing used to report "finished cleanly" on a real mailbox
# --------------------------------------------------------------------------------------------

def test_mail_in_the_window_is_exported_even_though_outlooks_date_filter_returns_nothing(monkeypatch):
    now = datetime.now()
    items = [FakeMailItem(f"M{i}", received=now - timedelta(hours=i + 1)) for i in range(22)]
    ns = FakeNamespace(inbox=items)
    code = run_main(monkeypatch, ns, ["--folders", "inbox", "--start", (now - timedelta(days=2)).strftime("%Y-%m-%d"),
                                      "--end", now.strftime("%Y-%m-%d")])
    assert code == 0
    assert len(os.listdir(cfg_path("OUTPUT_DIR"))) == 22
    assert ns.folders[6].Items.restrict_calls == []
    (m,) = manifests()
    inbox = m["folders"]["inbox"]
    assert inbox["written"] == 22 and inbox["scanned"] >= 22 and inbox["newest_seen"]


def test_folder_that_enumerates_nothing_is_a_failed_run_not_a_clean_one(monkeypatch, caplog):
    caplog.set_level(logging.ERROR)
    ns = FakeNamespace(inbox=[fresh_item("E1"), fresh_item("E2")], inbox_enumerates=False)
    code = run_main(monkeypatch, ns, ["--folders", "inbox"])
    assert code == ops.EXIT_FAILURES
    assert any("enumerating it returned none" in r.getMessage() for r in caplog.records)
    (m,) = manifests()
    assert m["status"] == "completed_with_failures"
    assert m["folders"]["inbox"]["watermark_advanced"] is False
    state = oe.load_state(cfg_path("STATE_FILE"))
    assert "inbox" not in state["watermarks"]          # the sync baseline did not move


def test_summary_line_shows_what_was_scanned(monkeypatch):
    now = datetime.now()
    ns = FakeNamespace(inbox=[FakeMailItem("A", received=now - timedelta(minutes=5)),
                              FakeMailItem("B", received=now - timedelta(days=90))])
    assert run_main(monkeypatch, ns, ["--folders", "inbox"]) == 0
    log = _log_text()
    assert "scanned=2" in log and "newest_seen=" in log and "written=1" in log
