"""
Shared test setup. Every test gets its own output, state, log, manifest and lock locations under
a temp directory, so nothing ever writes to the default C:\\OutlookExport paths and tests cannot
see each other's files or logging handlers.
"""

import os
import sys

import pytest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))
sys.path.insert(0, os.path.dirname(__file__))

import ops  # noqa: E402
import outlook_export as oe  # noqa: E402


@pytest.fixture(autouse=True)
def isolated_config(tmp_path, monkeypatch):
    work = tmp_path / "work"
    monkeypatch.setitem(oe.CONFIG, "OUTPUT_DIR", str(work / "markdown"))
    monkeypatch.setitem(oe.CONFIG, "STATE_FILE", str(work / "state.json"))
    monkeypatch.setitem(oe.CONFIG, "LOG_DIR", str(work / "logs"))
    monkeypatch.setitem(oe.CONFIG, "RUNS_DIR", str(work / "runs"))
    monkeypatch.setitem(oe.CONFIG, "LOCK_FILE", str(work / "outlook_export.lock"))
    yield work
    ops.teardown_logging()
