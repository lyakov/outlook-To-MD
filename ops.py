"""
Operational plumbing for unattended runs (no Outlook dependency):

    setup_logging / teardown_logging   rotating log file + console
    RunLock                            one run at a time (stale and dead-process aware)
    Watchdog                           hard stop when a run hangs (e.g. an Outlook security prompt)
    write_manifest                     one small JSON file per run, with counts and the exit status
    atomic_write_text                  write-then-rename file writes

Exit codes, so Task Scheduler (or any wrapper) can tell what happened:
    0  clean run
    1  fatal: bad arguments or configuration, unreadable state file, Outlook unavailable
    2  run finished, but at least one message or folder failed (those are retried next run)
    3  another run holds the lock
    4  run exceeded its time limit and was stopped
"""

import json
import logging
import logging.handlers
import os
import socket
import sys
import threading
import time
from datetime import datetime

EXIT_OK = 0
EXIT_FATAL = 1
EXIT_FAILURES = 2
EXIT_LOCKED = 3
EXIT_TIMEOUT = 4

LOG_FILE_NAME = "outlook_export.log"
LOG_MAX_BYTES = 5 * 1024 * 1024
LOG_BACKUPS = 5
MANIFESTS_KEPT = 200
LOGGER_NAME = "outlook_export"

log = logging.getLogger(LOGGER_NAME)

_HANDLER_TAG = "_outlook_export_handler"


# ----------------------------------------------------------------------------
# FILES
# ----------------------------------------------------------------------------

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


# ----------------------------------------------------------------------------
# LOGGING
# ----------------------------------------------------------------------------

def setup_logging(log_dir, level="INFO", console=True):
    """Logs to <log_dir>/outlook_export.log (rotating, 5 x 5 MB) and, unless `console` is False,
    to stderr. With console=False (used by --check, which prints its own readable report) the
    log file still gets every line, but nothing is echoed to the screen. If the log directory
    cannot be used, the console handler is added regardless and the problem is reported, so a
    log failure is never silent. Log lines carry EntryIDs, property names and error text, never
    message content. Returns the log file path, or None."""
    teardown_logging()
    numeric = getattr(logging, str(level).upper(), None)
    if not isinstance(numeric, int):
        numeric = logging.INFO
    formatter = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    log.setLevel(numeric)

    def add_console():
        handler = logging.StreamHandler(sys.stderr)
        handler.setFormatter(formatter)
        setattr(handler, _HANDLER_TAG, True)
        log.addHandler(handler)

    if console:
        add_console()

    log_path = None
    try:
        os.makedirs(log_dir, exist_ok=True)
        log_path = os.path.join(log_dir, LOG_FILE_NAME)
        file_handler = logging.handlers.RotatingFileHandler(
            log_path, maxBytes=LOG_MAX_BYTES, backupCount=LOG_BACKUPS, encoding="utf-8")
        file_handler.setFormatter(formatter)
        setattr(file_handler, _HANDLER_TAG, True)
        log.addHandler(file_handler)
    except OSError as e:
        log_path = None
        if not console:
            add_console()
        log.warning("Could not open a log file in %s (%s); logging to the console only.", log_dir, e)
    return log_path


def teardown_logging():
    """Removes and closes the handlers installed by setup_logging (safe to call repeatedly)."""
    for handler in list(log.handlers):
        if getattr(handler, _HANDLER_TAG, False):
            log.removeHandler(handler)
            try:
                handler.flush()
                handler.close()
            except Exception:
                pass
    log.setLevel(logging.NOTSET)


def flush_logging():
    for handler in log.handlers:
        try:
            handler.flush()
        except Exception:
            pass


# ----------------------------------------------------------------------------
# RUN LOCK
# ----------------------------------------------------------------------------

class LockHeld(Exception):
    """Another run holds the lock. `info` is what its lock file says (may be empty)."""

    def __init__(self, info):
        self.info = info or {}
        super().__init__(self.describe())

    def describe(self):
        pid = self.info.get("pid", "unknown")
        started = self.info.get("started_iso", "unknown time")
        return f"another run is in progress (pid {pid}, started {started})"


def pid_alive(pid):
    """Whether a process with this PID exists. Errs on the side of 'alive' when unsure."""
    try:
        pid = int(pid)
        if pid <= 0:
            return True
        if os.name == "nt":
            import ctypes
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(0x1000, False, pid)   # PROCESS_QUERY_LIMITED_INFORMATION
            if not handle:
                # Access denied means it exists; invalid parameter (87) means it does not.
                return ctypes.GetLastError() != 87
            try:
                code = ctypes.c_ulong()
                if kernel32.GetExitCodeProcess(handle, ctypes.byref(code)):
                    return code.value == 259                 # STILL_ACTIVE
                return True
            finally:
                kernel32.CloseHandle(handle)
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except Exception:
        return True


class RunLock:
    """Lock file created with O_CREAT|O_EXCL so two runs cannot both start. A lock left by a
    crashed run is taken over when its process is gone (same machine) or when it is older than
    `stale_after_seconds`. Taking over a stale lock is not atomic against a second simultaneous
    taker; that needs two runs starting in the same instant after a crash."""

    def __init__(self, path, stale_after_seconds):
        self.path = path
        self.stale_after = stale_after_seconds
        self.token = f"{os.getpid()}-{time.time_ns()}"
        self.held = False

    def _read(self):
        try:
            with open(self.path, "r", encoding="utf-8") as f:
                info = json.load(f)
            return info if isinstance(info, dict) else {}
        except (OSError, ValueError):
            return {}

    def _is_stale(self, info):
        started = info.get("started")
        if not isinstance(started, (int, float)):
            try:
                started = os.path.getmtime(self.path)
            except OSError:
                return True   # vanished between our attempts: let the caller retry
        if time.time() - started > self.stale_after:
            return True
        if info.get("host") == socket.gethostname() and not pid_alive(info.get("pid")):
            return True
        return False

    def acquire(self):
        os.makedirs(os.path.dirname(self.path) or ".", exist_ok=True)
        for _attempt in range(3):
            try:
                fd = os.open(self.path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            except FileExistsError:
                info = self._read()
                if self._is_stale(info):
                    log.warning("Removing stale lock (%s).", LockHeld(info).describe())
                    try:
                        os.remove(self.path)
                    except OSError:
                        pass
                    continue
                raise LockHeld(info)
            now = time.time()
            payload = {"pid": os.getpid(), "host": socket.gethostname(), "token": self.token,
                       "started": now, "started_iso": datetime.fromtimestamp(now).isoformat(timespec="seconds")}
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(payload, f)
            self.held = True
            return self
        raise LockHeld(self._read())

    def release(self):
        """Removes the lock if it is still ours."""
        if not self.held:
            return
        self.held = False
        if self._read().get("token") == self.token:
            try:
                os.remove(self.path)
            except OSError:
                pass

    def __enter__(self):
        return self.acquire()

    def __exit__(self, *exc):
        self.release()
        return False


# ----------------------------------------------------------------------------
# WATCHDOG
# ----------------------------------------------------------------------------

def hard_exit(code):
    """Terminates the process immediately. A COM call blocked on a dialog cannot be interrupted
    from Python, so a normal exit would hang with it."""
    flush_logging()
    os._exit(code)


class Watchdog:
    """Calls `on_timeout` from a background thread if not cancelled within `seconds`.
    `seconds` of 0 or None disables it."""

    def __init__(self, seconds, on_timeout):
        self.seconds = seconds
        self.on_timeout = on_timeout
        self._timer = None

    def start(self):
        if self.seconds and self.seconds > 0:
            self._timer = threading.Timer(self.seconds, self._fire)
            self._timer.daemon = True
            self._timer.start()
        return self

    def _fire(self):
        try:
            self.on_timeout()
        except Exception:
            log.exception("watchdog handler failed")
            hard_exit(EXIT_TIMEOUT)

    def cancel(self):
        if self._timer is not None:
            self._timer.cancel()
            self._timer = None

    def __enter__(self):
        return self.start()

    def __exit__(self, *exc):
        self.cancel()
        return False


# ----------------------------------------------------------------------------
# RUN MANIFEST
# ----------------------------------------------------------------------------

def manifest_name(started, pid=None):
    return f"{started.strftime('%Y%m%d_%H%M%S')}_{pid or os.getpid()}.json"


def write_manifest(runs_dir, manifest, started, keep=MANIFESTS_KEPT):
    """Writes runs/<timestamp>_<pid>.json atomically and prunes the oldest beyond `keep`.
    Manifests hold counts, flags and EntryIDs of failures, never message content.
    Returns the path, or None if it could not be written (logged, never raised)."""
    try:
        path = os.path.join(runs_dir, manifest_name(started))
        atomic_write_text(path, json.dumps(manifest, indent=2, default=str))
    except Exception as e:
        log.warning("Could not write run manifest to %s: %s", runs_dir, e)
        return None
    try:
        names = sorted(n for n in os.listdir(runs_dir) if n.endswith(".json"))
        for old in names[:-keep] if keep > 0 else []:
            os.remove(os.path.join(runs_dir, old))
    except OSError:
        pass
    return path
