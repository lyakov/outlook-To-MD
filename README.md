# outlook-To-MD

Exports Outlook mail (Inbox and/or Sent Items) to individual markdown files with YAML
frontmatter metadata, for downstream LLM ingestion. Supports date/sender/subject filtering,
incremental recurring runs via a persisted watermark, and optional body/attachment cleaning
(signature, disclaimer, quoted-reply, signature-image, and tracking-pixel removal). Text cleaning
is conservative by default: it removes only high-confidence matches, keeps anything uncertain,
and records every removal in the file's frontmatter.

## Requirements

- Windows OS with Outlook desktop client installed and configured (uses COM automation via
  `pywin32`; will not run on Linux/macOS)
- Python 3.9+
- `pip install -r requirements.txt` (installs `pywin32` on Windows)
- Optional: `pip install -r requirements-html.txt` for better HTML-to-text conversion of HTML-only
  mail (installs `html2text`, which is GPL-3.0-or-later, so it is not installed by default)

## Quick Start

```bash
# Once, interactively, as the user that will run it: checks Outlook access and all folders
python outlook_export.py --check
```

```bash
# Last 30 days, both folders, no cleaning
python outlook_export.py

# Scoped, filtered, with cleaning
python outlook_export.py --start 2026-08-11 --end 2026-08-18 \
    --folders inbox --sender morgan --strip-all
```

Full usage, configuration reference, scheduling setup, and troubleshooting:

- [`docs/admin_manual.md`](docs/admin_manual.md) — installation, configuration, scheduling, security, troubleshooting
- [`docs/user_manual.md`](docs/user_manual.md) — day-to-day usage, examples, FAQ

## Development / Testing

Outlook access is isolated in `outlook_adapter.py`, the only module that touches COM objects. It
returns plain `MailRecord` data, so the export loop, filters, state handling, Markdown writer and
the cleaning pipeline (`body_cleaning.py`) are importable and testable on any platform, including
CI runners without Windows or Outlook. `pywin32` is imported lazily. `ops.py` holds the run
plumbing (logging, lock, time limit, run manifest). Keep the four modules in the same folder.

```bash
pip install -r requirements-dev.txt
pytest tests/ -v
```

`tests/fakes.py` provides plain-Python stand-ins for the Outlook COM objects (Exchange senders,
missing properties, recipient lookups), so the adapter, export loop, state handling and Markdown
writer are tested without Outlook. `pyyaml` is a test-only
dependency used to check that every generated frontmatter block parses. CI
(`.github/workflows/ci.yml`) runs the suite on Windows and Linux with Python 3.9 and 3.12.

The cleaning tests can also run without pytest: `python tests/test_cleaning.py`.

## Data Handling Note

This tool exports real mailbox content (sender, recipients, subject, full body text) to local
markdown files. Nothing in this repository, `outlook_export.py`, `README.md`, `docs/`,
`tests/`, contains any actual mailbox content. Do not commit generated output
(`state.json`, exported `.md` files) to this repository; see `.gitignore`. Even in a private
repo, treat generated export output the same as any other export of organizational email data.

## License

MIT. See [`LICENSE`](LICENSE).

Third-party packages keep their own licenses. In particular, `html2text` (an optional
dependency that improves HTML-to-text conversion) is GPL-3.0-or-later. It is opt-in: it is not
in `requirements.txt` or the package's required dependencies, it is not bundled or modified
here, and the tool works without it, using a built-in fallback converter.
