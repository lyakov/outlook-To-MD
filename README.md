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
- Python 3.8+
- `pip install pywin32`
- Optional: `pip install html2text` (improves HTML-to-text fallback quality)

## Quick Start

```bash
# Last 30 days, both folders, no cleaning
python outlook_export.py

# Scoped, filtered, with cleaning
python outlook_export.py --start 2026-08-11 --end 2026-08-18 \
    --folders inbox --sender kordich --strip-all
```

Full usage, configuration reference, scheduling setup, and troubleshooting:

- [`docs/admin_manual.md`](docs/admin_manual.md) — installation, configuration, scheduling, security, troubleshooting
- [`docs/user_manual.md`](docs/user_manual.md) — day-to-day usage, examples, FAQ

## Development / Testing

The Outlook/COM dependency (`pywin32`) is imported lazily, so the module and its pure-logic
functions are importable and testable on any platform, including CI runners without Windows or
Outlook. The cleaning pipeline lives in `body_cleaning.py` and has no Outlook dependency at all;
keep it in the same folder as `outlook_export.py`.

```bash
pip install pytest pyyaml html2text
pytest tests/ -v
```

`tests/fakes.py` provides plain-Python stand-ins for the Outlook COM objects, so the export loop,
state handling and Markdown writer are tested without Outlook. `pyyaml` is a test-only
dependency used to check that every generated frontmatter block parses; `html2text` is optional
but lets the HTML conversion tests run.

The cleaning tests can also run without pytest: `python tests/test_cleaning.py`.

## Data Handling Note

This tool exports real mailbox content (sender, recipients, subject, full body text) to local
markdown files. Nothing in this repository, `outlook_export.py`, `README.md`, `docs/`,
`tests/`, contains any actual mailbox content. Do not commit generated output
(`state.json`, exported `.md` files) to this repository; see `.gitignore`. Even in a private
repo, treat generated export output the same as any other export of organizational email data.

## License

Internal / unlicensed. Add a license here if this repository's visibility or intended use changes.
