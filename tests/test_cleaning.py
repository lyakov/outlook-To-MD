"""
Unit tests for the body/attachment cleaning heuristics in outlook_export.py.

These exercise only the pure-logic functions (regex-based text transforms), not any
Outlook/win32com interaction, so this file runs on any platform, including CI.

Run with:
    pip install pytest
    pytest tests/test_cleaning.py -v
"""

import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from outlook_export import (
    strip_quoted_header_block,
    strip_signature_block,
    strip_disclaimer_block,
    strip_tracking_pixels_html,
    clean_body,
)


def test_strip_quoted_header_removes_original_message_block():
    body = (
        "Hi Alex,\n\n"
        "Thanks for the update, looks good to proceed.\n\n"
        "Best regards,\nTom Kordich\n\n"
        "-----Original Message-----\n"
        "From: Alex Lyakhovich\n"
        "Sent: Monday, August 18, 2026 9:00 AM\n"
        "To: Tom Kordich\n"
        "Subject: eComply blocker review\n\n"
        "Here is the draft for review.\n"
    )
    result = strip_quoted_header_block(body)
    assert "-----Original Message-----" not in result
    assert "Here is the draft for review" not in result
    assert "Best regards" in result  # signature stripping is a separate step


def test_strip_signature_chained_after_quoted_header():
    body = (
        "Hi Alex,\n\n"
        "Thanks for the update, looks good to proceed.\n\n"
        "Best regards,\nTom Kordich"
    )
    result = strip_signature_block(body)
    assert "Best regards" not in result
    assert "Thanks for the update" in result


def test_strip_disclaimer_removes_confidentiality_paragraph():
    body = (
        "Please see the attached report for Q3 figures.\n\n"
        "Let me know if you have questions.\n\n"
        "This email and any files transmitted with it are confidential and intended "
        "solely for the use of the individual to whom they are addressed. If you have "
        "received this email in error, please notify the sender immediately."
    )
    result = strip_disclaimer_block(body)
    assert "confidential" not in result.lower()
    assert "Q3 figures" in result


def test_strip_disclaimer_does_not_remove_single_keyword_sentence():
    """A single incidental keyword hit should not trigger removal (avoids false positives)."""
    body = "Please keep this confidential until the announcement next week. Thanks."
    result = strip_disclaimer_block(body)
    assert "confidential" in result.lower()


def test_strip_tracking_pixels_removes_1x1_image():
    html = (
        '<p>Hello</p>'
        '<img src="https://track.example.com/open.gif" width="1" height="1">'
        '<p>Regards</p>'
    )
    result = strip_tracking_pixels_html(html)
    assert "track.example.com" not in result
    assert "<p>Hello</p>" in result
    assert "<p>Regards</p>" in result


def test_strip_signature_detects_mobile_signoff():
    body = "On my way, will call you later.\n\nSent from my iPhone"
    result = strip_signature_block(body)
    assert "Sent from my iPhone" not in result
    assert "On my way" in result


def test_clean_body_reports_which_steps_applied():
    body = (
        "Quick note.\n\n"
        "Best regards,\nAlex\n\n"
        "-----Original Message-----\n"
        "From: Someone\nSent: today\nTo: Alex\nSubject: RE: thing\n\n"
        "Earlier content."
    )
    options = {
        "strip_quoted_header": True,
        "strip_signature": True,
        "strip_disclaimer": True,
    }
    cleaned, applied = clean_body(body, options)
    assert "Earlier content" not in cleaned
    assert "Best regards" not in cleaned
    assert "strip_quoted_header" in applied
    assert "strip_signature" in applied


def test_clean_body_no_changes_when_nothing_matches():
    body = "Just a short plain message with no signature or quoting."
    options = {
        "strip_quoted_header": True,
        "strip_signature": True,
        "strip_disclaimer": True,
    }
    cleaned, applied = clean_body(body, options)
    assert cleaned == body
    assert applied == []


if __name__ == "__main__":
    # Allow running without pytest installed: python tests/test_cleaning.py
    import inspect
    module = sys.modules[__name__]
    test_functions = [
        obj for name, obj in inspect.getmembers(module)
        if name.startswith("test_") and inspect.isfunction(obj)
    ]
    passed, failed = 0, 0
    for fn in test_functions:
        try:
            fn()
            print(f"PASS: {fn.__name__}")
            passed += 1
        except AssertionError as e:
            print(f"FAIL: {fn.__name__} - {e}")
            failed += 1
    print(f"\n{passed} passed, {failed} failed")
    sys.exit(1 if failed else 0)
