"""
Tests for the staged cleaning pipeline in body_cleaning.py: false-positive regressions (content
that must survive), true removals, safety checks, determinism, and the export integration
(`body_cleaning` frontmatter and the optional raw sidecar file).
"""

import os
import sys

import pytest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))
sys.path.insert(0, os.path.dirname(__file__))

import body_cleaning as bc
import outlook_export as oe
from fakes import FakeMailItem, FakeNamespace, make_args

ALL = {"strip_quoted_header": True, "strip_signature": True, "strip_disclaimer": True}

DISCLAIMER = (
    "This email and any files transmitted with it are confidential and intended solely for the "
    "use of the addressee. If you have received this email in error please notify the sender."
)


def clean(text, mode="conservative", subject=None, options=ALL):
    return bc.clean_text(text, options, mode=mode, subject=subject)


# --------------------------------------------------------------------------------------------
# Content that must survive in the default (conservative) mode
# --------------------------------------------------------------------------------------------

RETAINED = {
    "closing_at_top_followed_by_content":
        "Thanks,\nI reviewed the budget. Approved 40k for phase 2.\nPlease book the vendor by Friday.\n\nAlex",
    "closing_mid_body_followed_by_sentences":
        "Hi team,\n\nThanks,\nthe numbers look right. Please send the final deck by Friday morning.\n"
        "I will review it over the weekend.\n\nAlex",
    "bottom_posted_reply_no_preamble":
        "On Mon, Aug 18, 2026 at 9:00 AM Tom <t@x.com> wrote:\n> Can we ship?\n\n"
        "Yes, ship Tuesday. Rollback plan: revert tag v2.3.\n",
    "bottom_posted_reply_with_preamble":
        "Hi Tom,\n\nOn Mon, Aug 18, 2026 at 9:00 AM Tom <t@x.com> wrote:\n> Can we ship?\n\n"
        "Yes, ship Tuesday. Rollback plan: revert tag v2.3.\n",
    "inline_reply_between_quoted_lines":
        "Hello,\n\nOn Mon, Aug 18, 2026 at 9:00 AM Tom <t@x.com> wrote:\n> Can we ship?\nYes, Tuesday.\n"
        "> Who approves?\nAlex approves, then finance signs off on Wednesday afternoon.\n",
    "markdown_dash_separator":
        "Summary of findings\n\n--\n\nDecision: approve vendor B because cost is 30% lower.\n",
    "underscore_rule_without_header":
        "See answers inline.\n\n_______________________________\nQ1 budget? A: 40k\n",
    "short_reply_thanks": "Thanks!",
    "short_reply_ok": "Ok, will do.",
    "only_a_signoff": "Thanks,\nAlex",
    "mobile_phrase_mid_body":
        "Sent from my iPhone is the footer I want removed from the template.\nPlease update it today.",
    "nda_discussion_followed_by_text":
        "Clause 7 is the confidential information definition.\n\n"
        "This disclaimer clause covers confidential material and unauthorized use by the intended "
        "recipient; legal must approve wording by Friday.\n\nPlease confirm.",
    "single_keyword_sentence":
        "Please keep this confidential until the announcement next week. Thanks.",
    "markdown_table":
        "Results:\n\n| a | b |\n|---|---|\n| 1 | 2 |\n\nRegards,\nAlex\n\nP.S. The table above is final for the board.",
    "url_with_double_dash":
        "See https://example.com/a--b for details.\n\nBest,\nAlex\n\nPS call me about the invoice tomorrow morning.",
    "ps_after_signoff":
        "Done.\n\nThanks,\nAlex\n\nP.S. Remember to bring the badge to the meeting tomorrow.",
}


@pytest.mark.parametrize("name", sorted(RETAINED))
def test_content_is_retained_in_conservative_mode(name):
    text = RETAINED[name]
    result = clean(text)
    assert result.text == text, f"{name}: content was removed: {result.removals}"
    assert result.removals == []


def test_forward_is_retained_when_subject_is_a_forward():
    body = ("FYI see below, need your decision by Monday.\n\n"
            "From: Vendor <v@x.com>\nSent: Monday, August 18, 2026 9:00 AM\nTo: Alex\nCc: Bob\n"
            "Subject: Contract\n\nPrice is $120k, term 3 years, auto-renew.")
    for subject in ("FW: Contract", "Fwd: Contract", "WG: Vertrag"):
        result = clean(body, subject=subject)
        assert result.text == body
        assert "forwarded_content_retained" in result.warnings


def test_forward_marker_in_body_is_retained_without_subject():
    body = "See below.\n\n---------- Forwarded message ---------\nFrom: A\nDate: Mon\nSubject: x\nTo: b\n\nContent."
    result = clean(body)
    assert result.text == body


def test_reply_to_a_forward_still_drops_the_quote():
    body = ("Approved.\n\nFrom: Vendor\nSent: Monday\nTo: Alex\nSubject: FW: Contract\n\nPrice is $120k.")
    result = clean(body, subject="RE: FW: Contract")
    assert result.text == "Approved."


def test_quote_with_no_new_text_is_retained():
    body = "-----Original Message-----\nFrom: A\nSent: Mon\nTo: B\nSubject: x\n\nThe only content."
    result = clean(body)
    assert result.text == body
    assert "quoted_thread_without_new_text_retained" in result.warnings


def test_removal_that_would_leave_nothing_is_refused():
    body = "Best regards,\nAlex"
    result = clean(body)
    assert result.text == body


def test_message_that_is_only_a_disclaimer_is_not_emptied():
    result = clean(DISCLAIMER)
    assert result.text == DISCLAIMER
    assert "disclaimer_would_empty_body_retained" in result.warnings
    assert result.reverted and result.removals == []


def test_medium_confidence_removal_only_in_aggressive_mode():
    body = RETAINED["nda_discussion_followed_by_text"]
    conservative = clean(body)
    assert conservative.text == body
    assert any("retained_low_confidence" in w for w in conservative.warnings)

    aggressive = clean(body, mode="aggressive")
    assert "disclaimer clause" not in aggressive.text
    assert aggressive.text.startswith("Clause 7")
    assert aggressive.review_recommended
    assert aggressive.removals[0].confidence == bc.MEDIUM


# --------------------------------------------------------------------------------------------
# Removals that should happen (high confidence)
# --------------------------------------------------------------------------------------------

def test_outlook_top_post_with_signature_and_header_block():
    body = ("Approved, go ahead.\n\nThanks,\nAlex Lyakhovich\nSenior PM | NYC Parks\n212-555-0100\n\n"
            "________________________________\nFrom: Tom\nSent: Monday\nTo: Alex\nSubject: RE: x\n\nQuestion?")
    result = clean(body)
    assert result.text == "Approved, go ahead."
    assert result.applied_steps == ["strip_quoted_header", "strip_signature"]
    assert all(r.confidence == bc.HIGH for r in result.removals)
    assert not result.review_recommended


def test_gmail_attribution_with_prefixed_quote_including_wrapped_attribution():
    body = ("Yes, ship Tuesday.\n\nOn Mon, Aug 18, 2026 at 9:00 AM Tom <tom@example.com>\nwrote:\n"
            "> Can we ship?\n>\n> thanks")
    assert clean(body).text == "Yes, ship Tuesday."


@pytest.mark.parametrize("attribution", [
    "Le lun. 18 août 2026 à 09:00, Tom <t@x.com> a écrit :",
    "Am 18.08.2026 um 09:00 schrieb Tom <t@x.com>:",
    "El lun, 18 ago 2026 a las 9:00, Tom <t@x.com> escribió:",
])
def test_non_english_attribution_lines(attribution):
    body = f"Merci pour le retour.\n\n{attribution}\n> ok\n> ok"
    assert clean(body).text == "Merci pour le retour."


def test_localized_outlook_header_block():
    body = "Danke.\n\nVon: Tom\nGesendet: Montag\nAn: Alex\nBetreff: AW: x\n\nFrage?"
    assert clean(body).text == "Danke."


def test_html2text_bold_header_block():
    body = "Done.\n\n**From:** Tom  \n**Sent:** Monday  \n**To:** Alex  \n**Subject:** RE: x\n\nQuestion?"
    assert clean(body).text == "Done."


def test_trailing_disclaimer_removed_and_signature_stops_before_it():
    body = f"Done.\n\nBest regards,\nAlex\nPM\n\n{DISCLAIMER}"
    result = clean(body)
    assert result.text == "Done."
    assert [r.rule for r in result.removals] == ["signature", "disclaimer"]
    assert result.applied_steps == ["strip_signature", "strip_disclaimer"]


def test_unrecognised_signature_before_trailing_disclaimer_keeps_the_signature():
    body = f"Done.\n\nAlex Lyakhovich\nSenior PM\n\n{DISCLAIMER}"
    result = clean(body)
    assert result.text == "Done.\n\nAlex Lyakhovich\nSenior PM"


def test_mobile_footer_at_end_removed():
    assert clean("On my way, will call later.\n\nSent from my iPhone").text == "On my way, will call later."
    assert clean("On my way.\n\nGet Outlook for Android").text == "On my way."


def test_real_delimiter_signature_removed():
    body = "Report attached.\n\n--\nAlex Lyakhovich\nSenior PM\nalex@example.com"
    assert clean(body).text == "Report attached."


def test_each_removal_is_described():
    body = "Done.\n\nBest regards,\nAlex"
    r = clean(body).removals[0]
    assert r.rule == "signature" and r.confidence == bc.HIGH
    assert r.text == "Best regards,\nAlex"
    assert r.chars == len(r.text) and len(r.sha1) == 12
    assert r.preview.startswith("Best regards")


# --------------------------------------------------------------------------------------------
# Pipeline properties
# --------------------------------------------------------------------------------------------

SAMPLES = list(RETAINED.values()) + [
    f"Done.\n\nBest regards,\nAlex\n\n{DISCLAIMER}",
    "Approved.\n\nFrom: Vendor\nSent: Monday\nTo: Alex\nSubject: FW: Contract\n\nPrice is $120k.",
    "Yes.\n\nOn Mon Tom wrote:\n> a\n> b",
]


@pytest.mark.parametrize("mode", ["conservative", "aggressive"])
def test_idempotent(mode):
    for text in SAMPLES:
        once = clean(text, mode=mode).text
        assert clean(once, mode=mode).text == once


@pytest.mark.parametrize("mode", ["conservative", "aggressive"])
def test_cleaned_text_only_contains_original_lines_in_order(mode):
    for text in SAMPLES:
        original = [l.strip() for l in bc._normalize_newlines(text).split("\n") if l.strip()]
        cleaned = [l.strip() for l in clean(text, mode=mode).text.split("\n") if l.strip()]
        it = iter(original)
        assert all(line in it for line in cleaned), (text, cleaned)


def test_deterministic():
    for text in SAMPLES:
        assert clean(text) == clean(text)


def test_untouched_text_is_returned_exactly():
    text = "  keeps   odd spacing  \n\n\n\ntrailing   "
    assert clean(text).text == text


def test_crlf_is_normalised():
    assert clean("Done.\r\n\r\nBest regards,\r\nAlex").text == "Done."


def test_disabled_rules_do_nothing():
    text = f"Done.\n\nBest regards,\nAlex\n\n{DISCLAIMER}"
    result = bc.clean_text(text, {}, mode="conservative")
    assert result.text == text and result.rules_enabled == []
    only_sig = bc.clean_text(text, {"strip_signature": True})
    assert "Best regards" not in only_sig.text and "confidential" in only_sig.text


def test_unknown_mode_is_rejected():
    with pytest.raises(ValueError):
        bc.clean_text("x", ALL, mode="reckless")


def test_compat_wrappers_keep_working():
    text, applied = bc.clean_body("Done.\n\nBest regards,\nAlex", ALL)
    assert text == "Done." and applied == ["strip_signature"]
    assert bc.strip_signature_block("Done.\n\nCheers,\nAlex") == "Done."


# --------------------------------------------------------------------------------------------
# HTML stage
# --------------------------------------------------------------------------------------------

def test_html2text_does_not_hard_wrap_long_lines():
    pytest.importorskip("html2text")
    sentence = " ".join(["word"] * 60)
    text, source = bc.html_to_text(f"<p>{sentence}</p>")
    assert source == "html2text"
    assert text == sentence


def test_html_fallback_drops_style_and_script_and_decodes_entities():
    html = ("<html><head><title>t</title><style>p{color:red}</style></head><body>"
            "<script>alert(1)</script><p>Fish &amp; chips&nbsp;&lt;3</p><p>Second<br>line</p></body></html>")
    text = bc._html_to_text_fallback(html)
    assert "color:red" not in text and "alert" not in text
    assert "<p>" not in text and "<br" not in text
    assert "Fish & chips <3" in text
    assert "Second\nline" in text


def test_tracking_pixel_removed_before_conversion():
    html = '<p>Hello</p><img src="https://t.example.com/o.gif" width="1" height="1"><p>Bye</p>'
    text, _ = bc.html_to_text(html, strip_tracking=True)
    assert "t.example.com" not in text and "Hello" in text and "Bye" in text


# --------------------------------------------------------------------------------------------
# Export integration: frontmatter audit block and raw sidecar
# --------------------------------------------------------------------------------------------

@pytest.fixture
def cfg(tmp_path, monkeypatch):
    out = tmp_path / "out"
    monkeypatch.setitem(oe.CONFIG, "OUTPUT_DIR", str(out))
    monkeypatch.setitem(oe.CONFIG, "STATE_FILE", str(tmp_path / "state.json"))
    return out


def export(items, **arg_overrides):
    args = make_args(**arg_overrides)
    return oe.process_folder(FakeNamespace(inbox=items), "inbox", args, oe.new_state())


def frontmatter(path):
    yaml = pytest.importorskip("yaml")
    _, fm, body = open(path, encoding="utf-8").read().split("---\n", 2)
    return yaml.safe_load(fm), body


def files(out, suffix):
    return sorted(f for f in os.listdir(out) if f.endswith(suffix))


def test_default_run_has_no_body_cleaning_block_and_no_raw_file(cfg):
    export([FakeMailItem("E1", body="Done.\n\nBest regards,\nAlex")])
    meta, body = frontmatter(cfg / files(cfg, ".md")[0])
    assert "body_cleaning" not in meta
    assert meta["cleaning_applied"] == []
    assert "Best regards" in body
    assert files(cfg, ".raw.txt") == []


def test_high_confidence_removal_is_audited_without_raw_file(cfg):
    export([FakeMailItem("E1", body="Done.\n\nBest regards,\nAlex")], strip_signature=True)
    meta, body = frontmatter(cfg / files(cfg, ".md")[0])
    assert body.strip() == "Done."
    assert meta["cleaning_applied"] == ["strip_signature"]
    bcl = meta["body_cleaning"]
    assert bcl["mode"] == "conservative" and bcl["rules_enabled"] == ["strip_signature"]
    assert bcl["removals"][0]["rule"] == "signature" and bcl["removals"][0]["confidence"] == "high"
    assert bcl["removed_chars"] == len("Best regards,\nAlex")
    assert bcl["warnings"] == [] and "raw_body_file" not in bcl
    assert files(cfg, ".raw.txt") == []


def test_enabled_but_nothing_removed_is_recorded_with_warnings(cfg):
    text = RETAINED["markdown_dash_separator"]
    export([FakeMailItem("E1", body=text)], strip_signature=True)
    meta, body = frontmatter(cfg / files(cfg, ".md")[0])
    assert body.strip() == text.strip()
    assert meta["cleaning_applied"] == []
    assert meta["body_cleaning"]["removals"] == []
    assert meta["body_cleaning"]["warnings"]  # why the candidate was retained
    assert files(cfg, ".raw.txt") == []


def test_medium_removal_writes_raw_sidecar_and_links_it(cfg):
    text = RETAINED["nda_discussion_followed_by_text"]
    export([FakeMailItem("E1", body=text)], strip_disclaimer=True, cleaning_mode="aggressive")
    md = files(cfg, ".md")
    raw = files(cfg, ".raw.txt")
    assert len(md) == 1 and len(raw) == 1
    assert raw[0] == md[0][:-3] + ".raw.txt"
    assert open(cfg / raw[0], encoding="utf-8").read() == text
    meta, body = frontmatter(cfg / md[0])
    assert meta["body_cleaning"]["raw_body_file"] == raw[0]
    assert meta["body_cleaning"]["mode"] == "aggressive"
    assert "disclaimer clause" not in body


@pytest.mark.parametrize("keep_raw,expected", [("never", 0), ("on-warning", 0), ("always", 1)])
def test_keep_raw_policy_for_high_confidence_removal(cfg, keep_raw, expected):
    export([FakeMailItem("E1", body="Done.\n\nBest regards,\nAlex")], strip_signature=True,
           keep_raw=keep_raw)
    assert len(files(cfg, ".raw.txt")) == expected


def test_keep_raw_never_suppresses_even_medium(cfg):
    export([FakeMailItem("E1", body=RETAINED["nda_discussion_followed_by_text"])],
           strip_disclaimer=True, cleaning_mode="aggressive", keep_raw="never")
    assert files(cfg, ".raw.txt") == []


def test_forward_subject_protects_the_forwarded_content_end_to_end(cfg):
    body = ("FYI, decision needed by Monday.\n\nFrom: Vendor\nSent: Monday\nTo: Alex\n"
            "Subject: Contract\n\nPrice is $120k, term 3 years.")
    export([FakeMailItem("E1", subject="FW: Contract", body=body)], strip_all=True,
           strip_quoted_header=True)
    _, out_body = frontmatter(cfg / files(cfg, ".md")[0])
    assert "Price is $120k" in out_body


def test_audit_block_is_valid_yaml_with_awkward_preview(cfg):
    body = 'Done.\n\nBest regards,\n"Alex" \\ O\'Brien: PM'
    export([FakeMailItem("E1", body=body)], strip_signature=True)
    meta, _ = frontmatter(cfg / files(cfg, ".md")[0])
    assert meta["body_cleaning"]["removals"][0]["preview"] == 'Best regards, "Alex" \\ O\'Brien: PM'


def test_config_cleaning_mode_is_used_when_no_cli_flag(cfg, monkeypatch):
    monkeypatch.setitem(oe.CONFIG, "CLEANING_MODE", "aggressive")
    export([FakeMailItem("E1", body=RETAINED["nda_discussion_followed_by_text"])], strip_disclaimer=True)
    meta, _ = frontmatter(cfg / files(cfg, ".md")[0])
    assert meta["body_cleaning"]["mode"] == "aggressive"
