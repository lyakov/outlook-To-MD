"""
Email body cleaning pipeline (no Outlook / win32com dependency).

    raw HTML or text
      -> html_to_text()            HTML normalization and conversion
      -> clean_text()              quoted thread -> signature -> disclaimer
      -> CleaningResult            cleaned text + what was removed, why, and how sure we were

Design rules (see docs/admin_manual.md section 6):

* Rules PROPOSE removals (spans with a confidence level); the runner decides what to apply.
  Nothing truncates "from here to the end" without evidence about what follows.
* Two modes. "conservative" (default) applies only HIGH-confidence removals. "aggressive" also
  applies MEDIUM ones. Anything uncertain is retained, and the reason is recorded as a warning.
* A removal that would leave no real text is never applied.
* Every applied removal is recorded (rule, confidence, size, hash, preview) so a reviewer can
  see exactly what was cut from any message.
* Deterministic: same input and options always give the same output.
"""

import hashlib
import html as html_lib
import re
from dataclasses import dataclass, field
from typing import List, Optional

try:
    import html2text
    HAVE_HTML2TEXT = True
except ImportError:
    HAVE_HTML2TEXT = False


HIGH = "high"
MEDIUM = "medium"

MODES = {
    "conservative": frozenset({HIGH}),
    "aggressive": frozenset({HIGH, MEDIUM}),
}
DEFAULT_MODE = "conservative"

# option name (CLI/CONFIG key, also what `cleaning_applied` records) -> rule name
OPTION_RULES = {
    "strip_quoted_header": "quoted_thread",
    "strip_signature": "signature",
    "strip_disclaimer": "disclaimer",
}

MAX_WARNINGS = 8


# ----------------------------------------------------------------------------
# RESULT TYPES
# ----------------------------------------------------------------------------

@dataclass
class Removal:
    rule: str
    start: int          # offsets are into the text this rule saw (the output of the previous stage)
    end: int
    confidence: str
    text: str

    @property
    def chars(self):
        return len(self.text)

    @property
    def sha1(self):
        return hashlib.sha1(self.text.encode("utf-8", "replace")).hexdigest()[:12]

    @property
    def preview(self):
        return re.sub(r"\s+", " ", self.text).strip()[:60]


@dataclass
class CleaningResult:
    original_text: str
    text: str
    mode: str
    rules_enabled: List[str] = field(default_factory=list)   # option names that were switched on
    applied_steps: List[str] = field(default_factory=list)   # option names that changed the text
    removals: List[Removal] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    reverted: bool = False   # a proposed removal was refused by a safety check

    @property
    def removed_chars(self):
        return sum(r.chars for r in self.removals)

    @property
    def review_recommended(self):
        """True when something was removed that a person may want to double-check against the
        original: a removal below HIGH confidence, or a removal refused by a safety check."""
        return bool(self.removals and any(r.confidence != HIGH for r in self.removals)) or self.reverted


@dataclass
class Context:
    subject: Optional[str] = None


# ----------------------------------------------------------------------------
# HELPERS
# ----------------------------------------------------------------------------

_WORD = re.compile(r"\w")
_SEPARATOR_LINE = re.compile(r"^\s*(?:[-_*=~]\s*){3,}$")


def _has_content(s):
    return bool(_WORD.search(s))


def _normalize_newlines(text):
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _warn(warnings, message):
    if len(warnings) < MAX_WARNINGS and message not in warnings:
        warnings.append(message)


def _line_offsets(text):
    lines = text.split("\n")
    offsets, pos = [], 0
    for line in lines:
        offsets.append(pos)
        pos += len(line) + 1
    return lines, offsets


def _extend_start_over_separators(text, start):
    """Moves a cut point (the start of a line) back over blank lines and rule lines
    ('____', '---', '* * *') that visually belong to what is being cut; Outlook puts a rule
    above the reply header."""
    lines = text[:start].split("\n")[:-1]   # whole lines before the cut line
    while lines and (not lines[-1].strip() or _SEPARATOR_LINE.match(lines[-1])):
        lines.pop()
    return sum(len(line) + 1 for line in lines)


def _apply_removals(text, removals):
    """Removes spans (non-overlapping) and tidies the seams."""
    pieces, pos = [], 0
    for r in sorted(removals, key=lambda r: r.start):
        pieces.append(text[pos:r.start])
        pos = r.end
    pieces.append(text[pos:])
    out = pieces[0].rstrip()
    for piece in pieces[1:]:
        piece = piece.strip()
        if piece:
            out = f"{out}\n\n{piece}" if out else piece
    return out


def _make_removal(rule, text, start, end, confidence):
    return Removal(rule, start, end, confidence, text[start:end])


# ----------------------------------------------------------------------------
# HTML STAGE
# ----------------------------------------------------------------------------

TRACKING_PIXEL_PATTERNS = [
    re.compile(r'<img[^>]*\bwidth\s*=\s*["\']?0?1["\']?[^>]*\bheight\s*=\s*["\']?0?1["\']?[^>]*>', re.IGNORECASE),
    re.compile(r'<img[^>]*\bheight\s*=\s*["\']?0?1["\']?[^>]*\bwidth\s*=\s*["\']?0?1["\']?[^>]*>', re.IGNORECASE),
    re.compile(r'<img[^>]*style\s*=\s*["\'][^"\']*display\s*:\s*none[^"\']*["\'][^>]*>', re.IGNORECASE),
    re.compile(r'<img[^>]*(open|track|pixel|beacon)[^>]*\.(gif|png)[^>]*>', re.IGNORECASE),
]


def strip_tracking_pixels_html(html_body):
    """Removes 1x1 / hidden / known-tracking <img> tags from raw HTML before text conversion."""
    cleaned = html_body
    for pattern in TRACKING_PIXEL_PATTERNS:
        cleaned = pattern.sub("", cleaned)
    return cleaned


_NON_CONTENT_BLOCKS = re.compile(r"<(script|style|head)\b[^>]*>.*?</\1\s*>", re.IGNORECASE | re.DOTALL)
_COMMENTS = re.compile(r"<!--.*?-->", re.DOTALL)
_BLOCK_BREAKS = re.compile(r"</?(?:p|div|tr|li|h[1-6]|table|blockquote)\b[^>]*>|<br\s*/?>", re.IGNORECASE)


def _html_to_text_fallback(html_body):
    """Used when html2text is not installed: drops script/style/head, keeps paragraph and line
    breaks, strips tags and decodes entities."""
    text = _NON_CONTENT_BLOCKS.sub("", html_body)
    text = _COMMENTS.sub("", text)
    text = _BLOCK_BREAKS.sub("\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = html_lib.unescape(text).replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r" ?\n ?", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def html_to_text(html_body, strip_tracking=False):
    """Converts an HTML body to text. Returns (text, source) where source is 'html2text' or
    'html_fallback'. Lines are not hard-wrapped (body_width=0), so a long sentence stays on one
    line and downstream line-based matching is not defeated by wrapping."""
    if strip_tracking:
        html_body = strip_tracking_pixels_html(html_body)
    if HAVE_HTML2TEXT:
        h = html2text.HTML2Text()
        h.ignore_images = True
        h.ignore_links = False
        h.body_width = 0
        return h.handle(html_body).strip(), "html2text"
    return _html_to_text_fallback(html_body), "html_fallback"


# ----------------------------------------------------------------------------
# RULE: QUOTED THREAD
# ----------------------------------------------------------------------------

_HEADER_KEYS = (
    r"From|Sent|Date|To|Cc|Bcc|Subject|"
    r"De|Envoy[ée]|Objet|À|Enviado|Para|Asunto|Asunto|"
    r"Von|Gesendet|An|Betreff|Datum|"
    r"Da|Inviato|A|Oggetto|Från|Skickat|Till|Ämne"
)
_HDR_LINE = re.compile(rf"^\**\s*(?:{_HEADER_KEYS})\s*:\**\s*\S", re.IGNORECASE)
_FROM_LINE = re.compile(r"^\**\s*(?:From|De|Von|Da|Från)\s*:\**\s*\S", re.IGNORECASE)
_ORIGINAL_MSG = re.compile(
    r"^[-_*=\s]*(?:Original Message|Mensaje original|Message d'origine|"
    r"Ursprüngliche Nachricht|Messaggio originale)[-_*=\s]*$", re.IGNORECASE)
_UNDERSCORE_RULE = re.compile(r"^_{10,}\s*$")
_ATTRIBUTION = re.compile(
    r"^(?:On|Le|Am|El|Il|Em)\b[^\n]{3,200}(?:\n[^\n]{0,120})?"
    r"\b(?:wrote|a écrit|escribió|ha scritto|escreveu|schrieb[^\n:]{0,80})\s*:\s*$",
    re.IGNORECASE | re.MULTILINE)
_FORWARD_MARKER = re.compile(
    r"^[\s\-_=*]*(?:begin forwarded message|forwarded message)\b", re.IGNORECASE | re.MULTILINE)
_FORWARD_SUBJECT = re.compile(r"^\s*(?:fw|fwd|wg|tr|rv|enc)\s*:", re.IGNORECASE)


@dataclass
class _Marker:
    start: int
    kind: str       # "original_message" | "header_block" | "attribution"
    fields: int     # header lines recognised (0 for attribution)
    end: int = 0    # end of the marker text itself (attribution only)


def _count_header_fields(lines, i):
    """lines[i] must be a From-line. Counts it plus the header lines that follow
    (blank lines between header lines are tolerated, as html2text emits them)."""
    count, k, blanks = 1, i + 1, 0
    while k < len(lines) and count < 10:
        stripped = lines[k].strip()
        if not stripped:
            blanks += 1
            if blanks > 3:
                break
        elif _HDR_LINE.match(stripped):
            count += 1
        else:
            break
        k += 1
    return count


def _header_block_after(lines, j):
    while j < len(lines) and not lines[j].strip():
        j += 1
    if j < len(lines) and _FROM_LINE.match(lines[j].strip()):
        return _count_header_fields(lines, j)
    return 0


def _find_markers(text):
    lines, offsets = _line_offsets(text)
    markers = []
    for i, line in enumerate(lines):
        stripped = line.strip()
        if not stripped:
            continue
        if _ORIGINAL_MSG.match(stripped):
            markers.append(_Marker(offsets[i], "original_message", _header_block_after(lines, i + 1)))
        elif _UNDERSCORE_RULE.match(stripped):
            fields = _header_block_after(lines, i + 1)
            if fields >= 3:
                markers.append(_Marker(offsets[i], "header_block", fields))
        elif _FROM_LINE.match(stripped):
            fields = _count_header_fields(lines, i)
            if fields >= 3:
                markers.append(_Marker(offsets[i], "header_block", fields))
    for m in _ATTRIBUTION.finditer(text):
        markers.append(_Marker(m.start(), "attribution", 0, m.end()))
    markers.sort(key=lambda m: m.start)
    return markers


def find_quoted_thread(text, ctx):
    """Proposes removal of the quoted earlier thread, but only when the evidence says the quote
    runs to the end of the message and the sender wrote something above it.

    Retained (with a warning) when: the message is a forward; there is no new text above the
    quote; or non-quoted prose follows the quote (bottom-posted or inline replies)."""
    markers = _find_markers(text)
    if not markers:
        return [], []
    first = markers[0]
    warnings = []

    if (ctx.subject and _FORWARD_SUBJECT.match(ctx.subject)) or _FORWARD_MARKER.search(text):
        return [], ["forwarded_content_retained"]

    start = _extend_start_over_separators(text, first.start)
    if not _has_content(text[:start]):
        return [], ["quoted_thread_without_new_text_retained"]

    if first.kind in ("original_message", "header_block"):
        confidence = HIGH if first.fields >= 3 else MEDIUM
    else:
        tail_lines = [l for l in text[first.end:].split("\n") if l.strip()]
        quoted = [l for l in tail_lines if l.lstrip().startswith(">")]
        if not tail_lines:
            confidence = HIGH
        elif quoted:
            if tail_lines[-1].lstrip().startswith(">") and len(quoted) / len(tail_lines) >= 0.8:
                confidence = HIGH
            else:
                return [], ["bottom_posted_or_inline_reply_retained"]
        else:
            confidence = MEDIUM   # no '>' prefixes: cannot tell quote from bottom-posted reply
            _warn(warnings, "quote_without_prefix_markers")
    return [_make_removal("quoted_thread", text, start, len(text), confidence)], warnings


# ----------------------------------------------------------------------------
# RULE: SIGNATURE
# ----------------------------------------------------------------------------

_CLOSINGS = frozenset({
    "best regards", "kind regards", "warm regards", "best wishes", "warm wishes", "all the best",
    "regards", "sincerely", "yours sincerely", "yours truly", "yours faithfully", "respectfully",
    "thanks", "thank you", "many thanks", "thanks again", "thanks and regards", "thanks & regards",
    "with thanks", "cheers", "best", "talk soon", "take care",
    "cordialement", "merci", "mit freundlichen grüßen", "mit freundlichen grussen", "viele grüße",
    "danke", "saludos", "atentamente", "gracias", "cordiali saluti", "grazie",
})
_MOBILE_FOOTER = re.compile(
    r"^(?:sent from my [\w .\-]{1,40}|get outlook for (?:ios|android)|"
    r"sent from outlook for (?:ios|android)|sent from mail for windows|sent via [\w .\-]{1,40})\s*$",
    re.IGNORECASE)

SIG_MAX_LINES_HIGH = 8
SIG_MAX_LINES_MEDIUM = 15


def _is_closing(line):
    s = line.strip().rstrip(",.!:;").strip().lower()
    return s in _CLOSINGS and len(line.strip()) <= 40


def _is_prose(line):
    """A sentence-like line. Signatures are mostly short fragments (name, title, phone); a line
    that reads like a sentence means the 'signature' still contains message content."""
    s = line.strip()
    words = s.split()
    if len(words) >= 12:
        return True
    return len(words) >= 6 and bool(re.search(r"[.!?:;]$", s)) and "@" not in s and "://" not in s


def find_signature(text, ctx):
    """Proposes removal of a signature block that runs from a sign-off line to the end of the
    message (or to the start of a trailing disclaimer, which has its own rule).

    A sign-off such as 'Thanks,' only counts when what follows is short and not prose. The
    earliest qualifying sign-off wins; one that is followed by real sentences is retained."""
    lines, offsets = _line_offsets(text)
    disc_start = _first_disclaimer_offset(text)
    end_of_sig = disc_start if disc_start is not None else len(text)
    warnings = []
    medium_candidate = None

    for i, line in enumerate(lines):
        stripped = line.strip()
        if not stripped:
            continue
        is_delim = stripped == "--"
        is_mobile = bool(_MOBILE_FOOTER.match(stripped))
        if not (is_delim or is_mobile or _is_closing(stripped)):
            continue
        start = offsets[i]
        if start >= end_of_sig or not _has_content(text[:start]):
            continue
        tail = [l for l in text[start + len(line):end_of_sig].split("\n") if l.strip()]
        prose = [l for l in tail if _is_prose(l)]
        if len(tail) <= SIG_MAX_LINES_HIGH and not prose:
            return [_make_removal("signature", text, start, end_of_sig, HIGH)], warnings
        if medium_candidate is None and len(tail) <= SIG_MAX_LINES_MEDIUM and len(prose) <= 1:
            medium_candidate = _make_removal("signature", text, start, end_of_sig, MEDIUM)
        elif medium_candidate is None:
            _warn(warnings, f"signature_opener_retained_followed_by_content: {stripped[:30]}")

    if medium_candidate is not None:
        return [medium_candidate], warnings
    return [], warnings


# ----------------------------------------------------------------------------
# RULE: DISCLAIMER
# ----------------------------------------------------------------------------

DISCLAIMER_KEYWORDS = [
    "confidential", "intended recipient", "intended solely", "if you have received this email in error",
    "this email and any files transmitted", "may contain confidential", "please notify the sender",
    "this message is intended only for", "unauthorized use", "delete this email", "disclaimer",
    "do not represent the views of", "privileged information",
]
# Phrases that essentially only appear in boilerplate disclaimers
DISCLAIMER_STRONG_PHRASES = [
    "if you have received this", "intended recipient", "this email and any", "please notify the sender",
    "delete this email", "may contain confidential", "this message is intended only for",
    "do not represent the views of", "intended solely",
]
DISCLAIMER_MIN_WORDS = 12

_PARAGRAPH = re.compile(r"\S[\s\S]*?(?=\n\s*\n|\Z)")


def _disclaimer_hits(paragraph):
    lower = paragraph.lower()
    return sum(1 for kw in DISCLAIMER_KEYWORDS if kw in lower)


def _disclaimer_paragraphs(text):
    """Returns [(start, end, hits, strong, is_candidate)] for every paragraph."""
    out = []
    for m in _PARAGRAPH.finditer(text):
        para = m.group()
        lower = para.lower()
        hits = _disclaimer_hits(para)
        strong = any(p in lower for p in DISCLAIMER_STRONG_PHRASES)
        candidate = hits >= 2 and len(para.split()) >= DISCLAIMER_MIN_WORDS
        out.append((m.start(), m.end(), hits, strong, candidate))
    return out


def _first_disclaimer_offset(text):
    for start, _end, _hits, _strong, candidate in _disclaimer_paragraphs(text):
        if candidate:
            return start
    return None


def find_disclaimer(text, ctx):
    """Proposes removal of legal/confidentiality boilerplate paragraphs.

    HIGH: the paragraph is at the very end of the message (only further disclaimer-ish
    paragraphs follow) and contains a boilerplate phrase. MEDIUM: keyword-dense paragraph
    elsewhere in the message, for example one that is followed by more message text."""
    paras = _disclaimer_paragraphs(text)
    removals, warnings = [], []
    for idx, (start, end, hits, strong, candidate) in enumerate(paras):
        if not candidate:
            continue
        trailing = all(p[2] >= 1 for p in paras[idx + 1:])
        confidence = HIGH if (trailing and strong) else MEDIUM
        removals.append(_make_removal("disclaimer", text, start, end, confidence))
    return removals, warnings


# ----------------------------------------------------------------------------
# PIPELINE
# ----------------------------------------------------------------------------

_STAGES = [
    ("strip_quoted_header", "quoted_thread", find_quoted_thread),
    ("strip_signature", "signature", find_signature),
    ("strip_disclaimer", "disclaimer", find_disclaimer),
]


def clean_text(text, options, mode=DEFAULT_MODE, subject=None):
    """Runs the enabled rules in a fixed order (quoted thread, signature, disclaimer) and returns
    a CleaningResult. The order is deliberate: dropping the quoted thread first means signature
    and disclaimer detection only look at the current message.

    If nothing is removed the text is returned unchanged (apart from newline normalization)."""
    if mode not in MODES:
        raise ValueError(f"unknown cleaning mode {mode!r}; expected one of {sorted(MODES)}")
    allowed = MODES[mode]
    original = _normalize_newlines(text)
    result = CleaningResult(
        original_text=original, text=original, mode=mode,
        rules_enabled=[opt for opt, _r, _f in _STAGES if options.get(opt)],
    )
    ctx = Context(subject=subject)
    current = original

    for option, rule, finder in _STAGES:
        if not options.get(option):
            continue
        proposals, warns = finder(current, ctx)
        for w in warns:
            _warn(result.warnings, w)
        chosen = [r for r in proposals if r.confidence in allowed]
        for r in proposals:
            if r.confidence not in allowed:
                _warn(result.warnings, f"{rule}_retained_low_confidence: {r.preview[:30]}")
        if not chosen:
            continue
        candidate_text = _apply_removals(current, chosen)
        if not _has_content(candidate_text):
            _warn(result.warnings, f"{rule}_would_empty_body_retained")
            result.reverted = True
            continue
        result.removals.extend(chosen)
        result.applied_steps.append(option)
        current = candidate_text

    result.text = current
    return result


def clean_body(body, options, subject=None, mode=DEFAULT_MODE):
    """Compatibility wrapper: returns (cleaned_text, applied_option_names)."""
    result = clean_text(body, options, mode=mode, subject=subject)
    return result.text, result.applied_steps


def _single(option, body, mode=DEFAULT_MODE, subject=None):
    return clean_text(body, {option: True}, mode=mode, subject=subject).text


def strip_quoted_header_block(body, subject=None, mode=DEFAULT_MODE):
    return _single("strip_quoted_header", body, mode, subject)


def strip_signature_block(body, subject=None, mode=DEFAULT_MODE):
    return _single("strip_signature", body, mode, subject)


def strip_disclaimer_block(body, subject=None, mode=DEFAULT_MODE):
    return _single("strip_disclaimer", body, mode, subject)
