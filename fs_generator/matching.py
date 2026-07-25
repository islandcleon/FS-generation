"""Matches a docx statement/note line label against a Trial Balance keyword.

Two independent signals are combined to decide a match:

1. **Text similarity** between the (normalized) docx label and the keyword,
   since labels are rarely identical (``"Investment in a subsidiary"`` vs
   ``"Investment in Subsidiary Companies"``).
2. **Numeric reconciliation**: the docx's existing current-year value (which
   is about to become the new prior-year value) is compared against the
   xlsx's own prior-year total for that keyword. If they reconcile (same or
   exactly opposite sign), that is strong independent confirmation the match
   is correct, and it also tells us the sign multiplier to apply when we
   later write the new current-year figure.

A JSON mapping config persists confirmed matches so re-runs (and future
years) don't need to re-guess -- and so a human can correct a bad guess once
and have it stick.
"""

from __future__ import annotations

import difflib
import json
import re
from dataclasses import asdict, dataclass
from pathlib import Path

_PUNCTUATION_RE = re.compile(r"[^\w\s]")
_WHITESPACE_RE = re.compile(r"\s+")
_STOPWORDS = {"a", "an", "the", "of", "and", "in", "for", "to", "at", "on"}

DEFAULT_TEXT_CUTOFF = 0.35
RECONCILE_ABS_TOLERANCE = 1.0
RECONCILE_REL_TOLERANCE = 0.01


def normalize(text: str) -> str:
    """Lowercase, drop punctuation/stopwords, collapse whitespace."""
    text = text.replace("&", " and ")
    text = _PUNCTUATION_RE.sub(" ", text.lower())
    words = [w for w in text.split() if w not in _STOPWORDS]
    return _WHITESPACE_RE.sub(" ", " ".join(words)).strip()


def _text_score(norm_a: str, norm_b: str) -> float:
    """Combine character-level similarity with word-overlap (Jaccard) so
    matches like "investment in a subsidiary" vs
    "investment in subsidiary companies" score well even though they are not
    character-for-character close."""
    if not norm_a or not norm_b:
        return 0.0
    seq_ratio = difflib.SequenceMatcher(None, norm_a, norm_b).ratio()
    words_a, words_b = set(norm_a.split()), set(norm_b.split())
    if words_a and words_b:
        jaccard = len(words_a & words_b) / len(words_a | words_b)
    else:
        jaccard = 0.0
    return max(seq_ratio, jaccard)


def calibrate_sign(
    old_current_year_value: float | None,
    xlsx_prior_year_value: float,
    abs_tolerance: float = RECONCILE_ABS_TOLERANCE,
    rel_tolerance: float = RECONCILE_REL_TOLERANCE,
) -> tuple[int | None, bool, bool]:
    """Compare the docx's existing (about to become prior-year) figure
    against the xlsx's recomputed prior-year figure for a keyword.

    Returns ``(sign_multiplier, reconciled, trivial)``. ``sign_multiplier``
    is ``None`` when it can't be determined (e.g. the docx cell was blank).
    ``trivial`` flags a reconciliation that only "worked" because both sides
    were ~zero -- that's weak evidence on its own and shouldn't alone be
    enough to auto-confirm a poor text match.
    """
    if old_current_year_value is None:
        return None, False, False

    magnitude = max(abs(old_current_year_value), abs(xlsx_prior_year_value))
    # Two near-zero figures will "reconcile" within tolerance almost by
    # construction -- that's not meaningful confirmation of a good keyword
    # match, just a side effect of both sides being immaterial.
    trivial = magnitude < max(abs_tolerance * 5, 5.0)

    if magnitude < 1e-9:
        return 1, True, True

    tolerance = max(abs_tolerance, rel_tolerance * magnitude)

    if abs(old_current_year_value - xlsx_prior_year_value) <= tolerance:
        return 1, True, trivial
    if abs(old_current_year_value + xlsx_prior_year_value) <= tolerance:
        return -1, True, trivial
    return None, False, False


TRIVIAL_RECONCILIATION_MIN_TEXT_SCORE = 0.6


@dataclass
class MatchResult:
    keyword: str | None
    sign: int | None
    confidence: float
    source: str  # "config" | "auto-confirmed" | "auto-unconfirmed" | "none"
    reconciled: bool = False


def match_label(
    label: str,
    old_current_year_value: float | None,
    keywords,
    keyword_prior_year: dict,
    mapping_config: "MappingConfig",
    text_cutoff: float = DEFAULT_TEXT_CUTOFF,
) -> MatchResult:
    normalized = normalize(label)
    if not normalized:
        return MatchResult(None, None, 0.0, "none")

    configured = mapping_config.get(normalized)
    if configured is not None:
        return MatchResult(
            keyword=configured.keyword,
            sign=configured.sign,
            confidence=configured.confidence,
            source="config",
            reconciled=True,
        )

    scored = sorted(
        ((_text_score(normalized, normalize(kw)), kw) for kw in keywords),
        key=lambda pair: pair[0],
        reverse=True,
    )
    if not scored:
        return MatchResult(None, None, 0.0, "none")

    best = None  # (combined_score, text_score, keyword, sign, reconciled)
    for text_score, keyword in scored[:5]:
        py_value = keyword_prior_year.get(keyword, 0.0)
        sign, reconciled, trivial = calibrate_sign(old_current_year_value, py_value)
        if trivial and text_score < TRIVIAL_RECONCILIATION_MIN_TEXT_SCORE:
            # Both sides being ~zero is very weak evidence on its own; don't
            # let it rescue an otherwise poor text match.
            reconciled = False
        combined = text_score + (0.5 if reconciled else 0.0)
        if best is None or combined > best[0]:
            best = (combined, text_score, keyword, sign, reconciled)

    _, text_score, keyword, sign, reconciled = best
    if text_score < text_cutoff and not reconciled:
        return MatchResult(None, None, text_score, "none")

    confidence = min(1.0, text_score if reconciled else text_score * 0.7)
    source = "auto-confirmed" if reconciled else "auto-unconfirmed"
    return MatchResult(keyword=keyword, sign=sign if sign is not None else 1, confidence=confidence, source=source, reconciled=reconciled)


@dataclass
class MappingEntry:
    keyword: str | None
    sign: int
    confidence: float
    source: str
    label: str = ""
    # "balance" uses the xlsx keyword's current-year balance as-is; "movement"
    # uses (current year balance - prior year balance) -- useful for cash
    # flow statement lines that represent a change in a balance rather than
    # the balance itself (e.g. "Repayment to holding company"). Set this by
    # hand in the mapping config file; the tool never infers it automatically.
    mode: str = "balance"


class MappingConfig:
    """Loads/saves the human-editable ``mapping_config.json`` that records,
    for each normalized docx label, which xlsx keyword and sign it resolves
    to. Confirmed entries short-circuit fuzzy matching on the next run."""

    def __init__(self, entries: dict | None = None):
        self.entries: dict[str, MappingEntry] = entries or {}

    @classmethod
    def load(cls, path) -> "MappingConfig":
        path = Path(path)
        if not path.exists():
            return cls()
        raw = json.loads(path.read_text(encoding="utf-8"))
        entries = {
            key: MappingEntry(**value)
            for key, value in raw.get("entries", {}).items()
        }
        return cls(entries)

    def get(self, normalized_label: str) -> MappingEntry | None:
        entry = self.entries.get(normalized_label)
        if entry is None or entry.source == "none" or entry.keyword is None:
            return None
        return entry

    def record(self, normalized_label: str, original_label: str, result: MatchResult) -> None:
        existing = self.entries.get(normalized_label)
        preserved_mode = existing.mode if existing is not None else "balance"
        self.entries[normalized_label] = MappingEntry(
            keyword=result.keyword,
            sign=result.sign or 1,
            confidence=result.confidence,
            source=result.source,
            label=original_label,
            mode=preserved_mode,
        )

    def save(self, path) -> None:
        path = Path(path)
        payload = {"entries": {key: asdict(value) for key, value in sorted(self.entries.items())}}
        path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
