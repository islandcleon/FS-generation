"""Helpers to parse the way figures are formatted inside the docx tables
(``"(9,995)"``, ``"-"``, ``"57,117,635"``, ``"1,761"``) into floats, and to
format floats back into the same visual style so the generated document
looks consistent with the original.
"""

from __future__ import annotations

import re

_DASH_CHARS = {"-", "\u2013", "\u2014"}  # hyphen, en dash, em dash (used for nil/zero)
_NUMERIC_RE = re.compile(r"^\(?-?[\d,]*\.?\d*\)?%?$")


def looks_numeric(text: str | None) -> bool:
    """True if the cell text is empty, a nil dash, or a formatted number."""
    if text is None:
        return False
    stripped = text.strip()
    if stripped == "":
        return True
    if stripped in _DASH_CHARS:
        return True
    return bool(_NUMERIC_RE.match(stripped)) and any(ch.isdigit() for ch in stripped)


def parse_number(text: str | None) -> float | None:
    """Parse a docx-formatted figure into a float.

    Returns ``0.0`` for a nil dash (``"-"``), ``None`` for a genuinely blank
    cell or unparsable text (e.g. a row label).
    """
    if text is None:
        return None
    stripped = text.strip()
    if stripped == "":
        return None
    if stripped in _DASH_CHARS:
        return 0.0

    negative = False
    body = stripped
    if body.startswith("(") and body.endswith(")"):
        negative = True
        body = body[1:-1]
    body = body.replace(",", "").replace("$", "").strip()
    if body.endswith("%"):
        body = body[:-1]
    if body == "":
        return None
    try:
        value = float(body)
    except ValueError:
        return None
    return -value if negative else value


def infer_decimals(sample_text: str | None) -> int:
    """Infer the number of decimal places used by an existing cell, so a
    replacement value can be formatted consistently. Defaults to 0."""
    if not sample_text:
        return 0
    match = re.search(r"\.(\d+)", sample_text)
    return len(match.group(1)) if match else 0


def format_number(value: float, sample_text: str | None = None, decimals: int | None = None) -> str:
    """Format ``value`` using thousands separators and parentheses for
    negatives, matching the style already used in these financial
    statements. Zero is rendered as ``"-"``."""
    if decimals is None:
        decimals = infer_decimals(sample_text)

    rounded = round(value, decimals)
    if rounded == 0:
        return "-"

    formatted = f"{abs(rounded):,.{decimals}f}"
    return f"({formatted})" if rounded < 0 else formatted
