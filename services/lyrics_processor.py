"""Lyrics parsing and validation.

Input format (per stanza, separated by one or more blank lines):
    Tamil line 1
    Tamil line 2
    Tanglish line 1
    Tanglish line 2

Lyrics are never translated or altered, except that leading/trailing
whitespace is trimmed and runs of spaces/tabs inside a line are collapsed.
"""
import re

LINES_PER_STANZA = 4
_TAMIL = re.compile(r"[\u0B80-\u0BFF]")
_SPACES = re.compile(r"[ \t\u00A0]+")


def _clean(line: str) -> str:
    return _SPACES.sub(" ", line).strip()


def has_tamil(text: str) -> bool:
    return bool(_TAMIL.search(text))


def split_stanzas(raw: str):
    """Return list of stanzas; each is a list of (line_number, text)."""
    text = (raw or "").replace("\ufeff", "").replace("\r\n", "\n").replace("\r", "\n")
    stanzas, current = [], []
    for number, line in enumerate(text.split("\n"), start=1):
        cleaned = _clean(line)
        if cleaned:
            current.append((number, cleaned))
        elif current:
            stanzas.append(current)
            current = []
    if current:
        stanzas.append(current)
    return stanzas


def process_lyrics(raw: str) -> dict:
    """Parse + validate.

    A stanza (block separated by blank lines) must have 2 (1 Tamil + 1 Tanglish),
    4, 8, 12 ... lines:
    the first half are Tamil, the second half Tanglish. Every 2 Tamil + 2 Tanglish
    lines become ONE slide, so an 8-line stanza makes 2 slides.
    """
    errors, warnings, slides = [], [], []
    parsed = split_stanzas(raw)
    if not parsed:
        return {"valid": False, "stanza_count": 0, "slide_count": 0, "stanzas": [],
                "errors": ["Please paste the song lyrics."], "warnings": []}

    for idx, block in enumerate(parsed, start=1):
        n, first, last = len(block), block[0][0], block[-1][0]
        if n != 2 and n % LINES_PER_STANZA != 0:
            errors.append(
                f"Stanza {idx} (lines {first}–{last}) has {n} line{'s' if n != 1 else ''}. "
                f"Use 2 lines (1 Tamil + 1 Tanglish), 4 lines (2 + 2), or 8, 12… lines with all Tamil "
                f"lines first, then all Tanglish lines. Separate stanzas with a blank line."
            )
            continue
        lines = [t for _, t in block]
        half = n // 2
        tamil, tang = lines[:half], lines[half:]
        if not all(has_tamil(l) for l in tamil):
            warnings.append(f"Stanza {idx}: the first {half} lines should be Tamil script.")
        if any(has_tamil(l) for l in tang):
            warnings.append(f"Stanza {idx}: the last {half} lines should be Tanglish (English letters).")
        step = 1 if n == 2 else 2
        for i in range(0, half, step):
            slides.append({"index": len(slides) + 1, "stanza": idx,
                           "tamil": tamil[i:i + step], "tanglish": tang[i:i + step]})

    return {"valid": not errors, "stanza_count": len(parsed), "slide_count": len(slides),
            "stanzas": slides, "errors": errors, "warnings": warnings}
