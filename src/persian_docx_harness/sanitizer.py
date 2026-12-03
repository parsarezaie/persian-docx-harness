# -*- coding: utf-8 -*-
"""Persian text normalization, BiDi trap sanitization, and Jalali date formatting."""

import re
import warnings
from typing import Iterable, List, Optional


PERSIAN_REGEX = re.compile(r"[\u0600-\u06FF]")

# Technical Token Regex Pattern: isolates standards, model codes, units, and alphanumeric tokens into LTR runs.
TECH_PATTERN = re.compile(
    r"("
    r"\bISO/IEC\s*\d+\b|"
    r"\bISO\s*\d+(?:-\d+)*(?::\d+)?\b|"
    r"\b[A-Za-z0-9]+-[A-Za-z0-9-:]+\b|"
    r"\b[A-Za-z]+\s*\d+[A-Za-z0-9]*\b|"
    r"\b\d+[A-Za-z]+[0-9A-Za-z]*\b|"
    r"\b\d+(?:\.\d+)?\s*(?:bit|ms|s|min|h|kg|g|mg|mm|cm|m|km|Hz|kHz|MHz|GHz|V|mV|kV|A|mA|mT|T|rpm|bar|mbar|MPa|kPa|Pa|dB|%|°C|C|K|N|Nm|MB|GB|TB|KB|bps|kbps|Mbps|ohm|kohm)\b"
    r")",
    re.IGNORECASE,
)


def to_persian_digits(text: str) -> str:
    """Converts ASCII digits (0-9) in text to Persian digits (۰-۹)."""
    return str(text).translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))


def format_jalali_date(date_input: str) -> str:
    """
    Normalizes a Jalali date into canonical YYYY/MM/DD Persian-digit format (e.g. ۱۴۰۵/۰۸/۲۳)
    so that when placed in a non-RTL run inside an RTL paragraph, it renders visually as Year-on-left, Day-on-right.
    """
    fa_to_en = str.maketrans("۰۱۲۳۴۵۶۷۸۹", "0123456789")
    clean = str(date_input).translate(fa_to_en).strip()
    parts = [p.strip() for p in re.split(r"[/-]", clean) if p.strip()]
    if len(parts) == 3:
        if len(parts[0]) == 4:
            y, m, d = int(parts[0]), int(parts[1]), int(parts[2])
        elif len(parts[2]) == 4:
            d, m, y = int(parts[0]), int(parts[1]), int(parts[2])
        else:
            y, m, d = int(parts[0]), int(parts[1]), int(parts[2])
        return to_persian_digits(f"{y:04d}/{m:02d}/{d:02d}")
    return to_persian_digits(date_input)


def normalize_persian_text(text: str) -> str:
    """
    Normalizes Arabic Yeh/Kaf to Persian Yeh/Kaf and enforces ZWNJ (U+200C) hygiene
    on common prefixes/suffixes without altering inline code or fenced code blocks.
    """
    if not text:
        return ""

    code_split_re = re.compile(r"(```[\s\S]*?```|`[^`]+`)")
    prefix_re = re.compile(r"(?<![\u0600-\u06FF\u200c])(ن?می)\s+(?=[\u0600-\u06FF])")
    suffix_re = re.compile(
        r"(?<=[\u0600-\u06FF])\s+(ها(?:ی|یی|ست|ش|ت|م|مان|تان|شان)?)(?![\u0600-\u06FF\u200c])"
    )

    parts = code_split_re.split(text)
    for idx in range(0, len(parts), 2):
        seg = parts[idx].replace("\u064a", "\u06cc").replace("\u0643", "\u06a9")
        seg = prefix_re.sub("\\1\u200c", seg)
        seg = suffix_re.sub("\u200c\\1", seg)
        parts[idx] = seg
    return "".join(parts)


class TextSanitizer:
    """Sanitizes Persian-English prose by neutralizing BiDi traps and manual bullets."""

    BULLET_CHARS = ["•", "▪", "●", "■", "◆", "►", "★"]
    # Match number slashes like "9857 / 4723" while preserving dates like "1405/08/23"
    SLASH_REGEX = re.compile(r"(?<!/)(?<!\d/)\b(\d+)\s*/\s*(\d+)\b(?!/\d)(?!/)")
    MIXED_PAREN_REGEX = re.compile(
        r"\(([^)]*[\u0600-\u06FF]+[^)]*[A-Za-z0-9]+[^)]*)\)|"
        r"\(([^)]*[A-Za-z0-9]+[^)]*[\u0600-\u06FF]+[^)]*)\)"
    )
    LATIN_PAREN_PRE = re.compile(r"([^\s(«])\(([A-Za-z0-9_.\s-]+)\)")
    LATIN_PAREN_POST = re.compile(r"\(([A-Za-z0-9_.\s-]+)\)([^\s)».,:;!?،؛])")

    @classmethod
    def sanitize(cls, text: str) -> str:
        """Applies Persian character normalization, bullet stripping, and BiDi punctuation fixes."""
        if not text:
            return ""

        text = normalize_persian_text(text)

        for bullet in cls.BULLET_CHARS:
            text = text.replace(bullet, "")

        def _replace_paren(match: re.Match) -> str:
            inner = match.group(1) or match.group(2)
            return f"«{inner.strip()}»"

        text = cls.MIXED_PAREN_REGEX.sub(_replace_paren, text)
        text = cls.LATIN_PAREN_PRE.sub(r"\1 (\2)", text)
        text = cls.LATIN_PAREN_POST.sub(r"(\1) \2", text)
        text = cls.SLASH_REGEX.sub(r"\1 و \2", text)

        lines = [line.strip() for line in text.split("\n")]
        return "\n".join(lines)

    @staticmethod
    def validate_prose(text: str, forbidden_terms: Optional[Iterable[str]] = None) -> List[str]:
        """Checks prose against configurable forbidden terms and returns any matched terms."""
        if not text or not forbidden_terms:
            return []
        lowered = text.lower()
        found = []
        for term in forbidden_terms:
            if term and term.lower() in lowered:
                found.append(term)
                warnings.warn(f"Forbidden prose term detected: '{term}'", UserWarning, stacklevel=2)
        return found
