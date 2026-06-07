"""Detect [N] citation patterns and build bibliography cross-reference mapping.

Handles two citation modes:
  1. Sentence-end superscript: "...结果见[1]。" → [1] becomes superscript
  2. In-text inline mention: "由文献[8,10-14]可知" → [8,10-14] stays inline
"""

import re
from config import ThesisConfig

# Match [1], [1,2], [1-3], [1,3-5,8], [8,10-14] etc.
CITATION_RE = re.compile(r"\[(\d+(?:[,，\-]\d+)*)\]")


def find_citations(text: str) -> list:
    """Find all [N] patterns in text.

    Args:
        text: paragraph or line text

    Returns:
        List of dicts: {"start": int, "end": int, "numbers": [int,...], "full_text": str}
    """
    results = []
    for m in CITATION_RE.finditer(text):
        nums_str = m.group(1)
        nums = _parse_number_list(nums_str)
        results.append({
            "start": m.start(),
            "end": m.end(),
            "numbers": nums,
            "full_text": m.group(0),
        })
    return results


def classify_citation(text: str, match_info: dict) -> str:
    """Classify a citation as 'superscript' or 'inline'.

    Args:
        text: full paragraph text
        match_info: single result dict from find_citations()

    Returns:
        "superscript" or "inline"
    """
    before = text[:match_info["start"]]

    # Check if preceded by inline trigger keywords
    for trigger in ThesisConfig.CITATION_INLINE_TRIGGERS:
        if trigger in before[-10:]:
            return "inline"

    # Check if at sentence end (followed by 。！？)
    after = text[match_info["end"]:]
    if re.match(r"^\s*[。！？\.!\?]", after):
        return "superscript"

    return "superscript"


def build_bib_map(reference_items: list) -> dict:
    """Build mapping from citation number → reference list index.

    Args:
        reference_items: list of {"index": N, "text": "..."}

    Returns:
        {"1": 0, "2": 1, ...} where value is index into reference_items
    """
    return {str(item["index"]): i for i, item in enumerate(reference_items)}


def _parse_number_list(s: str) -> list:
    """Parse citation number string like "1,3-5,8" → [1, 3, 4, 5, 8].

    Supports comma/Chinese-comma separators and dash ranges.
    """
    nums = []
    parts = re.split(r"[,，]\s*", s)
    for part in parts:
        part = part.strip()
        if "-" in part:
            try:
                a, b = part.split("-", 1)
                nums.extend(range(int(a), int(b) + 1))
            except ValueError:
                pass
        else:
            try:
                nums.append(int(part))
            except ValueError:
                pass
    return nums
