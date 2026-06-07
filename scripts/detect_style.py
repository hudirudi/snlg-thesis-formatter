"""Auto-detect heading numbering style: STEM (1, 1.1, 1.1.1) vs
Liberal Arts (一、(一)、1、(1)).
"""

import re

STEM_PATTERN = re.compile(r"^\d+(?:\.\d+)*$")
LA_LEVEL1_PATTERN = re.compile(r"^[一二三四五六七八九十]+、$")
LA_LEVEL2_PATTERN = re.compile(r"^（[一二三四五六七八九十]+）$")


def detect_style(body_chapters: list) -> str:
    """Analyze heading number patterns and return 'stem' or 'liberal'.

    Args:
        body_chapters: list of chapter dicts from structure_detect.detect_structure()

    Returns:
        "stem" or "liberal" (defaults to "stem" if no chapters)
    """
    if not body_chapters:
        return "stem"

    stem_count = 0
    la_count = 0

    def count_nodes(nodes):
        nonlocal stem_count, la_count
        for node in nodes:
            num = node.get("number", "")
            if STEM_PATTERN.match(num):
                stem_count += 1
            elif LA_LEVEL1_PATTERN.match(num) or LA_LEVEL2_PATTERN.match(num):
                la_count += 1
            children = node.get("children", [])
            if children:
                count_nodes(children)

    count_nodes(body_chapters)

    if la_count > stem_count:
        return "liberal"
    return "stem"


def validate_style_consistency(body_chapters: list, detected: str) -> dict:
    """Check for mixed heading styles.

    Args:
        body_chapters: list of chapter dicts
        detected: "stem" or "liberal"

    Returns:
        {"consistent": bool, "warnings": [str]}
    """
    warnings = []

    def check(nodes, path=""):
        for node in nodes:
            num = node.get("number", "")
            if detected == "stem":
                if LA_LEVEL1_PATTERN.match(num) or LA_LEVEL2_PATTERN.match(num):
                    warnings.append(
                        f"Mixed style: '{num}' looks liberal-arts in STEM document"
                    )
            else:
                if STEM_PATTERN.match(num) and "." in num:
                    warnings.append(
                        f"Mixed style: '{num}' looks STEM in liberal-arts document"
                    )
            children = node.get("children", [])
            if children:
                check(children, f"{path}/{num}")

    check(body_chapters)
    return {"consistent": len(warnings) == 0, "warnings": warnings}
