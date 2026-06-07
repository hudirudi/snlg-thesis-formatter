"""Detect document section boundaries using heuristic keyword + pattern matching.

Identifies: cover, abstract_zh, abstract_en, toc, introduction, body chapters,
references, acknowledgement, appendix.
"""

import re

# Detection patterns in priority order
# (step, type, regex_pattern)
PATTERNS = [
    (1,  "cover",          re.compile(r"单位代码|本科毕业论文|密级")),
    (2,  "declaration",    re.compile(r"原创性声明|版权使用|本人郑重")),
    (3,  "task_book",      re.compile(r"任务书")),
    (4,  "abstract_zh",    re.compile(r"\[摘要\]")),
    (5,  "abstract_en",    re.compile(r"Abstract\s*:")),
    (6,  "toc_original",   re.compile(r"^\s*目\s*录\s*$")),
    (7,  "introduction",   re.compile(r"^\s*(绪论|引言|前言)\s*$")),
    (9,  "references",     re.compile(r"^\s*参考文献\s*$")),
    (10, "acknowledgement", re.compile(r"^\s*(致谢|谢辞)\s*$")),
    (11, "appendix",       re.compile(r"^\s*附录\s*[A-Za-z]?")),
]

# Body heading patterns
HEADING_RE = re.compile(
    r"^\s*"
    r"(?:"
    r"(\d+(?:\.\d+)*)\.?\s+"           # STEM: "1. Title" or "1.1 Title"
    r"|"
    r"([一二三四五六七八九十]+、)\s*"    # LA: "一、Title"
    r"|"
    r"(（[一二三四五六七八九十]+）)\s*"  # LA: "（一）Title"
    r"|"
    r"(\([1-9]\d*\))\s*"               # LA: "(1) Title"
    r"|"
    r"([\d]+)[\.\s]*"                   # Plain number: "1 Title"
    r")"
    r"(.+)?"
)

REF_ENTRY_RE = re.compile(r"^\s*\[(\d+)\]\s*(.+)")


def detect_structure(elements: list) -> dict:
    """Annotate elements with section types and return structured sections.

    Args:
        elements: flat list from parser.parse()

    Returns:
        {"sections": [...], "body_chapters": [...],
         "reference_items": [...], "status": {...}}
    """
    total = len(elements)
    section_starts = {}  # type → first matching element index
    status = {}

    # Pass 1: find section boundaries
    for i, el in enumerate(elements):
        if el["type"] != "paragraph":
            continue
        text = el["text"].strip()

        for _step, stype, pattern in PATTERNS:
            if stype in section_starts:
                continue
            if pattern.search(text):
                section_starts[stype] = i
                status[stype] = True
                break

    # Fill missing statuses
    for _step, stype, _pattern in PATTERNS:
        if stype not in status:
            status[stype] = False

    # Pass 2: build sections with start/end indices
    boundaries = sorted(section_starts.items(), key=lambda x: x[1])
    sections = []
    for idx, (stype, start_i) in enumerate(boundaries):
        end_i = boundaries[idx + 1][1] if idx + 1 < len(boundaries) else total
        sections.append({"type": stype, "start_idx": start_i, "end_idx": end_i})

    # Pass 2b: extract text content for abstract/intro/ack sections
    for sec in sections:
        stype = sec["type"]
        if stype in ("abstract_zh", "abstract_en", "introduction", "acknowledgement"):
            texts = []
            # Collect all paragraph text within section boundaries, skipping the label itself
            for i in range(sec["start_idx"] + 1, sec["end_idx"]):
                if i < len(elements) and elements[i]["type"] == "paragraph":
                    t = elements[i]["text"]
                    if t.strip():
                        texts.append(t)

            sec["text"] = "\n".join(texts)

            # For abstracts, also try to detect keywords
            if stype in ("abstract_zh", "abstract_en"):
                sep = "；" if stype == "abstract_zh" else ";"
                for t in texts:
                    if "关键词" in t or "Key words" in t:
                        label = "[关键词]" if stype == "abstract_zh" else "Key words:"
                        kw_text = t.replace(label, "").strip()
                        if kw_text:
                            sec["keywords"] = kw_text
                        break

    # Pass 3: extract body chapters
    body_chapters = _extract_chapters(elements, sections)

    # Pass 4: extract reference items
    reference_items = _extract_references(elements, section_starts)

    return {
        "sections": sections,
        "body_chapters": body_chapters,
        "reference_items": reference_items,
        "status": status,
    }


def _extract_chapters(elements: list, sections: list) -> list:
    """Recursively build chapter tree from body elements."""
    # Find body boundaries: from first chapter heading to references
    body_start = None
    body_end = None
    for s in sections:
        if s["type"] in ("introduction", "body"):
            if body_start is None:
                body_start = s["start_idx"]
            body_end = s["end_idx"]
        elif s["type"] == "references" and body_end is None:
            body_end = s["start_idx"]

    if body_start is None:
        body_start = 0
    if body_end is None:
        body_end = len(elements)

    chapters = []
    chapter_stack = []

    for i in range(body_start, body_end):
        el = elements[i]
        if el["type"] != "paragraph":
            continue
        text = el["text"].strip()
        if not text:
            continue

        level, number_str, title = _match_heading(text)
        if level is None:
            continue

        node = {
            "level": level,
            "number": number_str,
            "title": title.strip(),
            "start_idx": i,
            "children": [],
        }

        # Pop to correct parent level
        while chapter_stack and chapter_stack[-1]["level"] >= level:
            chapter_stack.pop()

        if not chapter_stack:
            chapters.append(node)
        else:
            chapter_stack[-1]["children"].append(node)

        chapter_stack.append(node)

    return chapters


def _match_heading(text: str) -> tuple:
    """Try to match text as a heading. Returns (level, number_str, title) or (None,None,None)."""
    m = HEADING_RE.match(text)
    if not m:
        return (None, None, None)

    stem_num, la1, la2, la3, plain_num, title = m.groups()
    title = (title or "").strip()

    if stem_num:
        level = min(stem_num.count(".") + 1, 4)
        return (level, stem_num, title)
    elif la1:
        return (1, la1, title)
    elif la2:
        return (2, la2, title)
    elif la3:
        return (4, la3, title)
    elif plain_num:
        level = 1 if "." not in plain_num else plain_num.count(".") + 1
        return (min(level, 4), plain_num, title)

    return (None, None, None)


def _extract_references(elements: list, section_starts: dict) -> list:
    """Extract reference entries from the references section."""
    items = []
    if "references" not in section_starts:
        return items

    start = section_starts["references"]
    in_refs = False

    for i in range(start, len(elements)):
        el = elements[i]
        if el["type"] != "paragraph":
            continue
        text = el["text"].strip()

        # Detect start of ref list (skip the "参考文献" title)
        if not in_refs:
            if text == "参考文献":
                in_refs = True
            continue

        m = REF_ENTRY_RE.match(text)
        if m:
            items.append({"index": int(m.group(1)), "text": m.group(2).strip()})
        elif items and text:
            # Continuation of previous entry
            items[-1]["text"] += " " + text
        elif items and not text:
            break

    return items
