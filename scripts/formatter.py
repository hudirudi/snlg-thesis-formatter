"""Core formatting engine: structured dict → formatted .docx Document.

Uses python-docx for high-level Document creation, supplemented by lxml
for advanced elements (TOC fields, tab stops, etc.).
"""

from docx import Document as DocxDocument
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import re

from config import ThesisConfig, build_heading_number


def create_formatted_doc(structured: dict, config: ThesisConfig = None,
                         input_doc_path: str = None) -> DocxDocument:
    """Create a new formatted .docx Document from structured IR.

    Args:
        structured: output from structure_detect.detect_structure()
        config: ThesisConfig instance
        input_doc_path: original .docx path (unused, reserved for image transfer)

    Returns:
        Formatted python-docx Document ready to save
    """
    if config is None:
        config = ThesisConfig()

    style = structured.get("meta", {}).get("detected_style", "stem")

    doc = DocxDocument()

    # Set default style
    default_style = doc.styles["Normal"]
    default_style.font.name = config.BODY_FONT_CN
    default_style.font.size = config.SIZE_MAP[config.BODY_SIZE_KEY]
    default_style.paragraph_format.line_spacing = config.LINE_SPACING

    # ===== Section 0: Cover =====
    _build_cover(doc, structured, config)

    # ===== Section 1: Front matter =====
    _add_next_page_break(doc)
    _build_abstract_zh(doc, structured, config)
    _build_abstract_en(doc, structured, config)
    _build_toc(doc, structured, config)

    # ===== Section 2: Body =====
    _add_next_page_break(doc)
    _build_introduction(doc, structured, config)
    _build_body(doc, structured, config, style)
    _build_references(doc, structured, config)
    _build_acknowledgement(doc, structured, config)

    return doc


def _build_cover(doc, structured, config):
    """Generate cover page."""
    cover = structured.get("cover_fields", {})
    sz_title = config.SIZE_MAP[config.ZH_TITLE_SIZE_KEY]
    sz_small = config.SIZE_MAP[config.ZH_AUTHOR_SIZE_KEY]

    # Unit code + classification
    p = doc.add_paragraph()
    run = p.add_run(f"单位代码：{cover.get('unit_code', config.UNIT_CODE)}")
    run.font.name = config.BODY_FONT_CN
    run.font.size = sz_small

    # Blank lines
    for _ in range(config.ZH_TITLE_BLANK_LINES):
        doc.add_paragraph()

    # "本科毕业论文（设计）"
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("本科毕业论文（设计）")
    run.font.name = config.ZH_TITLE_FONT
    run.font.size = sz_title

    # Blank lines
    for _ in range(config.ZH_TITLE_BLANK_LINES):
        doc.add_paragraph()

    # Title
    title = cover.get("title", "[论文题目]")
    p = doc.add_paragraph()
    p.alignment = config.ZH_TITLE_ALIGN
    run = p.add_run(title)
    run.font.name = config.ZH_TITLE_FONT
    run.font.size = sz_title

    # Blank lines
    for _ in range(config.ZH_AUTHOR_BLANK_LINES):
        doc.add_paragraph()

    # Author
    p = doc.add_paragraph()
    p.alignment = config.ZH_AUTHOR_ALIGN
    run = p.add_run(cover.get("author", "[作者]"))
    run.font.name = config.ZH_AUTHOR_FONT
    run.font.size = sz_small

    # Affiliation
    p = doc.add_paragraph()
    p.alignment = config.ZH_AFFILIATION_ALIGN
    aff_text = config.ZH_AFFILIATION_TEMPLATE.format(
        school=config.SCHOOL_NAME,
        college=cover.get("school", "XX学院"),
        major=cover.get("major_class", "XX专业"),
        class_name=cover.get("class_name", "XX班"),
        address=config.ADDRESS,
    )
    run = p.add_run(aff_text)
    run.font.name = config.ZH_AFFILIATION_FONT
    run.font.size = sz_small

    # Tutor
    p = doc.add_paragraph()
    p.alignment = config.ZH_TUTOR_ALIGN
    run = p.add_run(config.ZH_TUTOR_TEMPLATE.format(
        name=cover.get("tutor", "XXX")
    ))
    run.font.name = config.ZH_TUTOR_FONT
    run.font.size = sz_small


def _build_abstract_zh(doc, structured, config):
    """Format Chinese abstract section."""
    size = config.SIZE_MAP[config.ZH_ABSTRACT_SIZE_KEY]
    sections = structured.get("sections", [])

    # Find abstract section
    sec = _find_section(sections, "abstract_zh")
    if not sec:
        return

    # Blank line before
    doc.add_paragraph()

    # [摘要] label
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0.74)
    run = p.add_run(config.ZH_ABSTRACT_LABEL)
    run.font.name = config.ZH_ABSTRACT_FONT
    run.font.size = size
    run.bold = config.ZH_LABEL_BOLD

    # Abstract content — extract from section text, skip label lines
    content = sec.get("text", "")
    if content:
        # Remove any leading label line
        for label in [config.ZH_ABSTRACT_LABEL, config.ZH_KEYWORDS_LABEL]:
            content = content.replace(label, "")
        content = content.strip()
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = config.LINE_SPACING
        pf.first_line_indent = Cm(0.74)
        run = p.add_run(content)
        run.font.name = config.ZH_ABSTRACT_FONT
        run.font.size = size

    # [关键词] label
    kw_text = sec.get("keywords", "")
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0.74)
    run = p.add_run(config.ZH_KEYWORDS_LABEL)
    run.font.name = config.ZH_ABSTRACT_FONT
    run.font.size = size
    run.bold = config.ZH_LABEL_BOLD
    if kw_text:
        run2 = p.add_run(kw_text)
        run2.font.name = config.ZH_ABSTRACT_FONT
        run2.font.size = size


def _build_abstract_en(doc, structured, config):
    """Format English abstract section."""
    size_en = config.SIZE_MAP[config.EN_ABSTRACT_SIZE_KEY]
    sections = structured.get("sections", [])
    cover = structured.get("cover_fields", {})

    sec = _find_section(sections, "abstract_en")
    if not sec:
        return

    doc.add_paragraph()

    # English title
    en_title = cover.get("title_en", cover.get("title", "[Title]"))
    p = doc.add_paragraph()
    p.alignment = config.EN_TITLE_ALIGN
    run = p.add_run(en_title)
    run.font.name = config.EN_TITLE_FONT
    run.font.size = config.SIZE_MAP[config.EN_TITLE_SIZE_KEY]
    run.bold = config.EN_TITLE_BOLD

    # Center blank line
    doc.add_paragraph()

    # Author
    p = doc.add_paragraph()
    p.alignment = config.EN_AUTHOR_ALIGN
    run = p.add_run(cover.get("author_en", cover.get("author", "[Author]")))
    run.font.name = config.EN_AUTHOR_FONT
    run.font.size = size_en

    # English affiliation
    en_aff = config.EN_AFFILIATION_TEMPLATE.format(
        grade=cover.get("grade", "XX"),
        class_name=cover.get("class_name", "XX"),
        major=cover.get("major_en", cover.get("major_class", "XXX")),
        college=cover.get("school_en", cover.get("school", "XXX")),
    )
    p = doc.add_paragraph()
    p.alignment = config.EN_AFFILIATION_ALIGN
    run = p.add_run(en_aff)
    run.font.name = config.EN_AFFILIATION_FONT
    run.font.size = size_en

    # Tutor
    en_tutor = config.EN_TUTOR_TEMPLATE.format(
        name=cover.get("tutor_en", cover.get("tutor", "XXX"))
    )
    p = doc.add_paragraph()
    p.alignment = config.EN_TUTOR_ALIGN
    run = p.add_run(en_tutor)
    run.font.name = config.EN_TUTOR_FONT
    run.font.size = size_en

    # Blank line
    doc.add_paragraph()

    # Abstract: label + content
    content = sec.get("text", "").replace("Abstract:", "").replace("Abstract:", "").strip()
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0.74)
    pf.line_spacing = config.LINE_SPACING
    run_label = p.add_run(config.EN_ABSTRACT_LABEL + " ")
    run_label.font.name = config.EN_ABSTRACT_FONT
    run_label.font.size = size_en
    run_label.bold = config.EN_LABEL_BOLD
    if content:
        run_content = p.add_run(content)
        run_content.font.name = config.EN_ABSTRACT_FONT
        run_content.font.size = size_en

    # Key words:
    kw_text = sec.get("keywords", "")
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0.74)
    run_label = p.add_run(config.EN_KEYWORDS_LABEL + " ")
    run_label.font.name = config.EN_ABSTRACT_FONT
    run_label.font.size = size_en
    run_label.bold = config.EN_LABEL_BOLD
    if kw_text:
        run_kw = p.add_run(kw_text)
        run_kw.font.name = config.EN_ABSTRACT_FONT
        run_kw.font.size = size_en


def _build_toc(doc, structured, config):
    """Insert TOC title and field."""
    size = config.SIZE_MAP[config.TOC_TITLE_SIZE_KEY]
    tsize = config.SIZE_MAP[config.TOC_L1_SIZE_KEY]

    # Blank line above
    for _ in range(config.TOC_BLANK_LINES_ABOVE):
        doc.add_paragraph()

    # "目 录" title
    p = doc.add_paragraph()
    p.alignment = config.TOC_TITLE_ALIGN
    run = p.add_run(config.TOC_TITLE_TEXT)
    run.font.name = config.TOC_TITLE_FONT
    run.font.size = size

    # Blank line below
    for _ in range(config.TOC_BLANK_LINES_BELOW):
        doc.add_paragraph()

    # TOC field
    _insert_toc_field(doc)


def _insert_toc_field(doc):
    """Insert Word TOC field into a new paragraph."""
    p = doc.add_paragraph()

    run1 = p.add_run()
    fldChar_begin = OxmlElement("w:fldChar")
    fldChar_begin.set(qn("w:fldCharType"), "begin")
    run1._element.append(fldChar_begin)

    run2 = p.add_run()
    instrText = OxmlElement("w:instrText")
    instrText.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instrText.text = ' TOC \\o "1-3" \\h \\z \\u '
    run2._element.append(instrText)

    run3 = p.add_run()
    fldChar_sep = OxmlElement("w:fldChar")
    fldChar_sep.set(qn("w:fldCharType"), "separate")
    run3._element.append(fldChar_sep)

    run4 = p.add_run("[打开文档后按 Ctrl+A 再按 F9 更新目录]")
    run4.font.size = Pt(9)

    run5 = p.add_run()
    fldChar_end = OxmlElement("w:fldChar")
    fldChar_end.set(qn("w:fldCharType"), "end")
    run5._element.append(fldChar_end)


def _build_introduction(doc, structured, config):
    """Build introduction section."""
    intro_size = config.SIZE_MAP[config.INTRODUCTION_SIZE_KEY]
    body_size = config.SIZE_MAP[config.BODY_SIZE_KEY]
    sections = structured.get("sections", [])

    sec = _find_section(sections, "introduction")
    intro_title = "绪论"

    if sec and sec.get("text"):
        text = sec["text"]
        # Determine title (绪论/引言/前言)
        for candidate in ["绪论", "引言", "前言"]:
            if candidate in text:
                intro_title = candidate
                break

    # Title — left aligned
    p = doc.add_paragraph()
    p.alignment = config.INTRODUCTION_ALIGN
    run = p.add_run(intro_title)
    run.font.name = config.INTRODUCTION_FONT
    run.font.size = intro_size
    run.bold = True

    # Content
    if sec and sec.get("text"):
        content = sec["text"]
        # Remove title line from content
        for title_keyword in ["绪论", "引言", "前言"]:
            content = re.sub(r"^\s*" + title_keyword + r"\s*", "", content).strip()
        # Split into paragraphs
        for para_text in content.split("\n"):
            para_text = para_text.strip()
            if not para_text:
                continue
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.line_spacing = config.LINE_SPACING
            pf.space_before = config.BODY_PARAGRAPH_BEFORE
            pf.space_after = config.BODY_PARAGRAPH_AFTER
            run = p.add_run(para_text)
            run.font.name = config.BODY_FONT_CN
            run.font.size = body_size


def _build_body(doc, structured, config, style):
    """Build body chapters with proper heading hierarchy."""
    body_size = config.SIZE_MAP[config.BODY_SIZE_KEY]
    chapters = structured.get("body_chapters", [])
    counters = [0, 0, 0, 0]

    def render_chapter(chapter, depth=0):
        counters[depth] += 1
        for d in range(depth + 1, 4):
            counters[d] = 0

        level = chapter.get("level", depth + 1)
        number = build_heading_number(style, level, counters[:level])
        title = chapter.get("title", "")
        heading_text = f"{number}{title}"

        hs = config.HEADING_STYLES[style][level]
        hs_size = config.SIZE_MAP[hs["size_key"]]

        p = doc.add_paragraph()
        p.alignment = hs["align"]
        run = p.add_run(heading_text)
        run.font.name = hs["font"]
        run.font.size = hs_size
        run.bold = True

        # Set outline level for TOC
        pPr = p._element.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p._element.insert(0, pPr)
        outlineLvl = OxmlElement("w:outlineLvl")
        outlineLvl.set(qn("w:val"), str(level - 1))
        pPr.append(outlineLvl)

        # Recursively render sub-chapters
        for sub in chapter.get("children", []):
            if sub.get("level"):
                render_chapter(sub, depth + 1)

    for ch in chapters:
        render_chapter(ch)


def _build_references(doc, structured, config):
    """Build references section with hanging indent."""
    ref_title_size = config.SIZE_MAP[config.REF_TITLE_SIZE_KEY]
    ref_size = config.SIZE_MAP[config.REF_ENTRY_SIZE_KEY]
    items = structured.get("reference_items", [])

    if not items:
        return

    # Page break
    doc.add_page_break()

    # Blank line above
    for _ in range(config.REF_TITLE_BLANK_ABOVE):
        doc.add_paragraph()

    # Title
    p = doc.add_paragraph()
    p.alignment = config.REF_TITLE_ALIGN
    run = p.add_run(config.REF_TITLE)
    run.font.name = config.REF_TITLE_FONT
    run.font.size = ref_title_size
    run.bold = True

    # Entries with hanging indent
    for item in items:
        entry_text = f"[{item['index']}]{item['text']}{config.REF_END_MARKER}"
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = config.LINE_SPACING
        pf.left_indent = config.REF_HANGING_INDENT
        pf.first_line_indent = -config.REF_HANGING_INDENT
        run = p.add_run(entry_text)
        run.font.name = config.REF_ENTRY_FONT
        run.font.size = ref_size


def _build_acknowledgement(doc, structured, config):
    """Build acknowledgement section."""
    ack_size = config.SIZE_MAP[config.ACK_TITLE_SIZE_KEY]
    body_size = config.SIZE_MAP[config.BODY_SIZE_KEY]
    sections = structured.get("sections", [])

    sec = _find_section(sections, "acknowledgement")
    if not sec:
        return

    doc.add_page_break()

    # Blank
    for _ in range(config.ACK_TITLE_BLANK_ABOVE):
        doc.add_paragraph()

    # Title
    p = doc.add_paragraph()
    p.alignment = config.ACK_TITLE_ALIGN
    run = p.add_run(config.ACK_TITLE)
    run.font.name = config.ACK_TITLE_FONT
    run.font.size = ack_size
    run.bold = True

    # Content
    if sec.get("text"):
        text = sec["text"]
        # Remove "致谢" from content
        text = re.sub(r"^\s*致谢\s*", "", text).strip()
        # Split into paragraphs
        for para_text in text.split("\n"):
            para_text = para_text.strip()
            if not para_text:
                continue
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.line_spacing = config.LINE_SPACING
            run = p.add_run(para_text)
            run.font.name = config.BODY_FONT_CN
            run.font.size = body_size


def _add_next_page_break(doc):
    """Insert a minimal page break paragraph."""
    p = doc.add_paragraph()
    run = p.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run._element.append(br)


def _find_section(sections: list, stype: str) -> dict:
    """Find a section by type."""
    for s in sections:
        if s.get("type") == stype:
            return s
    return None
