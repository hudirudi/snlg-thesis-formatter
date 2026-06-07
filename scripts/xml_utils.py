"""Shared lxml helpers for low-level XML manipulation in .docx files.

Used by: page_layout.py, threeline_table.py, toc_generator.py, crossref.py
"""

from lxml import etree

# XML namespaces
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
XML_NS = "{http://www.w3.org/XML/1998/namespace}"


def make_run(text: str, font: str = None, size_pt: float = None,
             bold: bool = False, superscript: bool = False) -> etree.Element:
    """Create a <w:r> element with optional formatting.

    Args:
        text: text content
        font: font name (e.g. "宋体", "Times New Roman")
        size_pt: font size in points
        bold: bold flag
        superscript: superscript flag

    Returns:
        lxml Element <w:r>
    """
    r = etree.Element(f"{{{W}}}r")
    rPr = etree.SubElement(r, f"{{{W}}}rPr")

    if font:
        rFonts = etree.SubElement(rPr, f"{{{W}}}rFonts")
        rFonts.set(f"{{{W}}}eastAsia", font)
        rFonts.set(f"{{{W}}}ascii", font)
        rFonts.set(f"{{{W}}}hAnsi", font)

    if size_pt is not None:
        sz_val = str(int(size_pt * 2))
        sz = etree.SubElement(rPr, f"{{{W}}}sz")
        sz.set(f"{{{W}}}val", sz_val)
        szCs = etree.SubElement(rPr, f"{{{W}}}szCs")
        szCs.set(f"{{{W}}}val", sz_val)

    if bold:
        etree.SubElement(rPr, f"{{{W}}}b")

    if superscript:
        vertAlign = etree.SubElement(rPr, f"{{{W}}}vertAlign")
        vertAlign.set(f"{{{W}}}val", "superscript")

    t = etree.SubElement(r, f"{{{W}}}t")
    t.set(f"{XML_NS}space", "preserve")
    t.text = text

    return r


def make_paragraph(runs: list = None, alignment: str = None,
                   spacing_before: int = None, spacing_after: int = None,
                   line_spacing: float = None, indent_left: int = None,
                   indent_first_line: int = None) -> etree.Element:
    """Create a <w:p> element.

    Args:
        runs: list of <w:r> elements
        alignment: "center", "left", "right", "both"
        spacing_before: twips before paragraph
        spacing_after: twips after paragraph
        line_spacing: multiplier (e.g. 1.5 for 1.5×)
        indent_left: twips left indent
        indent_first_line: twips first line indent (negative = hanging indent)

    Returns:
        lxml Element <w:p>
    """
    p = etree.Element(f"{{{W}}}p")
    pPr = etree.SubElement(p, f"{{{W}}}pPr")

    if alignment:
        jc = etree.SubElement(pPr, f"{{{W}}}jc")
        jc.set(f"{{{W}}}val", alignment)

    if spacing_before is not None or spacing_after is not None or line_spacing is not None:
        spacing = etree.SubElement(pPr, f"{{{W}}}spacing")
        if spacing_before is not None:
            spacing.set(f"{{{W}}}before", str(spacing_before))
        if spacing_after is not None:
            spacing.set(f"{{{W}}}after", str(spacing_after))
        if line_spacing is not None:
            spacing.set(f"{{{W}}}line", str(int(line_spacing * 240)))
            spacing.set(f"{{{W}}}lineRule", "auto")

    if indent_left is not None or indent_first_line is not None:
        ind = etree.SubElement(pPr, f"{{{W}}}ind")
        if indent_left is not None:
            ind.set(f"{{{W}}}left", str(indent_left))
        if indent_first_line is not None:
            ind.set(f"{{{W}}}firstLine", str(indent_first_line))

    if runs:
        for r in runs:
            p.append(r)

    return p


def cm_to_twips(cm: float) -> int:
    """Convert centimeters to twips (twentieths of a point). 1 cm ≈ 567 twips."""
    return int(cm * 567)


def cm_to_dxa(cm: float) -> int:
    """Convert centimeters to DXA (twentieths of a point). Same as twips."""
    return cm_to_twips(cm)


def pt_to_half_pt(pt: float) -> int:
    """Convert points to half-points (used in w:sz XML attribute)."""
    return int(pt * 2)


def pt_to_eighths(pt: float) -> int:
    """Convert points to eighths of a point (used in border w:sz)."""
    return int(pt * 8)


def remove_all_borders(cell_xml: etree.Element) -> None:
    """Remove all border elements from a table cell <w:tc>."""
    tcPr = cell_xml.find(f"{{{W}}}tcPr")
    if tcPr is not None:
        tcBorders = tcPr.find(f"{{{W}}}tcBorders")
        if tcBorders is not None:
            tcPr.remove(tcBorders)


def set_cell_border(cell_xml: etree.Element, position: str,
                    style: str = "single", sz_eighths: int = 4,
                    color: str = "000000") -> None:
    """Set a single border on a table cell.

    Args:
        cell_xml: lxml Element <w:tc>
        position: "top", "bottom", "left", "right"
        style: border style string
        sz_eighths: size in eighths of a point (4=0.5pt, 12=1.5pt, 24=3pt)
        color: hex color code
    """
    tcPr = cell_xml.find(f"{{{W}}}tcPr")
    if tcPr is None:
        tcPr = etree.SubElement(cell_xml, f"{{{W}}}tcPr")

    borders = tcPr.find(f"{{{W}}}tcBorders")
    if borders is None:
        borders = etree.SubElement(tcPr, f"{{{W}}}tcBorders")

    border = etree.SubElement(borders, f"{{{W}}}{position}")
    border.set(f"{{{W}}}val", style)
    border.set(f"{{{W}}}sz", str(sz_eighths))
    border.set(f"{{{W}}}color", color)
    border.set(f"{{{W}}}space", "0")


def build_toc_field_paragraph() -> etree.Element:
    """Create a <w:p> containing a Word TOC field.

    The TOC field uses: \\o "1-3" (headings 1-3), \\h (hyperlinks), \\z (hide in web).

    Returns:
        lxml Element <w:p> with TOC field codes
    """
    p = etree.Element(f"{{{W}}}p")

    # Field begin
    r1 = etree.SubElement(p, f"{{{W}}}r")
    fldChar1 = etree.SubElement(r1, f"{{{W}}}fldChar")
    fldChar1.set(f"{{{W}}}fldCharType", "begin")

    # Field instruction
    r2 = etree.SubElement(p, f"{{{W}}}r")
    instrText = etree.SubElement(r2, f"{{{W}}}instrText")
    instrText.set(f"{XML_NS}space", "preserve")
    instrText.text = ' TOC \\o "1-3" \\h \\z \\u '

    # Field separate
    r3 = etree.SubElement(p, f"{{{W}}}r")
    fldChar2 = etree.SubElement(r3, f"{{{W}}}fldChar")
    fldChar2.set(f"{{{W}}}fldCharType", "separate")

    # Placeholder text
    r4 = etree.SubElement(p, f"{{{W}}}r")
    t = etree.SubElement(r4, f"{{{W}}}t")
    t.set(f"{XML_NS}space", "preserve")
    t.text = "[打开文档后按 Ctrl+A 再按 F9 更新目录]"

    # Field end
    r5 = etree.SubElement(p, f"{{{W}}}r")
    fldChar3 = etree.SubElement(r5, f"{{{W}}}fldChar")
    fldChar3.set(f"{{{W}}}fldCharType", "end")

    return p
