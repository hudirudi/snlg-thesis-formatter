"""Post-process .docx file to set up 3-section layout with headers/footers.

Operations (performed via lxml on the raw XML):
  1. Replace placeholder section breaks with proper sectPr elements
  2. Set page margins, gutter, paper size for all sections
  3. Configure odd/even headers with underline
  4. Configure Roman (front matter) vs Arabic (body) page numbers
  5. Create header/footer XML part files when missing
"""

from lxml import etree
import zipfile
import os
import shutil
import tempfile
import copy

from docx.shared import Pt, Cm
from config import ThesisConfig

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS = "{http://www.w3.org/XML/1998/namespace}"


def apply_page_layout(docx_path: str, output_path: str,
                      config: ThesisConfig = None,
                      paper_title: str = "") -> None:
    """Post-process a .docx to add headers, footers, page numbers, and margins.

    This is a low-level XML operation because python-docx cannot create multiple
    sections with different header/footer configurations.

    Args:
        docx_path: input .docx (content already formatted)
        output_path: output .docx path
        config: ThesisConfig
        paper_title: paper title (used in even-page headers)
    """
    if config is None:
        config = ThesisConfig()

    tmpdir = tempfile.mkdtemp()

    try:
        # Unzip
        with zipfile.ZipFile(docx_path, "r") as zf:
            zf.extractall(tmpdir)

        # Edit document.xml
        doc_xml_path = os.path.join(tmpdir, "word", "document.xml")
        tree = etree.parse(doc_xml_path)
        root = tree.getroot()
        body = root.find(f"{{{W}}}body")

        # Create header XML files
        _ensure_header_footer_files(tmpdir, config, paper_title)

        # Modify section properties
        _fix_sections(body, config, paper_title)

        # Write back
        tree.write(doc_xml_path, xml_declaration=True, encoding="UTF-8", standalone=True)

        # Repack
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf_out:
            for dirpath, _dirnames, filenames in os.walk(tmpdir):
                for f in filenames:
                    file_path = os.path.join(dirpath, f)
                    arcname = os.path.relpath(file_path, tmpdir)
                    zf_out.write(file_path, arcname)

    finally:
        shutil.rmtree(tmpdir)


def _ensure_header_footer_files(tmpdir: str, config: ThesisConfig,
                                paper_title: str) -> None:
    """Create header/footer XML part files in word/ directory."""
    header_size_pt = config.SIZE_MAP[config.HEADER_SIZE_KEY] / Pt(1)
    pn_size_pt = config.SIZE_MAP[config.PAGE_NUMBER_SIZE_KEY] / Pt(1)

    def _make_header_xml(text: str) -> str:
        """Header with centered text and bottom border (underline)."""
        underline = ""
        if config.HEADER_UNDERLINE:
            underline = (
                '<w:pBdr>'
                '<w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/>'
                '</w:pBdr>'
            )
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:hdr xmlns:w="{W}">'
            f'<w:p>'
            f'<w:pPr><w:jc w:val="center"/>{underline}</w:pPr>'
            f'<w:r>'
            f'<w:rPr>'
            f'<w:rFonts w:eastAsia="{config.HEADER_FONT}" '
            f'w:ascii="{config.HEADER_FONT}" w:hAnsi="{config.HEADER_FONT}"/>'
            f'<w:sz w:val="{int(header_size_pt * 2)}"/>'
            f'<w:szCs w:val="{int(header_size_pt * 2)}"/>'
            f'</w:rPr>'
            f'<w:t xml:space="preserve">{text}</w:t>'
            f'</w:r>'
            f'</w:p>'
            f'</w:hdr>'
        )

    def _make_footer_xml() -> str:
        """Footer with centered PAGE field."""
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:ftr xmlns:w="{W}">'
            f'<w:p>'
            f'<w:pPr><w:jc w:val="center"/></w:pPr>'
            f'<w:r>'
            f'<w:rPr>'
            f'<w:rFonts w:eastAsia="{config.PAGE_NUMBER_FONT}" '
            f'w:ascii="{config.PAGE_NUMBER_FONT}" w:hAnsi="{config.PAGE_NUMBER_FONT}"/>'
            f'<w:sz w:val="{int(pn_size_pt * 2)}"/>'
            f'</w:rPr>'
            f'<w:fldChar w:fldCharType="begin"/>'
            f'</w:r>'
            f'<w:r>'
            f'<w:rPr>'
            f'<w:rFonts w:eastAsia="{config.PAGE_NUMBER_FONT}" '
            f'w:ascii="{config.PAGE_NUMBER_FONT}" w:hAnsi="{config.PAGE_NUMBER_FONT}"/>'
            f'<w:sz w:val="{int(pn_size_pt * 2)}"/>'
            f'</w:rPr>'
            f'<w:instrText xml:space="preserve"> PAGE </w:instrText>'
            f'</w:r>'
            f'<w:r>'
            f'<w:rPr>'
            f'<w:rFonts w:eastAsia="{config.PAGE_NUMBER_FONT}" '
            f'w:ascii="{config.PAGE_NUMBER_FONT}" w:hAnsi="{config.PAGE_NUMBER_FONT}"/>'
            f'<w:sz w:val="{int(pn_size_pt * 2)}"/>'
            f'</w:rPr>'
            f'<w:fldChar w:fldCharType="end"/>'
            f'</w:r>'
            f'</w:p>'
            f'</w:ftr>'
        )

    odd_header_text = config.HEADER_ODD_TEXT
    even_header_text = config.HEADER_EVEN_TEXT.format(title=paper_title)

    # Write header/footer XML files
    word_dir = os.path.join(tmpdir, "word")
    os.makedirs(word_dir, exist_ok=True)

    with open(os.path.join(word_dir, "header_odd.xml"), "w", encoding="utf-8") as f:
        f.write(_make_header_xml(odd_header_text))
    with open(os.path.join(word_dir, "header_even.xml"), "w", encoding="utf-8") as f:
        f.write(_make_header_xml(even_header_text))
    with open(os.path.join(word_dir, "footer_odd.xml"), "w", encoding="utf-8") as f:
        f.write(_make_footer_xml())
    with open(os.path.join(word_dir, "footer_even.xml"), "w", encoding="utf-8") as f:
        f.write(_make_footer_xml())

    # Add relationships for header/footer parts
    rels_path = os.path.join(tmpdir, "word", "_rels", "document.xml.rels")
    if os.path.exists(rels_path):
        rels_tree = etree.parse(rels_path)
        rels_root = rels_tree.getroot()

        # Find max existing rId number
        max_id = 0
        for rel in rels_root:
            rid = rel.get("Id", "")
            if rid.startswith("rId"):
                try:
                    max_id = max(max_id, int(rid[3:]))
                except ValueError:
                    pass

        # Add header/footer relationships
        _add_rel(rels_root, f"rId{max_id + 1}",
                 "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
                 "header_odd.xml")
        _add_rel(rels_root, f"rId{max_id + 2}",
                 "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
                 "header_even.xml")
        _add_rel(rels_root, f"rId{max_id + 3}",
                 "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
                 "footer_odd.xml")
        _add_rel(rels_root, f"rId{max_id + 4}",
                 "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
                 "footer_even.xml")

        rels_tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Register in [Content_Types].xml
    ct_path = os.path.join(tmpdir, "[Content_Types].xml")
    if os.path.exists(ct_path):
        ct_tree = etree.parse(ct_path)
        ct_root = ct_tree.getroot()
        ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"
        for part_name in ["header_odd.xml", "header_even.xml",
                          "footer_odd.xml", "footer_even.xml"]:
            override = etree.SubElement(ct_root, f"{{{ns_ct}}}Override")
            override.set("PartName", f"/word/{part_name}")
            if "header" in part_name:
                override.set("ContentType",
                             "application/vnd.openxmlformats-officedocument.header+xml")
            else:
                override.set("ContentType",
                             "application/vnd.openxmlformats-officedocument.footer+xml")
        ct_tree.write(ct_path, xml_declaration=True, encoding="UTF-8", standalone=True)


def _add_rel(rels_root, rid: str, reltype: str, target: str) -> None:
    """Add a Relationship element."""
    rel = etree.SubElement(rels_root, "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
    rel.set("Id", rid)
    rel.set("Type", reltype)
    rel.set("Target", target)


def _fix_sections(body, config, paper_title):
    """Replace all sectPr elements with properly configured versions.

    Strategy: find existing sectPr elements (one per section break paragraph),
    replace them with properly configured sectPr including header/footer refs.
    """
    sect_prs = body.findall(f"{{{W}}}sectPr")

    # We need at least one sectPr for the final section properties
    if not sect_prs:
        # No section breaks found — just set page dimensions on default
        sectPr = _build_sect_pr(config, "body", paper_title)
        body.append(sectPr)
        return

    # Update each sectPr with page dimensions
    # First sectPr = cover section
    # Middle sectPr = front matter section
    # Last sectPr = body section
    types = ["cover", "front_matter", "body"]

    for i, sp in enumerate(sect_prs):
        if i < len(types):
            stype = types[i]
        else:
            stype = "body"

        _apply_sect_pr(sp, config, stype, paper_title)


def _apply_sect_pr(sectPr, config, section_type, paper_title):
    """Apply page dimensions, headers, footers to an existing sectPr element."""
    # Remove existing page size/margin children
    for tag in ["pgSz", "pgMar", "headerReference", "footerReference",
                "footerReference", "pgNumType", "evenAndOddHeaders"]:
        for el in sectPr.findall(f"{{{W}}}{tag}"):
            sectPr.remove(el)

    # Page size
    pgSz = etree.Element(f"{{{W}}}pgSz")
    pgSz.set(f"{{{W}}}w", str(_cm_to_dxa(ThesisConfig.PAGE_WIDTH / Cm(1))))
    pgSz.set(f"{{{W}}}h", str(_cm_to_dxa(ThesisConfig.PAGE_HEIGHT / Cm(1))))
    sectPr.insert(0, pgSz)

    # Page margins
    pgMar = etree.Element(f"{{{W}}}pgMar")
    pgMar.set(f"{{{W}}}top", str(_cm_to_dxa(ThesisConfig.MARGIN_TOP / Cm(1))))
    pgMar.set(f"{{{W}}}bottom", str(_cm_to_dxa(ThesisConfig.MARGIN_BOTTOM / Cm(1))))
    pgMar.set(f"{{{W}}}left", str(_cm_to_dxa(ThesisConfig.MARGIN_LEFT / Cm(1))))
    pgMar.set(f"{{{W}}}right", str(_cm_to_dxa(ThesisConfig.MARGIN_RIGHT / Cm(1))))
    pgMar.set(f"{{{W}}}gutter", str(_cm_to_dxa(ThesisConfig.GUTTER / Cm(1))))
    sectPr.insert(1, pgMar)

    # Header/footer references differ by section type
    if section_type == "cover":
        pass  # no headers, no footers

    elif section_type == "front_matter":
        # Roman numerals
        pgNumType = etree.Element(f"{{{W}}}pgNumType")
        pgNumType.set(f"{{{W}}}fmt", "lowerRoman")
        pgNumType.set(f"{{{W}}}start", str(ThesisConfig.PAGE_NUMBER_ROMAN_START))
        sectPr.append(pgNumType)

    elif section_type == "body":
        # Odd/even headers + page numbers
        sectPr.set(f"{{{W}}}evenAndOddHeaders", "1")

        # Headers
        _add_hdr_ftr_ref(sectPr, "headerReference", "odd", "rIdHeaderOdd")
        _add_hdr_ftr_ref(sectPr, "headerReference", "even", "rIdHeaderEven")
        _add_hdr_ftr_ref(sectPr, "footerReference", "odd", "rIdFooterOdd")
        _add_hdr_ftr_ref(sectPr, "footerReference", "even", "rIdFooterEven")

        # Arabic page numbers starting from 1
        pgNumType = etree.Element(f"{{{W}}}pgNumType")
        pgNumType.set(f"{{{W}}}fmt", "decimal")
        pgNumType.set(f"{{{W}}}start", str(ThesisConfig.PAGE_NUMBER_ARABIC_START))
        sectPr.append(pgNumType)


def _add_hdr_ftr_ref(sectPr, tag, htype, rid):
    """Add a header/footer reference to sectPr."""
    ref = etree.Element(f"{{{W}}}{tag}")
    ref.set(f"{{{W}}}type", htype)
    ref.set(f"{{{R}}}id", rid)
    sectPr.append(ref)


def _build_sect_pr(config, section_type, paper_title):
    """Create a new sectPr element (used as fallback)."""
    sectPr = etree.Element(f"{{{W}}}sectPr")
    _apply_sect_pr(sectPr, config, section_type, paper_title)
    return sectPr


def _cm_to_dxa(cm: float) -> int:
    """Convert cm to DXA (twips)."""
    return int(cm * 567)
