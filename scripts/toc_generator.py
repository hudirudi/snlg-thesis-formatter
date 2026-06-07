"""Insert TOC (Table of Contents) field into .docx XML and optionally
auto-update via Word COM (Windows only).
"""

from lxml import etree
import zipfile
import os
import shutil
import tempfile

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "{http://www.w3.org/XML/1998/namespace}"


def insert_toc_field(docx_path: str, output_path: str = None) -> None:
    """Insert a TOC field right after the '目 录' heading in document.xml.

    Finds the paragraph containing '目' and '录', then inserts a TOC
    field paragraph after it.

    Args:
        docx_path: path to .docx file
        output_path: if None, overwrites input
    """
    if output_path is None:
        output_path = docx_path

    tmpdir = tempfile.mkdtemp()

    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            zf.extractall(tmpdir)

        doc_xml_path = os.path.join(tmpdir, "word", "document.xml")
        tree = etree.parse(doc_xml_path)
        root = tree.getroot()
        body = root.find(f"{{{W}}}body")

        # Find '目 录' paragraph
        toc_title_p = None
        for p in body.findall(f"{{{W}}}p"):
            text = "".join(
                (t.text or "")
                for t in p.iter(f"{{{W}}}t")
            )
            if "目" in text and "录" in text:
                toc_title_p = p
                break

        if toc_title_p is not None:
            toc_p = _make_toc_field_paragraph()
            idx = list(body).index(toc_title_p)
            body.insert(idx + 1, toc_p)

        tree.write(doc_xml_path, xml_declaration=True, encoding="UTF-8", standalone=True)

        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf_out:
            for dirpath, _dirnames, filenames in os.walk(tmpdir):
                for f in filenames:
                    file_path = os.path.join(dirpath, f)
                    arcname = os.path.relpath(file_path, tmpdir)
                    zf_out.write(file_path, arcname)

    finally:
        shutil.rmtree(tmpdir)


def _make_toc_field_paragraph() -> etree.Element:
    """Create a <w:p> containing a Word TOC field.

    Field instruction: TOC \\o "1-3" \\h \\z \\u
    - \\o "1-3": include heading levels 1-3
    - \\h: hyperlinks
    - \\z: hide tab leader and page numbers in web layout
    - \\u: use applied paragraph outline level
    """
    p = etree.Element(f"{{{W}}}p")

    r1 = etree.SubElement(p, f"{{{W}}}r")
    fld1 = etree.SubElement(r1, f"{{{W}}}fldChar")
    fld1.set(f"{{{W}}}fldCharType", "begin")

    r2 = etree.SubElement(p, f"{{{W}}}r")
    instr = etree.SubElement(r2, f"{{{W}}}instrText")
    instr.set(f"{XML_NS}space", "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '

    r3 = etree.SubElement(p, f"{{{W}}}r")
    fld2 = etree.SubElement(r3, f"{{{W}}}fldChar")
    fld2.set(f"{{{W}}}fldCharType", "separate")

    r4 = etree.SubElement(p, f"{{{W}}}r")
    t = etree.SubElement(r4, f"{{{W}}}t")
    t.set(f"{XML_NS}space", "preserve")
    t.text = "[打开文档后按 Ctrl+A 再按 F9 更新目录]"

    r5 = etree.SubElement(p, f"{{{W}}}r")
    fld3 = etree.SubElement(r5, f"{{{W}}}fldChar")
    fld3.set(f"{{{W}}}fldCharType", "end")

    return p


# NOTE: auto_update_toc_win32() removed — Windows COM not available on Linux servers.
# Users should manually Ctrl+A → F9 in Word after downloading.
