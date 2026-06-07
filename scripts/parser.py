"""Parse .docx file into structured intermediate representation.

Provides the parse() function that reads a .docx and returns a flat list of
typed elements with run-level font information.
"""

from docx import Document as DocxDocument
from docx.oxml.ns import qn


def parse(docx_path: str) -> dict:
    """Read a .docx file and return a structured dict.

    Args:
        docx_path: absolute path to .docx file

    Returns:
        {
            "meta": {"raw_paragraphs": N, "total_paragraphs": N, ...},
            "elements": [{"type": "paragraph"|"table", ...}, ...],
            "images": [{"rel_id": "rId99", ...}, ...]
        }
    """
    doc = DocxDocument(docx_path)
    elements = []
    para_idx = 0

    for para in doc.paragraphs:
        para_idx += 1
        text = para.text or ""
        style_name = para.style.name if para.style else "Normal"

        runs_info = _extract_runs_info(para)

        elements.append({
            "type": "paragraph",
            "index": para_idx,
            "text": text,
            "style": style_name,
            "runs": runs_info,
        })

    # Extract tables
    for ti, table in enumerate(doc.tables):
        rows_data = []
        for row in table.rows:
            cells_data = []
            for cell in row.cells:
                cells_data.append({
                    "text": cell.text or "",
                    "paragraphs": [p.text for p in cell.paragraphs],
                })
            rows_data.append(cells_data)
        elements.append({
            "type": "table",
            "index": len(elements) + 1,
            "table_index": ti,
            "rows": rows_data,
            "row_count": len(rows_data),
            "col_count": len(table.columns),
        })

    # Extract image relationships
    images = []
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            images.append({
                "rel_id": rel.rId,
                "rel_type": rel.reltype,
                "file_ext": rel.target_ref.split(".")[-1]
                if "." in rel.target_ref else "png",
            })

    return {
        "meta": {
            "raw_paragraphs": len(elements),
            "total_paragraphs": para_idx,
            "total_tables": sum(1 for e in elements if e["type"] == "table"),
        },
        "elements": elements,
        "images": images,
    }


def _extract_runs_info(para) -> list:
    """Extract per-run font info from a python-docx paragraph."""
    runs_info = []
    for run in para.runs:
        text = run.text
        if not text:
            continue
        font = run.font
        font_name = font.name
        sz = font.size
        sz_pt = sz / 12700 if sz else None  # EMU → pt
        is_bold = font.bold
        runs_info.append({
            "text": text,
            "font": font_name,
            "size_pt": sz_pt,
            "size_half_pt": int(sz_pt * 2) if sz_pt else None,
            "bold": is_bold,
        })
    # If no runs extracted, create a fallback from paragraph-level style
    if not runs_info and para.text:
        runs_info.append({
            "text": para.text,
            "font": None,
            "size_pt": None,
            "size_half_pt": None,
            "bold": False,
        })
    return runs_info
