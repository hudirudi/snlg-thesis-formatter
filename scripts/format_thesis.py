"""SNLG Thesis Formatter — Backend API entry point.

Provides run_format_pipeline() — callable from app.py or anywhere.
No argparse/CLI. No Windows dependencies.
"""

import sys
import os

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from config import ThesisConfig
from parser import parse
from structure_detect import detect_structure
from detect_style import detect_style, validate_style_consistency
from crossref import find_citations, build_bib_map
from formatter import create_formatted_doc
from page_layout import apply_page_layout
from toc_generator import insert_toc_field


def run_format_pipeline(
    input_path: str,
    output_path: str,
    style: str = "auto",
    cover_title: str = None,
    cover_author: str = None,
) -> dict:
    """Run the full thesis formatting pipeline.

    Args:
        input_path: absolute path to input .docx file
        output_path: absolute path for output .docx file
        style: "auto", "stem", or "liberal"
        cover_title: override paper title (None = use detected)
        cover_author: override author name (None = use detected)

    Returns:
        {
            "success": True|False,
            "output_path": str,
            "stats": {
                "paragraphs": int, "tables": int, "sections": int,
                "chapters": int, "references": int, "citations": int,
                "style": "stem"|"liberal",
                "status": {...}
            },
            "warnings": [str, ...],
            "error": str|None
        }
    """
    warnings = []
    stats = {}
    tmp_path = output_path.replace(".docx", "_tmp.docx")

    try:
        config = ThesisConfig()

        # ===== Phase 1: Parse =====
        raw = parse(input_path)
        elements = raw["elements"]
        stats["paragraphs"] = raw["meta"]["total_paragraphs"]
        stats["tables"] = raw["meta"]["total_tables"]

        # ===== Phase 2: Structure Detection =====
        structured = detect_structure(elements)
        structured["meta"] = raw["meta"]
        structured["images"] = raw.get("images", [])
        structured["elements"] = elements

        status = structured["status"]
        stats["sections"] = len(structured["sections"])
        stats["status"] = status

        if not status.get("abstract_zh"):
            warnings.append("未检测到中文摘要 ([摘要]/[关键词])")
        if not status.get("references"):
            warnings.append("未检测到参考文献 — 交叉引用功能已跳过")

        # ===== Phase 3: Style Detection =====
        if style == "auto":
            detected = detect_style(structured.get("body_chapters", []))
            structured["meta"]["detected_style"] = detected
            check = validate_style_consistency(
                structured.get("body_chapters", []), detected
            )
            warnings.extend(check.get("warnings", []))
        else:
            structured["meta"]["detected_style"] = style
            detected = style

        stats["style"] = detected
        stats["chapters"] = len(structured.get("body_chapters", []))

        # ===== Phase 4: Crossref =====
        ref_items = structured.get("reference_items", [])
        stats["references"] = len(ref_items)
        stats["citations"] = 0
        if ref_items:
            bib_map = build_bib_map(ref_items)
            structured.setdefault("registry", {})
            structured["registry"]["bib_map"] = bib_map

            citation_count = 0
            for el in elements:
                if el["type"] == "paragraph":
                    citation_count += len(find_citations(el.get("text", "")))
            stats["citations"] = citation_count

        # ===== Phase 5: Cover overrides =====
        if cover_title or cover_author:
            cf = structured.setdefault("cover_fields", {})
            if cover_title:
                cf["title"] = cover_title
            if cover_author:
                cf["author"] = cover_author

        # ===== Phase 6: Format =====
        doc = create_formatted_doc(structured, config, input_path)
        doc.save(tmp_path)

        # ===== Phase 7: Page Layout =====
        paper_title = cover_title or _extract_title(structured)
        apply_page_layout(tmp_path, output_path, config, paper_title=paper_title)

        # ===== Phase 8: TOC =====
        insert_toc_field(output_path)

        return {
            "success": True,
            "output_path": output_path,
            "stats": stats,
            "warnings": warnings,
            "error": None,
        }

    except Exception as e:
        # If tmp_path was created, try to copy it as partial output
        if os.path.exists(tmp_path):
            import shutil
            shutil.copy(tmp_path, output_path)
        return {
            "success": False,
            "output_path": output_path if os.path.exists(output_path) else None,
            "stats": stats,
            "warnings": warnings,
            "error": str(e),
        }

    finally:
        # Clean up temp
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


def _extract_title(structured: dict) -> str:
    cover = structured.get("cover_fields", {})
    return cover.get("title", "")
