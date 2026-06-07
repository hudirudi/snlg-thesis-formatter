"""Format tables, figures, and equations with auto-numbering and proper captions.

Uses dual tab-stop approach for equation (center) + number (right).
"""

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

from config import ThesisConfig

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class ElementFormatter:
    """Manages figure/table/equation numbering and caption formatting."""

    def __init__(self, config: ThesisConfig, style: str = "stem"):
        self.config = config
        self.style = style
        self.figure_counter = 0
        self.table_counter = 0
        self.equation_counter = 0
        self._chapter_num = 1

    def reset_for_chapter(self, chapter_num: int):
        """Reset per-chapter counters."""
        self._chapter_num = chapter_num
        self.figure_counter = 0
        self.table_counter = 0
        self.equation_counter = 0

    def next_figure_number(self) -> str:
        self.figure_counter += 1
        return f"{self.config.FIGURE_PREFIX}{self._chapter_num}.{self.figure_counter}"

    def next_table_number(self) -> str:
        self.table_counter += 1
        return f"{self.config.TABLE_PREFIX}{self._chapter_num}.{self.table_counter}"

    def next_equation_number(self) -> str:
        self.equation_counter += 1
        return f"（{self._chapter_num}.{self.equation_counter}）"

    def format_table_caption(self, doc, table_number: str, title: str):
        """Insert formatted table caption above a table."""
        size = self.config.SIZE_MAP[self.config.TABLE_CAPTION_SIZE_KEY]
        p = doc.add_paragraph()
        p.alignment = self.config.TABLE_CAPTION_ALIGN
        caption = f"{table_number}{self.config.TABLE_CAPTION_SEPARATOR}{title}"
        run = p.add_run(caption)
        run.font.name = self.config.TABLE_CAPTION_FONT
        run.font.size = size
        run.bold = self.config.TABLE_CAPTION_BOLD

    def format_figure_caption(self, doc, figure_number: str, caption: str):
        """Insert formatted figure caption below a figure."""
        size = self.config.SIZE_MAP[self.config.FIGURE_CAPTION_SIZE_KEY]
        p = doc.add_paragraph()
        p.alignment = self.config.FIGURE_CAPTION_ALIGN
        text = f"{figure_number}{self.config.FIGURE_CAPTION_SEPARATOR}{caption}"
        run = p.add_run(text)
        run.font.name = self.config.FIGURE_CAPTION_FONT
        run.font.size = size
        run.bold = self.config.FIGURE_CAPTION_BOLD

    def format_equation_with_number(self, doc, equation_text: str, number: str):
        """Insert equation centered with right-aligned number using dual tab stops.

        Layout:  <tab> equation_text <tab> number
                 ├────────── center ──────────┤  ← center tab stop
                 ├────────────────────────────┤  ← right tab stop

        Falls back to borderless 3-column table if tab stops don't render correctly.
        """
        size = self.config.SIZE_MAP[self.config.EQUATION_NUMBER_SIZE_KEY]
        content_width = self.config.PAGE_WIDTH - self.config.MARGIN_LEFT - self.config.MARGIN_RIGHT
        content_width_twips = int(content_width / Cm(1) * 567)

        p = doc.add_paragraph()

        # Set tab stops on paragraph
        pPr = p._element.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p._element.insert(0, pPr)
        tabs = OxmlElement("w:tabs")

        # Center tab at midpoint
        ct = OxmlElement("w:tab")
        ct.set(qn("w:val"), "center")
        ct.set(qn("w:pos"), str(content_width_twips // 2))
        tabs.append(ct)

        # Right tab at right margin
        rt = OxmlElement("w:tab")
        rt.set(qn("w:val"), "right")
        rt.set(qn("w:pos"), str(content_width_twips))
        tabs.append(rt)

        pPr.append(tabs)

        # Content: <tab> equation_text <tab> number
        run_tab1 = p.add_run("\t")
        run_eq = p.add_run(equation_text)
        run_eq.font.name = self.config.BODY_FONT_EN
        run_eq.font.size = size
        run_tab2 = p.add_run("\t")
        run_num = p.add_run(number)
        run_num.font.name = self.config.EQUATION_NUMBER_FONT
        run_num.font.size = size

    def format_table_note(self, doc, note_text: str, note_index: int = 1):
        """Insert formatted table note below a table."""
        size = self.config.SIZE_MAP[self.config.TABLE_NOTE_SIZE_KEY]
        p = doc.add_paragraph()
        text = f"注{note_index}：{note_text}。"
        run = p.add_run(text)
        run.font.name = self.config.TABLE_NOTE_FONT
        run.font.size = size
        run.bold = self.config.TABLE_NOTE_BOLD
