"""ThesisConfig — centralized format parameters for 陕西理工大学 thesis standard.

Change this file to adapt to a different university's format requirements.
All formatting rules are data, not code. The processing pipeline is school-agnostic.

Usage:
    from config import ThesisConfig, number_to_chinese, build_heading_number

    config = ThesisConfig()
    size = config.SIZE_MAP["三号"]  # → Pt(16)

    # Custom school:
    class BeijingUnivConfig(ThesisConfig):
        TITLE_FONT = "宋体"
        HEADER_ODD_TEXT = "北京大学本科毕业论文"
    python format_thesis.py thesis.docx --config config_beijing_univ.py
"""

from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH


class ThesisConfig:
    """All formatting rules in one place. Processing code reads from here, never hardcodes."""

    # ===== School Identity =====
    SCHOOL_NAME = "陕西理工大学"
    SCHOOL_NAME_EN = "Shaanxi University of Technology"
    UNIT_CODE = "10720"
    ADDRESS = "陕西 汉中 723001"

    # ===== Paper & Margins =====
    PAGE_WIDTH = Cm(21.0)
    PAGE_HEIGHT = Cm(29.7)
    MARGIN_TOP = Cm(2.5)
    MARGIN_BOTTOM = Cm(2.5)
    MARGIN_LEFT = Cm(2.0)
    MARGIN_RIGHT = Cm(2.0)
    GUTTER = Cm(1.0)

    # ===== Font Size Map (chinese name → Pt) =====
    SIZE_MAP = {
        "小二": Pt(18),
        "三号": Pt(16),
        "四号": Pt(14),
        "小四": Pt(12),
        "五号": Pt(10.5),
        "小五": Pt(9),
    }

    # ===== Line Spacing =====
    LINE_SPACING = 1.5

    # ===== Chinese Title Page =====
    ZH_TITLE_FONT = "黑体"
    ZH_TITLE_SIZE_KEY = "小二"
    ZH_TITLE_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    ZH_TITLE_BLANK_LINES = 2

    ZH_AUTHOR_FONT = "宋体"
    ZH_AUTHOR_SIZE_KEY = "小四"
    ZH_AUTHOR_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    ZH_AUTHOR_BLANK_LINES = 1

    ZH_AFFILIATION_FONT = "宋体"
    ZH_AFFILIATION_SIZE_KEY = "小四"
    ZH_AFFILIATION_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    ZH_AFFILIATION_TEMPLATE = "（{school}{college}{major}{class_name}，{address}）"

    ZH_TUTOR_FONT = "宋体"
    ZH_TUTOR_SIZE_KEY = "小四"
    ZH_TUTOR_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    ZH_TUTOR_TEMPLATE = "指导教师：{name}"

    ZH_ABSTRACT_LABEL = "[摘要]"
    ZH_KEYWORDS_LABEL = "[关键词]"
    ZH_ABSTRACT_FONT = "宋体"
    ZH_ABSTRACT_SIZE_KEY = "小四"
    ZH_LABEL_BOLD = True
    ZH_LABEL_INDENT_CHARS = 2
    ZH_KEYWORD_SEPARATOR = "；"

    # ===== English Title Page =====
    EN_TITLE_FONT = "Times New Roman"
    EN_TITLE_SIZE_KEY = "小二"
    EN_TITLE_BOLD = True
    EN_TITLE_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    EN_TITLE_BLANK_LINES = 2

    EN_AUTHOR_FONT = "Times New Roman"
    EN_AUTHOR_SIZE_KEY = "小四"
    EN_AUTHOR_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    EN_AUTHOR_BLANK_LINES = 1

    EN_AFFILIATION_FONT = "Times New Roman"
    EN_AFFILIATION_SIZE_KEY = "小四"
    EN_AFFILIATION_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    EN_AFFILIATION_TEMPLATE = (
        "(Grade {grade}, Class {class_name}, Major of {major}, "
        "School of {college}, Shaanxi University of Technology, "
        "Hanzhong 723001, Shaanxi)"
    )

    EN_TUTOR_FONT = "Times New Roman"
    EN_TUTOR_SIZE_KEY = "小四"
    EN_TUTOR_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    EN_TUTOR_TEMPLATE = "Tutor: {name}"

    EN_ABSTRACT_LABEL = "Abstract:"
    EN_KEYWORDS_LABEL = "Key words:"
    EN_ABSTRACT_FONT = "Times New Roman"
    EN_ABSTRACT_SIZE_KEY = "小四"
    EN_LABEL_BOLD = True
    EN_LABEL_INDENT_CHARS = 2
    EN_KEYWORD_SEPARATOR = ";"

    # ===== Heading Hierarchy =====
    HEADING_STYLES = {
        "stem": {
            1: {
                "number_template": "{n}",
                "font": "黑体",
                "size_key": "三号",
                "align": WD_ALIGN_PARAGRAPH.CENTER,
            },
            2: {
                "number_template": "{n}.{m}",
                "font": "黑体",
                "size_key": "四号",
                "align": WD_ALIGN_PARAGRAPH.LEFT,
            },
            3: {
                "number_template": "{n}.{m}.{k}",
                "font": "黑体",
                "size_key": "小四",
                "align": WD_ALIGN_PARAGRAPH.LEFT,
            },
        },
        "liberal": {
            1: {
                "number_template": "一、",
                "font": "黑体",
                "size_key": "三号",
                "align": WD_ALIGN_PARAGRAPH.CENTER,
            },
            2: {
                "number_template": "（一）",
                "font": "黑体",
                "size_key": "四号",
                "align": WD_ALIGN_PARAGRAPH.LEFT,
            },
            3: {
                "number_template": "{n}",
                "font": "黑体",
                "size_key": "小四",
                "align": WD_ALIGN_PARAGRAPH.LEFT,
            },
            4: {
                "number_template": "（{n}）",
                "font": "黑体",
                "size_key": "小四",
                "align": WD_ALIGN_PARAGRAPH.LEFT,
            },
        },
    }

    # ===== Introduction (special — LEFT aligned, NOT centered) =====
    INTRODUCTION_FONT = "黑体"
    INTRODUCTION_SIZE_KEY = "三号"
    INTRODUCTION_ALIGN = WD_ALIGN_PARAGRAPH.LEFT

    # ===== Body Text =====
    BODY_FONT_CN = "宋体"
    BODY_FONT_EN = "Times New Roman"
    BODY_SIZE_KEY = "小四"
    BODY_PARAGRAPH_BEFORE = Pt(0)
    BODY_PARAGRAPH_AFTER = Pt(0)

    # ===== TOC (Table of Contents) =====
    TOC_TITLE_TEXT = "目 录"
    TOC_TITLE_FONT = "黑体"
    TOC_TITLE_SIZE_KEY = "小二"
    TOC_TITLE_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    TOC_BLANK_LINES_ABOVE = 1
    TOC_BLANK_LINES_BELOW = 1
    TOC_L1_FONT = "黑体"
    TOC_L1_SIZE_KEY = "小四"
    TOC_L23_FONT = "宋体"
    TOC_L23_SIZE_KEY = "小四"

    # ===== References =====
    REF_TITLE = "参考文献"
    REF_TITLE_FONT = "黑体"
    REF_TITLE_SIZE_KEY = "三号"
    REF_TITLE_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    REF_TITLE_BLANK_ABOVE = 1
    REF_ENTRY_FONT = "宋体"
    REF_ENTRY_SIZE_KEY = "小四"
    REF_END_MARKER = "．"
    REF_HANGING_INDENT = Cm(0.7)

    # ===== Citation Style =====
    CITATION_SUPERSCRIPT_SIZE_KEY = "五号"
    CITATION_INLINE_SIZE_KEY = "五号"
    CITATION_INLINE_TRIGGERS = [
        "根据", "由", "参见", "见", "依据", "参照", "文献", "参考"
    ]

    # ===== Figures & Tables =====
    FIGURE_PREFIX = "图"
    FIGURE_CAPTION_FONT = "宋体"
    FIGURE_CAPTION_SIZE_KEY = "五号"
    FIGURE_CAPTION_BOLD = True
    FIGURE_CAPTION_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    FIGURE_CAPTION_SEPARATOR = " "

    TABLE_PREFIX = "表"
    TABLE_CAPTION_FONT = "宋体"
    TABLE_CAPTION_SIZE_KEY = "五号"
    TABLE_CAPTION_BOLD = True
    TABLE_CAPTION_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    TABLE_CAPTION_SEPARATOR = " "
    TABLE_BODY_FONT = "宋体"
    TABLE_BODY_SIZE_KEY = "五号"
    TABLE_NOTE_FONT = "宋体"
    TABLE_NOTE_BOLD = True
    TABLE_NOTE_SIZE_KEY = "五号"

    # ===== Three-Line Table Borders =====
    TABLE_TOP_LINE_PT = 1.5
    TABLE_COLUMN_LINE_PT = 0.75
    TABLE_BOTTOM_LINE_PT = 1.5

    # ===== Equations =====
    EQUATION_NUMBER_FONT = "宋体"
    EQUATION_NUMBER_SIZE_KEY = "小四"

    # ===== Headers & Footers =====
    HEADER_FONT = "宋体"
    HEADER_SIZE_KEY = "小五"
    HEADER_ODD_TEXT = "陕西理工大学本科毕业论文（设计）"
    HEADER_EVEN_TEXT = "{title}"
    HEADER_UNDERLINE = True
    HEADER_MARGIN_MM = 15

    PAGE_NUMBER_FONT = "宋体"
    PAGE_NUMBER_SIZE_KEY = "小五"
    PAGE_NUMBER_ROMAN_START = 1
    PAGE_NUMBER_ARABIC_START = 1

    # ===== Notes (注释) =====
    NOTE_FOOTNOTE_FONT = "宋体"
    NOTE_FOOTNOTE_SIZE_KEY = "小五"
    NOTE_ENDNOTE_FONT = "宋体"
    NOTE_ENDNOTE_SIZE_KEY = "小四"

    # ===== Acknowledgement =====
    ACK_TITLE = "致谢"
    ACK_TITLE_FONT = "黑体"
    ACK_TITLE_SIZE_KEY = "三号"
    ACK_TITLE_ALIGN = WD_ALIGN_PARAGRAPH.CENTER
    ACK_TITLE_BLANK_ABOVE = 1

    # ===== Appendix =====
    APPENDIX_TITLE_FONT = "黑体"
    APPENDIX_TITLE_SIZE_KEY = "三号"
    APPENDIX_TITLE_ALIGN = WD_ALIGN_PARAGRAPH.CENTER


# ===== Helper Functions =====

def number_to_chinese(n: int) -> str:
    """Convert 1-99 to Chinese numeral.

    Args:
        n: integer 1-99

    Returns:
        Chinese numeral string: 一, 二, ..., 十一, 二十, 二十一, ...

    >>> number_to_chinese(3)
    '三'
    >>> number_to_chinese(15)
    '十五'
    >>> number_to_chinese(20)
    '二十'
    """
    digits = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九"]
    if n <= 0:
        return ""
    if n <= 9:
        return digits[n]
    if n <= 19:
        return "十" + (digits[n % 10] if n % 10 != 0 else "")
    tens = digits[n // 10] + "十"
    ones = digits[n % 10] if n % 10 != 0 else ""
    return tens + ones


def build_heading_number(style: str, level: int, counters: list) -> str:
    """Build formatted heading number string from counter values.

    STEM style (理工科):
        level 1, counters=[1]     → "1"
        level 2, counters=[1,2]   → "1.2"
        level 3, counters=[1,2,3] → "1.2.3"

    Liberal Arts style (文科):
        level 1, counters=[3] → "三、"
        level 2, counters=[1] → "（一）"
        level 3, counters=[1] → "1"
        level 4, counters=[1] → "（1）"

    Args:
        style: "stem" or "liberal"
        level: heading level 1-4
        counters: list of counter values (1-indexed) at each level

    Returns:
        Formatted heading number string
    """
    if style not in ThesisConfig.HEADING_STYLES:
        raise ValueError(f"Unknown style '{style}'. Use 'stem' or 'liberal'.")
    if level not in ThesisConfig.HEADING_STYLES[style]:
        raise ValueError(
            f"Level {level} not defined for style '{style}'. "
            f"Available: {list(ThesisConfig.HEADING_STYLES[style].keys())}"
        )

    if style == "liberal":
        if level == 1:
            return number_to_chinese(counters[0]) + "、"
        elif level == 2:
            return "（" + number_to_chinese(counters[0]) + "）"
        elif level == 3:
            return str(counters[0])
        elif level == 4:
            return "（" + str(counters[0]) + "）"

    # STEM: substitute placeholders {n}, {m}, {k}, {j}
    template = ThesisConfig.HEADING_STYLES[style][level]["number_template"]
    result = template
    placeholders = {0: "n", 1: "m", 2: "k", 3: "j"}
    for i, c in enumerate(counters):
        if i < len(placeholders):
            result = result.replace("{" + placeholders[i] + "}", str(c))
    return result
