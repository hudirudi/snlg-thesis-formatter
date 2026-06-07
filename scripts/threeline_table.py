"""Convert table borders to three-line style (三线表).

Layout:
  ───────────────  top line (1.5pt)
  ───────────────  column line below header (0.75pt)
  ───────────────  bottom line (1.5pt)

No left/right/inside borders.
Operates on raw lxml <w:tbl> elements for precision.
"""

from lxml import etree
from config import ThesisConfig

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def convert_to_three_line(table_element: etree.Element,
                          config: ThesisConfig = None) -> None:
    """Modify a <w:tbl> element in-place to three-line style.

    Args:
        table_element: lxml element for <w:tbl>
        config: ThesisConfig instance (uses defaults if None)
    """
    if config is None:
        config = ThesisConfig()

    rows = table_element.findall(f"{{{W}}}tr")
    if not rows:
        return

    top_sz = _pt_to_eighths(config.TABLE_TOP_LINE_PT)
    col_sz = _pt_to_eighths(config.TABLE_COLUMN_LINE_PT)
    bot_sz = _pt_to_eighths(config.TABLE_BOTTOM_LINE_PT)

    # 1. Remove ALL existing borders from every cell
    _strip_all_borders(table_element)

    # 2. Remove table-level border properties
    tblPr = table_element.find(f"{{{W}}}tblPr")
    if tblPr is not None:
        tblBorders = tblPr.find(f"{{{W}}}tblBorders")
        if tblBorders is not None:
            tblPr.remove(tblBorders)

    # 3. Apply three-line borders
    first_row = rows[0]
    last_row = rows[-1]

    # Top line on first row cells
    for cell in first_row.findall(f"{{{W}}}tc"):
        _set_cell_border(cell, "top", top_sz)

    # Column line: bottom of header row (first row)
    for cell in first_row.findall(f"{{{W}}}tc"):
        _set_cell_border(cell, "bottom", col_sz)

    # Bottom line on last row cells
    for cell in last_row.findall(f"{{{W}}}tc"):
        _set_cell_border(cell, "bottom", bot_sz)


def _strip_all_borders(table_element: etree.Element) -> None:
    """Remove all borders from every cell in a table."""
    for row in table_element.findall(f"{{{W}}}tr"):
        for cell in row.findall(f"{{{W}}}tc"):
            tcPr = cell.find(f"{{{W}}}tcPr")
            if tcPr is not None:
                borders = tcPr.find(f"{{{W}}}tcBorders")
                if borders is not None:
                    tcPr.remove(borders)


def _set_cell_border(cell: etree.Element, position: str,
                     sz_eighths: int) -> None:
    """Set a single border on a cell.

    Args:
        cell: lxml Element <w:tc>
        position: "top" or "bottom"
        sz_eighths: size in eighths of a point
    """
    tcPr = cell.find(f"{{{W}}}tcPr")
    if tcPr is None:
        tcPr = etree.SubElement(cell, f"{{{W}}}tcPr")

    borders = tcPr.find(f"{{{W}}}tcBorders")
    if borders is None:
        borders = etree.SubElement(tcPr, f"{{{W}}}tcBorders")

    border = etree.SubElement(borders, f"{{{W}}}{position}")
    border.set(f"{{{W}}}val", "single")
    border.set(f"{{{W}}}sz", str(sz_eighths))
    border.set(f"{{{W}}}color", "000000")
    border.set(f"{{{W}}}space", "0")


def _pt_to_eighths(pt: float) -> int:
    """Convert points to eighths of a point. 1pt = 8 eighths."""
    return int(pt * 8)
