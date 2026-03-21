"""Generate a comprehensive Word (.docx) documentation report for an Excel model."""

from __future__ import annotations

import io
from collections import Counter
from datetime import date

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import networkx as nx

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

from parser import ExcelParser
from cell_utils import generate_cell_description

# ---------------------------------------------------------------------------
# Color palette (matches the Streamlit UI)
# ---------------------------------------------------------------------------
_COLORS = {
    "INPUTS": {"fill": (232, 245, 233), "border": (67, 160, 71), "text": (46, 125, 50)},
    "CALCULATIONS": {"fill": (227, 242, 253), "border": (74, 108, 247), "text": (21, 101, 192)},
    "OUTPUTS": {"fill": (255, 243, 224), "border": (251, 140, 0), "text": (230, 81, 0)},
}

_ACCENT = RGBColor(0x4A, 0x6C, 0xF7)
_DARK = RGBColor(0x1A, 0x1A, 0x2E)
_GRAY = RGBColor(0x55, 0x55, 0x55)
_LIGHT_GRAY = RGBColor(0x88, 0x88, 0x88)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _set_cell_shading(cell, hex_color: str) -> None:
    """Apply background shading to a table cell."""
    shading = cell._element.get_or_add_tcPr()
    shading_elem = shading.makeelement(qn("w:shd"), {
        qn("w:fill"): hex_color,
        qn("w:val"): "clear",
    })
    shading.append(shading_elem)


def _add_styled_paragraph(doc: Document, text: str, style: str = "Normal",
                          bold: bool = False, color: RGBColor | None = None,
                          size: int | None = None,
                          alignment: int | None = None,
                          space_after: int | None = None) -> None:
    """Add a paragraph with optional formatting."""
    p = doc.add_paragraph(style=style)
    run = p.add_run(text)
    if bold:
        run.bold = True
    if color:
        run.font.color.rgb = color
    if size:
        run.font.size = Pt(size)
    if alignment is not None:
        p.alignment = alignment
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)


def _get_badge_label(sheets: list[str], input_set: set[str], output_set: set[str]) -> str:
    if all(s in input_set for s in sheets):
        return "INPUTS"
    if all(s in output_set for s in sheets):
        return "OUTPUTS"
    return "CALCULATIONS"


# ---------------------------------------------------------------------------
# Flow diagram (matplotlib -> PNG bytes)
# ---------------------------------------------------------------------------

def _get_graphviz_positions(ordered_groups: list[str]) -> dict[str, tuple[float, float]] | None:
    """Get node positions from Graphviz dot layout. Returns None if Graphviz unavailable."""
    if not ordered_groups:
        return None
    try:
        G = nx.DiGraph()
        for i, g in enumerate(ordered_groups):
            G.add_node(g)
            if i < len(ordered_groups) - 1:
                G.add_edge(ordered_groups[i], ordered_groups[i + 1])
        pos = nx.drawing.nx_pydot.graphviz_layout(G, prog="dot")
        return pos
    except Exception:
        return None


def generate_flow_diagram_image(
    ordered_groups: list[str],
    group_lookup: dict[str, list[str]],
    input_set: set[str],
    output_set: set[str],
) -> bytes:
    """Render the grouped model flow as a vertical diagram and return PNG bytes.
    Uses Graphviz layout when available, otherwise manual hierarchical layout.
    """
    n = len(ordered_groups) if ordered_groups else 1
    fig_height = max(3, n * 1.6)
    fig, ax = plt.subplots(figsize=(6.5, fig_height))
    ax.axis("off")

    gv_pos = _get_graphviz_positions(ordered_groups)
    if gv_pos and len(gv_pos) == len(ordered_groups):
        x_vals = [gv_pos[g][0] for g in ordered_groups]
        y_vals = [gv_pos[g][1] for g in ordered_groups]
        x_min, x_max = min(x_vals), max(x_vals)
        y_min, y_max = min(y_vals), max(y_vals)
        x_range = x_max - x_min or 1
        y_range = y_max - y_min or 1
        scale_x = 8 / x_range
        scale_y = (fig_height - 1) / y_range
        scale = min(scale_x, scale_y)
        ox, oy = (10 - (x_min + x_max) * scale / 2) / 2, 0.5
    else:
        gv_pos = None

    box_w, box_h = 7, 1.1
    x_center = 5
    x_left = x_center - box_w / 2

    for i, group_name in enumerate(ordered_groups):
        sheets = group_lookup.get(group_name, [])
        badge = _get_badge_label(sheets, input_set, output_set)
        colors = _COLORS.get(badge, _COLORS["CALCULATIONS"])
        fill = tuple(c / 255 for c in colors["fill"])
        border = tuple(c / 255 for c in colors["border"])

        if gv_pos:
            gx, gy = gv_pos[group_name]
            y = oy + (gy - y_min) * scale
            x_center_i = ox + (gx - x_min) * scale
            x_left_i = x_center_i - box_w / 2
        else:
            y = (n - 1 - i) * 1.6 + 0.4
            x_left_i = x_left
            x_center_i = x_center

        rect = mpatches.FancyBboxPatch(
            (x_left_i, y), box_w, box_h,
            boxstyle="round,pad=0.15",
            facecolor=fill, edgecolor=border, linewidth=2,
        )
        ax.add_patch(rect)

        rect_center_x = x_left_i + box_w / 2
        ax.text(rect_center_x, y + 0.68, group_name,
                ha="center", va="center", fontsize=11, fontweight="bold",
                color=tuple(c / 255 for c in colors["text"]))

        sheet_label = ", ".join(sheets) if len(sheets) <= 4 else ", ".join(sheets[:4]) + f" +{len(sheets)-4}"
        ax.text(rect_center_x, y + 0.32, sheet_label,
                ha="center", va="center", fontsize=8, color=(0.4, 0.4, 0.4))

        if i < n - 1:
            next_group = ordered_groups[i + 1]
            if gv_pos:
                ny = oy + (gv_pos[next_group][1] - y_min) * scale
                arrow_y_end = ny + box_h
            else:
                arrow_y_end = y - 0.5
            ax.annotate("", xy=(rect_center_x, arrow_y_end),
                        xytext=(rect_center_x, y),
                        arrowprops=dict(arrowstyle="->", color=(0.29, 0.42, 0.97), lw=2))

    if not gv_pos:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, n * 1.6 + 0.5)
    else:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, fig_height)

    plt.tight_layout(pad=0.3)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=180, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ---------------------------------------------------------------------------
# Word document builder
# ---------------------------------------------------------------------------

def _set_document_margins(doc: Document) -> None:
    """Set professional margins for A4/Letter."""
    margin = Inches(0.75)
    for section in doc.sections:
        section.top_margin = margin
        section.bottom_margin = margin
        section.left_margin = margin
        section.right_margin = margin


def build_one_page_summary(
    model_summary: str,
    filename: str,
    assumptions: list[str] | None = None,
    risks: list[str] | None = None,
    review_areas: list[str] | None = None,
) -> io.BytesIO:
    """Build a one-page summary document for meetings."""
    doc = Document()
    _set_document_margins(doc)
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    style.paragraph_format.space_after = Pt(6)

    doc.add_paragraph("")
    _add_styled_paragraph(doc, "Model Summary", bold=True, size=14, color=_DARK, space_after=4)
    _add_styled_paragraph(doc, filename, bold=False, size=11, color=_ACCENT, space_after=8)
    doc.add_paragraph(model_summary, style="Normal")
    doc.add_paragraph("")

    if assumptions:
        _add_styled_paragraph(doc, "Key Assumptions", bold=True, size=12, color=_DARK, space_after=4)
        for a in assumptions[:5]:
            doc.add_paragraph(f"• {a}", style="List Bullet")
        doc.add_paragraph("")

    if risks:
        _add_styled_paragraph(doc, "Top Risks to Review", bold=True, size=12, color=_DARK, space_after=4)
        for r in risks[:5]:
            doc.add_paragraph(f"• {r}", style="List Bullet")
        doc.add_paragraph("")

    if review_areas:
        _add_styled_paragraph(doc, "Recommended Next Steps", bold=True, size=12, color=_DARK, space_after=4)
        for i, ra in enumerate(review_areas[:5], 1):
            doc.add_paragraph(f"{i}. {ra}", style="Normal")
        doc.add_paragraph("")

    _add_styled_paragraph(doc, f"Generated on {date.today().strftime('%B %d, %Y')} by Excel Model Explorer",
                          size=8, color=_LIGHT_GRAY, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def build_documentation(
    parser: ExcelParser,
    model_summary: str,
    sheet_groups: dict | None,
    group_narratives: dict[str, str],
    sheet_summaries: dict[str, str],
    filename: str,
) -> io.BytesIO:
    """Build a complete Word document and return it as a BytesIO stream.

    All data (LLM summaries, groups, narratives) are passed in -- no LLM calls
    are made inside this function.
    """
    doc = Document()
    _set_document_margins(doc)

    # -- Default font and spacing --
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    style.paragraph_format.space_after = Pt(8)

    classification = parser.classify_sheets_by_role()
    input_set = set(classification["input"])
    output_set = set(classification["output"])

    # -----------------------------------------------------------------------
    # 1) Title page
    # -----------------------------------------------------------------------
    doc.add_paragraph("")  # spacing
    _add_styled_paragraph(doc, "Excel Model Documentation", bold=True, size=26,
                          color=_DARK, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
    _add_styled_paragraph(doc, filename, bold=False, size=14,
                          color=_ACCENT, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    _add_styled_paragraph(doc, f"Generated on {date.today().strftime('%B %d, %Y')}",
                          size=10, color=_LIGHT_GRAY,
                          alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=24)

    doc.add_page_break()

    # -----------------------------------------------------------------------
    # 2) Executive Summary
    # -----------------------------------------------------------------------
    doc.add_heading("Executive Summary", level=1)
    doc.add_paragraph(model_summary)
    doc.add_paragraph("")

    # -----------------------------------------------------------------------
    # 3) Model Flow Diagram
    # -----------------------------------------------------------------------
    ordered_groups, group_lookup = _resolve_groups(parser, sheet_groups, classification)

    if ordered_groups:
        doc.add_heading("Model Flow", level=1)
        img_bytes = generate_flow_diagram_image(ordered_groups, group_lookup, input_set, output_set)
        stream = io.BytesIO(img_bytes)
        doc.add_picture(stream, width=Inches(5.5))
        last_paragraph = doc.paragraphs[-1]
        last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("")

    # -----------------------------------------------------------------------
    # 4) Model Documentation (per-group narratives)
    # -----------------------------------------------------------------------
    doc.add_heading("Model Documentation", level=1)

    for group_name in ordered_groups:
        sheets = group_lookup.get(group_name, [])
        badge = _get_badge_label(sheets, input_set, output_set)
        narrative = group_narratives.get(group_name, "")

        p = doc.add_paragraph()
        badge_run = p.add_run(f"  {badge}  ")
        badge_run.bold = True
        badge_run.font.size = Pt(8)
        colors = _COLORS.get(badge, _COLORS["CALCULATIONS"])
        badge_run.font.color.rgb = RGBColor(*colors["text"])

        name_run = p.add_run(f"  {group_name}")
        name_run.bold = True
        name_run.font.size = Pt(13)
        name_run.font.color.rgb = _DARK

        if narrative:
            doc.add_paragraph(narrative)

        sheets_p = doc.add_paragraph()
        sheets_label = sheets_p.add_run("Sheets: ")
        sheets_label.bold = True
        sheets_label.font.size = Pt(9)
        sheets_label.font.color.rgb = _LIGHT_GRAY
        sheets_value = sheets_p.add_run(", ".join(sheets))
        sheets_value.font.size = Pt(9)
        sheets_value.font.color.rgb = _LIGHT_GRAY

        doc.add_paragraph("")

    # -- Footer --
    doc.add_paragraph("")
    _add_styled_paragraph(doc, "Report generated by Excel Model Explorer", size=8,
                          color=_LIGHT_GRAY, alignment=WD_ALIGN_PARAGRAPH.CENTER)

    # -- Serialize --
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _resolve_groups(parser, sheet_groups, classification):
    """Determine ordered_groups and group_lookup from sheet_groups or fallback."""
    if sheet_groups and "groups" in sheet_groups and "flow" in sheet_groups:
        group_lookup = {g["name"]: g["sheets"] for g in sheet_groups["groups"]}
        ordered_groups: list[str] = []
        for src, tgt in sheet_groups["flow"]:
            if src not in ordered_groups:
                ordered_groups.append(src)
            if tgt not in ordered_groups:
                ordered_groups.append(tgt)
        for g in sheet_groups["groups"]:
            if g["name"] not in ordered_groups:
                ordered_groups.append(g["name"])
        return ordered_groups, group_lookup

    ordered_groups = []
    group_lookup = {}
    for role, label in [("input", "Inputs & Assumptions"), ("calculation", "Calculations"), ("output", "Outputs & Results")]:
        sheets = classification[role]
        if sheets:
            ordered_groups.append(label)
            group_lookup[label] = sheets
    return ordered_groups, group_lookup


def _add_cell_table(doc: Document, parser: ExcelParser, sheet_name: str, cells: list) -> None:
    """Add the cell logic table for a single sheet."""
    columns = ["Cell", "Row Label", "Type", "Readable Formula", "Plain English"]
    max_rows = 150

    rows_data = []
    for c in cells[:max_rows]:
        formula = c.get("formula", "")
        human = parser.humanize_formula(sheet_name, formula) if formula else ""
        prec = parser.get_cell_precedents(sheet_name, c["address"])
        desc = generate_cell_description(c, prec)

        rows_data.append([
            c["address"],
            c.get("row_label", ""),
            c.get("classification", ""),
            human,
            desc,
        ])

    table = doc.add_table(rows=1 + len(rows_data), cols=len(columns))
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = True

    for ci, col_name in enumerate(columns):
        table.rows[0].cells[ci].text = col_name

    _style_table_header_row(table)

    for ri, row in enumerate(rows_data, start=1):
        for ci, val in enumerate(row):
            cell = table.rows[ri].cells[ci]
            cell.text = val or ""
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(8)

        if ri % 2 == 0:
            for ci in range(len(columns)):
                _set_cell_shading(table.rows[ri].cells[ci], "F2F6FF")

    if len(cells) > max_rows:
        doc.add_paragraph(f"(Showing first {max_rows} of {len(cells)} cells.)")


def _style_table_header_row(table) -> None:
    """Apply blue header styling to the first row of a table."""
    for cell in table.rows[0].cells:
        _set_cell_shading(cell, "4A6CF7")
        for p in cell.paragraphs:
            for run in p.runs:
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                run.font.size = Pt(9)
                run.bold = True
