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
from docx.oxml.shared import OxmlElement

from parser import ExcelParser
from cell_utils import generate_cell_description

# ---------------------------------------------------------------------------
# Color palette (light theme for Word export)
# ---------------------------------------------------------------------------
_COLORS = {
    "INPUTS": {"fill": (232, 245, 233), "border": (67, 160, 71), "text": (46, 125, 50)},
    "CALCULATIONS": {"fill": (227, 242, 253), "border": (74, 108, 247), "text": (21, 101, 192)},
    "OUTPUTS": {"fill": (255, 243, 224), "border": (251, 140, 0), "text": (230, 81, 0)},
}

# Dark theme for Streamlit (matches .streamlit/config.toml)
_COLORS_DARK = {
    "INPUTS": {"fill": (0.12, 0.30, 0.18), "border": (0.14, 0.53, 0.21), "text": (0.25, 0.98, 0.31)},
    "CALCULATIONS": {"fill": (0.08, 0.22, 0.42), "border": (0.12, 0.44, 0.92), "text": (0.35, 0.65, 1.0)},
    "OUTPUTS": {"fill": (0.38, 0.32, 0.12), "border": (0.62, 0.42, 0.01), "text": (0.83, 0.65, 0.17)},
}
_DARK_BG = (0.05, 0.08, 0.125)  # #0d1520
_DARK_ARROW = (0.35, 0.65, 1.0)  # #58a6ff

_ACCENT = RGBColor(0x4A, 0x6C, 0xF7)
_DARK = RGBColor(0x1A, 0x1A, 0x2E)
_GRAY = RGBColor(0x55, 0x55, 0x55)
_LIGHT_GRAY = RGBColor(0x88, 0x88, 0x88)

# Professional document colors (hex for shading)
_COLOR_PRIMARY = "1e3a5f"      # Navy blue
_COLOR_ACCENT = "4A6CF7"       # Blue accent
_COLOR_INPUT = "e8f5e9"        # Light green
_COLOR_OUTPUT = "fff3e0"       # Light amber
_COLOR_CALC = "e3f2fd"         # Light blue
_COLOR_CALLOUT = "f5f7fa"     # Off-white section bg
_COLOR_HEADER_BG = "1e3a5f"    # Navy for headers
_COLOR_BORDER = "c5d9ed"       # Soft blue border


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _set_paragraph_shading(paragraph, hex_fill: str) -> None:
    """Apply background shading to a paragraph."""
    p_pr = paragraph._element.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_fill)
    p_pr.append(shd)


def _add_heading_styled(doc: Document, text: str, level: int = 1) -> None:
    """Add a styled heading with accent color and spacing."""
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x1e, 0x3a, 0x5f)
        run.font.size = Pt(18 if level == 1 else 14)
        run.bold = True
    h.paragraph_format.space_before = Pt(16 if level == 1 else 12)
    h.paragraph_format.space_after = Pt(8)


def _add_callout_paragraph(doc: Document, text: str, hex_fill: str = _COLOR_CALLOUT) -> None:
    """Add a paragraph with subtle background for callouts."""
    p = doc.add_paragraph(text)
    p.paragraph_format.left_indent = Pt(12)
    p.paragraph_format.right_indent = Pt(12)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    _set_paragraph_shading(p, hex_fill)
    for run in p.runs:
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)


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
    *,
    dark_theme: bool = False,
) -> bytes:
    """Render the grouped model flow as a vertical diagram and return PNG bytes.
    Uses Graphviz layout when available, otherwise manual hierarchical layout.
    dark_theme: if True, use dark background and accent colors for Streamlit.
    """
    n = len(ordered_groups) if ordered_groups else 1
    fig_height = max(3.2, n * 1.8)
    fig, ax = plt.subplots(figsize=(8, fig_height))
    ax.axis("off")

    if dark_theme:
        fig.patch.set_facecolor(_DARK_BG)
        ax.set_facecolor(_DARK_BG)
        palette = _COLORS_DARK
        arrow_color = _DARK_ARROW
        sheet_color = (0.55, 0.58, 0.62)  # #8b949e
    else:
        palette = _COLORS
        arrow_color = (0.29, 0.42, 0.97)
        sheet_color = (0.4, 0.4, 0.4)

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

    box_w, box_h = 7.2, 1.25
    x_center = 5
    x_left = x_center - box_w / 2

    for i, group_name in enumerate(ordered_groups):
        sheets = group_lookup.get(group_name, [])
        badge = _get_badge_label(sheets, input_set, output_set)
        colors = palette.get(badge, palette["CALCULATIONS"])
        fill = colors["fill"] if dark_theme else tuple(c / 255 for c in colors["fill"])
        border = colors["border"] if dark_theme else tuple(c / 255 for c in colors["border"])
        text_color = colors["text"] if dark_theme else tuple(c / 255 for c in colors["text"])

        if gv_pos:
            gx, gy = gv_pos[group_name]
            y = oy + (gy - y_min) * scale
            x_center_i = ox + (gx - x_min) * scale
            x_left_i = x_center_i - box_w / 2
        else:
            y = (n - 1 - i) * 1.8 + 0.5
            x_left_i = x_left
            x_center_i = x_center

        rect = mpatches.FancyBboxPatch(
            (x_left_i, y), box_w, box_h,
            boxstyle="round,pad=0.12,rounding_size=0.2",
            facecolor=fill, edgecolor=border, linewidth=2.5,
        )
        ax.add_patch(rect)

        rect_center_x = x_left_i + box_w / 2
        ax.text(rect_center_x, y + 0.8, group_name,
                ha="center", va="center", fontsize=12, fontweight="bold",
                color=text_color)

        sheet_label = ", ".join(sheets) if len(sheets) <= 4 else ", ".join(sheets[:4]) + f" +{len(sheets)-4}"
        ax.text(rect_center_x, y + 0.35, sheet_label,
                ha="center", va="center", fontsize=9, color=sheet_color)

        if i < n - 1:
            next_group = ordered_groups[i + 1]
            if gv_pos:
                ny = oy + (gv_pos[next_group][1] - y_min) * scale
                arrow_y_end = ny + box_h
            else:
                arrow_y_end = y - 0.5
            ax.annotate("",
                        xy=(rect_center_x, arrow_y_end),
                        xytext=(rect_center_x, y),
                        arrowprops=dict(
                            arrowstyle="-|>",
                            color=arrow_color,
                            lw=2.5,
                            mutation_scale=14,
                        ))

    if not gv_pos:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, n * 1.8 + 0.6)
    else:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, fig_height)

    plt.tight_layout(pad=0.4)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=200, bbox_inches="tight",
                facecolor=fig.get_facecolor(), edgecolor="none")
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


def _add_section_header(doc: Document, text: str, hex_bg: str = _COLOR_HEADER_BG) -> None:
    """Add a styled section header with colored background."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    _set_paragraph_shading(p, hex_bg)
    r = p.add_run(f"  {text}")
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def build_one_page_summary(
    model_summary: str,
    filename: str,
    assumptions: list[str] | None = None,
    risks: list[str] | None = None,
    review_areas: list[str] | None = None,
    *,
    business_goal: str = "",
    user_guide: str = "",
) -> io.BytesIO:
    """Build a one-page summary document for meetings."""
    doc = Document()
    _set_document_margins(doc)
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    style.paragraph_format.space_after = Pt(5)

    # Title bar
    doc.add_paragraph("")
    title_p = doc.add_paragraph()
    _set_paragraph_shading(title_p, _COLOR_HEADER_BG)
    r1 = title_p.add_run("  Model Summary")
    r1.bold = True
    r1.font.size = Pt(14)
    r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    title_p.paragraph_format.space_after = Pt(8)

    filename_p = doc.add_paragraph()
    r2 = filename_p.add_run(filename)
    r2.font.size = Pt(11)
    r2.font.color.rgb = _ACCENT
    filename_p.paragraph_format.space_after = Pt(6)

    _add_callout_paragraph(doc, model_summary)

    if business_goal:
        goal_p = doc.add_paragraph()
        goal_p.paragraph_format.space_before = Pt(4)
        goal_p.paragraph_format.left_indent = Pt(8)
        goal_p.paragraph_format.right_indent = Pt(8)
        _set_paragraph_shading(goal_p, _COLOR_INPUT)
        gl = goal_p.add_run("Business goal: ")
        gl.bold = True
        gl.font.size = Pt(10)
        gl.font.color.rgb = RGBColor(0x2e, 0x7d, 0x32)
        gv = goal_p.add_run(business_goal)
        gv.font.size = Pt(10)
        gv.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
        goal_p.paragraph_format.space_after = Pt(6)

    if user_guide:
        _add_section_header(doc, "User Guide", _COLOR_ACCENT)
        for line in user_guide.strip().split("\n"):
            if line.strip():
                up = doc.add_paragraph(line.strip())
                up.paragraph_format.left_indent = Pt(12)
                up.paragraph_format.space_after = Pt(3)
                for run in up.runs:
                    run.font.size = Pt(10)
        doc.add_paragraph("")

    if assumptions:
        _add_section_header(doc, "Key Assumptions")
        for a in assumptions[:5]:
            ap = doc.add_paragraph(f"• {a}")
            ap.paragraph_format.left_indent = Pt(12)
            ap.paragraph_format.space_after = Pt(2)
            for run in ap.runs:
                run.font.size = Pt(10)
        doc.add_paragraph("")

    if risks:
        _add_section_header(doc, "Top Risks to Review")
        for r in risks[:5]:
            rp = doc.add_paragraph(f"• {r}")
            rp.paragraph_format.left_indent = Pt(12)
            rp.paragraph_format.space_after = Pt(2)
            for run in rp.runs:
                run.font.size = Pt(10)
        doc.add_paragraph("")

    if review_areas:
        _add_section_header(doc, "Recommended Next Steps")
        for i, ra in enumerate(review_areas[:5], 1):
            rap = doc.add_paragraph(f"{i}. {ra}")
            rap.paragraph_format.left_indent = Pt(12)
            rap.paragraph_format.space_after = Pt(2)
            for run in rap.runs:
                run.font.size = Pt(10)
        doc.add_paragraph("")

    footer_p = doc.add_paragraph()
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer_p.paragraph_format.space_before = Pt(12)
    fr = footer_p.add_run(f"Generated on {date.today().strftime('%B %d, %Y')} by Excel Model Explorer")
    fr.font.size = Pt(8)
    fr.font.color.rgb = _LIGHT_GRAY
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
    *,
    business_goal: str = "",
    user_guide: str = "",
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
    # -- Title page with professional header --
    doc.add_paragraph("")
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(8)
    r1 = title_p.add_run("Excel Model Documentation")
    r1.bold = True
    r1.font.size = Pt(28)
    r1.font.color.rgb = RGBColor(0x1e, 0x3a, 0x5f)

    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_p.paragraph_format.space_after = Pt(6)
    r2 = sub_p.add_run(filename)
    r2.font.size = Pt(14)
    r2.font.color.rgb = _ACCENT

    date_p = doc.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    date_p.paragraph_format.space_after = Pt(24)
    r3 = date_p.add_run(f"Generated on {date.today().strftime('%B %d, %Y')}")
    r3.font.size = Pt(10)
    r3.font.color.rgb = _LIGHT_GRAY

    doc.add_page_break()

    # -----------------------------------------------------------------------
    # 2) Executive Summary (callout style)
    # -----------------------------------------------------------------------
    _add_heading_styled(doc, "Executive Summary", level=1)
    _add_callout_paragraph(doc, model_summary)

    if business_goal:
        goal_p = doc.add_paragraph()
        goal_p.paragraph_format.space_before = Pt(10)
        goal_p.paragraph_format.left_indent = Pt(12)
        goal_p.paragraph_format.right_indent = Pt(12)
        _set_paragraph_shading(goal_p, _COLOR_INPUT)
        r_label = goal_p.add_run("Business goal: ")
        r_label.bold = True
        r_label.font.size = Pt(11)
        r_label.font.color.rgb = RGBColor(0x2e, 0x7d, 0x32)
        r_val = goal_p.add_run(business_goal)
        r_val.font.size = Pt(11)
        r_val.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
        goal_p.paragraph_format.space_after = Pt(10)

    if user_guide:
        _add_heading_styled(doc, "User Guide — How to Use This Model", level=2)
        for line in user_guide.strip().split("\n"):
            line = line.strip()
            if line:
                p = doc.add_paragraph(line)
                p.paragraph_format.left_indent = Pt(18)
                p.paragraph_format.space_after = Pt(4)
                for run in p.runs:
                    run.font.size = Pt(11)
        doc.add_paragraph("")

    # -----------------------------------------------------------------------
    # 3) Model Flow Diagram
    # -----------------------------------------------------------------------
    ordered_groups, group_lookup = _resolve_groups(parser, sheet_groups, classification)

    if ordered_groups:
        _add_heading_styled(doc, "Model Flow", level=1)
        img_bytes = generate_flow_diagram_image(ordered_groups, group_lookup, input_set, output_set)
        stream = io.BytesIO(img_bytes)
        doc.add_picture(stream, width=Inches(5.5))
        last_paragraph = doc.paragraphs[-1]
        last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("")

    # -----------------------------------------------------------------------
    # 4) Model Documentation (per-group narratives)
    # -----------------------------------------------------------------------
    _add_heading_styled(doc, "Model Documentation", level=1)

    for group_name in ordered_groups:
        sheets = group_lookup.get(group_name, [])
        badge = _get_badge_label(sheets, input_set, output_set)
        narrative = group_narratives.get(group_name, "")

        # Group header with colored badge
        header_p = doc.add_paragraph()
        header_p.paragraph_format.space_before = Pt(14)
        header_p.paragraph_format.space_after = Pt(6)
        header_p.paragraph_format.left_indent = Pt(0)
        header_p.paragraph_format.right_indent = Pt(0)
        bg_hex = {"INPUTS": _COLOR_INPUT, "OUTPUTS": _COLOR_OUTPUT, "CALCULATIONS": _COLOR_CALC}.get(badge, _COLOR_CALC)
        _set_paragraph_shading(header_p, bg_hex)

        badge_run = header_p.add_run(f"  {badge}  ")
        badge_run.bold = True
        badge_run.font.size = Pt(9)
        colors = _COLORS.get(badge, _COLORS["CALCULATIONS"])
        badge_run.font.color.rgb = RGBColor(*colors["text"])

        name_run = header_p.add_run(f"  {group_name}")
        name_run.bold = True
        name_run.font.size = Pt(12)
        name_run.font.color.rgb = _DARK

        if narrative:
            narr_p = doc.add_paragraph(narrative)
            narr_p.paragraph_format.space_after = Pt(4)
            for run in narr_p.runs:
                run.font.size = Pt(11)
                run.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

        sheets_p = doc.add_paragraph()
        sheets_label = sheets_p.add_run("Sheets: ")
        sheets_label.bold = True
        sheets_label.font.size = Pt(9)
        sheets_label.font.color.rgb = _LIGHT_GRAY
        sheets_value = sheets_p.add_run(", ".join(sheets))
        sheets_value.font.size = Pt(9)
        sheets_value.font.color.rgb = _LIGHT_GRAY
        sheets_p.paragraph_format.space_after = Pt(8)

    # -- Footer --
    doc.add_paragraph("")
    footer_p = doc.add_paragraph()
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer_r = footer_p.add_run("Report generated by Excel Model Explorer")
    footer_r.font.size = Pt(9)
    footer_r.font.color.rgb = _LIGHT_GRAY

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
                _set_cell_shading(table.rows[ri].cells[ci], _COLOR_CALLOUT)

    if len(cells) > max_rows:
        doc.add_paragraph(f"(Showing first {max_rows} of {len(cells)} cells.)")


def _style_table_header_row(table) -> None:
    """Apply professional navy header styling to the first row of a table."""
    for cell in table.rows[0].cells:
        _set_cell_shading(cell, _COLOR_HEADER_BG)
        for p in cell.paragraphs:
            for run in p.runs:
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                run.font.size = Pt(9)
                run.bold = True
