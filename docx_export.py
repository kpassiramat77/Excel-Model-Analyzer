"""Generate a comprehensive Word (.docx) documentation report for an Excel model."""

from __future__ import annotations

import io
from collections import Counter
from datetime import date

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches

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

def generate_flow_diagram_image(
    ordered_groups: list[str],
    group_lookup: dict[str, list[str]],
    input_set: set[str],
    output_set: set[str],
) -> bytes:
    """Render the grouped model flow as a vertical diagram and return PNG bytes."""
    n = len(ordered_groups) if ordered_groups else 1
    fig_height = max(3, n * 1.6)
    fig, ax = plt.subplots(figsize=(6.5, fig_height))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, n * 1.6 + 0.5)
    ax.axis("off")

    box_w, box_h = 7, 1.1
    x_center = 5
    x_left = x_center - box_w / 2

    for i, group_name in enumerate(ordered_groups):
        sheets = group_lookup.get(group_name, [])
        badge = _get_badge_label(sheets, input_set, output_set)
        colors = _COLORS.get(badge, _COLORS["CALCULATIONS"])
        fill = tuple(c / 255 for c in colors["fill"])
        border = tuple(c / 255 for c in colors["border"])

        y = (n - 1 - i) * 1.6 + 0.4

        rect = mpatches.FancyBboxPatch(
            (x_left, y), box_w, box_h,
            boxstyle="round,pad=0.15",
            facecolor=fill, edgecolor=border, linewidth=2,
        )
        ax.add_patch(rect)

        ax.text(x_center, y + 0.68, group_name,
                ha="center", va="center", fontsize=11, fontweight="bold",
                color=tuple(c / 255 for c in colors["text"]))

        sheet_label = ", ".join(sheets) if len(sheets) <= 4 else ", ".join(sheets[:4]) + f" +{len(sheets)-4}"
        ax.text(x_center, y + 0.32, sheet_label,
                ha="center", va="center", fontsize=8, color=(0.4, 0.4, 0.4))

        if i < n - 1:
            arrow_y_start = y
            arrow_y_end = y - 0.5
            ax.annotate("", xy=(x_center, arrow_y_end), xytext=(x_center, arrow_y_start),
                        arrowprops=dict(arrowstyle="->", color=(0.29, 0.42, 0.97), lw=2))

    plt.tight_layout(pad=0.3)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=180, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ---------------------------------------------------------------------------
# Word document builder
# ---------------------------------------------------------------------------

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

    # -- Default font --
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)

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
    # 4) How This Model Works (per-group narratives)
    # -----------------------------------------------------------------------
    doc.add_heading("How This Model Works", level=1)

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

    doc.add_page_break()

    # -----------------------------------------------------------------------
    # 5) Per-Sheet Breakdown
    # -----------------------------------------------------------------------
    doc.add_heading("Per-Sheet Breakdown", level=1)

    all_sheets_ordered = []
    for g in ordered_groups:
        for s in group_lookup.get(g, []):
            if s not in all_sheets_ordered:
                all_sheets_ordered.append(s)
    for s in parser.sheet_names:
        if s not in all_sheets_ordered:
            all_sheets_ordered.append(s)

    for sheet_name in all_sheets_ordered:
        doc.add_heading(sheet_name, level=2)

        summary = sheet_summaries.get(sheet_name, "")
        if summary:
            p = doc.add_paragraph()
            run = p.add_run(summary)
            run.italic = True
            run.font.color.rgb = _GRAY

        cells = parser.cells_by_sheet.get(sheet_name, [])
        if not cells:
            doc.add_paragraph("(No cells found in this sheet.)")
            continue

        type_counts = Counter(c.get("classification", "") for c in cells)
        summary_parts = [f"{len(cells)} cells"]
        for t in ["Input", "Calculation", "Lookup", "Label"]:
            if type_counts.get(t, 0) > 0:
                summary_parts.append(f"{type_counts[t]} {t}")
        deps_of_sheet = parser.get_sheet_dependencies().get(sheet_name, [])
        if deps_of_sheet:
            summary_parts.append(f"References: {', '.join(deps_of_sheet)}")

        _add_styled_paragraph(doc, " · ".join(summary_parts), size=9, color=_LIGHT_GRAY, space_after=4)

        _add_cell_table(doc, parser, sheet_name, cells)

    doc.add_page_break()

    # -----------------------------------------------------------------------
    # 6) Key Findings
    # -----------------------------------------------------------------------
    doc.add_heading("Key Findings", level=1)
    findings = parser.get_key_findings()
    for f in findings:
        doc.add_paragraph(f, style="List Bullet")

    doc.add_paragraph("")

    # -----------------------------------------------------------------------
    # 7) Technical Appendix
    # -----------------------------------------------------------------------
    doc.add_heading("Technical Appendix", level=1)

    metadata = parser.get_workbook_metadata()
    health = parser.calculate_model_health()

    doc.add_heading("Model Health", level=2)
    _add_styled_paragraph(doc, f"Score: {health['score']}/100   Grade: {health['grade']}",
                          bold=True, size=12, color=_ACCENT)
    for issue in health.get("issues", []):
        doc.add_paragraph(f"Issue: {issue}", style="List Bullet")
    for warning in health.get("warnings", []):
        doc.add_paragraph(f"Warning: {warning}", style="List Bullet")

    doc.add_heading("Statistics", level=2)
    stats_table = doc.add_table(rows=5, cols=2)
    stats_table.alignment = WD_TABLE_ALIGNMENT.LEFT
    stats_data = [
        ("Sheets", str(metadata["sheet_count"])),
        ("Total Cells", str(metadata["total_cells"])),
        ("Formulas", str(metadata["total_formulas"])),
        ("Cross-Sheet References", str(metadata["cross_sheet_references"])),
        ("Max Formula Depth", str(health["max_depth"])),
    ]
    for i, (label, val) in enumerate(stats_data):
        stats_table.rows[i].cells[0].text = label
        stats_table.rows[i].cells[1].text = val
        for cell in stats_table.rows[i].cells:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)
    _style_table_header_row(stats_table)

    doc.add_paragraph("")

    all_patterns: dict[str, int] = {}
    for sheet_cells in parser.cells_by_sheet.values():
        for c in sheet_cells:
            pat = c.get("pattern", "")
            if pat:
                all_patterns[pat] = all_patterns.get(pat, 0) + 1
    if all_patterns:
        doc.add_heading("Business Patterns", level=2)
        pat_table = doc.add_table(rows=len(all_patterns) + 1, cols=2)
        pat_table.alignment = WD_TABLE_ALIGNMENT.LEFT
        pat_table.rows[0].cells[0].text = "Pattern"
        pat_table.rows[0].cells[1].text = "Count"
        for i, (pat, cnt) in enumerate(sorted(all_patterns.items(), key=lambda x: -x[1]), start=1):
            pat_table.rows[i].cells[0].text = pat
            pat_table.rows[i].cells[1].text = str(cnt)
        _style_table_header_row(pat_table)

    named = metadata.get("named_ranges", [])
    if named:
        doc.add_heading("Named Ranges", level=2)
        nr_table = doc.add_table(rows=min(len(named), 30) + 1, cols=3)
        nr_table.alignment = WD_TABLE_ALIGNMENT.LEFT
        nr_table.rows[0].cells[0].text = "Name"
        nr_table.rows[0].cells[1].text = "Sheet"
        nr_table.rows[0].cells[2].text = "Address"
        for i, nr in enumerate(named[:30], start=1):
            nr_table.rows[i].cells[0].text = nr.get("name", "")
            nr_table.rows[i].cells[1].text = nr.get("sheet", "") or "N/A"
            nr_table.rows[i].cells[2].text = nr.get("address", "") or "N/A"
        _style_table_header_row(nr_table)

    # -- Footer --
    doc.add_paragraph("")
    _add_styled_paragraph(doc, "Report generated by Excel Model Analyzer", size=8,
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
