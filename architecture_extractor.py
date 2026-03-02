from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any

from openpyxl.worksheet.worksheet import Worksheet

from parser import ExcelParser


@dataclass(frozen=True)
class _Block:
    sheet: str
    top_row: int
    bottom_row: int
    left_col: int
    right_col: int
    block_id: str


def extract_row_family_fields(parser: ExcelParser) -> dict[str, Any]:
    """Extract row-family fields across the workbook.

    A row-family field groups one row label (usually in the left axis) with all
    sibling data cells in the same row (e.g., A14 -> B14,C14,D14).
    """
    fields: list[dict[str, Any]] = []
    blocks_out: list[dict[str, Any]] = []
    ambiguous_rows: list[dict[str, Any]] = []

    for sheet_name in parser.sheet_names:
        worksheet = parser.workbook[sheet_name]
        blocks = _detect_table_blocks(sheet_name, worksheet)

        for block in blocks:
            axis = _infer_axes(block, worksheet)
            blocks_out.append(
                {
                    "block_id": block.block_id,
                    "sheet": sheet_name,
                    "range": _range_a1(block.top_row, block.left_col, block.bottom_row, block.right_col),
                    "label_col": _col_letter(axis["label_col"]),
                    "header_rows": axis["header_rows"],
                    "data_cols": [_col_letter(c) for c in axis["data_cols"]],
                    "excluded_cols": [_col_letter(c) for c in axis["excluded_cols"]],
                    "data_rows": [axis["data_start_row"], block.bottom_row],
                }
            )

            dimension = _build_dimension(axis, worksheet)

            for row_idx in range(axis["data_start_row"], block.bottom_row + 1):
                field_or_reason = _extract_row_field(
                    parser=parser,
                    worksheet=worksheet,
                    sheet_name=sheet_name,
                    block=block,
                    axis=axis,
                    row_idx=row_idx,
                    dimension=dimension,
                )
                if field_or_reason is None:
                    continue

                if field_or_reason.get("_ambiguous"):
                    ambiguous_rows.append(
                        {
                            "sheet": sheet_name,
                            "row": row_idx,
                            "reason": field_or_reason["reason"],
                            "block_id": block.block_id,
                        }
                    )
                    continue

                fields.append(field_or_reason)

    fields.sort(key=lambda f: (f["excel"]["sheet"], f["excel"]["label_cell"]))
    return {
        "fields": fields,
        "diagnostics": {
            "total_sheets": len(parser.sheet_names),
            "total_blocks": len(blocks_out),
            "total_fields": len(fields),
            "blocks": blocks_out,
            "ambiguous_rows": ambiguous_rows,
        },
    }


def build_machine_blueprint(parser: ExcelParser) -> dict[str, Any]:
    """Build a stack-agnostic machine blueprint from parser + field families.

    Phase scope:
    - parameters (from input/static_factor fields)
    - rules (from calculation fields)
    - measures (terminal calculations / output-sheet calculations)
    - pipelines (sheet-to-sheet dependencies)
    - mapping index (concept/cell traceability)
    - risks (from existing model health + metadata)
    """
    field_pack = extract_row_family_fields(parser)
    fields = field_pack["fields"]
    diagnostics = field_pack["diagnostics"]
    role_map = parser.classify_sheets_v2()
    weighted_deps = parser.get_weighted_dependencies()
    metadata = parser.get_workbook_metadata()
    health = parser.calculate_model_health()

    cell_to_field: dict[tuple[str, str], dict[str, Any]] = {}
    for f in fields:
        sheet = f["excel"]["sheet"]
        for c in f["cells"]:
            cell_to_field[(sheet, c["cell"])] = f

    parameters: list[dict[str, Any]] = []
    rules: list[dict[str, Any]] = []
    measures: list[dict[str, Any]] = []
    mapping_index: list[dict[str, Any]] = []

    for f in fields:
        sheet = f["excel"]["sheet"]
        field_kind = f["field_kind"]

        if field_kind in ("input", "static_factor") and _is_parameter_field(f, parser):
            parameters.append(
                {
                    "parameter_id": f"param_{f['field_id']}",
                    "field_id": f["field_id"],
                    "concept_id": f["concept_id"],
                    "label": f["label"],
                    "parameter_type": field_kind,
                    "data_type": f["data_type"],
                    "required": f.get("required", False),
                    "sheet": sheet,
                    "dimension": f.get("dimension"),
                    "cells": f["cells"],
                    "confidence": f["inference"]["confidence"],
                }
            )

        if field_kind == "calculation":
            rule_entries: list[dict[str, Any]] = []
            downstream_sheets: set[str] = set()

            for c in f["cells"]:
                rule_text = c.get("rule", "")
                if not rule_text:
                    continue
                cell_addr = c["cell"]
                precedents = parser.get_cell_precedents(sheet, cell_addr)
                dependents = parser.get_cell_dependents(sheet, cell_addr)
                for d in dependents:
                    if d["sheet"] != sheet:
                        downstream_sheets.add(d["sheet"])

                rule_entries.append(
                    {
                        "rule_cell": cell_addr,
                        "member": c.get("member", ""),
                        "rule": rule_text,
                        "precedents": precedents,
                    }
                )

            if rule_entries:
                rules.append(
                    {
                        "rule_id": f"rule_{f['field_id']}",
                        "field_id": f["field_id"],
                        "concept_id": f["concept_id"],
                        "label": f["label"],
                        "sheet": sheet,
                        "rule_archetype": _infer_rule_archetype(f),
                        "rules_by_member": rule_entries,
                        "downstream_sheets": sorted(downstream_sheets),
                        "confidence": f["inference"]["confidence"],
                    }
                )

            if _is_measure_field(f, parser, role_map):
                measures.append(
                    {
                        "measure_id": f"measure_{f['field_id']}",
                        "field_id": f["field_id"],
                        "concept_id": f["concept_id"],
                        "label": f["label"],
                        "sheet": sheet,
                        "data_type": f["data_type"],
                        "dimension": f.get("dimension"),
                        "cells": [c["cell"] for c in f["cells"]],
                        "confidence": f["inference"]["confidence"],
                    }
                )

        for c in f["cells"]:
            mapping_index.append(
                {
                    "concept_id": f["concept_id"],
                    "field_id": f["field_id"],
                    "entity_type": f["field_kind"],
                    "sheet": sheet,
                    "cell": c["cell"],
                    "member": c.get("member", ""),
                }
            )

    pipelines: list[dict[str, Any]] = []
    for e in weighted_deps:
        pipelines.append(
            {
                "pipeline_id": f"pipe_{_slug(e['from'])}_to_{_slug(e['to'])}",
                "from_sheet": e["from"],
                "to_sheet": e["to"],
                "strength": e["ref_count"],
                "example_rule": e["example_formula"],
            }
        )

    risks = _build_risks(metadata, health, diagnostics)

    return {
        "blueprint_spec_version": "0.1.0",
        "workbook": {
            "sheet_count": metadata["sheet_count"],
            "sheet_names": parser.sheet_names,
            "total_cells": metadata["total_cells"],
            "total_formulas": metadata["total_formulas"],
        },
        "sheets": [
            {"name": sn, "role": role_map.get(sn, "calculations")} for sn in parser.sheet_names
        ],
        "parameters": parameters,
        "rules": rules,
        "measures": measures,
        "pipelines": pipelines,
        "mapping_index": mapping_index,
        "risks": risks,
        "field_families": fields,
        "diagnostics": diagnostics,
    }


def render_human_blueprint_markdown(blueprint: dict[str, Any]) -> str:
    """Render a hybrid plain-language blueprint: sheet overview + table details."""
    workbook = blueprint.get("workbook", {})
    sheets = blueprint.get("sheets", [])
    pipelines = blueprint.get("pipelines", [])
    risks = blueprint.get("risks", [])
    fields = blueprint.get("field_families", [])
    rules = blueprint.get("rules", [])
    measures = blueprint.get("measures", [])
    diagnostics = blueprint.get("diagnostics", {})

    rule_by_field: dict[str, dict[str, Any]] = {r.get("field_id", ""): r for r in rules}
    measure_field_ids = {m.get("field_id", "") for m in measures}

    blocks_meta: dict[tuple[str, str], dict[str, Any]] = {}
    for b in diagnostics.get("blocks", []):
        key = (b.get("sheet", ""), b.get("block_id", ""))
        blocks_meta[key] = b

    fields_by_sheet: dict[str, list[dict[str, Any]]] = {}
    for f in fields:
        fields_by_sheet.setdefault(f["excel"]["sheet"], []).append(f)

    role_by_sheet = {s.get("name", ""): s.get("role", "calculations") for s in sheets}

    lines: list[str] = []
    lines.append("# Human Blueprint")
    lines.append("")
    lines.append(
        "This document explains how the workbook works in plain language so "
        "business users, developers, and AI agents can rebuild it."
    )
    lines.append("")
    lines.append("## Workbook Overview")
    lines.append("")
    lines.append(
        f"The model has {workbook.get('sheet_count', len(sheets))} sheets and "
        f"{len(fields)} detected field families."
    )
    lines.append(
        f"It contains {workbook.get('total_formulas', 0)} formulas and "
        f"{len(pipelines)} cross-sheet pipelines."
    )
    lines.append("")

    if pipelines:
        lines.append("Main workbook flow (strongest links):")
        for p in sorted(pipelines, key=lambda x: -x.get("strength", 0))[:8]:
            lines.append(
                f"- {p.get('from_sheet', '?')} feeds {p.get('to_sheet', '?')} "
                f"(strength {p.get('strength', 0)})."
            )
        lines.append("")

    for sheet_name in sorted(fields_by_sheet.keys()):
        sheet_fields = fields_by_sheet[sheet_name]
        role = role_by_sheet.get(sheet_name, "calculations")
        sheet_inputs = [f for f in sheet_fields if f.get("field_kind") == "input"]
        sheet_static = [f for f in sheet_fields if f.get("field_kind") == "static_factor"]
        sheet_calc = [f for f in sheet_fields if f.get("field_kind") == "calculation"]
        sheet_measures = [f for f in sheet_fields if f.get("field_id") in measure_field_ids]

        lines.append(f"## {sheet_name}")
        lines.append("")
        lines.append(
            f"This sheet is classified as **{role}**. It has "
            f"{len(sheet_inputs)} inputs, {len(sheet_static)} static factors, "
            f"{len(sheet_calc)} calculations, and {len(sheet_measures)} measures."
        )
        lines.append("")

        blocks: dict[str, list[dict[str, Any]]] = {}
        for f in sheet_fields:
            block_id = f["excel"].get("table_block_id", "tbl_unknown")
            blocks.setdefault(block_id, []).append(f)

        for block_id, block_fields in sorted(blocks.items(), key=lambda x: x[0]):
            block_key = (sheet_name, block_id)
            block_meta = blocks_meta.get(block_key, {})
            block_range = block_meta.get("range", "unknown range")
            block_inputs = [f for f in block_fields if f.get("field_kind") == "input"]
            block_static = [f for f in block_fields if f.get("field_kind") == "static_factor"]
            block_calc = [f for f in block_fields if f.get("field_kind") == "calculation"]
            block_measures = [f for f in block_fields if f.get("field_id") in measure_field_ids]

            lines.append(f"### Table {block_id} ({sheet_name})")
            lines.append("")
            lines.append(
                f"Range: `{block_range}`. This table has {len(block_inputs)} input rows, "
                f"{len(block_static)} static factor rows, and {len(block_calc)} calculation rows."
            )
            lines.append("")

            if block_inputs:
                lines.append("#### Key Inputs")
                for f in block_inputs[:8]:
                    cells = [c.get("cell", "") for c in f.get("cells", [])]
                    lines.append(
                        f"- {f.get('label', '')} "
                        f"(source: {f['excel'].get('label_cell', '')}; values: {', '.join(cells)})"
                    )
                lines.append("")

            if block_static:
                lines.append("#### Static Factors")
                for f in block_static[:8]:
                    cells = [c.get("cell", "") for c in f.get("cells", [])]
                    lines.append(
                        f"- {f.get('label', '')} "
                        f"(fixed values in: {', '.join(cells)})"
                    )
                lines.append("")

            if block_calc:
                lines.append("#### Calculation Rules")
                for f in block_calc[:8]:
                    r = rule_by_field.get(f.get("field_id", ""), {})
                    per_member = r.get("rules_by_member", [])
                    if per_member:
                        short_rules = ", ".join(
                            f"{x.get('rule_cell', '')}={x.get('rule', '')}" for x in per_member[:3]
                        )
                    else:
                        short_rules = "rule not available"
                    lines.append(f"- {f.get('label', '')}: {short_rules}")
                lines.append("")

            if block_measures:
                lines.append("#### Outputs from this table")
                for f in block_measures[:8]:
                    lines.append(f"- {f.get('label', '')}")
                lines.append("")

    lines.append("## Risks to Review")
    lines.append("")
    if risks:
        for r in risks[:12]:
            lines.append(
                f"- [{r.get('severity', 'unknown')}] {r.get('category', 'risk')}: "
                f"{r.get('detail', '')}"
            )
    else:
        lines.append("- No explicit risks detected.")
    lines.append("")

    lines.append("## Extraction Notes")
    lines.append("")
    lines.append(f"- Table blocks detected: {diagnostics.get('total_blocks', 0)}")
    lines.append(f"- Field families extracted: {diagnostics.get('total_fields', 0)}")
    lines.append(f"- Ambiguous rows flagged: {len(diagnostics.get('ambiguous_rows', []))}")
    lines.append("")
    lines.append("*Generated from machine blueprint. No stack-specific assumptions.*")
    return "\n".join(lines)


def _detect_table_blocks(sheet_name: str, worksheet: Worksheet) -> list[_Block]:
    """Detect candidate table rectangles using row density and contiguous ranges."""
    row_non_empty_cols: dict[int, list[int]] = {}

    for row in worksheet.iter_rows(
        min_row=1,
        max_row=worksheet.max_row or 1,
        min_col=1,
        max_col=worksheet.max_column or 1,
    ):
        row_idx = row[0].row
        cols = [cell.column for cell in row if cell.value is not None and str(cell.value).strip() != ""]
        if len(cols) >= 2:
            row_non_empty_cols[row_idx] = sorted(cols)

    if not row_non_empty_cols:
        return []

    dense_rows = sorted(row_non_empty_cols.keys())
    groups: list[list[int]] = []
    current = [dense_rows[0]]
    for r in dense_rows[1:]:
        if r == current[-1] + 1:
            current.append(r)
        else:
            groups.append(current)
            current = [r]
    groups.append(current)

    blocks: list[_Block] = []
    block_index = 1
    for g in groups:
        if len(g) < 2:
            continue
        all_cols: list[int] = []
        for r in g:
            all_cols.extend(row_non_empty_cols[r])
        left_col = min(all_cols)
        right_col = max(all_cols)
        if right_col - left_col < 1:
            continue

        block_id = f"tbl_{_slug(sheet_name)}_{block_index:02d}"
        block_index += 1
        blocks.append(
            _Block(
                sheet=sheet_name,
                top_row=min(g),
                bottom_row=max(g),
                left_col=left_col,
                right_col=right_col,
                block_id=block_id,
            )
        )
    return blocks


def _infer_axes(block: _Block, worksheet: Worksheet) -> dict[str, Any]:
    label_col = block.left_col
    raw_data_cols = list(range(block.left_col + 1, block.right_col + 1))

    header_row = _detect_header_row(block, raw_data_cols, worksheet)
    if header_row is not None:
        data_start_row = header_row + 1
        header_rows = [header_row]
        data_cols, excluded_cols = _select_series_columns(header_row, raw_data_cols, worksheet)
    else:
        data_start_row = block.top_row
        header_rows = []
        data_cols = raw_data_cols
        excluded_cols = []

    if data_start_row > block.bottom_row:
        data_start_row = block.top_row

    return {
        "label_col": label_col,
        "data_cols": data_cols,
        "raw_data_cols": raw_data_cols,
        "excluded_cols": excluded_cols,
        "header_rows": header_rows,
        "data_start_row": data_start_row,
    }


def _detect_header_row(block: _Block, data_cols: list[int], worksheet: Worksheet) -> int | None:
    candidate = None
    best_score = -1.0
    search_end = min(block.top_row + 3, block.bottom_row)

    for row_idx in range(block.top_row, search_end + 1):
        text_count = 0
        numeric_count = 0
        for col in data_cols:
            value = worksheet.cell(row=row_idx, column=col).value
            if _is_empty(value):
                continue
            if isinstance(value, str):
                text_count += 1
            elif isinstance(value, (int, float)):
                numeric_count += 1

        density = (text_count + numeric_count) / max(len(data_cols), 1)
        score = text_count * 1.5 - numeric_count + density
        if score > best_score and text_count >= 1:
            candidate = row_idx
            best_score = score

    return candidate


def _build_dimension(axis: dict[str, Any], worksheet: Worksheet) -> dict[str, Any] | None:
    if not axis["header_rows"]:
        return None

    header_row = axis["header_rows"][0]
    members: list[str] = []
    header_cells: list[str] = []

    for col in axis["data_cols"]:
        value = worksheet.cell(row=header_row, column=col).value
        if _is_empty(value):
            members.append(f"Col {_col_letter(col)}")
        else:
            members.append(str(value).strip())
        header_cells.append(f"{_col_letter(col)}{header_row}")

    dimension_name = _infer_dimension_name(worksheet, header_row, axis["data_cols"])
    return {
        "name": dimension_name,
        "type": "ordinal",
        "members": members,
        "member_order": members[:],
        "header_cells": header_cells,
    }


def _infer_dimension_name(worksheet: Worksheet, header_row: int, data_cols: list[int]) -> str:
    name_row = header_row - 1
    if name_row >= 1:
        text_values: list[str] = []
        for col in data_cols:
            v = worksheet.cell(row=name_row, column=col).value
            if isinstance(v, str) and v.strip():
                text_values.append(v.strip())
        if text_values:
            uniq = sorted(set(text_values), key=text_values.index)
            return " / ".join(uniq)
    return "Scenario"


def _extract_row_field(
    parser: ExcelParser,
    worksheet: Worksheet,
    sheet_name: str,
    block: _Block,
    axis: dict[str, Any],
    row_idx: int,
    dimension: dict[str, Any] | None,
) -> dict[str, Any] | None:
    label_col = axis["label_col"]
    data_cols = axis["data_cols"]
    label_cell = worksheet.cell(row=row_idx, column=label_col)
    label_text = str(label_cell.value).strip() if isinstance(label_cell.value, str) else ""

    if not label_text:
        return None

    data_cells = [worksheet.cell(row=row_idx, column=c) for c in data_cols]
    active_data_cells = [
        c for c in data_cells if not _is_empty(c.value) or _lookup_formula(parser, sheet_name, c.coordinate)
    ]
    if not active_data_cells:
        return {"_ambiguous": True, "reason": "label_without_data_cells"}

    kind = _classify_field_kind(parser, sheet_name, active_data_cells, label_text)
    dtype = _infer_data_type(parser, sheet_name, active_data_cells, kind)

    dim_members = dimension["members"] if dimension else [f"Col {_col_letter(c.column)}" for c in data_cells]
    member_by_col: dict[int, str] = {}
    for idx, col in enumerate(axis["data_cols"]):
        if idx < len(dim_members):
            member_by_col[col] = dim_members[idx]
        else:
            member_by_col[col] = f"Col {_col_letter(col)}"

    cell_entries: list[dict[str, Any]] = []
    formulas_present = 0
    for c in data_cells:
        formula = _lookup_formula(parser, sheet_name, c.coordinate)
        entry = {
            "cell": c.coordinate.upper(),
            "member": member_by_col.get(c.column, f"Col {_col_letter(c.column)}"),
            "address_role": "data_cell",
        }
        if kind == "calculation":
            entry["rule"] = formula or ""
            if formula:
                formulas_present += 1
        elif kind == "static_factor":
            entry["value"] = c.value
        cell_entries.append(entry)

    source_cells = [f"{_col_letter(label_col)}{row_idx}"] + [e["cell"] for e in cell_entries]
    signals = _build_signals(axis, data_cells, formulas_present)
    confidence = _score_confidence(signals)

    return {
        "field_id": _make_field_id(sheet_name, label_text, block.block_id, row_idx),
        "concept_id": _make_concept_id(sheet_name, label_text, row_idx),
        "label": label_text,
        "field_kind": kind,
        "data_type": dtype,
        "required": kind == "input",
        "excel": {
            "sheet": sheet_name,
            "label_cell": f"{_col_letter(label_col)}{row_idx}",
            "source_cells": source_cells,
            "table_block_id": block.block_id,
        },
        "dimension": dimension if dimension else None,
        "cells": cell_entries,
        "inference": {
            "confidence": confidence,
            "signals": signals,
            "notes": (
                "Row label in the left axis maps to aligned data cells "
                "under detected column members."
            ),
        },
        "lineage": {
            "upstream_fields": [],
            "downstream_rules": [],
        },
    }


def _classify_field_kind(
    parser: ExcelParser, sheet_name: str, data_cells: list[Any], label_text: str
) -> str:
    has_formula = any(_lookup_formula(parser, sheet_name, c.coordinate) for c in data_cells)
    if has_formula:
        return "calculation"

    parser_cells = [_lookup_cell(parser, sheet_name, c.coordinate) for c in data_cells]
    has_dropdown = any(bool(pc and pc.get("has_dropdown")) for pc in parser_cells)

    all_numeric_like = all(isinstance(c.value, (int, float, bool)) for c in data_cells)
    static_keywords = (
        "rate",
        "ratio",
        "factor",
        "multiple",
        "assumption",
        "required",
        "%",
    )
    label_lower = label_text.lower()
    looks_static_by_name = any(k in label_lower for k in static_keywords)

    if all_numeric_like and not has_dropdown and looks_static_by_name:
        return "static_factor"
    return "input"


def _infer_data_type(
    parser: ExcelParser, sheet_name: str, data_cells: list[Any], kind: str
) -> str:
    if kind == "calculation":
        parser_cells = [_lookup_cell(parser, sheet_name, c.coordinate) for c in data_cells]
        formulas = [pc.get("formula", "") for pc in parser_cells if pc]
        if any("%" in str(c.number_format or "") for c in data_cells):
            return "percent"
        if any("/" in f for f in formulas):
            return "ratio"
        return "number"

    if any("%" in str(c.number_format or "") for c in data_cells):
        return "percent"
    if all(isinstance(c.value, int) for c in data_cells if c.value is not None):
        return "integer"
    if all(isinstance(c.value, (int, float, bool)) for c in data_cells if c.value is not None):
        return "number"
    return "string"


def _lookup_cell(parser: ExcelParser, sheet_name: str, address: str) -> dict[str, Any] | None:
    return parser._cell_lookup.get((sheet_name, address.replace("$", "").upper()))  # noqa: SLF001


def _lookup_formula(parser: ExcelParser, sheet_name: str, address: str) -> str:
    cell = _lookup_cell(parser, sheet_name, address)
    if not cell:
        return ""
    return str(cell.get("formula") or "")


def _build_signals(axis: dict[str, Any], non_empty_data_cells: list[Any], formulas_present: int) -> list[str]:
    signals: list[str] = []
    signals.append("label_in_left_axis")
    if axis["header_rows"]:
        signals.append("header_row_detected")

    # Data cells should be contiguous in their row for a strong family mapping.
    sorted_cols = sorted([c.column for c in non_empty_data_cells])
    contiguous = all(sorted_cols[i] + 1 == sorted_cols[i + 1] for i in range(len(sorted_cols) - 1))
    if contiguous:
        signals.append("aligned_row_family")

    if axis.get("excluded_cols"):
        signals.append("helper_columns_excluded")
    if axis.get("header_rows"):
        signals.append("series_bounded_by_header_members")

    if len(non_empty_data_cells) >= 2:
        signals.append("multi_member_series")
    if formulas_present > 0:
        signals.append("formula_row_detected")
    return signals


def _score_confidence(signals: list[str]) -> float:
    score = 0.45
    weights = {
        "label_in_left_axis": 0.15,
        "header_row_detected": 0.16,
        "aligned_row_family": 0.12,
        "series_bounded_by_header_members": 0.06,
        "helper_columns_excluded": 0.03,
        "multi_member_series": 0.08,
        "formula_row_detected": 0.04,
    }
    for s in signals:
        score += weights.get(s, 0.0)
    return round(min(score, 0.98), 2)


def _make_field_id(sheet: str, label: str, block_id: str, row_idx: int) -> str:
    return f"fld_{_slug(sheet)}_{_slug(label)}_{_slug(block_id)}_r{row_idx}"


def _make_concept_id(sheet: str, label: str, row_idx: int) -> str:
    return f"concept_{_slug(sheet)}_{_slug(label)}_r{row_idx}"


def _slug(text: str) -> str:
    cleaned = re.sub(r"[^a-zA-Z0-9]+", "_", text.strip().lower())
    cleaned = cleaned.strip("_")
    return cleaned or "unnamed"


def _col_letter(col_idx: int) -> str:
    result = ""
    n = col_idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def _range_a1(r1: int, c1: int, r2: int, c2: int) -> str:
    return f"{_col_letter(c1)}{r1}:{_col_letter(c2)}{r2}"


def _is_empty(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def _select_series_columns(header_row: int, raw_data_cols: list[int], worksheet: Worksheet) -> tuple[list[int], list[int]]:
    """Select contiguous member columns from header row and exclude helper columns."""
    header_text_by_col: dict[int, str] = {}
    for col in raw_data_cols:
        v = worksheet.cell(row=header_row, column=col).value
        header_text_by_col[col] = str(v).strip() if isinstance(v, str) else ""

    non_empty_cols = [c for c in raw_data_cols if header_text_by_col[c]]
    if not non_empty_cols:
        return raw_data_cols, []

    series_cols: list[int] = [non_empty_cols[0]]
    for col in non_empty_cols[1:]:
        if col == series_cols[-1] + 1:
            series_cols.append(col)
        else:
            break

    filtered_cols: list[int] = []
    excluded_cols: list[int] = []
    for col in series_cols:
        text = header_text_by_col[col]
        if _is_helper_header_text(text):
            excluded_cols.append(col)
        else:
            filtered_cols.append(col)

    if not filtered_cols:
        return series_cols, [c for c in raw_data_cols if c not in series_cols] + excluded_cols

    excluded_all = [c for c in raw_data_cols if c not in filtered_cols]
    return filtered_cols, excluded_all


def _is_helper_header_text(text: str) -> bool:
    upper = (text or "").strip().upper()
    if not upper:
        return True

    helper_words = {"REF", "CALC", "CALCULATION", "CHECK", "NOTE", "NOTES"}
    if upper in helper_words:
        return True

    if re.search(r"[=+\-*/()]", upper):
        return True

    if re.fullmatch(r"[A-Z]", upper):
        return True

    return False


def _infer_rule_archetype(field: dict[str, Any]) -> str:
    label = field.get("label", "").lower()
    if any(k in label for k in ("ratio", "margin", "rate", "irr")):
        return "ratio_or_rate"
    if any(k in label for k in ("total", "sum", "aggregate")):
        return "aggregation"
    return "calculation"


def _is_measure_field(field: dict[str, Any], parser: ExcelParser, role_map: dict[str, str]) -> bool:
    """A measure is a calculation field with no in-sheet formula dependents,
    or a calculation on a sheet classified as outputs/statements.
    """
    sheet = field["excel"]["sheet"]
    role = role_map.get(sheet, "calculations")
    if _looks_like_section_header_label(field.get("label", "")):
        return False

    if role in ("outputs", "statements"):
        return not _has_in_sheet_dependents(field, parser)

    return not _has_any_dependents(field, parser)


def _build_risks(
    metadata: dict[str, Any], health: dict[str, Any], diagnostics: dict[str, Any]
) -> list[dict[str, Any]]:
    risks: list[dict[str, Any]] = []
    for issue in health.get("issues", []):
        risks.append({"severity": "high", "category": "model_issue", "detail": issue})
    for warning in health.get("warnings", []):
        risks.append({"severity": "medium", "category": "warning", "detail": warning})
    for link in metadata.get("external_links", []):
        risks.append(
            {"severity": "medium", "category": "external_dependency", "detail": link}
        )
    for hs in metadata.get("hidden_sheets", []):
        risks.append({"severity": "medium", "category": "hidden_sheet", "detail": hs})
    if diagnostics.get("ambiguous_rows"):
        risks.append(
            {
                "severity": "medium",
                "category": "extraction_ambiguity",
                "detail": f"{len(diagnostics['ambiguous_rows'])} ambiguous row(s) detected",
            }
        )
    return risks


def _is_parameter_field(field: dict[str, Any], parser: ExcelParser) -> bool:
    """Keep only likely user/static inputs; drop section/title rows."""
    kind = field.get("field_kind", "")
    if kind == "static_factor":
        return True
    if kind != "input":
        return False

    if _looks_like_section_header_label(field.get("label", "")):
        return False

    sheet = field["excel"]["sheet"]
    parser_cells = [_lookup_cell(parser, sheet, c["cell"]) for c in field.get("cells", [])]
    parser_cells = [pc for pc in parser_cells if pc is not None]
    if not parser_cells:
        return False

    if any(bool(pc.get("has_dropdown")) for pc in parser_cells):
        return True

    has_numeric_like = any(
        isinstance(pc.get("value"), (int, float, bool))
        for pc in parser_cells
        if pc.get("value") is not None
    )
    if has_numeric_like:
        return True

    # String-only rows are often table/section headers and should not become parameters.
    return False


def _looks_like_section_header_label(label: str) -> bool:
    txt = (label or "").strip()
    if not txt:
        return True

    upper = txt.upper()
    keywords = (
        "STATEMENT",
        "MONTHS",
        "BY MONTH",
        "NOTES",
        "SUMMARY",
        "SCHEDULE",
        "ASSUMPTIONS",
        "CALCULATION",
    )
    if any(k in upper for k in keywords):
        return True

    if len(txt) <= 3:
        return True

    # All-caps labels with no digits are often section headers.
    letters = [ch for ch in txt if ch.isalpha()]
    if letters and all(ch.isupper() for ch in letters) and not any(ch.isdigit() for ch in txt):
        if len(txt.split()) <= 6:
            return True

    return False


def _has_in_sheet_dependents(field: dict[str, Any], parser: ExcelParser) -> bool:
    sheet = field["excel"]["sheet"]
    for c in field.get("cells", []):
        dep = parser.get_cell_dependents(sheet, c["cell"])
        if any(d["sheet"] == sheet for d in dep):
            return True
    return False


def _has_any_dependents(field: dict[str, Any], parser: ExcelParser) -> bool:
    sheet = field["excel"]["sheet"]
    for c in field.get("cells", []):
        dep = parser.get_cell_dependents(sheet, c["cell"])
        if dep:
            return True
    return False
