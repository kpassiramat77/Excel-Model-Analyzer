import base64
import io
import json
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches

import pandas as pd
import streamlit as st
from openai import OpenAI
from streamlit_agraph import agraph, Node, Edge, Config
from streamlit_float import float_init

from parser import ExcelParser
from vba_parser import VbaParser
from cell_utils import generate_cell_description
from docx_export import build_documentation, build_one_page_summary, generate_flow_diagram_image
from architecture_extractor import (
    build_machine_blueprint,
    render_human_blueprint_markdown,
)

# =============================================================================
# SAMPLE MODEL
# =============================================================================
_SAMPLE_FILE_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "Financial Projections Model v6.8.4.xlsx",
)
_LOGO_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "excel-analyzer-showcase-NMfEfDtSeMVg7SJXBsMfJj.jpg",
)


def _load_logo_base64() -> str:
    """Load logo as base64 for inline display. Returns empty string if file missing."""
    if not os.path.isfile(_LOGO_PATH):
        return ""
    with open(_LOGO_PATH, "rb") as f:
        return base64.b64encode(f.read()).decode("utf-8")


def _load_sample_file():
    """Load the sample Excel file as a file-like object for parsing."""
    if not os.path.isfile(_SAMPLE_FILE_PATH):
        return None
    with open(_SAMPLE_FILE_PATH, "rb") as f:
        data = f.read()
    buf = io.BytesIO(data)
    buf.name = "Financial Projections Model v6.8.4.xlsx"
    buf.size = len(data)
    return buf


# =============================================================================
# CACHED RESOURCE LOADERS
# =============================================================================

@st.cache_resource(show_spinner="Step 1 of 3: Parsing workbook...")
def _parse_workbook(_uploaded_file, file_key: str) -> ExcelParser:
    """Cache the parsed workbook so it survives Streamlit reruns."""
    _uploaded_file.seek(0)
    return ExcelParser(_uploaded_file)


@st.cache_resource
def _get_openai_client(api_key: str):
    """Singleton OpenAI client -- reuses HTTP connection pool across calls."""
    return OpenAI(api_key=api_key)


# =============================================================================
# API KEY FROM SECRETS
# =============================================================================
_OPENAI_API_KEY = st.secrets.get("OPENAI_API_KEY", "")

_AVAILABLE_MODELS = [
    "gpt-4.1-mini",
    "gpt-4.1-nano",
    "gpt-4.1",
    "gpt-4o-mini",
    "gpt-4o",
    "gpt-5-nano",
    "gpt-5-mini",
    "gpt-5",
    "gpt-5.1",
    "gpt-5.2",
]

if "selected_model" not in st.session_state:
    st.session_state.selected_model = _AVAILABLE_MODELS[0]


def _call_llm(system_msg: str, user_msg: str, max_tokens: int = 800) -> str:
    """Make an LLM call using the model chosen in the sidebar."""
    if not _OPENAI_API_KEY:
        return "[OpenAI API key not configured. Add OPENAI_API_KEY to .streamlit/secrets.toml]"
    try:
        client = _get_openai_client(_OPENAI_API_KEY)
        response = client.chat.completions.create(
            model=st.session_state.selected_model,
            messages=[
                {"role": "system", "content": system_msg},
                {"role": "user", "content": user_msg},
            ],
            temperature=0,
            max_completion_tokens=max_tokens,
        )
        return response.choices[0].message.content.strip()
    except Exception as e:
        return f"[LLM error: {e}]"


def _call_llm_chat(messages: list[dict[str, str]], max_tokens: int = 1200) -> str:
    """LLM call that accepts a full message list (for multi-turn chat)."""
    if not _OPENAI_API_KEY:
        return "[OpenAI API key not configured. Add OPENAI_API_KEY to .streamlit/secrets.toml]"
    try:
        client = _get_openai_client(_OPENAI_API_KEY)
        response = client.chat.completions.create(
            model=st.session_state.selected_model,
            messages=messages,
            temperature=0,
            max_completion_tokens=max_tokens,
        )
        return response.choices[0].message.content.strip()
    except Exception as e:
        return f"[LLM error: {e}]"


def _stream_llm_chat(messages: list[dict[str, str]], max_tokens: int = 1200):
    """Stream LLM response chunks for the chat -- yields text fragments."""
    if not _OPENAI_API_KEY:
        yield "[OpenAI API key not configured. Add OPENAI_API_KEY to .streamlit/secrets.toml]"
        return
    try:
        client = _get_openai_client(_OPENAI_API_KEY)
        stream = client.chat.completions.create(
            model=st.session_state.selected_model,
            messages=messages,
            temperature=0,
            max_completion_tokens=max_tokens,
            stream=True,
        )
        for chunk in stream:
            delta = chunk.choices[0].delta.content
            if delta:
                yield delta
    except Exception as e:
        yield f"[LLM error: {e}]"


import re as _re

def _resolve_mentioned_sheets(question: str, parser: ExcelParser) -> list[str]:
    """Detect which sheet names appear in the user's question (case-insensitive).

    Also scans for cell-style references like SHEET!A1 or 'SHEET'!A1.
    Returns a deduplicated list of canonical sheet names.
    """
    q_lower = question.lower()
    mentioned: list[str] = []

    for sn in parser.sheet_names:
        if sn.lower() in q_lower:
            mentioned.append(sn)

    ref_pattern = _re.compile(r"['\"]?([A-Za-z0-9_ -]+)['\"]?![A-Z]{1,3}\d+", _re.IGNORECASE)
    for m in ref_pattern.finditer(question):
        candidate = m.group(1).strip().strip("'\"")
        canonical = parser._sheet_name_by_lower.get(candidate.lower())
        if canonical and canonical not in mentioned:
            mentioned.append(canonical)

    return mentioned


# =============================================================================
# DEPENDENCY DIAGRAM HELPERS
# =============================================================================

_ROLE_META: dict[str, dict] = {
    "docs":         {"color": "#9e9e9e", "label": "Docs",                   "level": 0},
    "inputs":       {"color": "#43a047", "label": "Inputs & Assumptions",   "level": 1},
    "calculations": {"color": "#1565c0", "label": "Drivers & Calculations", "level": 2},
    "statements":   {"color": "#7b1fa2", "label": "Statements",             "level": 3},
    "outputs":      {"color": "#e65100", "label": "Outputs",                "level": 4},
}


def _build_graph_nodes(
    parser: ExcelParser,
    role_map: dict[str, str],
    include_sheets: set[str] | None = None,
) -> list[Node]:
    """Create agraph Nodes styled by role. If *include_sheets* is given, only those."""
    nodes: list[Node] = []
    for sn in parser.sheet_names:
        if include_sheets is not None and sn not in include_sheets:
            continue
        role = role_map.get(sn, "calculations")
        meta = _ROLE_META[role]
        cells = parser.cells_by_sheet.get(sn, [])
        formula_count = sum(1 for c in cells if c.get("formula"))
        cell_count = len(cells)
        size = 20 if role == "docs" else 28
        title = f"{sn}\nRole: {meta['label']}\nCells: {cell_count}  Formulas: {formula_count}"
        nodes.append(
            Node(
                id=sn,
                label=sn,
                size=size,
                color=meta["color"],
                level=meta["level"],
                font={"color": "#000000", "size": 12},
                title=title,
            )
        )
    return nodes


def _build_graph_edges(
    weighted_deps: list[dict],
    min_ref_count: int = 1,
    top_n_per_node: int | None = None,
    label_threshold: int = 50,
) -> list[Edge]:
    """Create agraph Edges from weighted dependency list with filtering."""
    filtered = [e for e in weighted_deps if e["ref_count"] >= min_ref_count]

    if top_n_per_node is not None:
        outgoing: dict[str, list[dict]] = {}
        incoming: dict[str, list[dict]] = {}
        for e in filtered:
            outgoing.setdefault(e["from"], []).append(e)
            incoming.setdefault(e["to"], []).append(e)

        keep: set[tuple[str, str]] = set()
        for edges_list in outgoing.values():
            for e in sorted(edges_list, key=lambda x: -x["ref_count"])[:top_n_per_node]:
                keep.add((e["from"], e["to"]))
        for edges_list in incoming.values():
            for e in sorted(edges_list, key=lambda x: -x["ref_count"])[:top_n_per_node]:
                keep.add((e["from"], e["to"]))
        filtered = [e for e in filtered if (e["from"], e["to"]) in keep]

    max_rc = max((e["ref_count"] for e in filtered), default=1)
    edges: list[Edge] = []
    for e in filtered:
        thickness = max(1.0, 6.0 * e["ref_count"] / max_rc)
        lbl = str(e["ref_count"]) if e["ref_count"] >= label_threshold else ""
        title = (
            f"{e['from']} → {e['to']}\n"
            f"References: {e['ref_count']}\n"
            f"Example: {e['example_formula'][:80]}"
        )
        edges.append(
            Edge(
                source=e["from"],
                target=e["to"],
                color="#888888",
                width=thickness,
                label=lbl,
                title=title,
            )
        )
    return edges


def _get_focus_neighborhood(
    weighted_deps: list[dict],
    focus_sheet: str,
) -> tuple[set[str], list[dict]]:
    """Return the set of sheets and edge dicts in the 1-hop neighborhood of *focus_sheet*."""
    neighbors: set[str] = {focus_sheet}
    relevant: list[dict] = []
    for e in weighted_deps:
        if e["from"] == focus_sheet or e["to"] == focus_sheet:
            neighbors.add(e["from"])
            neighbors.add(e["to"])
            relevant.append(e)
    return neighbors, relevant


def _render_dependency_diagram(parser: ExcelParser) -> None:
    """Full dependency diagram UI with three modes."""

    role_map = parser.classify_sheets_v2()
    weighted_deps = parser.get_weighted_dependencies()
    max_ref = max((e["ref_count"] for e in weighted_deps), default=0)

    if not weighted_deps:
        st.info("No cross-sheet dependencies found in this workbook.")
        return

    # --- session state for focus ---
    if "dep_focus_sheet" not in st.session_state:
        st.session_state.dep_focus_sheet = None

    # --- view selector ---
    view = st.radio(
        "View mode",
        ["Business Flow", "Strength Filter", "Focus"],
        horizontal=True,
        key="dep_view_mode",
    )

    # =====================================================================
    # BUSINESS FLOW VIEW
    # =====================================================================
    if view == "Business Flow":
        st.session_state.dep_focus_sheet = None

        backbone = st.toggle("Backbone only (top 10 sheets)", value=True, key="dep_backbone")

        if backbone:
            total_refs: dict[str, int] = {}
            for e in weighted_deps:
                total_refs[e["from"]] = total_refs.get(e["from"], 0) + e["ref_count"]
                total_refs[e["to"]] = total_refs.get(e["to"], 0) + e["ref_count"]
            top_sheets = set(
                s for s, _ in sorted(total_refs.items(), key=lambda x: -x[1])[:10]
            )
            deps_subset = [e for e in weighted_deps if e["from"] in top_sheets and e["to"] in top_sheets]
            nodes = _build_graph_nodes(parser, role_map, include_sheets=top_sheets)
            edges = _build_graph_edges(deps_subset, min_ref_count=1, top_n_per_node=5, label_threshold=50)
        else:
            nodes = _build_graph_nodes(parser, role_map)
            edges = _build_graph_edges(weighted_deps, min_ref_count=10, top_n_per_node=5, label_threshold=50)

        config = Config(
            width=800,
            height=500,
            directed=True,
            physics=False,
            hierarchical=True,
            nodeHighlightBehavior=True,
            highlightColor="#F7A7A6",
            collapsible=False,
            node={"labelProperty": "label"},
            link={"labelProperty": "label", "renderLabel": True},
        )
        clicked = agraph(nodes=nodes, edges=edges, config=config)
        if clicked:
            st.session_state.dep_focus_sheet = clicked

    # =====================================================================
    # STRENGTH FILTER VIEW
    # =====================================================================
    elif view == "Strength Filter":
        st.session_state.dep_focus_sheet = None

        default_val = min(10, max_ref)
        threshold = st.slider(
            "Minimum reference count per edge",
            min_value=1,
            max_value=max(max_ref, 1),
            value=default_val,
            key="dep_strength_slider",
        )
        visible_count = sum(1 for e in weighted_deps if e["ref_count"] >= threshold)
        st.caption(f"{visible_count} edges visible (of {len(weighted_deps)} total)")

        if visible_count == 0:
            st.warning("No edges meet this threshold. Lower the slider.")
        else:
            nodes = _build_graph_nodes(parser, role_map)
            edges = _build_graph_edges(weighted_deps, min_ref_count=threshold, label_threshold=50)
            config = Config(
                width=800,
                height=500,
                directed=True,
                physics=False,
                hierarchical=True,
                nodeHighlightBehavior=True,
                highlightColor="#F7A7A6",
                collapsible=False,
                node={"labelProperty": "label"},
                link={"labelProperty": "label", "renderLabel": True},
            )
            clicked = agraph(nodes=nodes, edges=edges, config=config)
            if clicked:
                st.session_state.dep_focus_sheet = clicked

    # =====================================================================
    # FOCUS VIEW
    # =====================================================================
    else:
        focus_options = ["(none)"] + list(parser.sheet_names)
        current_idx = 0
        if st.session_state.dep_focus_sheet in parser.sheet_names:
            current_idx = focus_options.index(st.session_state.dep_focus_sheet)
        chosen = st.selectbox(
            "Select a sheet to focus on",
            focus_options,
            index=current_idx,
            key="dep_focus_select",
        )
        if chosen != "(none)":
            st.session_state.dep_focus_sheet = chosen
        else:
            st.session_state.dep_focus_sheet = None

        if st.session_state.dep_focus_sheet:
            focus = st.session_state.dep_focus_sheet
            neighbor_set, neighbor_edges = _get_focus_neighborhood(weighted_deps, focus)
            if not neighbor_edges:
                st.info(f"**{focus}** has no cross-sheet dependencies.")
            else:
                nodes = _build_graph_nodes(parser, role_map, include_sheets=neighbor_set)
                edges = _build_graph_edges(neighbor_edges, min_ref_count=1, label_threshold=0)
                config = Config(
                    width=800,
                    height=450,
                    directed=True,
                    physics=False,
                    hierarchical=True,
                    nodeHighlightBehavior=True,
                    highlightColor="#F7A7A6",
                    collapsible=False,
                    node={"labelProperty": "label"},
                    link={"labelProperty": "label", "renderLabel": True},
                )
                agraph(nodes=nodes, edges=edges, config=config)

                upstream = [e for e in neighbor_edges if e["to"] == focus]
                downstream = [e for e in neighbor_edges if e["from"] == focus]
                c1, c2 = st.columns(2)
                with c1:
                    st.markdown(f"**Upstream ({len(upstream)})**")
                    for e in sorted(upstream, key=lambda x: -x["ref_count"]):
                        st.write(f"← {e['from']}  ({e['ref_count']} refs)")
                with c2:
                    st.markdown(f"**Downstream ({len(downstream)})**")
                    for e in sorted(downstream, key=lambda x: -x["ref_count"]):
                        st.write(f"→ {e['to']}  ({e['ref_count']} refs)")
        else:
            st.info("Pick a sheet above or click a node in Business Flow / Strength Filter to focus.")

    # --- legend ---
    legend_items = "  ".join(
        f'<span style="display:inline-flex;align-items:center;margin-right:14px;">'
        f'<span style="width:12px;height:12px;border-radius:3px;background:{m["color"]};'
        f'display:inline-block;margin-right:4px;"></span>{m["label"]}</span>'
        for m in _ROLE_META.values()
    )
    st.markdown(
        f'<div style="font-size:13px;margin-top:8px;">{legend_items}</div>',
        unsafe_allow_html=True,
    )


def generate_model_summary(parser: ExcelParser) -> str:
    """LLM: 3-4 sentence plain-English summary of what the model does."""
    context = parser.get_llm_context()
    return _call_llm(
        system_msg="You are a business analyst explaining Excel models in plain English.",
        user_msg=(
            "You are given the structure of an Excel workbook. Based on the sheet names, "
            "column headers, and named ranges below, write a 3-4 sentence summary explaining "
            "what this model does in business terms.\n\n"
            "Do not mention cells or formulas. Explain it as if describing the model to a "
            "non-technical manager.\n\n"
            f"{context}"
        ),
        max_tokens=300,
    )


def generate_business_goal(parser: ExcelParser) -> str:
    """LLM: 1-2 sentences stating the business purpose of the model."""
    context = parser.get_llm_context()
    return _call_llm(
        system_msg="You are a business analyst. Be concise and direct.",
        user_msg=(
            "Based on the Excel workbook structure below, write 1-2 sentences stating "
            "the business goal or purpose of this model. Examples: 'This model projects "
            "5-year revenue and EBITDA for budget planning.' or 'This model calculates "
            "premium rates by exposure and loss trends.' Use business language, not "
            "technical jargon.\n\n"
            f"{context}"
        ),
        max_tokens=150,
    )


def generate_user_guide(
    parser: ExcelParser,
    ordered_groups: list[str],
    group_lookup: dict[str, list[str]],
    classification: dict[str, list[str]],
    blueprint: dict,
) -> str:
    """LLM: step-by-step user guide for how to use the Excel model."""
    input_sheets = ", ".join(classification.get("input", [])) or "N/A"
    output_sheets = ", ".join(classification.get("output", [])) or "N/A"
    params = blueprint.get("parameters", [])[:15]
    param_list = ", ".join(p.get("label", "") for p in params if p.get("label")) or "N/A"
    flow_desc = " → ".join(ordered_groups) if ordered_groups else "N/A"

    context = parser.get_walkthrough_context()
    return _call_llm(
        system_msg="You are writing a user guide for business users. Use numbered steps. Be practical and specific.",
        user_msg=(
            "Based on the workbook structure below, write a short USER GUIDE (4-7 numbered steps) "
            "that walks a new user through how to use this Excel model. Each step should be actionable "
            "and mention specific sheet names where relevant.\n\n"
            "Use this structure:\n"
            "- Step 1: What to enter first (inputs/assumptions)\n"
            "- Steps 2–4: What happens in the middle (calculations – user may not need to edit)\n"
            "- Final step: Where to find the outputs and what to review\n\n"
            f"Input sheets: {input_sheets}\n"
            f"Output sheets: {output_sheets}\n"
            f"Flow: {flow_desc}\n"
            f"Key assumptions (examples): {param_list}\n\n"
            f"WORKBOOK STRUCTURE:\n{context}\n\n"
            "Return ONLY the user guide text, no headers or markdown. Use numbered format: 1. ... 2. ..."
        ),
        max_tokens=500,
    )


def generate_group_narratives(parser: ExcelParser, sheet_groups: dict) -> dict[str, str]:
    """LLM: generate a 2-3 sentence narrative for each group of sheets.
    
    Returns dict mapping group name to its narrative description.
    """
    context = parser.get_walkthrough_context()
    group_list = "\n".join(
        f"- {g['name']}: {', '.join(g['sheets'])}"
        for g in sheet_groups.get("groups", [])
    )
    raw = _call_llm(
        system_msg="You are a senior business analyst. Respond ONLY with valid JSON.",
        user_msg=(
            "You are given an Excel workbook's structure and its sheets grouped by business "
            "function. For each group, write 2-3 sentences explaining what those sheets do "
            "together in the model. Mention each sheet name and explain its role. Write as if "
            "explaining to a new team member. Do not mention cell addresses.\n\n"
            f"GROUPS:\n{group_list}\n\n"
            f"WORKBOOK STRUCTURE:\n{context}\n\n"
            'Return ONLY valid JSON: {"Group Name": "description", ...}'
        ),
        max_tokens=1200,
    )
    try:
        cleaned = raw.strip()
        if cleaned.startswith("```"):
            cleaned = cleaned.split("\n", 1)[1]
            if cleaned.endswith("```"):
                cleaned = cleaned[:-3]
        parsed = json.loads(cleaned)
        return parsed if isinstance(parsed, dict) else {}
    except (json.JSONDecodeError, IndexError):
        return {}


def generate_sheet_summaries(parser: ExcelParser) -> dict[str, str]:
    """LLM: generate a 1-2 sentence summary for each sheet.
    
    Returns dict mapping sheet name to its summary.
    """
    per_sheet_context = "\n\n".join(
        parser.get_sheet_summary_context(s) for s in parser.sheet_names
    )
    raw = _call_llm(
        system_msg="You are a senior business analyst. Respond ONLY with valid JSON.",
        user_msg=(
            "You are given details about each sheet in an Excel workbook. For each sheet, "
            "write 1-2 sentences explaining what the sheet does and how it fits in the model. "
            "Mention the key rows/columns. Do not mention cell addresses. Write in plain English.\n\n"
            f"{per_sheet_context}\n\n"
            'Return ONLY valid JSON: {"SheetName": "summary", ...}'
        ),
        max_tokens=1500,
    )
    try:
        cleaned = raw.strip()
        if cleaned.startswith("```"):
            cleaned = cleaned.split("\n", 1)[1]
            if cleaned.endswith("```"):
                cleaned = cleaned[:-3]
        parsed = json.loads(cleaned)
        return parsed if isinstance(parsed, dict) else {}
    except (json.JSONDecodeError, IndexError):
        return {}


def generate_sheet_groups(parser: ExcelParser) -> dict | None:
    """LLM: group sheets into 3-6 business categories and describe flow between them.
    
    Returns a dict like:
        {"groups": [{"name": "Revenue", "sheets": ["REV_1", "REV_2"]}, ...],
         "flow": [["Revenue", "Expenses"], ["Expenses", "Financial Statements"], ...]}
    Or None if the LLM call fails.
    """
    context = parser.get_walkthrough_context()
    raw = _call_llm(
        system_msg=(
            "You are a business analyst. You respond ONLY with valid JSON, no markdown, "
            "no explanation, no code fences."
        ),
        user_msg=(
            "You are given the structure of an Excel workbook including sheet names, their "
            "column headers, row labels, and dependencies.\n\n"
            "Group these sheets into 3-6 business categories. Each group should have a short "
            "business label (e.g., 'Revenue & Sales', 'Operating Costs', 'Financial Statements'). "
            "Then describe how the groups connect to each other (the data flow).\n\n"
            "Return ONLY valid JSON in this exact format (no markdown, no code fences):\n"
            '{"groups": [{"name": "Group Name", "sheets": ["Sheet1", "Sheet2"]}, ...], '
            '"flow": [["Source Group", "Target Group"], ...]}\n\n'
            f"{context}"
        ),
        max_tokens=600,
    )
    try:
        cleaned = raw.strip()
        if cleaned.startswith("```"):
            cleaned = cleaned.split("\n", 1)[1]
            if cleaned.endswith("```"):
                cleaned = cleaned[:-3]
        return json.loads(cleaned)
    except (json.JSONDecodeError, IndexError):
        return None


def _generate_sheet_connection_diagram(
    sheet_name: str, feeds_from: list[str], feeds_into: list[str]
) -> bytes | None:
    """Render a small horizontal connection diagram and return PNG bytes.

    Layout:  [predecessors] --> [ THIS SHEET ] --> [successors]
    Returns None if the sheet is isolated (no connections).
    """
    if not feeds_from and not feeds_into:
        return None

    left_count = max(len(feeds_from), 1)
    right_count = max(len(feeds_into), 1)
    row_count = max(left_count, right_count)

    fig_h = max(1.6, row_count * 0.55 + 0.6)
    fig, ax = plt.subplots(figsize=(7, fig_h))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, fig_h)
    ax.axis("off")

    center_x, center_y = 5, fig_h / 2
    box_w, box_h = 2.2, 0.7

    center_rect = mpatches.FancyBboxPatch(
        (center_x - box_w / 2, center_y - box_h / 2), box_w, box_h,
        boxstyle="round,pad=0.12", facecolor="#e3f2fd",
        edgecolor="#4a6cf7", linewidth=2,
    )
    ax.add_patch(center_rect)
    ax.text(center_x, center_y, sheet_name, ha="center", va="center",
            fontsize=10, fontweight="bold", color="#1565c0")

    def _draw_side_boxes(names, x_anchor, is_left):
        if not names:
            return
        total_h = len(names) * 0.5 + (len(names) - 1) * 0.08
        start_y = center_y + total_h / 2 - 0.25
        sm_w, sm_h = 1.6, 0.42
        for i, name in enumerate(names):
            y = start_y - i * 0.58
            fill = "#e8f5e9" if is_left else "#fff3e0"
            edge = "#43a047" if is_left else "#fb8c00"
            txt_c = "#2e7d32" if is_left else "#e65100"
            rx = x_anchor - sm_w / 2
            rect = mpatches.FancyBboxPatch(
                (rx, y - sm_h / 2), sm_w, sm_h,
                boxstyle="round,pad=0.08", facecolor=fill,
                edgecolor=edge, linewidth=1.2,
            )
            ax.add_patch(rect)
            label = name if len(name) <= 14 else name[:12] + ".."
            ax.text(x_anchor, y, label, ha="center", va="center",
                    fontsize=7.5, fontweight="600", color=txt_c)
            if is_left:
                ax.annotate(
                    "", xy=(center_x - box_w / 2 - 0.05, center_y),
                    xytext=(x_anchor + sm_w / 2 + 0.05, y),
                    arrowprops=dict(arrowstyle="->", color="#90a4ae", lw=1.3),
                )
            else:
                ax.annotate(
                    "", xy=(x_anchor - sm_w / 2 - 0.05, y),
                    xytext=(center_x + box_w / 2 + 0.05, center_y),
                    arrowprops=dict(arrowstyle="->", color="#90a4ae", lw=1.3),
                )

    _draw_side_boxes(feeds_from, 1.5, is_left=True)
    _draw_side_boxes(feeds_into, 8.5, is_left=False)

    plt.tight_layout(pad=0.2)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=150, bbox_inches="tight",
                facecolor="#0d1520", edgecolor="none")
    plt.close(fig)
    buf.seek(0)
    return buf.read()


def generate_sheet_structure_narrative(
    parser: ExcelParser, sheet_name: str, structure: dict, connections: dict
) -> str:
    """LLM: explain the internal flow of a single sheet in 2-3 sentences."""
    input_labels = [r["label"] for r in structure["input_rows"] if r["label"]][:10]
    output_labels = [r["label"] for r in structure["output_rows"] if r["label"]][:10]
    calc_count = len(structure["calculation_rows"])

    feeds_from = connections["feeds_from"]
    feeds_into = connections["feeds_into"]

    context = (
        f"Sheet: {sheet_name}\n"
        f"Input values ({len(structure['input_rows'])}): {', '.join(input_labels) or '(none with labels)'}\n"
        f"Calculation cells: {calc_count}\n"
        f"Output values ({len(structure['output_rows'])}): {', '.join(output_labels) or '(none with labels)'}\n"
        f"Pulls data from sheets: {', '.join(feeds_from) or 'none (standalone)'}\n"
        f"Results used by sheets: {', '.join(feeds_into) or 'none (final output)'}\n"
    )

    return _call_llm(
        system_msg="You are a business analyst explaining Excel sheets in plain English.",
        user_msg=(
            "You are given the internal structure of one Excel sheet. "
            "Write 2-3 sentences explaining the internal flow of this sheet -- "
            "what goes in, what gets calculated, and what comes out. "
            "Use the actual row labels. Do not mention cell addresses.\n\n"
            f"{context}"
        ),
        max_tokens=250,
    )


def _render_sheet_cell_table(
    parser: ExcelParser,
    sheet_name: str,
    key_suffix: str = "",
    sheet_summary: str = "",
) -> None:
    """Render a sheet's cell table with humanized formulas and inline cell details."""
    if sheet_summary:
        st.markdown(
            f'<p style="color: #8b949e; font-size: 0.95em; margin-bottom: 12px;">{sheet_summary}</p>',
            unsafe_allow_html=True,
        )

    # ----- NEW: Sheet-level deep dive layers -----
    connections = parser.get_sheet_connections(sheet_name)
    structure = parser.get_sheet_internal_structure(sheet_name)

    # Layer 1: Mini connection diagram
    diagram_bytes = _generate_sheet_connection_diagram(
        sheet_name, connections["feeds_from"], connections["feeds_into"]
    )
    if diagram_bytes:
        st.image(diagram_bytes, width=st.session_state.get("diagram_zoom", 600))

    # Layer 2: Internal row grouping badges
    n_in = len(structure["input_rows"])
    n_calc = len(structure["calculation_rows"])
    n_out = len(structure["output_rows"])

    badges_html = (
        f'<div style="display:flex; gap:12px; flex-wrap:wrap; margin:8px 0 4px 0;">'
        f'<span style="background:rgba(35,134,54,0.25); color:#3fb950; padding:4px 10px; '
        f'border-radius:8px; font-size:12px; font-weight:600; border:1px solid #238636;">'
        f'{n_in} Input</span>'
        f'<span style="background:rgba(56,139,253,0.25); color:#58a6ff; padding:4px 10px; '
        f'border-radius:8px; font-size:12px; font-weight:600; border:1px solid #1f6feb;">'
        f'{n_calc} Calculation</span>'
        f'<span style="background:rgba(210,153,34,0.25); color:#d4a72c; padding:4px 10px; '
        f'border-radius:8px; font-size:12px; font-weight:600; border:1px solid #9e6a03;">'
        f'{n_out} Output</span>'
        f'</div>'
    )
    st.markdown(badges_html, unsafe_allow_html=True)

    input_labels = [r["label"] for r in structure["input_rows"] if r["label"]][:8]
    output_labels = [r["label"] for r in structure["output_rows"] if r["label"]][:8]
    detail_parts = []
    if input_labels:
        detail_parts.append(f'<b style="color:#3fb950;">Inputs:</b> {", ".join(input_labels)}')
    if output_labels:
        detail_parts.append(f'<b style="color:#d4a72c;">Outputs:</b> {", ".join(output_labels)}')
    if detail_parts:
        st.markdown(
            f'<p style="font-size:12px; color:#8b949e; margin:0 0 8px 0;">'
            f'{" &nbsp;|&nbsp; ".join(detail_parts)}</p>',
            unsafe_allow_html=True,
        )

    # Layer 3: LLM structure narrative (cached per sheet)
    _cache = st.session_state.get("llm_cache", {})
    narr_key = f"sheet_narrative_{sheet_name}"
    if narr_key not in _cache:
        _cache[narr_key] = generate_sheet_structure_narrative(parser, sheet_name, structure, connections)
        st.session_state.llm_cache = _cache
    narrative = _cache[narr_key]
    if narrative and not narrative.startswith("["):
        st.markdown(
        f'<div style="background: #161b22; border-left: 4px solid #58a6ff; border: 1px solid #21262d; padding: 12px 16px; '
        f'border-radius: 8px; font-size: 14px; color: #b1bac4; line-height: 1.65; margin-bottom: 12px;">'
            f'{narrative}</div>',
            unsafe_allow_html=True,
        )

    st.markdown("---")

    # ----- Existing: Cell table -----
    cells = parser.cells_by_sheet.get(sheet_name, [])
    if not cells:
        tb = getattr(parser, "textbox_content", {}).get(sheet_name, [])
        if tb:
            st.markdown(
                '<p style="font-size: 12px; font-weight: 600; color: #58a6ff; '
                'margin-bottom: 4px;">Text box content found on this sheet:</p>',
                unsafe_allow_html=True,
            )
            st.markdown(
                '<div style="background: #161b22; border-left: 4px solid #58a6ff; border: 1px solid #21262d; '
                'padding: 12px 16px; border-radius: 8px; font-size: 14px; '
                'color: #b1bac4; line-height: 1.7; white-space: pre-wrap;">'
                + "<br>".join(tb)
                + '</div>',
                unsafe_allow_html=True,
            )
        else:
            st.caption("No cells found in this sheet.")
        return

    # Build table rows with humanized formulas
    rows = []
    for c in cells:
        formula = c.get("formula", "")
        human_formula = parser.humanize_formula(sheet_name, formula) if formula else ""

        # Build inline detail string
        prec = parser.get_cell_precedents(sheet_name, c["address"])
        deps = parser.get_cell_dependents(sheet_name, c["address"])
        detail_parts = []
        if prec:
            prec_str = ", ".join(f"{p['sheet']}!{p['address']}" for p in prec[:4])
            if len(prec) > 4:
                prec_str += f" +{len(prec)-4} more"
            detail_parts.append(f"Depends on: {prec_str}")
        if deps:
            deps_str = ", ".join(f"{d['sheet']}!{d['address']}" for d in deps[:4])
            if len(deps) > 4:
                deps_str += f" +{len(deps)-4} more"
            detail_parts.append(f"Used by: {deps_str}")

        desc = _generate_cell_description(c, prec)

        rows.append({
            "Cell": c["address"],
            "Row Label": c.get("row_label", ""),
            "Type": c.get("classification", ""),
            "Pattern": c.get("pattern", ""),
            "Readable Formula": human_formula,
            "Plain English": desc,
            "Dependencies": " | ".join(detail_parts) if detail_parts else "",
        })

    details_df = pd.DataFrame(rows)

    # Summary line
    type_counts = details_df["Type"].value_counts().to_dict()
    summary_parts = [f"{len(details_df)} cells"]
    for t in ["Input", "Calculation", "Lookup", "Label"]:
        if type_counts.get(t, 0) > 0:
            summary_parts.append(f"{type_counts[t]} {t}")
    deps_of_sheet = parser.get_sheet_dependencies().get(sheet_name, [])
    if deps_of_sheet:
        summary_parts.append(f"References: {', '.join(deps_of_sheet)}")
    st.caption(" · ".join(summary_parts))

    fc1, fc2, fc3 = st.columns([2, 1, 1])
    with fc1:
        search = st.text_input("Search", placeholder="Search...", key=f"search_{sheet_name}_{key_suffix}")
    with fc2:
        types = ["All"] + sorted(details_df["Type"].unique().tolist())
        type_f = st.selectbox("Type", types, key=f"type_{sheet_name}_{key_suffix}")
    with fc3:
        formulas_f = st.checkbox("Formulas only", key=f"formulas_{sheet_name}_{key_suffix}")

    filtered = details_df.copy()
    if search:
        sl = search.lower()
        mask = (
            filtered["Cell"].str.lower().str.contains(sl, na=False) |
            filtered["Row Label"].str.lower().str.contains(sl, na=False) |
            filtered["Readable Formula"].str.lower().str.contains(sl, na=False)
        )
        filtered = filtered[mask]
    if type_f != "All":
        filtered = filtered[filtered["Type"] == type_f]
    if formulas_f:
        filtered = filtered[filtered["Readable Formula"].str.len() > 0]

    st.caption(f"Showing {len(filtered)} of {len(details_df)} cells")
    st.dataframe(filtered, use_container_width=True, hide_index=True)


def _generate_cell_description(cell_data: dict, precedents: list) -> str:
    """Thin wrapper around the shared utility for backward compatibility."""
    return generate_cell_description(cell_data, precedents)


# =============================================================================
# PAGE CONFIG
# =============================================================================
st.set_page_config(page_title="Excel Model Explorer", layout="wide", page_icon="📊")

# Page-level styling (dark theme - darker blue, warmer and more user-friendly)
st.markdown("""
<style>
    .stApp { 
        background: linear-gradient(180deg, #0d1520 0%, #0a0f18 100%);
    }
    section[data-testid="stSidebar"] { 
        background: linear-gradient(180deg, #161b22 0%, #0d1520 100%);
        border-right: 1px solid #21262d;
    }
    h1 { 
        color: #f0f6fc !important; 
        font-weight: 600;
        letter-spacing: -0.02em;
    }
    h2, h3 { 
        color: #c9d1d9 !important; 
        font-weight: 600;
        border-bottom: 1px solid #21262d;
        padding-bottom: 6px;
        margin-top: 1.5em;
    }
    .stMarkdown p { color: #b1bac4; line-height: 1.6; }
    .stCaption { color: #8b949e !important; }
    .section-label {
        font-size: 11px; text-transform: uppercase; letter-spacing: 1.5px;
        color: #58a6ff; font-weight: 600; margin-bottom: 4px;
    }
    div[data-testid="stExpander"] {
        background: #161b22;
        border: 1px solid #21262d;
        border-radius: 8px;
    }
    .stSuccess { background: rgba(35, 134, 54, 0.15) !important; border-left: 4px solid #3fb950; }
    .stWarning { background: rgba(210, 153, 34, 0.15) !important; border-left: 4px solid #d4a72c; }
    .stInfo { background: rgba(56, 139, 253, 0.15) !important; border-left: 4px solid #58a6ff; }
</style>
""", unsafe_allow_html=True)

float_init()

if "chat_history" not in st.session_state:
    st.session_state.chat_history = []
if "llm_cache" not in st.session_state:
    st.session_state.llm_cache = {}
if "cached_file_key" not in st.session_state:
    st.session_state.cached_file_key = None
if "chat_open" not in st.session_state:
    st.session_state.chat_open = False
if "using_sample" not in st.session_state:
    st.session_state.using_sample = False

# =============================================================================
# WELCOME & VALUE PROPOSITION
# =============================================================================
_logo_b64 = _load_logo_base64()
if _logo_b64:
    st.markdown(
        '<div style="display: flex; align-items: center; gap: 16px; margin-bottom: 4px;">'
        f'<img src="data:image/jpeg;base64,{_logo_b64}" alt="Excel Model Explorer" '
        'style="height: 44px; width: auto; object-fit: contain; border-radius: 6px; flex-shrink: 0;" />'
        '<h1 style="margin: 0; font-size: 2rem; font-weight: 600; letter-spacing: -0.02em; '
        'color: #f0f6fc; line-height: 1.2;">Excel Model Explorer</h1>'
        '</div>',
        unsafe_allow_html=True,
    )
else:
    st.title("Excel Model Explorer")
st.markdown(
    '<p style="font-size: 17px; color: #58a6ff; font-weight: 500; margin-bottom: 6px;">Understand complex Excel rating models in minutes.</p>'
    '<p style="font-size: 14px; color: #b1bac4; line-height: 1.6; margin-bottom: 8px;">'
    'Generate documentation and identify gaps automatically. '
    'This tool helps teams analyze Excel-based rating models and generate clear documentation, '
    'summaries, and review points—especially when documentation is missing or the original model owner is unavailable.</p>'
    '<p style="font-size: 12px; color: #8b949e;">No account needed. Files processed locally. Analysis typically takes 30–60 seconds.</p>',
    unsafe_allow_html=True,
)

st.markdown("---")
st.markdown(
    '<p style="font-size: 13px; font-weight: 600; color: #8b949e; margin-bottom: 12px;">Why this matters</p>'
    '<div style="display: flex; flex-wrap: wrap; gap: 16px; margin-bottom: 8px;">'
    '<span style="background: rgba(56,139,253,0.15); color: #58a6ff; padding: 8px 14px; border-radius: 8px; font-size: 13px; border: 1px solid rgba(56,139,253,0.3);">✓ Speeds up model understanding</span>'
    '<span style="background: rgba(35,134,54,0.15); color: #3fb950; padding: 8px 14px; border-radius: 8px; font-size: 13px; border: 1px solid rgba(35,134,54,0.3);">✓ Reduces dependency on a single expert</span>'
    '<span style="background: rgba(210,153,34,0.15); color: #d4a72c; padding: 8px 14px; border-radius: 8px; font-size: 13px; border: 1px solid rgba(210,153,34,0.3);">✓ Supports model validation and review</span>'
    '<span style="background: rgba(163,113,247,0.15); color: #a371f7; padding: 8px 14px; border-radius: 8px; font-size: 13px; border: 1px solid rgba(163,113,247,0.3);">✓ Helps document legacy Excel models faster</span>'
    '</div>',
    unsafe_allow_html=True,
)
st.markdown("---")

# =============================================================================
# UPLOAD
# =============================================================================
st.header("Upload Excel Model")

# Try with sample or upload
uploaded_files = st.file_uploader(
    "Upload Excel file(s)",
    type=["xlsx", "xlsm", "xls"],
    accept_multiple_files=True,
    help="Supported formats: .xlsx, .xlsm (Excel with macros), .xls (legacy Excel). Upload up to 10 files.",
)

# If user uploaded via widget, clear sample mode
if uploaded_files:
    st.session_state.using_sample = False

# Try with sample or download sample
sample_available = os.path.isfile(_SAMPLE_FILE_PATH)
if sample_available:
    sample_col1, sample_col2 = st.columns(2)
    with sample_col1:
        if not uploaded_files and st.button("Try with sample", type="secondary", use_container_width=True):
            st.session_state.using_sample = True
            st.rerun()
    with sample_col2:
        with open(_SAMPLE_FILE_PATH, "rb") as f:
            sample_bytes = f.read()
        st.download_button(
            "Download sample model",
            data=sample_bytes,
            file_name="Financial Projections Model v6.8.4.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="dl_sample",
        )

if st.session_state.get("using_sample") and not uploaded_files:
    sample_file = _load_sample_file()
    if sample_file:
        uploaded_files = [sample_file]
        st.info("Using sample model: **Financial Projections Model v6.8.4.xlsx**. Upload a file above to analyze your own.")

if uploaded_files:
    if len(uploaded_files) > 10:
        st.warning("Maximum 10 files allowed. Only the first 10 will be analyzed.")
        uploaded_files = uploaded_files[:10]

    if len(uploaded_files) > 1:
        file_names = [f.name for f in uploaded_files]
        selected_file_name = st.selectbox("Select file to analyze", file_names)
        uploaded_file = next(f for f in uploaded_files if f.name == selected_file_name)
        st.info(f"Analyzing {len(uploaded_files)} file(s). Currently viewing: **{selected_file_name}**")
    else:
        uploaded_file = uploaded_files[0]

if uploaded_files and uploaded_file is not None:
    file_key = uploaded_file.name + "_" + str(uploaded_file.size)

    try:
        parser = _parse_workbook(uploaded_file, file_key)
    except Exception as exc:
        st.error(f"Failed to parse workbook: {exc}")
        st.stop()

    st.success(f"Successfully parsed: {uploaded_file.name}")

    if st.session_state.cached_file_key != file_key:
        st.session_state.llm_cache = {}
        st.session_state.chat_history = []
        st.session_state.cached_file_key = file_key

    # =========================================================================
    # SIDEBAR (model selector hidden; uses default _AVAILABLE_MODELS[0])
    # =========================================================================
    with st.sidebar:
        st.caption("Diagram zoom")
        st.session_state.diagram_zoom = st.select_slider(
            "Diagram size",
            options=[300, 400, 500, 600, 700, 800],
            value=st.session_state.get("diagram_zoom", 600),
            format_func=lambda x: {300: "XS", 400: "S", 500: "M", 600: "L", 700: "XL", 800: "Full"}[x],
            key="diagram_zoom_slider",
            label_visibility="collapsed",
        )
        st.markdown("---")

    prev_model = st.session_state.get("_cached_model")
    if prev_model and prev_model != st.session_state.selected_model:
        st.session_state.llm_cache = {}
        st.session_state.chat_history = []
        st.toast(f"Switched to **{st.session_state.selected_model}** — regenerating answers...")
    st.session_state._cached_model = st.session_state.selected_model

    _cache = st.session_state.llm_cache

    # =========================================================================
    # Business Summary
    # =========================================================================
    st.markdown("---")
    st.header("Business Summary")

    if "model_summary" not in _cache:
        with st.spinner("Step 2 of 3: Generating model summary..."):
            _cache["model_summary"] = generate_model_summary(parser)
            _cache["business_goal"] = generate_business_goal(parser)
    model_summary = _cache["model_summary"]
    business_goal = _cache.get("business_goal", "")

    st.markdown(
        f'<div style="background: linear-gradient(135deg, #161b22 0%, #1c2128 100%); border-radius: 12px; padding: 24px 28px; '
        f'border: 1px solid #21262d; border-left: 4px solid #58a6ff; box-shadow: 0 2px 8px rgba(0,0,0,0.25); '
        f'line-height: 1.7; font-size: 15px; color: #f0f6fc;">'
        f'{model_summary}</div>',
        unsafe_allow_html=True,
    )

    if business_goal:
        st.markdown(
            f'<div style="background: #161b22; border-radius: 8px; padding: 16px 20px; margin-top: 12px; '
            f'border: 1px solid #21262d; border-left: 3px solid #3fb950;">'
            f'<span style="font-size: 12px; color: #8b949e; text-transform: uppercase; letter-spacing: 0.5px;">Business goal</span>'
            f'<p style="margin: 6px 0 0 0; font-size: 14px; color: #f0f6fc; line-height: 1.5;">{business_goal}</p>'
            f'</div>',
            unsafe_allow_html=True,
        )

    all_findings = parser.get_key_findings()
    non_warning_findings = [f.replace("⚠️ ", "") for f in all_findings if not f.startswith("⚠️")]
    if non_warning_findings:
        st.caption("Key structure: " + " · ".join(non_warning_findings[:5]))

    # Confidence indicator (blueprint built in Step 3)
    blueprint = _cache.get("machine_blueprint")
    if not blueprint:
        blueprint = build_machine_blueprint(parser)
        _cache["machine_blueprint"] = blueprint
        st.session_state.llm_cache = _cache
    health = parser.calculate_model_health()
    diag = blueprint.get("diagnostics", {})
    ambiguous = len(diag.get("ambiguous_rows", []))
    score = health.get("score", 100)
    param_count = len(blueprint.get("parameters", []))

    # Tighter confidence logic: High = strong structure + no ambiguity; Low = weak or many ambiguous
    if score >= 80 and ambiguous == 0:
        conf_label, conf_color = "High", "#3fb950"
    elif score >= 60 and ambiguous < 8:
        conf_label, conf_color = "Medium", "#d4a72c"
    else:
        conf_label, conf_color = "Low", "#f85149"

    # Badge-style display with clearer wording
    conf_badge = (
        f'<span style="display:inline-block;background:rgba(0,0,0,0.2);color:{conf_color};'
        f'font-weight:600;font-size:13px;padding:6px 12px;border-radius:8px;'
        f'border:1px solid {conf_color}40;">Confidence: {conf_label}</span>'
    )
    param_badge = (
        f'<span style="display:inline-block;background:rgba(88,166,255,0.15);color:#58a6ff;'
        f'font-size:13px;padding:6px 12px;border-radius:8px;'
        f'margin-left:8px;border:1px solid #1f6feb40;">'
        f'{param_count} assumption{"s" if param_count != 1 else ""} detected</span>'
    )
    if ambiguous:
        sme_badge = (
            f'<span style="display:inline-block;background:rgba(212,167,44,0.2);color:#d4a72c;'
            f'font-size:13px;padding:6px 12px;border-radius:8px;margin-left:8px;'
            f'border:1px solid #9e6a0340;">{ambiguous} flagged for review</span>'
        )
        sme_hint = (
            '<span style="font-size:12px;color:#8b949e;margin-left:8px;">'
            '(see Recommended Review Areas below)</span>'
        )
    else:
        sme_badge = ""
        sme_hint = ""

    st.markdown(
        f'<div style="display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin-top:8px;">'
        f'{conf_badge}{param_badge}{sme_badge}{sme_hint}'
        f'</div>',
        unsafe_allow_html=True,
    )

    with st.expander("How to improve confidence", expanded=False):
        st.caption("Confidence = Health score ≥ 80 and no ambiguous rows")
        tips = []
        if ambiguous:
            tips.append(
                f"**Fix {ambiguous} flagged row(s):** Rows with a label but no data/formulas in the "
                "corresponding cells. Add values or formulas, or remove the label if unused."
            )
        issues = health.get("issues", [])
        if issues:
            tips.append("**Model health issues:** " + " · ".join(issues[:4]))
        warnings = health.get("warnings", [])
        if warnings:
            tips.append("**Consider:** " + " · ".join(warnings[:4]))
        if score < 80 and not (ambiguous or issues):
            tips.append(
                "**Structure:** Use clear label columns and aligned data. "
                "Avoid circular references, broken external links, and many hidden sheets."
            )
        if tips:
            for t in tips:
                st.markdown(f"- {t}")
        else:
            st.info("Confidence is High. No specific improvements needed.")

    # =========================================================================
    # Model Documentation
    # =========================================================================
    st.markdown("---")
    st.header("Model Documentation")
    st.caption("Click any group to see the cells inside each sheet.")

    if "sheet_groups" not in _cache:
        with st.spinner("Step 3 of 3: Analyzing model structure..."):
            _cache["sheet_groups"] = generate_sheet_groups(parser)
            sg = _cache["sheet_groups"]
            if sg and "groups" in sg:
                _cache["group_narratives"] = generate_group_narratives(parser, sg)
                _cache["sheet_summaries"] = generate_sheet_summaries(parser)
            else:
                _cache["group_narratives"] = {}
                _cache["sheet_summaries"] = {}
            _cache["machine_blueprint"] = build_machine_blueprint(parser)
            # User guide needs ordered groups - compute here for generation
            _cl = parser.classify_sheets_by_role()
            _sg = sg or {}
            _gl = {g["name"]: g["sheets"] for g in _sg.get("groups", [])}
            _og: list[str] = []
            for src, tgt in _sg.get("flow", []):
                if src not in _og:
                    _og.append(src)
                if tgt not in _og:
                    _og.append(tgt)
            for g in _sg.get("groups", []):
                if g["name"] not in _og:
                    _og.append(g["name"])
            if not _og and _cl:
                for role, label in [("input", "Inputs & Assumptions"), ("calculation", "Calculations"), ("output", "Outputs & Results")]:
                    if _cl.get(role):
                        _og.append(label)
                        _gl[label] = _cl[role]
            try:
                _cache["user_guide"] = generate_user_guide(parser, _og, _gl, _cl, _cache["machine_blueprint"])
            except Exception:
                _cache["user_guide"] = ""

    sheet_groups = _cache.get("sheet_groups", {})
    group_narratives = _cache.get("group_narratives", {})
    sheet_summaries = _cache.get("sheet_summaries", {})

    # Determine group ordering and classification badges
    classification = parser.classify_sheets_by_role()
    input_set = set(classification["input"])
    output_set = set(classification["output"])

    def _get_group_badge(sheets: list[str]) -> tuple[str, str, str, str]:
        """Return (label, bg_color, text_color, border_color) for a group badge."""
        if all(s in input_set for s in sheets):
            return "INPUTS", "rgba(35, 134, 54, 0.2)", "#3fb950", "#238636"
        if all(s in output_set for s in sheets):
            return "OUTPUTS", "rgba(210, 153, 34, 0.2)", "#d4a72c", "#9e6a03"
        return "CALCULATIONS", "rgba(56, 139, 253, 0.2)", "#58a6ff", "#1f6feb"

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
    else:
        # Fallback grouping
        ordered_groups = []
        group_lookup = {}
        group_narratives = {}
        for role, label in [("input", "Inputs & Assumptions"), ("calculation", "Calculations"), ("output", "Outputs & Results")]:
            sheets = classification[role]
            if sheets:
                ordered_groups.append(label)
                group_lookup[label] = sheets

    if "user_guide" not in _cache:
        try:
            _cache["user_guide"] = generate_user_guide(parser, ordered_groups, group_lookup, classification, blueprint)
        except Exception:
            _cache["user_guide"] = ""
    user_guide = _cache.get("user_guide", "")

    if user_guide:
        with st.expander("User guide — How to use this model", expanded=True):
            st.markdown(user_guide)

    # =========================================================================
    # SIDEBAR: Model Flow + Cell Explorer (second sidebar block)
    # =========================================================================
    with st.sidebar:
        st.header("Model Flow")
        for i, group_name in enumerate(ordered_groups):
            sheets = group_lookup.get(group_name, [])
            _, _, _, bcolor = _get_group_badge(sheets)
            st.markdown(
                f'<div style="background: #161b22; border-radius: 10px; padding: 12px 14px; '
                f'margin-bottom: 8px; border: 1px solid #21262d; '
                f'border-left: 4px solid {bcolor}; box-shadow: 0 1px 4px rgba(0,0,0,0.15);">'
                f'<div style="font-size: 12px; font-weight: 600; color: #f0f6fc;">{group_name}</div>'
                f'<div style="font-size: 11px; color: #8b949e; margin-top: 2px;">{", ".join(sheets)}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )
            if i < len(ordered_groups) - 1:
                st.markdown(
                    '<div style="text-align: center; color: #58a6ff; font-size: 14px; '
                    'padding: 4px 0;">▼</div>',
                    unsafe_allow_html=True,
                )

        st.markdown("---")

        st.header("Explore cells")
        st.caption("Cell dependencies and details")

        explorer_sheet = st.selectbox(
            "Sheet",
            parser.sheet_names,
            key="explorer_sheet"
        )

        sheet_cells = parser.cells_by_sheet.get(explorer_sheet, [])
        cell_addresses = [c["address"] for c in sheet_cells]

        if cell_addresses:
            explorer_cell = st.selectbox(
                "Cell",
                cell_addresses,
                key="explorer_cell"
            )

            cell_data = None
            for c in sheet_cells:
                if c["address"] == explorer_cell:
                    cell_data = c
                    break

            if cell_data:
                st.divider()

                st.subheader(f"{explorer_sheet}!{explorer_cell}")

                col1, col2 = st.columns(2)
                col1.write(f"**Type:** {cell_data['classification']}")
                if cell_data.get('pattern'):
                    col2.write(f"**Pattern:** {cell_data['pattern']}")

                if cell_data.get('value'):
                    st.write(f"**Value:** `{cell_data['value']}`")

                if cell_data.get('row_label'):
                    st.write(f"**Row Label:** {cell_data['row_label']}")

                if cell_data.get('formula'):
                    st.write("**Formula:**")
                    st.code(cell_data['formula'], language=None)

                if cell_data.get('has_dropdown'):
                    st.info(f"Dropdown - Source: {cell_data.get('dropdown_source', 'Unknown')}")

                st.divider()

                precedents = parser.get_cell_precedents(explorer_sheet, explorer_cell)
                if precedents:
                    st.write(f"**Depends on ({len(precedents)}):**")
                    for p in precedents[:10]:
                        st.write(f"  - {p['sheet']}!{p['address']}")
                    if len(precedents) > 10:
                        st.caption(f"  ... and {len(precedents) - 10} more")

                dependents = parser.get_cell_dependents(explorer_sheet, explorer_cell)
                if dependents:
                    st.write(f"**Used by ({len(dependents)}):**")
                    for d in dependents[:10]:
                        st.write(f"  - {d['sheet']}!{d['address']}")
                    if len(dependents) > 10:
                        st.caption(f"  ... and {len(dependents) - 10} more")

                st.divider()
                description = _generate_cell_description(cell_data, precedents)
                st.write("**Plain English:**")
                st.info(description)
        else:
            st.info("No cells in this sheet")

    # Flow diagram (visible in main view, collapsed by default)
    if ordered_groups and group_lookup:
        try:
            diagram_bytes = generate_flow_diagram_image(
                ordered_groups, group_lookup, input_set, output_set,
                dark_theme=True,
            )
            if diagram_bytes:
                with st.expander("Model flow", expanded=False):
                    st.caption("Visual flow of groups from inputs to outputs.")
                    st.image(diagram_bytes, use_container_width=True)
                st.markdown("---")
        except Exception:
            pass  # Fallback: no diagram if generation fails

    # Narrative cards (full width)
    for i, group_name in enumerate(ordered_groups):
        sheets = group_lookup.get(group_name, [])
        badge_label, badge_bg, badge_fg, border_color = _get_group_badge(sheets)
        narrative = group_narratives.get(group_name, "")

        st.markdown(
            f'<div style="background: linear-gradient(135deg, #161b22 0%, #1c2128 100%); border-radius: 12px; padding: 20px 24px; '
            f'margin-bottom: 16px; border: 1px solid #21262d; '
            f'border-left: 4px solid {border_color}; box-shadow: 0 2px 8px rgba(0,0,0,0.2);">'
            f'<h4 style="margin: 0 0 8px 0; display: flex; align-items: center; gap: 8px;">'
            f'<span style="background: {badge_bg}; color: {badge_fg}; font-size: 11px; '
            f'padding: 2px 10px; border-radius: 12px; font-weight: 600;">{badge_label}</span>'
            f'{group_name}</h4>'
            f'<p style="font-size: 14px; color: #b1bac4; line-height: 1.65; margin: 0 0 8px 0;">'
            f'{narrative}</p>'
            f'<span style="font-size: 13px; color: #8b949e;">Sheets: {", ".join(sheets)}</span>'
            f'</div>',
            unsafe_allow_html=True,
        )

        for sheet in sheets:
            summary = sheet_summaries.get(sheet, "")
            with st.expander(f"  {sheet}", expanded=False):
                _render_sheet_cell_table(
                    parser, sheet,
                    key_suffix=f"card_{i}",
                    sheet_summary=summary,
                )

    # =========================================================================
    # Inputs and Outputs
    # =========================================================================
    st.markdown("---")
    with st.expander("Inputs and Outputs", expanded=False):
        inp_sheets = classification.get("input", [])
        out_sheets = classification.get("output", [])
        calc_sheets = classification.get("calculation", [])
        if inp_sheets:
            st.markdown(f"**Input sheets:** {', '.join(inp_sheets)}")
        if out_sheets:
            st.markdown(f"**Output sheets:** {', '.join(out_sheets)}")
        if calc_sheets:
            st.markdown(f"**Calculation sheets:** {', '.join(calc_sheets[:10])}{'...' if len(calc_sheets) > 10 else ''}")
        measures = blueprint.get("measures", [])
        if measures:
            st.markdown(f"**Key outputs ({len(measures)}):** " + ", ".join(m.get("label", "") for m in measures[:8]))

    # =========================================================================
    # Key Assumptions
    # =========================================================================
    st.markdown("---")
    with st.expander("Key Assumptions", expanded=False):
        params = blueprint.get("parameters", [])
        if params:
            for p in params[:20]:
                label = p.get("label", "Unknown")
                sheet = p.get("sheet", "")
                ptype = p.get("parameter_type", "")
                st.markdown(f"- **{label}** ({sheet})" + (f" — {ptype}" if ptype else ""))
            if len(params) > 20:
                st.caption(f"Showing 20 of {len(params)} assumptions.")
        else:
            st.info("No assumptions detected. The model may use only calculated values.")

    # =========================================================================
    # Potential Gaps and Risks
    # =========================================================================
    st.markdown("---")
    with st.expander("Potential Gaps and Risks", expanded=False):
        risks = blueprint.get("risks", [])
        if risks:
            for r in risks[:15]:
                severity = r.get("severity", "medium")
                detail = r.get("detail", "")
                cat = r.get("category", "")
                icon = "⚠️" if severity == "high" else "•"
                st.markdown(f"{icon} **{detail}**" + (f" ({cat})" if cat else ""))
            if len(risks) > 15:
                st.caption(f"Showing 15 of {len(risks)} items.")
        else:
            st.success("No significant gaps or risks detected.")

    # =========================================================================
    # Recommended Review Areas
    # =========================================================================
    st.markdown("---")
    with st.expander("Recommended Review Areas", expanded=False):
        review_items = []
        for r in risks[:8]:
            d = r.get("detail", "")
            c = r.get("category", "")
            if "external" in c or "External" in d:
                review_items.append("Confirm external file dependencies are still valid")
            elif "hidden" in c or "Hidden" in d:
                review_items.append("Review hidden sheets for relevance")
            elif "circular" in str(d).lower():
                review_items.append("Validate circular references are intentional")
            elif "ambiguous" in c:
                review_items.append("Clarify ambiguous row structures with SME")
            else:
                review_items.append(f"Review: {d[:80]}{'...' if len(d) > 80 else ''}")
        review_items = list(dict.fromkeys(review_items))  # dedupe
        if review_items:
            for i, item in enumerate(review_items[:8], 1):
                st.markdown(f"{i}. {item}")
        else:
            st.info("No specific review areas identified.")

    findings_warnings = [f for f in all_findings if f.startswith("⚠️")]
    if findings_warnings:
        for w in findings_warnings:
            st.warning(w)

    # =========================================================================
    # Export
    # =========================================================================
    st.markdown("---")
    st.subheader("Export")

    base_name = uploaded_file.name.rsplit(".", 1)[0]
    exp_col1, exp_col2 = st.columns(2)
    with exp_col1:
        if "docx_bytes" not in _cache:
            docx_buf = build_documentation(
                parser=parser,
                model_summary=model_summary,
                sheet_groups=sheet_groups,
                group_narratives=group_narratives,
                sheet_summaries=sheet_summaries,
                filename=uploaded_file.name,
                business_goal=_cache.get("business_goal", ""),
                user_guide=_cache.get("user_guide", ""),
            )
            _cache["docx_bytes"] = docx_buf.getvalue()
        st.download_button(
            label="Download full documentation (.docx)",
            data=_cache["docx_bytes"],
            file_name=f"{base_name}_documentation.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            key="dl_full",
        )
    with exp_col2:
        assumptions_list = [p.get("label", "") for p in blueprint.get("parameters", [])[:5]]
        risks_list = [r.get("detail", "") for r in blueprint.get("risks", [])[:5]]
        review_list = []
        for r in risks[:5]:
            d = r.get("detail", "")
            c = r.get("category", "")
            if "external" in c:
                review_list.append("Confirm external file dependencies")
            elif "hidden" in c:
                review_list.append("Review hidden sheets")
            elif "circular" in str(d).lower():
                review_list.append("Validate circular references")
            elif "ambiguous" in c:
                review_list.append("Clarify ambiguous structures with SME")
            else:
                review_list.append(d[:60] + ("..." if len(d) > 60 else ""))
        review_list = list(dict.fromkeys(review_list))
        one_page_buf = build_one_page_summary(
            model_summary=model_summary,
            filename=uploaded_file.name,
            assumptions=assumptions_list or None,
            risks=risks_list or None,
            review_areas=review_list or None,
            business_goal=_cache.get("business_goal", ""),
            user_guide=_cache.get("user_guide", ""),
        )
        st.download_button(
            label="Download one-page summary (.docx)",
            data=one_page_buf,
            file_name=f"{base_name}_summary.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            key="dl_onepage",
        )

    st.markdown("---")

    # =========================================================================
    # TECHNICAL DETAILS -- everything below is collapsed by default
    # =========================================================================
    with st.expander("Detailed Technical View", expanded=False):

        is_xlsm = uploaded_file.name.lower().endswith('.xlsm')
        tab_labels = ["Summary", "Health", "Dependencies", "Sheet Details", "Export"]
        if is_xlsm:
            tab_labels.append("VBA Macros")
        tech_tabs = st.tabs(tab_labels)

        # -- Tab 0: Summary --
        with tech_tabs[0]:
            st.subheader("Workbook Summary")
            metadata = parser.get_workbook_metadata()

            if metadata["external_links"]:
                st.warning(
                    f"**External Dependencies:** References "
                    f"{len(metadata['external_links'])} external file(s): "
                    f"{', '.join(metadata['external_links'])}"
                )
            if metadata["hidden_sheets"]:
                st.warning(
                    f"**Hidden Sheets:** {len(metadata['hidden_sheets'])} hidden: "
                    f"{', '.join(metadata['hidden_sheets'])}"
                )

            tc1, tc2, tc3, tc4 = st.columns(4)
            tc1.metric("Sheets", metadata["sheet_count"])
            tc2.metric("Total Cells", metadata["total_cells"])
            tc3.metric("Formulas", metadata["total_formulas"])
            tc4.metric("Cross-Sheet Refs", metadata["cross_sheet_references"])

            sheets_df = pd.DataFrame(metadata["sheets"])
            sheets_df.columns = ["Sheet Name", "Rows", "Columns", "Cells", "Formulas", "Hidden"]
            st.dataframe(sheets_df, use_container_width=True, hide_index=True)

            if metadata["named_ranges"]:
                st.write(f"**Named Ranges ({len(metadata['named_ranges'])})**")
                named_df = pd.DataFrame(metadata["named_ranges"])
                named_df = named_df[["name", "sheet", "address"]]
                named_df.columns = ["Name", "Sheet", "Address"]
                st.dataframe(named_df, use_container_width=True, hide_index=True)

            st.divider()

            st.subheader("Business Pattern Summary")

            all_patterns: dict[str, int] = {}
            for sheet_cells_list in parser.cells_by_sheet.values():
                for cell in sheet_cells_list:
                    pattern = cell.get("pattern", "")
                    if pattern:
                        all_patterns[pattern] = all_patterns.get(pattern, 0) + 1

            if all_patterns:
                pattern_cols = st.columns(min(len(all_patterns), 4))
                for idx, (pat, cnt) in enumerate(sorted(all_patterns.items(), key=lambda x: -x[1])):
                    pattern_cols[idx % 4].metric(pat, cnt)
                st.caption(
                    "**Business Rules** = IF/CHOOSE | **Aggregations** = SUM/AVERAGE | "
                    "**Lookups** = table references | **Dropdowns** = user selection"
                )
            else:
                st.info("No specific business patterns detected.")

        # -- Tab 1: Health --
        with tech_tabs[1]:
            st.subheader("Model Health Score")
            health = parser.calculate_model_health()

            hc1, hc2, hc3 = st.columns([1, 2, 1])
            hc1.metric("Health Score", f"{health['score']}/100")
            hc2.metric("Grade", health['grade'])
            hc3.metric("Formula Depth", health['max_depth'])

            for issue in health.get('issues', []):
                st.error(f"❌ {issue}")
            for warning in health.get('warnings', []):
                st.warning(f"⚠️ {warning}")
            if not health['issues'] and not health['warnings']:
                st.success("✅ No significant issues detected!")

            circular_refs = parser.detect_circular_references()
            dead_cells = parser.detect_dead_cells()
            dc1, dc2 = st.columns(2)
            with dc1:
                st.write("**Circular References:**")
                if circular_refs:
                    for ci, cycle in enumerate(circular_refs[:5], 1):
                        st.write(f"{ci}. {' → '.join(f'{c[0]}!{c[1]}' for c in cycle)}")
                else:
                    st.write("None ✓")
            with dc2:
                st.write("**Dead Cells:**")
                if dead_cells:
                    for dc in dead_cells[:5]:
                        lbl = f" ({dc['row_label']})" if dc['row_label'] else ""
                        st.write(f"- {dc['sheet']}!{dc['address']}{lbl}")
                else:
                    st.write("None ✓")

        # -- Tab 2: Dependencies --
        with tech_tabs[2]:
            st.subheader("Interactive Dependency Diagram")
            _render_dependency_diagram(parser)

        # -- Tab 3: Sheet Details --
        with tech_tabs[3]:
            st.subheader("Sheet Details")
            selected_sheet = st.selectbox("Select a sheet", parser.sheet_names, key="tech_sheet")
            _render_sheet_cell_table(parser, selected_sheet, key_suffix="tech")

        # -- Tab 4: Export --
        with tech_tabs[4]:
            st.subheader("Export Report")
            markdown_report = parser.export_to_markdown()
            st.download_button(
                label="Download Markdown report",
                data=markdown_report,
                file_name=f"{uploaded_file.name.rsplit('.', 1)[0]}_analysis.md",
                mime="text/markdown",
            )

            st.divider()
            st.subheader("Structured data export")

            if "machine_blueprint" not in _cache:
                with st.spinner("Building analysis..."):
                    _cache["machine_blueprint"] = build_machine_blueprint(parser)
                    st.session_state.llm_cache = _cache

            machine_blueprint = _cache["machine_blueprint"]
            blueprint_json = json.dumps(machine_blueprint, indent=2, ensure_ascii=False)

            c1, c2, c3 = st.columns(3)
            c1.metric("Parameters", len(machine_blueprint.get("parameters", [])))
            c2.metric("Rules", len(machine_blueprint.get("rules", [])))
            c3.metric("Measures", len(machine_blueprint.get("measures", [])))

            st.download_button(
                label="Download structured data (.json)",
                data=blueprint_json,
                file_name=f"{uploaded_file.name.rsplit('.', 1)[0]}_structure.json",
                mime="application/json",
            )

            if "human_blueprint_md" not in _cache:
                _cache["human_blueprint_md"] = render_human_blueprint_markdown(
                    machine_blueprint
                )
                st.session_state.llm_cache = _cache

            st.download_button(
                label="Download technical documentation (.md)",
                data=_cache["human_blueprint_md"],
                file_name=f"{uploaded_file.name.rsplit('.', 1)[0]}_technical.md",
                mime="text/markdown",
            )

        # -- Tab 5: VBA Macros (only for .xlsm) --
        if is_xlsm:
            with tech_tabs[5]:
                st.subheader("VBA Macro Analysis")
                uploaded_file.seek(0)
                with st.spinner("Analyzing VBA macros..."):
                    vba = VbaParser(uploaded_file)
                vba_summary = vba.get_summary()

                if vba_summary["error"]:
                    st.error(f"Error: {vba_summary['error']}")
                elif not vba_summary["has_vba"]:
                    st.info("No VBA macros found.")
                else:
                    vc1, vc2, vc3 = st.columns(3)
                    vc1.metric("Modules", vba_summary["module_count"])
                    vc2.metric("Procedures", vba_summary["procedure_count"])
                    vc3.metric("Cell Refs", len(vba_summary["cell_references"]))
                    st.warning("VBA macros can modify cells dynamically.")
                    for proc in vba_summary["procedures"]:
                        st.write(f"**{proc['type']} {proc['name']}** ({proc['module']}): {proc['description']}")

    # =========================================================================
    # Export .md (below Technical View)
    # =========================================================================
    st.markdown("---")
    if "human_blueprint_md" not in _cache:
        _cache["human_blueprint_md"] = render_human_blueprint_markdown(blueprint)
        st.session_state.llm_cache = _cache
    st.download_button(
        "Export .md",
        data=_cache["human_blueprint_md"],
        file_name=f"{uploaded_file.name.rsplit('.', 1)[0]}_documentation.md",
        mime="text/markdown",
        key="dl_md",
    )

    # =========================================================================
    # FLOATING CHAT ASSISTANT
    # =========================================================================
    _CHAT_SYSTEM_PROMPT = (
        "You are the Model Assistant for an Excel workbook analyzer. "
        "You have access to the full parsed structure of the uploaded workbook. "
        "Answer questions using ONLY the data provided below. "
        "Always cite specific sheet names, cell addresses, and row labels from the model. "
        "If the data does not contain enough information to answer, say so clearly -- never guess.\n\n"
    )

    if not st.session_state.chat_open:
        btn_container = st.container()
        with btn_container:
            if st.button("💬", key="chat_open_btn", type="primary"):
                st.session_state.chat_open = True
                st.rerun()
        btn_container.float(
            "position: fixed; bottom: 2rem; right: 2rem; width: 4rem; "
            "z-index: 999; background: transparent;"
        )
    else:
        # Check close FIRST via a callback so we skip all panel rendering
        if st.session_state.get("_chat_close_pending"):
            st.session_state._chat_close_pending = False
            st.session_state.chat_open = False
            st.rerun()

        def _close_chat():
            st.session_state._chat_close_pending = True

        chat_panel = st.container()
        with chat_panel:
            header_cols = st.columns([6, 1])
            with header_cols[0]:
                st.markdown(
                    '<p style="font-size: 15px; font-weight: 700; color: #58a6ff; '
                    'margin: 0;">Model Assistant</p>',
                    unsafe_allow_html=True,
                )
            with header_cols[1]:
                st.button("✕", key="chat_close_btn", on_click=_close_chat)

            msg_area = st.container(height=300)
            with msg_area:
                if not st.session_state.chat_history:
                    with st.chat_message("assistant"):
                        st.write(
                            "Hi! I know everything about this workbook. "
                            "Ask me about any sheet, formula, or business logic."
                        )
                for msg in st.session_state.chat_history:
                    with st.chat_message(msg["role"]):
                        st.write(msg["content"])

            with st.form("chat_form", clear_on_submit=True):
                fc1, fc2 = st.columns([5, 1])
                with fc1:
                    user_input = st.text_input(
                        "Message",
                        placeholder="Ask about the model...",
                        label_visibility="collapsed",
                        key="chat_msg_input",
                    )
                with fc2:
                    submitted = st.form_submit_button("➤")

            if submitted and user_input:
                st.session_state.chat_history.append(
                    {"role": "user", "content": user_input}
                )

                if "chat_context" not in _cache:
                    _cache["chat_context"] = parser.build_chat_context()
                base_context = _cache["chat_context"]

                mentioned = _resolve_mentioned_sheets(user_input, parser)
                detail_blocks = ""
                for sn in mentioned[:3]:
                    detail_key = f"sheet_detail_{sn}"
                    if detail_key not in _cache:
                        _cache[detail_key] = parser.get_sheet_detail_context(sn)
                    detail_blocks += "\n" + _cache[detail_key]

                system_content = _CHAT_SYSTEM_PROMPT + base_context
                if detail_blocks:
                    system_content += (
                        "\n\n=== DETAILED CELL DATA FOR REFERENCED SHEETS ==="
                        + detail_blocks
                    )

                messages: list[dict[str, str]] = [
                    {"role": "system", "content": system_content}
                ]
                history_window = st.session_state.chat_history[-8:]
                for h in history_window:
                    messages.append({"role": h["role"], "content": h["content"]})

                with msg_area:
                    with st.chat_message("user"):
                        st.write(user_input)
                    with st.chat_message("assistant"):
                        answer = st.write_stream(
                            _stream_llm_chat(messages, max_tokens=1200)
                        )

                st.session_state.chat_history.append(
                    {"role": "assistant", "content": answer}
                )
                st.rerun()

        chat_panel.float(
            "position: fixed; bottom: 2rem; right: 2rem; width: 28rem; "
            "background-color: #1a1d24; border-radius: 16px; padding: 1.2rem; "
            "box-shadow: 0 8px 32px rgba(0,0,0,0.15); "
            "border: 1px solid #e0e0e0; z-index: 998;"
        )

