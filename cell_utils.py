"""Shared utilities for cell-level logic used by both the Streamlit UI and docx export."""

from __future__ import annotations


def generate_cell_description(cell_data: dict, precedents: list) -> str:
    """Generate a plain English description of what a cell does."""
    classification = cell_data.get("classification", "")
    pattern = cell_data.get("pattern", "")
    formula = cell_data.get("formula", "")
    row_label = cell_data.get("row_label", "")
    has_dropdown = cell_data.get("has_dropdown", False)

    if has_dropdown:
        return "This cell allows the user to select a value from a dropdown list."

    if classification == "Label":
        return "This is a label or header cell (not used in calculations)."

    if classification == "Input":
        if row_label:
            return f"This is an input value for '{row_label}'."
        return "This is a user-entered input value."

    if not formula:
        return "This cell contains a static value."

    if pattern == "Business Rule":
        return "This cell implements a business rule using conditional logic (IF/CHOOSE)."

    if pattern == "Aggregation":
        if "SUM" in formula.upper():
            return f"This cell sums values from {len(precedents)} source cell(s)."
        if "AVERAGE" in formula.upper():
            return f"This cell calculates the average of {len(precedents)} value(s)."
        if "COUNT" in formula.upper():
            return f"This cell counts {len(precedents)} cell(s)."
        return f"This cell aggregates data from {len(precedents)} source(s)."

    if pattern == "Lookup":
        return "This cell retrieves a value from a lookup table."

    if pattern == "Financial Calc":
        if "NPV" in formula.upper():
            return "This cell calculates Net Present Value (NPV)."
        if "IRR" in formula.upper():
            return "This cell calculates Internal Rate of Return (IRR)."
        return "This cell performs a financial calculation."

    if pattern == "Ratio":
        return "This cell calculates a ratio by dividing values."

    if pattern == "Growth Rate":
        return "This cell calculates a growth rate (period-over-period change)."

    if pattern == "Weighted Avg":
        return "This cell calculates a weighted average."

    if pattern == "Credibility Blend":
        return "This cell blends values using credibility weighting."

    if pattern == "Loss Ratio":
        return "This cell calculates a loss ratio (claims/premium)."

    if len(precedents) == 1:
        return f"This cell transforms the value from {precedents[0]['sheet']}!{precedents[0]['address']}."
    elif len(precedents) == 2:
        return f"This cell combines values from {precedents[0]['address']} and {precedents[1]['address']}."
    elif len(precedents) > 2:
        return f"This cell combines {len(precedents)} input values."

    return "This cell contains a calculation."
