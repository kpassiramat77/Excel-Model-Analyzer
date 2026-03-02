from __future__ import annotations

import io
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import date, datetime, time
from typing import Any

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from cell_utils import generate_cell_description


class ExcelParser:
    """Parse an uploaded Excel workbook and expose model metadata.
    
    This class is the "brain" of the Excel Model Analyzer. It reads an Excel file
    and extracts all the information needed to understand the model's structure.
    """

    # Regex to find cell references in formulas (e.g., A1, $B$2, Sheet1!C3, 'Sheet Name'!D4)
    CELL_OR_RANGE_REF_REGEX = re.compile(
        r"(?<![A-Za-z0-9_])"
        r"(?:(?P<sheet1>'(?:[^']|'')+'|[A-Za-z0-9_.]+)!)?"
        r"(?P<cell1>\$?[A-Za-z]{1,3}\$?\d+)"
        r"(?::(?:(?P<sheet2>'(?:[^']|'')+'|[A-Za-z0-9_.]+)!)?(?P<cell2>\$?[A-Za-z]{1,3}\$?\d+))?"
    )

    # Regex to find external file references (e.g., '[Budget.xlsx]Sheet1'!A1 or [Budget.xlsx]Sheet1!A1)
    EXTERNAL_LINK_REGEX = re.compile(
        r"\[(?P<filename>[^\]]+\.xlsx?)\]"
    )

    LOOKUP_FUNCTIONS = ("VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "XLOOKUP")
    
    # =========================================================================
    # PHASE 3: Pattern Detection Constants
    # =========================================================================
    
    # Tier 1: Universal Patterns (found in any Excel model)
    BUSINESS_RULE_FUNCTIONS = ("IF", "IFS", "CHOOSE", "SWITCH")
    AGGREGATION_FUNCTIONS = ("SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "AVERAGE", 
                             "AVERAGEIF", "AVERAGEIFS", "COUNT", "COUNTA", 
                             "COUNTIF", "COUNTIFS", "MIN", "MAX")
    
    # Tier 2: Financial Model Patterns
    FINANCIAL_FUNCTIONS = ("NPV", "IRR", "XNPV", "XIRR", "PMT", "PV", "FV", 
                          "RATE", "NPER", "SLN", "DB", "DDB")
    FINANCIAL_KEYWORDS = ("margin", "ratio", "return", "yield", "rate", 
                         "growth", "revenue", "profit", "cost", "expense",
                         "income", "ebitda", "cashflow", "discount")
    
    # Tier 3: Actuarial Model Patterns  
    ACTUARIAL_KEYWORDS = ("factor", "rate", "multiplier", "premium", "claim",
                         "loss", "earned", "written", "exposure", "frequency",
                         "severity", "credibility", "blend", "trend")

    def __init__(self, uploaded_xlsx: Any) -> None:
        """Initialize the parser with an Excel file.
        
        Args:
            uploaded_xlsx: File path or file-like object (e.g., from Streamlit uploader)
        """
        if hasattr(uploaded_xlsx, 'read'):
            uploaded_xlsx.seek(0)
            self._raw_bytes: bytes = uploaded_xlsx.read()
            uploaded_xlsx.seek(0)
        else:
            with open(uploaded_xlsx, 'rb') as f:
                self._raw_bytes = f.read()

        self.workbook = load_workbook(
            io.BytesIO(self._raw_bytes), data_only=False
        )
        self.sheet_names = list(self.workbook.sheetnames)
        self._sheet_name_by_lower = {name.lower(): name for name in self.sheet_names}

        # Main data structure: all cells organized by sheet
        self.cells_by_sheet: dict[str, list[dict[str, Any]]] = {
            sheet: [] for sheet in self.sheet_names
        }
        
        # Quick lookup: (sheet_name, address) -> cell data
        self._cell_lookup: dict[tuple[str, str], dict[str, Any]] = {}
        
        # Row labels for readable formulas: (sheet_name, address) -> label text
        self._row_label_lookup: dict[tuple[str, str], str] = {}
        
        # Track which cells are referenced by formulas (to identify labels vs inputs)
        self._referenced_cells: set[tuple[str, str]] = set()
        
        # NEW: Cell-level dependency graph
        # Key: (sheet, address) of the cell WITH the formula
        # Value: list of (sheet, address) tuples it depends on (precedents)
        self._cell_precedents: dict[tuple[str, str], list[tuple[str, str]]] = {}
        
        # NEW: Reverse dependency graph (who depends on this cell?)
        # Key: (sheet, address) of a cell
        # Value: list of (sheet, address) tuples that reference it (dependents)
        self._cell_dependents: dict[tuple[str, str], list[tuple[str, str]]] = {}
        
        # NEW: Named ranges from the workbook
        # Key: name (e.g., "TotalRevenue")
        # Value: dict with 'sheet', 'address', and 'value' (the range it refers to)
        self.named_ranges: dict[str, dict[str, Any]] = {}
        
        # NEW: External file references found in formulas
        self.external_links: set[str] = set()
        
        # NEW: Hidden sheets
        self.hidden_sheets: list[str] = []

        # Text box / shape content (not in cells -- invisible to openpyxl iter_rows)
        self.textbox_content: dict[str, list[str]] = {}

        # Run the parsing pipeline
        self._parse_named_ranges()  # Parse named ranges first
        self._detect_hidden_sheets()  # Detect hidden sheets
        self._parse_cells()
        self._parse_references()
        self._build_dependency_graph()  # Build cell-level graph
        self._classify_cells()
        self._analyze_patterns()  # PHASE 3: Detect business patterns
        self._extract_textbox_content()

        del self._raw_bytes  # free memory after extraction

    # =========================================================================
    # NEW METHODS: Named Ranges, Hidden Sheets, External Links
    # =========================================================================

    def _parse_named_ranges(self) -> None:
        """Extract all named ranges from the workbook.
        
        Named ranges are user-defined names like "TotalRevenue" that refer to
        a cell or range. We need to know these to understand formulas that use names.
        
        Example: If a formula says "=TotalRevenue * 1.1", we need to know that
        TotalRevenue actually refers to Sheet1!B10.
        """
        # openpyxl's defined_names can be iterated directly (works across versions)
        for name in self.workbook.defined_names:
            # Skip internal Excel names (they start with "_")
            if name.startswith("_"):
                continue
            
            try:
                named_range = self.workbook.defined_names[name]
                # Get the destinations (a named range can refer to multiple areas)
                destinations = list(named_range.destinations)
                if destinations:
                    sheet_title, cell_range = destinations[0]
                    self.named_ranges[name] = {
                        "name": name,
                        "sheet": sheet_title,
                        "address": cell_range,
                        "full_reference": f"'{sheet_title}'!{cell_range}" if sheet_title else cell_range
                    }
            except Exception:
                # Some named ranges can't be parsed (e.g., they refer to external files)
                # We'll flag these but continue
                self.named_ranges[name] = {
                    "name": name,
                    "sheet": None,
                    "address": None,
                    "full_reference": "UNPARSEABLE"
                }

    def _detect_hidden_sheets(self) -> None:
        """Identify sheets that are hidden from view.
        
        Excel has two levels of hiding:
        - "hidden": User can unhide via right-click menu
        - "veryHidden": Only unhideable via VBA (often contains sensitive logic)
        
        We flag both because hidden sheets often contain critical calculations.
        """
        for sheet_name in self.sheet_names:
            worksheet = self.workbook[sheet_name]
            # sheet_state can be: 'visible', 'hidden', or 'veryHidden'
            if worksheet.sheet_state != 'visible':
                self.hidden_sheets.append(sheet_name)

    def _extract_textbox_content(self) -> None:
        """Extract text from text box / shape objects overlaid on sheets.

        Excel text boxes are DrawingML shapes stored in xl/drawings/drawingN.xml
        inside the xlsx ZIP archive.  openpyxl ignores these entirely, so sheets
        whose only content is a text box (like INSTRUCTIONS or WELCOME pages)
        appear empty.  This method parses the raw XML to recover that text.
        """
        _WS_REL = (
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
        )
        _DRAW_REL = (
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
        )
        _A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
        _XDR_NS = (
            "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        )
        _SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        _R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

        try:
            zf = zipfile.ZipFile(io.BytesIO(self._raw_bytes))
        except Exception:
            return

        try:
            # Map rId -> worksheet file from workbook rels
            rid_to_ws: dict[str, str] = {}
            wb_rels = "xl/_rels/workbook.xml.rels"
            if wb_rels in zf.namelist():
                for rel in ET.fromstring(zf.read(wb_rels)):
                    if rel.get("Type") == _WS_REL:
                        target = rel.get("Target", "")
                        path = ("xl/" + target) if not target.startswith("/") else target.lstrip("/")
                        rid_to_ws[rel.get("Id", "")] = path

            # Map sheet name -> worksheet file from workbook.xml
            name_to_ws: dict[str, str] = {}
            wb_path = "xl/workbook.xml"
            if wb_path in zf.namelist():
                wb_tree = ET.fromstring(zf.read(wb_path))
                for elem in wb_tree.iter(f"{{{_SHEET_NS}}}sheet"):
                    name = elem.get("name", "")
                    rid = elem.get(f"{{{_R_NS}}}id", "")
                    if name and rid in rid_to_ws:
                        name_to_ws[name] = rid_to_ws[rid]

            # For each sheet, find its drawing and extract text
            for sheet_name in self.sheet_names:
                ws_file = name_to_ws.get(sheet_name)
                if not ws_file:
                    continue

                ws_dir = ws_file.rsplit("/", 1)[0] if "/" in ws_file else ""
                ws_basename = ws_file.rsplit("/", 1)[-1]
                rels_path = f"{ws_dir}/_rels/{ws_basename}.rels"

                if rels_path not in zf.namelist():
                    continue

                drawing_path = None
                for rel in ET.fromstring(zf.read(rels_path)):
                    if rel.get("Type") == _DRAW_REL:
                        target = rel.get("Target", "")
                        if target.startswith(".."):
                            drawing_path = "xl/" + target.split("../", 1)[-1]
                        elif target.startswith("/"):
                            drawing_path = target.lstrip("/")
                        else:
                            drawing_path = f"{ws_dir}/{target}"
                        break

                if not drawing_path or drawing_path not in zf.namelist():
                    continue

                drawing_tree = ET.fromstring(zf.read(drawing_path))
                paragraphs: list[str] = []

                for sp in drawing_tree.iter(f"{{{_XDR_NS}}}sp"):
                    for p_elem in sp.iter(f"{{{_A_NS}}}p"):
                        para = "".join(
                            t.text for t in p_elem.iter(f"{{{_A_NS}}}t") if t.text
                        )
                        if para.strip():
                            paragraphs.append(para.strip())

                if paragraphs:
                    self.textbox_content[sheet_name] = paragraphs
        finally:
            zf.close()

    def _detect_external_links_in_formula(self, formula: str) -> None:
        """Scan a formula for references to external Excel files.
        
        External references look like: '[Budget.xlsx]Sheet1'!A1
        When we find these, the user needs to know the model depends on
        files they might not have.
        """
        if not formula:
            return
        
        for match in self.EXTERNAL_LINK_REGEX.finditer(formula):
            filename = match.group("filename")
            self.external_links.add(filename)

    def _build_dependency_graph(self) -> None:
        """Build the cell-to-cell dependency graph.
        
        This creates two views:
        1. Precedents: For cell X, which cells does X depend on? (inputs to X)
        2. Dependents: For cell X, which cells depend on X? (X is input to them)
        
        Example: If B5 has formula "=A1+A2", then:
        - B5's precedents are [A1, A2]
        - A1's dependents include B5
        - A2's dependents include B5
        """
        # First pass: build precedents from the references we already parsed
        for sheet_name, cells in self.cells_by_sheet.items():
            for cell in cells:
                if not cell["references"]:
                    continue
                
                cell_key = (sheet_name, cell["address"])
                precedents = []
                
                for ref in cell["references"]:
                    ref_key = (ref["sheet"], ref["address"])
                    precedents.append(ref_key)
                
                if precedents:
                    self._cell_precedents[cell_key] = precedents
        
        # Second pass: build dependents (reverse of precedents)
        for cell_key, precedents in self._cell_precedents.items():
            for precedent_key in precedents:
                if precedent_key not in self._cell_dependents:
                    self._cell_dependents[precedent_key] = []
                self._cell_dependents[precedent_key].append(cell_key)

    # =========================================================================
    # ORIGINAL METHOD (with small update to detect external links)
    # =========================================================================

    def _parse_cells(self) -> None:
        for sheet_name in self.sheet_names:
            worksheet = self.workbook[sheet_name]
            
            # Build a map of data validations for this sheet
            validation_map = self._get_validation_map(worksheet)

            for row in worksheet.iter_rows():
                for cell in row:
                    if self._is_empty(cell.value):
                        continue

                    address = self._normalize_cell_address(cell.coordinate)
                    row_label_value = worksheet.cell(row=cell.row, column=1).value
                    row_label = (
                        str(row_label_value).strip()
                        if not self._is_empty(row_label_value)
                        else ""
                    )

                    formula = self._extract_formula(cell.value, cell.data_type)
                    
                    # Check if this cell has data validation (dropdown)
                    has_dropdown = address in validation_map
                    dropdown_source = validation_map.get(address, "")
                    
                    cell_data = {
                        "sheet": sheet_name,
                        "address": address,
                        "row_label": row_label,
                        "value": cell.value,
                        "formula": formula,
                        "references": [],
                        "classification": "",
                        "pattern": "",  # NEW: Will be filled by _analyze_patterns()
                        "has_dropdown": has_dropdown,
                        "dropdown_source": dropdown_source,
                    }

                    self.cells_by_sheet[sheet_name].append(cell_data)
                    self._cell_lookup[(sheet_name, address)] = cell_data
                    if row_label:
                        self._row_label_lookup[(sheet_name, address)] = row_label
    
    def _get_validation_map(self, worksheet: Worksheet) -> dict[str, str]:
        """Extract data validation rules (dropdowns) from a worksheet.
        
        Returns a dict mapping cell addresses to their validation source.
        """
        validation_map: dict[str, str] = {}
        
        try:
            for dv in worksheet.data_validations.dataValidation:
                if dv.type == "list":
                    # Get the source formula/range for the dropdown
                    source = str(dv.formula1) if dv.formula1 else ""
                    
                    # dv.sqref contains the cells this validation applies to
                    if dv.sqref:
                        for cell_range in dv.sqref.ranges:
                            for cell in cell_range.cells:
                                col_letter = cell[0] if isinstance(cell[0], str) else ""
                                row_num = cell[1] if len(cell) > 1 else ""
                                if col_letter and row_num:
                                    addr = f"{col_letter}{row_num}".upper()
                                    validation_map[addr] = source
        except Exception:
            # Some worksheets may not have data validations or may have issues
            pass
        
        return validation_map

    def _parse_references(self) -> None:
        """Parse all cell references from formulas.
        
        For each formula, extract:
        1. Cell references (A1, Sheet1!B2, etc.)
        2. External file references ([Budget.xlsx]Sheet1!A1)
        """
        for sheet_name, cells in self.cells_by_sheet.items():
            for cell in cells:
                formula = cell["formula"]
                if not formula:
                    continue

                # Extract cell references within this workbook
                refs = self._extract_references(formula, current_sheet=sheet_name)
                cell["references"] = refs
                for ref in refs:
                    self._referenced_cells.add((ref["sheet"], ref["address"]))
                
                # NEW: Also check for external file references
                self._detect_external_links_in_formula(formula)

    def _classify_cells(self) -> None:
        for sheet_name, cells in self.cells_by_sheet.items():
            for cell in cells:
                formula = cell["formula"]
                value = cell["value"]
                address = cell["address"]

                if formula:
                    if any(func in formula.upper() for func in self.LOOKUP_FUNCTIONS):
                        cell["classification"] = "Lookup"
                    else:
                        cell["classification"] = "Calculation"
                    continue

                if isinstance(value, str):
                    text_value = value.strip()
                    if text_value and (
                        self._row_number(address) == 1
                        or (sheet_name, address) not in self._referenced_cells
                    ):
                        cell["classification"] = "Label"
                    else:
                        cell["classification"] = "Input"
                    continue

                if isinstance(value, (int, float, datetime, date, time)):
                    cell["classification"] = "Input"
                else:
                    cell["classification"] = "Input"

    # =========================================================================
    # PHASE 3: Pattern Recognition
    # =========================================================================

    def _analyze_patterns(self) -> None:
        """Detect business patterns in cells.
        
        This method identifies what role each cell plays in the model:
        - Dropdown: User selects from a list
        - Lookup Table: Data referenced by lookups
        - Business Rule: IF/CHOOSE logic making decisions
        - Aggregation: SUM/AVERAGE/COUNT formulas
        - Financial Calc: NPV/IRR/financial functions
        - Ratio: Division with financial keywords
        - Factor Table: Actuarial lookup tables
        
        Patterns are detected in priority order - first match wins.
        """
        for sheet_name, cells in self.cells_by_sheet.items():
            for cell in cells:
                pattern = self._detect_cell_pattern(cell, sheet_name)
                cell["pattern"] = pattern

    def _detect_cell_pattern(self, cell: dict[str, Any], sheet_name: str) -> str:
        """Detect the pattern for a single cell.
        
        Returns a human-readable pattern name or empty string if no pattern found.
        """
        formula = cell.get("formula", "")
        formula_upper = formula.upper() if formula else ""
        row_label = cell.get("row_label", "").lower()
        has_dropdown = cell.get("has_dropdown", False)
        classification = cell.get("classification", "")
        
        # Priority 1: Dropdown (explicit user input mechanism)
        if has_dropdown:
            return "Dropdown"
        
        # For non-formula cells, check if they're part of a lookup table
        if not formula:
            if classification == "Input":
                # Check if this cell is referenced by lookup formulas
                cell_key = (sheet_name, cell["address"])
                if self._is_lookup_table_cell(cell_key):
                    return "Lookup Table"
            return ""  # No pattern for plain inputs/labels
        
        # Priority 2: Lookup formulas
        if any(func in formula_upper for func in self.LOOKUP_FUNCTIONS):
            return "Lookup"
        
        # Priority 3: Business Rules (IF/CHOOSE/SWITCH logic)
        if any(func + "(" in formula_upper for func in self.BUSINESS_RULE_FUNCTIONS):
            return "Business Rule"
        
        # Priority 4: Financial Functions
        if any(func + "(" in formula_upper for func in self.FINANCIAL_FUNCTIONS):
            return "Financial Calc"
        
        # Priority 5: Aggregations
        if any(func + "(" in formula_upper for func in self.AGGREGATION_FUNCTIONS):
            return "Aggregation"
        
        # Priority 6: Ratio/Division with financial keywords
        if "/" in formula:
            if any(kw in row_label for kw in self.FINANCIAL_KEYWORDS):
                return "Ratio"
            if any(kw in row_label for kw in self.ACTUARIAL_KEYWORDS):
                return "Loss Ratio"
        
        # Priority 7: Weighted average patterns (credibility blend)
        if self._is_weighted_average(formula_upper):
            if "credib" in row_label:
                return "Credibility Blend"
            return "Weighted Avg"
        
        # Priority 8: Growth rate pattern (B-A)/A or B/A-1
        if self._is_growth_rate(formula_upper):
            return "Growth Rate"
        
        # No specific pattern detected
        return ""

    def _is_lookup_table_cell(self, cell_key: tuple[str, str]) -> bool:
        """Check if a cell is part of a range used in lookup formulas.
        
        A cell is considered part of a lookup table if it's referenced
        by a cell that contains a LOOKUP function.
        """
        dependents = self._cell_dependents.get(cell_key, [])
        
        for dep_key in dependents:
            dep_cell = self._cell_lookup.get(dep_key)
            if dep_cell:
                formula = dep_cell.get("formula", "").upper()
                if any(func in formula for func in self.LOOKUP_FUNCTIONS):
                    return True
        
        return False

    def _is_weighted_average(self, formula_upper: str) -> bool:
        """Detect weighted average pattern: weight*A + (1-weight)*B or SUMPRODUCT.
        
        Common in actuarial credibility blending and financial calculations.
        """
        # SUMPRODUCT is often used for weighted averages
        if "SUMPRODUCT" in formula_upper:
            return True
        
        # Pattern: contains both multiplication and (1-something)
        if "*" in formula_upper and "(1-" in formula_upper.replace(" ", ""):
            return True
        if "*" in formula_upper and "(1 -" in formula_upper:
            return True
        
        return False

    def _is_growth_rate(self, formula_upper: str) -> bool:
        """Detect growth rate pattern: (B-A)/A or B/A-1.
        
        Common in financial models for year-over-year comparisons.
        """
        # Remove spaces for easier pattern matching
        clean = formula_upper.replace(" ", "")
        
        # Pattern: (X-Y)/Y - growth rate formula
        if re.search(r"\([^)]+\-[^)]+\)/", clean):
            return True
        
        # Pattern: X/Y-1 - alternative growth rate
        if re.search(r"/[^-+]+\-1", clean):
            return True
        
        return False

    def _extract_references(self, formula: str, current_sheet: str) -> list[dict[str, str]]:
        refs: list[dict[str, str]] = []
        seen: set[tuple[str, str]] = set()

        for match in self.CELL_OR_RANGE_REF_REGEX.finditer(formula):
            raw_sheet_1 = match.group("sheet1")
            raw_cell_1 = match.group("cell1")
            raw_sheet_2 = match.group("sheet2")
            raw_cell_2 = match.group("cell2")

            first_sheet = self._resolve_sheet_name(raw_sheet_1, current_sheet)
            first_cell = self._normalize_cell_address(raw_cell_1)
            key1 = (first_sheet, first_cell)
            if key1 not in seen:
                seen.add(key1)
                refs.append({"sheet": first_sheet, "address": first_cell})

            if raw_cell_2:
                # In ranges like Sheet1!A1:B10, the second cell inherits Sheet1.
                second_sheet_token = raw_sheet_2 if raw_sheet_2 is not None else raw_sheet_1
                second_sheet = self._resolve_sheet_name(second_sheet_token, current_sheet)
                second_cell = self._normalize_cell_address(raw_cell_2)

                key2 = (second_sheet, second_cell)
                if key2 not in seen:
                    seen.add(key2)
                    refs.append({"sheet": second_sheet, "address": second_cell})

        return refs

    def _resolve_sheet_name(self, sheet_token: str | None, current_sheet: str) -> str:
        if not sheet_token:
            return current_sheet

        cleaned = sheet_token
        if cleaned.startswith("'") and cleaned.endswith("'"):
            cleaned = cleaned[1:-1].replace("''", "'")

        if cleaned in self.workbook.sheetnames:
            return cleaned

        lower = cleaned.lower()
        if lower in self._sheet_name_by_lower:
            return self._sheet_name_by_lower[lower]

        return cleaned

    @staticmethod
    def _normalize_cell_address(address: str) -> str:
        return address.replace("$", "").upper()

    @staticmethod
    def _extract_formula(value: Any, data_type: str | None) -> str:
        if value is None:
            return ""

        if data_type == "f":
            text = str(value)
            return text if text.startswith("=") else f"={text}"

        if isinstance(value, str) and value.startswith("="):
            return value

        return ""

    @staticmethod
    def _is_empty(value: Any) -> bool:
        if value is None:
            return True
        if isinstance(value, str) and value.strip() == "":
            return True
        return False

    @staticmethod
    def _row_number(address: str) -> int:
        digits = "".join(ch for ch in address if ch.isdigit())
        return int(digits) if digits else -1

    def _build_readable_formula(self, formula: str, current_sheet: str) -> str:
        if not formula:
            return ""

        def replace_match(match: re.Match[str]) -> str:
            raw_sheet_1 = match.group("sheet1")
            raw_cell_1 = match.group("cell1")
            raw_sheet_2 = match.group("sheet2")
            raw_cell_2 = match.group("cell2")

            first_original = f"{raw_sheet_1}!{raw_cell_1}" if raw_sheet_1 else raw_cell_1
            first_sheet = self._resolve_sheet_name(raw_sheet_1, current_sheet)
            first_cell = self._normalize_cell_address(raw_cell_1)
            first_row_label = self._row_label_lookup.get((first_sheet, first_cell), "").strip()
            first_replacement = f"[{first_row_label}]" if first_row_label else first_original

            if not raw_cell_2:
                return first_replacement

            second_original = f"{raw_sheet_2}!{raw_cell_2}" if raw_sheet_2 else raw_cell_2
            second_sheet_token = raw_sheet_2 if raw_sheet_2 is not None else raw_sheet_1
            second_sheet = self._resolve_sheet_name(second_sheet_token, current_sheet)
            second_cell = self._normalize_cell_address(raw_cell_2)
            second_row_label = self._row_label_lookup.get(
                (second_sheet, second_cell), ""
            ).strip()
            second_replacement = f"[{second_row_label}]" if second_row_label else second_original

            return f"{first_replacement}:{second_replacement}"

        return self.CELL_OR_RANGE_REF_REGEX.sub(replace_match, formula)

    def get_sheet_dependencies(self) -> dict[str, list[str]]:
        dependencies: dict[str, set[str]] = {sheet: set() for sheet in self.sheet_names}

        for sheet_name, cells in self.cells_by_sheet.items():
            for cell in cells:
                if not cell["formula"]:
                    continue
                for ref in cell["references"]:
                    ref_sheet = ref["sheet"]
                    if ref_sheet != sheet_name:
                        dependencies[sheet_name].add(ref_sheet)

        return {sheet: sorted(list(dep_set)) for sheet, dep_set in dependencies.items()}

    def get_weighted_dependencies(self) -> list[dict[str, Any]]:
        """Return cross-sheet edges with ref_count and one example formula.

        Each item: {"from": source_sheet, "to": target_sheet,
                     "ref_count": int, "example_formula": str}
        """
        edge_counts: dict[tuple[str, str], int] = {}
        edge_example: dict[tuple[str, str], str] = {}

        for sheet_name, cells in self.cells_by_sheet.items():
            for cell in cells:
                formula = cell["formula"]
                if not formula:
                    continue
                seen_targets: set[str] = set()
                for ref in cell["references"]:
                    target = ref["sheet"]
                    if target != sheet_name and target not in seen_targets:
                        seen_targets.add(target)
                        key = (sheet_name, target)
                        edge_counts[key] = edge_counts.get(key, 0) + 1
                        if key not in edge_example:
                            edge_example[key] = formula

        return [
            {
                "from": src,
                "to": tgt,
                "ref_count": edge_counts[(src, tgt)],
                "example_formula": edge_example[(src, tgt)],
            }
            for src, tgt in sorted(edge_counts, key=lambda k: -edge_counts[k])
        ]

    def get_sheet_details(self, sheet_name: str) -> list[dict[str, Any]]:
        if sheet_name not in self.cells_by_sheet:
            return []

        details: list[dict[str, Any]] = []
        for cell in self.cells_by_sheet[sheet_name]:
            formula = cell["formula"]
            details.append(
                {
                    "Cell": cell["address"],
                    "Row Label": cell["row_label"],
                    "Type": cell["classification"],
                    "Pattern": cell.get("pattern", ""),  # PHASE 3: Include pattern
                    "Original Formula": formula,
                    "Readable Formula": self._build_readable_formula(
                        formula, current_sheet=sheet_name
                    ),
                }
            )

        return details

    # =========================================================================
    # NEW PUBLIC METHODS: Metadata, Dependencies, Named Ranges
    # =========================================================================

    def get_workbook_metadata(self) -> dict[str, Any]:
        """Get summary statistics about the workbook.
        
        Returns a dictionary with:
        - sheet_count: Total number of sheets
        - sheets: List of sheet info (name, dimensions, cell count, formula count)
        - total_cells: Total non-empty cells across all sheets
        - total_formulas: Total cells containing formulas
        - cross_sheet_references: Count of formulas that reference other sheets
        - external_links: List of external files this workbook depends on
        - hidden_sheets: List of hidden sheet names
        - named_ranges: List of named range info
        """
        sheets_info = []
        total_cells = 0
        total_formulas = 0
        cross_sheet_refs = 0

        for sheet_name in self.sheet_names:
            worksheet = self.workbook[sheet_name]
            cells = self.cells_by_sheet[sheet_name]
            
            # Count formulas in this sheet
            formula_count = sum(1 for c in cells if c["formula"])
            
            # Count cross-sheet references from this sheet
            for cell in cells:
                if cell["formula"]:
                    for ref in cell["references"]:
                        if ref["sheet"] != sheet_name:
                            cross_sheet_refs += 1

            sheets_info.append({
                "name": sheet_name,
                "rows": worksheet.max_row or 0,
                "columns": worksheet.max_column or 0,
                "cell_count": len(cells),
                "formula_count": formula_count,
                "is_hidden": sheet_name in self.hidden_sheets
            })
            
            total_cells += len(cells)
            total_formulas += formula_count

        return {
            "sheet_count": len(self.sheet_names),
            "sheets": sheets_info,
            "total_cells": total_cells,
            "total_formulas": total_formulas,
            "cross_sheet_references": cross_sheet_refs,
            "external_links": sorted(list(self.external_links)),
            "hidden_sheets": self.hidden_sheets,
            "named_ranges": list(self.named_ranges.values()),
            "has_warnings": len(self.external_links) > 0 or len(self.hidden_sheets) > 0
        }

    def get_cell_precedents(self, sheet_name: str, address: str) -> list[dict[str, str]]:
        """Get all cells that a specific cell depends on (its inputs).
        
        Args:
            sheet_name: Name of the sheet
            address: Cell address (e.g., "B5")
            
        Returns:
            List of dicts with 'sheet' and 'address' for each precedent cell.
            Empty list if the cell has no formula or no precedents.
        """
        cell_key = (sheet_name, self._normalize_cell_address(address))
        precedents = self._cell_precedents.get(cell_key, [])
        return [{"sheet": p[0], "address": p[1]} for p in precedents]

    def get_cell_dependents(self, sheet_name: str, address: str) -> list[dict[str, str]]:
        """Get all cells that depend on a specific cell (use it as input).
        
        Args:
            sheet_name: Name of the sheet
            address: Cell address (e.g., "A1")
            
        Returns:
            List of dicts with 'sheet' and 'address' for each dependent cell.
            Empty list if no other cells reference this one.
        """
        cell_key = (sheet_name, self._normalize_cell_address(address))
        dependents = self._cell_dependents.get(cell_key, [])
        return [{"sheet": d[0], "address": d[1]} for d in dependents]

    def get_named_range(self, name: str) -> dict[str, Any] | None:
        """Look up a named range by its name.
        
        Args:
            name: The name to look up (e.g., "TotalRevenue")
            
        Returns:
            Dict with 'name', 'sheet', 'address', 'full_reference', or None if not found.
        """
        return self.named_ranges.get(name)

    # =========================================================================
    # PHASE 5: Quality Analysis Methods
    # =========================================================================

    def detect_circular_references(self) -> list[list[tuple[str, str]]]:
        """Detect circular references in the workbook.
        
        Uses depth-first search to find cycles in the dependency graph.
        
        Returns:
            List of cycles, where each cycle is a list of (sheet, address) tuples.
        """
        cycles: list[list[tuple[str, str]]] = []
        visited: set[tuple[str, str]] = set()
        rec_stack: set[tuple[str, str]] = set()
        path: list[tuple[str, str]] = []
        
        def dfs(node: tuple[str, str]) -> None:
            visited.add(node)
            rec_stack.add(node)
            path.append(node)
            
            # Get cells this node depends on (precedents)
            for precedent in self._cell_precedents.get(node, []):
                if precedent not in visited:
                    dfs(precedent)
                elif precedent in rec_stack:
                    # Found a cycle - extract it from path
                    cycle_start = path.index(precedent)
                    cycle = path[cycle_start:] + [precedent]
                    # Only add if we haven't seen this cycle before
                    cycle_set = frozenset(cycle)
                    if not any(frozenset(c) == cycle_set for c in cycles):
                        cycles.append(cycle)
            
            path.pop()
            rec_stack.remove(node)
        
        # Run DFS from all formula cells
        for cell_key in self._cell_precedents.keys():
            if cell_key not in visited:
                dfs(cell_key)
        
        return cycles

    def detect_dead_cells(self) -> list[dict[str, Any]]:
        """Find calculated cells that are not used by any other cells.
        
        Dead cells are formulas whose results are never referenced.
        They may indicate errors, obsolete calculations, or final outputs.
        
        Returns:
            List of dead cell info dicts with sheet, address, formula, and pattern.
        """
        dead_cells: list[dict[str, Any]] = []
        
        for sheet_name, cells in self.cells_by_sheet.items():
            for cell in cells:
                # Only check formula cells
                if not cell.get("formula"):
                    continue
                
                cell_key = (sheet_name, cell["address"])
                
                # Check if this cell has any dependents
                dependents = self._cell_dependents.get(cell_key, [])
                
                if not dependents:
                    dead_cells.append({
                        "sheet": sheet_name,
                        "address": cell["address"],
                        "formula": cell["formula"],
                        "pattern": cell.get("pattern", ""),
                        "row_label": cell.get("row_label", "")
                    })
        
        return dead_cells

    def calculate_model_health(self) -> dict[str, Any]:
        """Calculate a health score for the model.
        
        Score is 0-100 based on complexity and risk factors:
        - Base score starts at 100
        - Deductions for: circular refs, dead cells, external links, hidden sheets
        - Complexity adjustments based on formula count and cross-sheet refs
        
        Returns:
            Dict with score, grade, and breakdown of factors.
        """
        metadata = self.get_workbook_metadata()
        circular_refs = self.detect_circular_references()
        dead_cells = self.detect_dead_cells()
        
        # Start with perfect score
        score = 100
        issues: list[str] = []
        warnings: list[str] = []
        
        # Critical issues (large deductions)
        if circular_refs:
            deduction = min(30, len(circular_refs) * 10)
            score -= deduction
            issues.append(f"Circular references found: {len(circular_refs)} cycle(s)")
        
        if metadata["external_links"]:
            deduction = min(15, len(metadata["external_links"]) * 5)
            score -= deduction
            issues.append(f"External file dependencies: {len(metadata['external_links'])} file(s)")
        
        # Warnings (smaller deductions)
        if metadata["hidden_sheets"]:
            deduction = min(10, len(metadata["hidden_sheets"]) * 3)
            score -= deduction
            warnings.append(f"Hidden sheets: {len(metadata['hidden_sheets'])}")
        
        # Dead cells (may be intentional outputs, so smaller deduction)
        if dead_cells:
            # Only flag if there are many dead cells relative to total formulas
            dead_ratio = len(dead_cells) / max(metadata["total_formulas"], 1)
            if dead_ratio > 0.3:  # More than 30% dead cells is suspicious
                deduction = min(10, int(dead_ratio * 20))
                score -= deduction
                warnings.append(f"Unused calculations: {len(dead_cells)} ({int(dead_ratio*100)}% of formulas)")
        
        # Complexity factors (informational, minor impact)
        if metadata["total_formulas"] > 1000:
            score -= 5
            warnings.append(f"High formula count: {metadata['total_formulas']}")
        
        if metadata["cross_sheet_references"] > 500:
            score -= 5
            warnings.append(f"High cross-sheet complexity: {metadata['cross_sheet_references']} refs")
        
        # Calculate longest dependency chain (formula depth)
        max_depth = self._calculate_max_depth()
        if max_depth > 20:
            score -= 5
            warnings.append(f"Deep formula chains: {max_depth} levels")
        
        # Ensure score is in valid range
        score = max(0, min(100, score))
        
        # Assign grade
        if score >= 90:
            grade = "A"
        elif score >= 80:
            grade = "B"
        elif score >= 70:
            grade = "C"
        elif score >= 60:
            grade = "D"
        else:
            grade = "F"
        
        return {
            "score": score,
            "grade": grade,
            "issues": issues,
            "warnings": warnings,
            "circular_references": len(circular_refs),
            "dead_cells": len(dead_cells),
            "max_depth": max_depth,
            "external_links": len(metadata["external_links"]),
            "hidden_sheets": len(metadata["hidden_sheets"])
        }

    def _calculate_max_depth(self) -> int:
        """Calculate the maximum dependency chain depth.
        
        This measures how many levels of formulas reference other formulas.
        Deep chains can make models hard to understand and audit.
        """
        depth_cache: dict[tuple[str, str], int] = {}
        
        def get_depth(cell_key: tuple[str, str], visited: set) -> int:
            if cell_key in depth_cache:
                return depth_cache[cell_key]
            
            if cell_key in visited:
                return 0  # Circular reference, don't count
            
            precedents = self._cell_precedents.get(cell_key, [])
            if not precedents:
                depth_cache[cell_key] = 0
                return 0
            
            visited.add(cell_key)
            max_prec_depth = 0
            for prec in precedents:
                prec_depth = get_depth(prec, visited.copy())
                max_prec_depth = max(max_prec_depth, prec_depth)
            
            depth = max_prec_depth + 1
            depth_cache[cell_key] = depth
            return depth
        
        max_depth = 0
        for cell_key in self._cell_precedents.keys():
            depth = get_depth(cell_key, set())
            max_depth = max(max_depth, depth)
        
        return max_depth

    def export_to_markdown(self) -> str:
        """Generate a complete Markdown report of the model analysis.
        
        Returns:
            Markdown-formatted string with full analysis.
        """
        metadata = self.get_workbook_metadata()
        health = self.calculate_model_health()
        circular_refs = self.detect_circular_references()
        dead_cells = self.detect_dead_cells()
        dependencies = self.get_sheet_dependencies()
        
        lines: list[str] = []
        
        # Header
        lines.append("# Excel Model Analysis Report")
        lines.append("")
        lines.append("---")
        lines.append("")
        
        # Model Health
        lines.append("## Model Health Score")
        lines.append("")
        lines.append(f"**Score: {health['score']}/100 (Grade: {health['grade']})**")
        lines.append("")
        
        if health['issues']:
            lines.append("### Critical Issues")
            for issue in health['issues']:
                lines.append(f"- ❌ {issue}")
            lines.append("")
        
        if health['warnings']:
            lines.append("### Warnings")
            for warning in health['warnings']:
                lines.append(f"- ⚠️ {warning}")
            lines.append("")
        
        # Summary Statistics
        lines.append("## Summary Statistics")
        lines.append("")
        lines.append(f"| Metric | Value |")
        lines.append(f"|--------|-------|")
        lines.append(f"| Sheets | {metadata['sheet_count']} |")
        lines.append(f"| Total Cells | {metadata['total_cells']} |")
        lines.append(f"| Formulas | {metadata['total_formulas']} |")
        lines.append(f"| Cross-Sheet References | {metadata['cross_sheet_references']} |")
        lines.append(f"| Max Formula Depth | {health['max_depth']} |")
        lines.append("")
        
        # Sheet Details
        lines.append("## Sheets")
        lines.append("")
        lines.append("| Sheet Name | Rows | Cols | Cells | Formulas | Hidden |")
        lines.append("|------------|------|------|-------|----------|--------|")
        for sheet in metadata['sheets']:
            hidden = "Yes" if sheet['is_hidden'] else "No"
            lines.append(f"| {sheet['name']} | {sheet['rows']} | {sheet['columns']} | {sheet['cell_count']} | {sheet['formula_count']} | {hidden} |")
        lines.append("")
        
        # Dependencies
        lines.append("## Sheet Dependencies")
        lines.append("")
        for sheet, deps in dependencies.items():
            if deps:
                lines.append(f"- **{sheet}** depends on: {', '.join(deps)}")
        lines.append("")
        
        # Pattern Summary
        lines.append("## Business Patterns Detected")
        lines.append("")
        all_patterns: dict[str, int] = {}
        for sheet_cells in self.cells_by_sheet.values():
            for cell in sheet_cells:
                pattern = cell.get("pattern", "")
                if pattern:
                    all_patterns[pattern] = all_patterns.get(pattern, 0) + 1
        
        if all_patterns:
            lines.append("| Pattern | Count |")
            lines.append("|---------|-------|")
            for pattern, count in sorted(all_patterns.items(), key=lambda x: -x[1]):
                lines.append(f"| {pattern} | {count} |")
        else:
            lines.append("No specific patterns detected.")
        lines.append("")
        
        # Circular References
        if circular_refs:
            lines.append("## Circular References")
            lines.append("")
            lines.append("⚠️ **The following circular reference chains were detected:**")
            lines.append("")
            for i, cycle in enumerate(circular_refs[:5], 1):
                cycle_str = " → ".join([f"{c[0]}!{c[1]}" for c in cycle])
                lines.append(f"{i}. {cycle_str}")
            if len(circular_refs) > 5:
                lines.append(f"... and {len(circular_refs) - 5} more")
            lines.append("")
        
        # Dead Cells
        if dead_cells:
            lines.append("## Unused Calculations (Dead Cells)")
            lines.append("")
            lines.append("The following formula cells are not referenced by any other cells:")
            lines.append("")
            for cell in dead_cells[:20]:
                label = f" ({cell['row_label']})" if cell['row_label'] else ""
                lines.append(f"- {cell['sheet']}!{cell['address']}{label}")
            if len(dead_cells) > 20:
                lines.append(f"... and {len(dead_cells) - 20} more")
            lines.append("")
        
        # Named Ranges
        if metadata['named_ranges']:
            lines.append("## Named Ranges")
            lines.append("")
            lines.append("| Name | Sheet | Address |")
            lines.append("|------|-------|---------|")
            for nr in metadata['named_ranges']:
                lines.append(f"| {nr['name']} | {nr['sheet'] or 'N/A'} | {nr['address'] or 'N/A'} |")
            lines.append("")
        
        # Key Findings
        lines.append("## Key Findings")
        lines.append("")
        findings = self.get_key_findings()
        for finding in findings:
            lines.append(f"- {finding}")
        lines.append("")

        # Per-Sheet Breakdown
        lines.append("## Per-Sheet Breakdown")
        lines.append("")

        for sheet_name in self.sheet_names:
            cells = self.cells_by_sheet.get(sheet_name, [])
            lines.append(f"### {sheet_name}")
            lines.append("")

            if not cells:
                tb = getattr(self, "textbox_content", {}).get(sheet_name, [])
                if tb:
                    lines.append("**Text Box Content:**")
                    lines.append("")
                    for para in tb:
                        lines.append(f"> {para}")
                    lines.append("")
                else:
                    lines.append("(No cells found in this sheet.)")
                    lines.append("")
                continue

            formula_count = sum(1 for c in cells if c.get("formula"))
            type_counts: dict[str, int] = {}
            for c in cells:
                cls = c.get("classification", "")
                if cls:
                    type_counts[cls] = type_counts.get(cls, 0) + 1

            summary_parts = [f"{len(cells)} cells", f"{formula_count} formulas"]
            for t in ["Input", "Calculation", "Lookup", "Label"]:
                if type_counts.get(t, 0) > 0:
                    summary_parts.append(f"{type_counts[t]} {t}")
            deps_of = dependencies.get(sheet_name, [])
            if deps_of:
                summary_parts.append(f"References: {', '.join(deps_of)}")
            lines.append(f"_{' · '.join(summary_parts)}_")
            lines.append("")

            lines.append("| Cell | Row Label | Type | Readable Formula | Plain English |")
            lines.append("|------|-----------|------|-----------------|---------------|")
            max_rows = 150
            for c in cells[:max_rows]:
                addr = c.get("address", "")
                row_lbl = c.get("row_label", "")
                cls = c.get("classification", "")
                formula = c.get("formula", "")
                human = self.humanize_formula(sheet_name, formula) if formula else ""
                prec = self.get_cell_precedents(sheet_name, addr)
                desc = generate_cell_description(c, prec)
                human_escaped = human.replace("|", "\\|")
                row_lbl_escaped = row_lbl.replace("|", "\\|")
                desc_escaped = desc.replace("|", "\\|")
                lines.append(f"| {addr} | {row_lbl_escaped} | {cls} | {human_escaped} | {desc_escaped} |")
            if len(cells) > max_rows:
                lines.append(f"| ... | _{len(cells) - max_rows} more rows_ | | | |")
            lines.append("")

        # Footer
        lines.append("---")
        lines.append("")
        lines.append("*Report generated by Excel Model Analyzer*")
        
        return "\n".join(lines)

    # =========================================================================
    # STORY VIEW: Sheet Classification and LLM Context
    # =========================================================================

    def classify_sheets_by_role(self) -> dict[str, list[str]]:
        """Classify sheets into Input, Calculation, and Output roles.
        
        - Input sheets: Mostly static values, referenced by others but don't reference other sheets
        - Calculation sheets: Have formulas that reference other sheets
        - Output sheets: Referenced by nothing else (end of the chain)
        
        Returns:
            Dict with keys 'input', 'calculation', 'output' containing sheet names.
        """
        dependencies = self.get_sheet_dependencies()
        
        # Find which sheets are referenced by others
        referenced_by_others: set[str] = set()
        for sheet, deps in dependencies.items():
            for dep in deps:
                referenced_by_others.add(dep)
        
        input_sheets: list[str] = []
        calculation_sheets: list[str] = []
        output_sheets: list[str] = []
        
        for sheet_name in self.sheet_names:
            refs_other_sheets = len(dependencies.get(sheet_name, [])) > 0
            is_referenced = sheet_name in referenced_by_others
            
            # Count formulas in this sheet
            cells = self.cells_by_sheet.get(sheet_name, [])
            formula_count = sum(1 for c in cells if c.get("formula"))
            has_significant_formulas = formula_count > 5
            
            if not refs_other_sheets and is_referenced:
                # Doesn't reference others, but is referenced = Input
                input_sheets.append(sheet_name)
            elif refs_other_sheets and not is_referenced:
                # References others, but nothing references it = Output
                output_sheets.append(sheet_name)
            elif refs_other_sheets and is_referenced:
                # Both references and is referenced = Calculation
                calculation_sheets.append(sheet_name)
            elif not refs_other_sheets and not is_referenced:
                # Isolated sheet - classify by formula content
                if has_significant_formulas:
                    calculation_sheets.append(sheet_name)
                else:
                    input_sheets.append(sheet_name)
        
        return {
            "input": input_sheets,
            "calculation": calculation_sheets,
            "output": output_sheets
        }

    # Name-keyword heuristics for the 5-role classification.
    # Keys are roles, values are uppercase substrings to match against sheet names.
    # Easy to override: just extend or replace this dict before calling the method.
    SHEET_ROLE_KEYWORDS: dict[str, list[str]] = {
        "docs":         ["INSTRUCTION", "WELCOME", "README", "GUIDE", "NOTES",
                         "COVER", "TOC", "TABLE OF CONTENT", "DISCLAIMER"],
        "inputs":       ["ASSUMPTION", "INPUT", "DRIVER", "PARAM", "SCENARIO",
                         "SETUP", "CONFIG"],
        "statements":   ["INCOME", "CASHFLOW", "CASH FLOW", "BALANCE",
                         "P&L", "PNL", "PROFIT"],
        "outputs":      ["SUMMARY", "BREAKEVEN", "BREAK EVEN", "VAL",
                         "DASHBOARD", "KPI", "RESULT", "OVERVIEW", "REPORT"],
    }

    def classify_sheets_v2(self) -> dict[str, str]:
        """Classify every sheet into one of five roles.

        Roles: docs, inputs, calculations, statements, outputs.
        Returns {sheet_name: role}.

        Priority:
        1. Name-keyword heuristic (SHEET_ROLE_KEYWORDS).
        2. Dependency-based fallback from classify_sheets_by_role().
        3. Isolated sheets with no formulas and no cross-refs → docs.
        """
        role_map: dict[str, str] = {}

        # --- pass 1: name heuristics ------------------------------------------
        for sheet_name in self.sheet_names:
            upper = sheet_name.upper()
            matched_role: str | None = None
            for role, keywords in self.SHEET_ROLE_KEYWORDS.items():
                if any(kw in upper for kw in keywords):
                    matched_role = role
                    break
            if matched_role:
                role_map[sheet_name] = matched_role

        # --- pass 2: dependency-based fallback for remaining sheets ------------
        dep_roles = self.classify_sheets_by_role()
        dep_role_lookup: dict[str, str] = {}
        for role, sheets in dep_roles.items():
            for s in sheets:
                dep_role_lookup[s] = role

        for sheet_name in self.sheet_names:
            if sheet_name in role_map:
                continue
            dep_role = dep_role_lookup.get(sheet_name, "calculation")
            if dep_role == "input":
                role_map[sheet_name] = "inputs"
            elif dep_role == "output":
                role_map[sheet_name] = "outputs"
            else:
                role_map[sheet_name] = "calculations"

        # --- pass 3: reclassify truly isolated sheets as docs ------------------
        deps = self.get_sheet_dependencies()
        referenced_by: set[str] = set()
        for d in deps.values():
            referenced_by.update(d)

        for sheet_name in self.sheet_names:
            refs_others = len(deps.get(sheet_name, [])) > 0
            is_referenced = sheet_name in referenced_by
            cells = self.cells_by_sheet.get(sheet_name, [])
            formula_count = sum(1 for c in cells if c.get("formula"))
            has_textbox = bool(getattr(self, "textbox_content", {}).get(sheet_name))
            if not refs_others and not is_referenced and formula_count == 0:
                role_map[sheet_name] = "docs"
            elif not refs_others and not is_referenced and has_textbox and formula_count <= 2:
                role_map[sheet_name] = "docs"

        return role_map

    def get_column_headers(self) -> dict[str, list[str]]:
        """Extract column headers (row 1) from each sheet.
        
        This helps the LLM understand what data is in each sheet.
        
        Returns:
            Dict mapping sheet name to list of header values.
        """
        headers: dict[str, list[str]] = {}
        
        for sheet_name in self.sheet_names:
            worksheet = self.workbook[sheet_name]
            sheet_headers: list[str] = []
            
            # Get values from row 1
            for cell in worksheet[1]:
                if cell.value and isinstance(cell.value, str):
                    header_text = str(cell.value).strip()
                    if header_text and len(header_text) < 100:  # Skip very long text
                        sheet_headers.append(header_text)
            
            if sheet_headers:
                headers[sheet_name] = sheet_headers[:20]  # Limit to 20 headers per sheet
        
        return headers

    def get_llm_context(self) -> str:
        """Generate context string for LLM to understand the model.
        
        Returns a formatted string with sheet names, headers, and named ranges.
        """
        headers = self.get_column_headers()
        classification = self.classify_sheets_by_role()
        
        lines: list[str] = []
        
        lines.append("SHEET NAMES AND THEIR COLUMN HEADERS:")
        for sheet_name in self.sheet_names:
            sheet_headers = headers.get(sheet_name, [])
            if sheet_headers:
                lines.append(f"- {sheet_name}: {', '.join(sheet_headers)}")
            else:
                lines.append(f"- {sheet_name}: (no headers detected)")
        
        lines.append("")
        lines.append("SHEET CLASSIFICATION:")
        lines.append(f"- Input sheets (data entry): {', '.join(classification['input']) or 'None'}")
        lines.append(f"- Calculation sheets (formulas): {', '.join(classification['calculation']) or 'None'}")
        lines.append(f"- Output sheets (results): {', '.join(classification['output']) or 'None'}")
        
        if self.named_ranges:
            lines.append("")
            lines.append("NAMED RANGES:")
            for name, info in list(self.named_ranges.items())[:30]:
                lines.append(f"- {name}")

        if self.textbox_content:
            lines.append("")
            lines.append("SHEETS WITH TEXT BOX CONTENT (not in cells):")
            for sn, paras in self.textbox_content.items():
                preview = " ".join(paras)[:300]
                lines.append(f"- {sn}: {preview}")

        return "\n".join(lines)

    def get_key_findings(self) -> list[str]:
        """Generate key findings as bullet points for the Story View.
        
        Returns:
            List of finding strings.
        """
        findings: list[str] = []
        
        metadata = self.get_workbook_metadata()
        classification = self.classify_sheets_by_role()
        
        # Sheet organization
        findings.append(
            f"{metadata['sheet_count']} sheets: "
            f"{len(classification['input'])} input, "
            f"{len(classification['calculation'])} calculation, "
            f"{len(classification['output'])} output"
        )
        
        # Main calculation engine (sheets with most formulas)
        sheet_formulas = [
            (s['name'], s['formula_count']) 
            for s in metadata['sheets'] 
            if s['formula_count'] > 10
        ]
        sheet_formulas.sort(key=lambda x: -x[1])
        if sheet_formulas:
            top_sheets = [s[0] for s in sheet_formulas[:3]]
            findings.append(f"Main calculation engine: {', '.join(top_sheets)}")
        
        # Key inputs
        if classification['input']:
            findings.append(f"Key inputs from: {', '.join(classification['input'][:5])}")
        
        # Pattern counts
        all_patterns: dict[str, int] = {}
        for sheet_cells in self.cells_by_sheet.values():
            for cell in sheet_cells:
                pattern = cell.get("pattern", "")
                if pattern:
                    all_patterns[pattern] = all_patterns.get(pattern, 0) + 1
        
        if all_patterns.get("Business Rule", 0) > 0:
            findings.append(f"{all_patterns['Business Rule']} business rules detected (IF/CHOOSE logic)")
        
        if all_patterns.get("Lookup", 0) > 0:
            findings.append(f"{all_patterns['Lookup']} lookup references to data tables")
        
        if all_patterns.get("Aggregation", 0) > 0:
            findings.append(f"{all_patterns['Aggregation']} aggregation formulas (SUM/AVERAGE)")
        
        # Warnings
        if metadata['external_links']:
            findings.append(f"⚠️ References {len(metadata['external_links'])} external file(s)")
        
        if metadata['hidden_sheets']:
            findings.append(f"⚠️ {len(metadata['hidden_sheets'])} hidden sheet(s)")
        
        return findings

    def humanize_formula(self, sheet_name: str, formula: str) -> str:
        """Replace cell references in a formula with their row labels.
        
        Turns '=B8+B9+B10' into '= [Materials Cost] + [Subcontracting] + [Direct Labor]'
        by looking up what label is in column A for each referenced cell.
        """
        if not formula or not formula.startswith("="):
            return formula

        result = formula

        def _replace_ref(match: re.Match) -> str:
            ref_sheet = match.group("sheet1")
            cell_ref = match.group("cell1")
            if not cell_ref:
                return match.group(0)

            cell_clean = cell_ref.replace("$", "").upper()

            if ref_sheet:
                lookup_sheet = ref_sheet.strip("'").replace("''", "'")
            else:
                lookup_sheet = sheet_name

            label = self._row_label_lookup.get((lookup_sheet, cell_clean), "")
            if label:
                if lookup_sheet != sheet_name:
                    return f"[{label} from {lookup_sheet}]"
                return f"[{label}]"
            return match.group(0)

        result = self.CELL_OR_RANGE_REF_REGEX.sub(_replace_ref, result)
        return result

    def get_sheet_summary_context(self, sheet_name: str) -> str:
        """Build context for LLM to summarize a single sheet."""
        cells = self.cells_by_sheet.get(sheet_name, [])
        dependencies = self.get_sheet_dependencies()

        headers = self.get_column_headers().get(sheet_name, [])
        labels = self.get_row_labels().get(sheet_name, [])
        deps = dependencies.get(sheet_name, [])

        formula_count = sum(1 for c in cells if c.get("formula"))
        input_count = sum(1 for c in cells if c.get("classification") == "Input")

        lines = [
            f"Sheet: {sheet_name}",
            f"Column headers: {', '.join(headers) if headers else '(none)'}",
            f"Row labels: {', '.join(labels) if labels else '(none)'}",
            f"Depends on: {', '.join(deps) if deps else 'nothing (standalone)'}",
            f"Cells: {len(cells)}, Formulas: {formula_count}, Inputs: {input_count}",
        ]

        patterns: dict[str, int] = {}
        for c in cells:
            p = c.get("pattern", "")
            if p:
                patterns[p] = patterns.get(p, 0) + 1
        if patterns:
            lines.append(f"Patterns: {', '.join(f'{k}({v})' for k, v in patterns.items())}")

        tb = self.textbox_content.get(sheet_name, [])
        if tb:
            lines.append(f"Text box content: {' '.join(tb)[:500]}")

        return "\n".join(lines)

    def get_row_labels(self) -> dict[str, list[str]]:
        """Extract row labels from column A of each sheet.
        
        Row labels are the text values in column A that describe what each row
        represents (e.g., "Revenue", "Cost of Goods Sold", "Net Income").
        These give the LLM context about what each sheet actually calculates.
        
        Returns:
            Dict mapping sheet name to list of row label strings (max 10 per sheet).
        """
        row_labels: dict[str, list[str]] = {}
        
        for sheet_name in self.sheet_names:
            worksheet = self.workbook[sheet_name]
            labels: list[str] = []
            
            for row_num in range(1, min(worksheet.max_row or 1, 50) + 1):
                cell = worksheet.cell(row=row_num, column=1)
                if cell.value and isinstance(cell.value, str):
                    text = str(cell.value).strip()
                    if text and len(text) < 80 and not text.startswith("="):
                        labels.append(text)
                        if len(labels) >= 10:
                            break
            
            if labels:
                row_labels[sheet_name] = labels
        
        return row_labels

    def get_walkthrough_context(self) -> str:
        """Build rich context for the LLM to write a deep model walkthrough.
        
        Combines sheet names, column headers, row labels, dependency map,
        and sheet classification into one comprehensive text block.
        
        Returns:
            Formatted context string with all model structure information.
        """
        headers = self.get_column_headers()
        row_labels = self.get_row_labels()
        dependencies = self.get_sheet_dependencies()
        classification = self.classify_sheets_by_role()
        
        lines: list[str] = []
        
        lines.append("SHEET CLASSIFICATION:")
        lines.append(f"- Input sheets: {', '.join(classification['input']) or 'None'}")
        lines.append(f"- Calculation sheets: {', '.join(classification['calculation']) or 'None'}")
        lines.append(f"- Output sheets: {', '.join(classification['output']) or 'None'}")
        
        lines.append("")
        lines.append("SHEET DETAILS (name, column headers, row labels):")
        for sheet_name in self.sheet_names:
            lines.append(f"\n  Sheet: {sheet_name}")
            
            sheet_headers = headers.get(sheet_name, [])
            if sheet_headers:
                lines.append(f"  Column headers: {', '.join(sheet_headers)}")
            
            sheet_labels = row_labels.get(sheet_name, [])
            if sheet_labels:
                lines.append(f"  Row labels: {', '.join(sheet_labels)}")
            
            sheet_deps = dependencies.get(sheet_name, [])
            if sheet_deps:
                lines.append(f"  Depends on: {', '.join(sheet_deps)}")
            else:
                lines.append("  Depends on: nothing (standalone or input)")
        
        lines.append("")
        lines.append("DEPENDENCY MAP (which sheets feed into which):")
        for sheet_name, deps in dependencies.items():
            if deps:
                lines.append(f"- {sheet_name} uses data from: {', '.join(deps)}")
        
        if self.named_ranges:
            lines.append("")
            lines.append("NAMED RANGES:")
            for name, info in list(self.named_ranges.items())[:20]:
                lines.append(f"- {name}")
        
        return "\n".join(lines)

    # =========================================================================
    # SHEET-LEVEL DEEP DIVE
    # =========================================================================

    def get_sheet_connections(self, sheet_name: str) -> dict[str, list[str]]:
        """Return which sheets feed into *sheet_name* and which it feeds into.

        Uses the existing sheet-level dependency map but also computes the
        reverse direction (dependents).

        Returns:
            {"feeds_from": ["REVENUE", "VAL-1"], "feeds_into": ["INCOME", "SUMMARY"]}
        """
        dependencies = self.get_sheet_dependencies()

        feeds_from = dependencies.get(sheet_name, [])

        feeds_into: list[str] = []
        for other_sheet, deps in dependencies.items():
            if sheet_name in deps and other_sheet != sheet_name:
                feeds_into.append(other_sheet)

        return {"feeds_from": sorted(feeds_from), "feeds_into": sorted(feeds_into)}

    def get_sheet_internal_structure(self, sheet_name: str) -> dict[str, list[dict]]:
        """Classify cells within a sheet into Input / Calculation / Output / Header rows.

        - **Input**: no formula, referenced by at least one other cell
        - **Calculation**: has a formula AND is referenced by another cell in this sheet
        - **Output**: has a formula but nothing in this sheet depends on it (terminal)
        - **Header**: classification == "Label"

        Returns a dict with keys ``input_rows``, ``calculation_rows``,
        ``output_rows``, ``header_rows`` -- each a list of compact cell dicts.
        """
        cells = self.cells_by_sheet.get(sheet_name, [])

        input_rows: list[dict] = []
        calculation_rows: list[dict] = []
        output_rows: list[dict] = []
        header_rows: list[dict] = []

        for c in cells:
            mini = {
                "address": c["address"],
                "label": c.get("row_label", ""),
                "type": c.get("classification", ""),
                "pattern": c.get("pattern", ""),
            }

            if c.get("classification") == "Label":
                header_rows.append(mini)
                continue

            has_formula = bool(c.get("formula"))
            cell_key = (sheet_name, c["address"])

            dependents_in_sheet = [
                d for d in self._cell_dependents.get(cell_key, [])
                if d[0] == sheet_name
            ]

            if not has_formula:
                if dependents_in_sheet or c.get("classification") == "Input":
                    input_rows.append(mini)
                continue

            if dependents_in_sheet:
                calculation_rows.append(mini)
            else:
                output_rows.append(mini)

        return {
            "input_rows": input_rows,
            "calculation_rows": calculation_rows,
            "output_rows": output_rows,
            "header_rows": header_rows,
        }

    # =========================================================================
    # CHAT CONTEXT BUILDERS
    # =========================================================================

    def build_chat_context(self) -> str:
        """Build a comprehensive but token-efficient context string for the chat bot.

        Includes sheet names, roles, headers, row labels, dependency map,
        named ranges, patterns summary, and key findings -- everything the LLM
        needs to answer general questions without cell-level detail.
        """
        headers = self.get_column_headers()
        row_labels = self.get_row_labels()
        dependencies = self.get_sheet_dependencies()
        classification = self.classify_sheets_by_role()
        findings = self.get_key_findings()

        lines: list[str] = []

        lines.append("=== WORKBOOK OVERVIEW ===")
        lines.append(f"Sheets ({len(self.sheet_names)}): {', '.join(self.sheet_names)}")
        if self.hidden_sheets:
            lines.append(f"Hidden sheets: {', '.join(self.hidden_sheets)}")

        lines.append("")
        lines.append("=== SHEET ROLES ===")
        lines.append(f"Input sheets: {', '.join(classification['input']) or 'None'}")
        lines.append(f"Calculation sheets: {', '.join(classification['calculation']) or 'None'}")
        lines.append(f"Output sheets: {', '.join(classification['output']) or 'None'}")

        lines.append("")
        lines.append("=== PER-SHEET SUMMARY ===")
        for sn in self.sheet_names:
            cells = self.cells_by_sheet.get(sn, [])
            n_formula = sum(1 for c in cells if c.get("formula"))
            n_input = sum(1 for c in cells if c.get("classification") == "Input")
            deps = dependencies.get(sn, [])
            hdrs = headers.get(sn, [])
            lbls = row_labels.get(sn, [])

            patterns: dict[str, int] = {}
            for c in cells:
                p = c.get("pattern", "")
                if p:
                    patterns[p] = patterns.get(p, 0) + 1

            parts = [f"{sn}: {len(cells)} cells, {n_formula} formulas, {n_input} inputs"]
            if deps:
                parts.append(f"depends on [{', '.join(deps)}]")
            if hdrs:
                parts.append(f"headers: {', '.join(hdrs[:12])}")
            if lbls:
                parts.append(f"row labels: {', '.join(lbls[:12])}")
            if patterns:
                parts.append(f"patterns: {', '.join(f'{k}({v})' for k, v in patterns.items())}")
            tb = self.textbox_content.get(sn, [])
            if tb:
                parts.append(f"textbox: {' '.join(tb)[:200]}")

            lines.append(" | ".join(parts))

        lines.append("")
        lines.append("=== DEPENDENCY MAP ===")
        for sn in self.sheet_names:
            deps = dependencies.get(sn, [])
            if deps:
                lines.append(f"{sn} <- {', '.join(deps)}")

        if self.named_ranges:
            lines.append("")
            lines.append("=== NAMED RANGES ===")
            for name, info in list(self.named_ranges.items())[:40]:
                lines.append(f"{name}: {info.get('sheet', '?')}!{info.get('address', '?')}")

        if findings:
            lines.append("")
            lines.append("=== KEY FINDINGS ===")
            for f in findings:
                lines.append(f"- {f}")

        return "\n".join(lines)

    def get_sheet_detail_context(self, sheet_name: str) -> str:
        """Build detailed cell-level context for one sheet (for chat retrieval).

        Includes every cell with address, row label, value, humanized formula,
        classification, precedents, and dependents.
        """
        cells = self.cells_by_sheet.get(sheet_name, [])
        tb = self.textbox_content.get(sheet_name, [])

        if not cells and not tb:
            return f"Sheet '{sheet_name}' has no parsed cells or text box content."

        lines: list[str] = [f"=== DETAILED CELLS FOR SHEET: {sheet_name} ==="]

        if tb:
            lines.append(f"TEXT BOX CONTENT (shape overlaid on sheet):")
            lines.append("\n".join(tb))

        for c in cells:
            addr = c["address"]
            cell_key = (sheet_name, addr)

            parts = [f"{addr}"]
            if c.get("row_label"):
                parts.append(f'label="{c["row_label"]}"')
            parts.append(f"type={c.get('classification', '?')}")
            if c.get("pattern"):
                parts.append(f"pattern={c['pattern']}")

            if c.get("formula"):
                human = self.humanize_formula(sheet_name, c["formula"])
                parts.append(f"formula={human}")
            elif c.get("value") is not None:
                val = str(c["value"])
                if len(val) > 60:
                    val = val[:57] + "..."
                parts.append(f"value={val}")

            prec = self._cell_precedents.get(cell_key, [])
            if prec:
                prec_strs = [f"{s}!{a}" for s, a in prec]
                parts.append(f"depends_on=[{', '.join(prec_strs)}]")

            deps = self._cell_dependents.get(cell_key, [])
            if deps:
                dep_strs = [f"{s}!{a}" for s, a in deps]
                parts.append(f"used_by=[{', '.join(dep_strs)}]")

            lines.append(" | ".join(parts))

        return "\n".join(lines)
