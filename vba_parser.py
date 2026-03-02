"""VBA Parser module for extracting and analyzing VBA macros from Excel files.

This module uses oletools to extract VBA code from .xlsm files and provides
analysis of the macros including:
- List of modules, classes, and forms
- Sub/Function extraction
- Cell reference detection in VBA code
"""

from __future__ import annotations

import re
from typing import Any


class VbaParser:
    """Parse VBA macros from Excel files with macros (.xlsm).
    
    Uses oletools library to extract VBA source code and provides
    analysis of what the macros do.
    """
    
    # Regex to find cell references in VBA code
    # Matches patterns like: Range("A1"), Cells(1,1), [A1], Range("Sheet1!A1")
    CELL_REF_PATTERNS = [
        re.compile(r'Range\s*\(\s*["\']([^"\']+)["\']\s*\)', re.IGNORECASE),
        re.compile(r'Cells\s*\(\s*(\d+)\s*,\s*(\d+)\s*\)', re.IGNORECASE),
        re.compile(r'\[([A-Z]+\d+(?::[A-Z]+\d+)?)\]', re.IGNORECASE),
    ]
    
    # Regex to find Sub and Function declarations
    SUB_FUNC_PATTERN = re.compile(
        r'^\s*(Public\s+|Private\s+)?(Sub|Function)\s+(\w+)\s*\((.*?)\)',
        re.IGNORECASE | re.MULTILINE
    )
    
    def __init__(self, file_path_or_bytes: Any) -> None:
        """Initialize the VBA parser.
        
        Args:
            file_path_or_bytes: Path to .xlsm file or file-like object
        """
        self.modules: list[dict[str, Any]] = []
        self.procedures: list[dict[str, Any]] = []
        self.cell_references: set[str] = set()
        self.has_vba = False
        self.error: str | None = None
        
        self._parse_vba(file_path_or_bytes)
    
    def _parse_vba(self, file_path_or_bytes: Any) -> None:
        """Extract and parse VBA code from the file."""
        try:
            from oletools.olevba import VBA_Parser as OleVbaParser
            
            # Create parser
            vba_parser = OleVbaParser(file_path_or_bytes)
            
            if not vba_parser.detect_vba_macros():
                self.has_vba = False
                return
            
            self.has_vba = True
            
            # Extract all VBA modules
            for (filename, stream_path, vba_filename, vba_code) in vba_parser.extract_macros():
                if vba_code:
                    module_info = {
                        "name": vba_filename or "Unknown",
                        "type": self._detect_module_type(vba_filename, vba_code),
                        "code": vba_code,
                        "line_count": len(vba_code.splitlines()),
                        "procedures": []
                    }
                    
                    # Extract procedures from this module
                    procs = self._extract_procedures(vba_code, vba_filename)
                    module_info["procedures"] = procs
                    self.procedures.extend(procs)
                    
                    # Extract cell references
                    refs = self._extract_cell_references(vba_code)
                    self.cell_references.update(refs)
                    
                    self.modules.append(module_info)
            
            vba_parser.close()
            
        except ImportError:
            self.error = "oletools library not installed"
        except Exception as e:
            self.error = str(e)
    
    def _detect_module_type(self, filename: str | None, code: str) -> str:
        """Detect the type of VBA module."""
        if not filename:
            return "Unknown"
        
        filename_lower = filename.lower()
        
        if filename_lower.startswith("thisworkbook"):
            return "Workbook"
        elif filename_lower.startswith("sheet"):
            return "Worksheet"
        elif "class" in filename_lower or "Class " in code[:100]:
            return "Class"
        elif "userform" in filename_lower or filename_lower.endswith(".frm"):
            return "UserForm"
        else:
            return "Module"
    
    def _extract_procedures(self, code: str, module_name: str | None) -> list[dict[str, Any]]:
        """Extract all Sub and Function declarations from VBA code."""
        procedures = []
        
        for match in self.SUB_FUNC_PATTERN.finditer(code):
            visibility = (match.group(1) or "Public").strip()
            proc_type = match.group(2)  # Sub or Function
            proc_name = match.group(3)
            parameters = match.group(4).strip()
            
            # Find the procedure body (simplified - just get line count)
            start_pos = match.end()
            end_pattern = re.compile(
                rf'^\s*End\s+{proc_type}\s*$',
                re.IGNORECASE | re.MULTILINE
            )
            end_match = end_pattern.search(code, start_pos)
            
            if end_match:
                body = code[start_pos:end_match.start()]
                line_count = len(body.splitlines())
            else:
                body = ""
                line_count = 0
            
            # Detect cell references in this procedure
            proc_refs = self._extract_cell_references(body)
            
            procedures.append({
                "module": module_name or "Unknown",
                "name": proc_name,
                "type": proc_type,
                "visibility": visibility,
                "parameters": parameters,
                "line_count": line_count,
                "cell_references": list(proc_refs),
                "description": self._generate_procedure_description(proc_name, proc_type, proc_refs)
            })
        
        return procedures
    
    def _extract_cell_references(self, code: str) -> set[str]:
        """Extract all cell references from VBA code."""
        refs: set[str] = set()
        
        for pattern in self.CELL_REF_PATTERNS:
            for match in pattern.finditer(code):
                if match.lastindex == 1:
                    # Range("A1") or [A1] pattern
                    refs.add(match.group(1).upper())
                elif match.lastindex == 2:
                    # Cells(row, col) pattern - convert to A1 notation
                    try:
                        row = int(match.group(1))
                        col = int(match.group(2))
                        col_letter = self._col_to_letter(col)
                        refs.add(f"{col_letter}{row}")
                    except ValueError:
                        pass
        
        return refs
    
    @staticmethod
    def _col_to_letter(col: int) -> str:
        """Convert column number to letter (1=A, 2=B, etc.)."""
        result = ""
        while col > 0:
            col, remainder = divmod(col - 1, 26)
            result = chr(65 + remainder) + result
        return result
    
    def _generate_procedure_description(
        self, 
        name: str, 
        proc_type: str, 
        refs: set[str]
    ) -> str:
        """Generate a plain English description of what a procedure does."""
        name_lower = name.lower()
        
        # Event handlers
        if name_lower.startswith("workbook_"):
            event = name_lower.replace("workbook_", "").replace("_", " ")
            return f"Runs when the workbook {event}"
        
        if name_lower.startswith("worksheet_"):
            event = name_lower.replace("worksheet_", "").replace("_", " ")
            return f"Runs when the worksheet {event}"
        
        # Common naming patterns
        if name_lower.startswith("btn") or name_lower.startswith("cmd"):
            return "Button click handler"
        
        if "calculate" in name_lower or "calc" in name_lower:
            return "Performs calculations"
        
        if "update" in name_lower:
            return "Updates data or cells"
        
        if "refresh" in name_lower:
            return "Refreshes data"
        
        if "clear" in name_lower:
            return "Clears data or cells"
        
        if "save" in name_lower:
            return "Saves data"
        
        if "load" in name_lower or "import" in name_lower:
            return "Loads or imports data"
        
        if "export" in name_lower:
            return "Exports data"
        
        # Generic description
        if refs:
            return f"Interacts with cells: {', '.join(list(refs)[:3])}"
        
        return f"Custom {proc_type.lower()}"
    
    def get_summary(self) -> dict[str, Any]:
        """Get a summary of the VBA analysis.
        
        Returns:
            Dict with module count, procedure count, cell references, etc.
        """
        return {
            "has_vba": self.has_vba,
            "error": self.error,
            "module_count": len(self.modules),
            "procedure_count": len(self.procedures),
            "cell_references": sorted(list(self.cell_references)),
            "modules": [
                {
                    "name": m["name"],
                    "type": m["type"],
                    "line_count": m["line_count"],
                    "procedure_count": len(m["procedures"])
                }
                for m in self.modules
            ],
            "procedures": self.procedures
        }
