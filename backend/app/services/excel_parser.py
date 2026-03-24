"""
Excel Parsing Pipeline































































    print(f"    ... and {len(intermediate_outputs) - 10} more")if len(intermediate_outputs) > 10:    print(f"    {f.name:45s} group={f.group}  sheet={f.sheet}")for f in intermediate_outputs[:10]:print(f"\n  INTERMEDIATE outputs ({len(intermediate_outputs)}):")    print(f"    {f.name:45s} group={f.group}  sheet={f.sheet}")for f in final_outputs:print(f"\n  FINAL outputs ({len(final_outputs)}):")intermediate_outputs = [f for f in schema.output_fields if f.group == "intermediate"]final_outputs = [f for f in schema.output_fields if f.group != "intermediate"]print(f"\nOutputs: {len(schema.output_fields)} (was 87)")    print(f"  {f.name:45s} sheet={f.sheet}  default={str(f.default_value)[:40]}")for f in schema.input_fields:print(f"Inputs: {len(schema.input_fields)} (was 22)")print(f"\n=== RESULTS WITH FIXES ===")schema = parser.extract()# Now extract with fixes    print("\nAll sheets in one cluster (no filtering needed)")else:    print(f"\nPrimary cluster: {len(primary)} sheets")if primary:primary = parser._get_primary_cluster_sheets()        print(f"  [{role:12s}] {sh}")        role = next((si.role.value for si in parser._sheet_infos if si.sheet_name == sh), "?")    for sh in sorted(cluster):    print(f"\nCluster {i+1} ({len(cluster)} sheets):")for i, cluster in enumerate(clusters):clusters = parser._find_connected_sheet_clusters()print("=== SHEET CLUSTERS ===")# Test sheet clusteringparser.inspect()parser = ExcelRaterParser(excel_path)print()print(f"Parsing: {excel_path}")excel_path = os.path.join(rater_dir, excel_files[0])    sys.exit(1)    print("No Excel file found in", rater_dir)if not excel_files:excel_files = [f for f in os.listdir(rater_dir) if f.endswith((".xlsx", ".xlsm"))]import os# Find the Excel file        break        rater_dir = d.replace("schema.json", "")    if "excess" in s.get("rater_name", "").lower() or "follow" in s.get("rater_name", "").lower():        s = json.load(f)    with open(d) as f:for d in glob.glob("backend/data/raters/*/schema.json"):# Find the Excess Follow raterfrom app.services.excel_parser import ExcelRaterParsersys.path.insert(0, "backend")======================
Extracts inputs, outputs, lookup tables, and formula dependencies from
arbitrary insurance rater workbooks. Adapts to varying sheet layouts by
detecting naming conventions (Xinput_/Xoutput_ prefixed named ranges,
label+value cell pairs, and tabular regions).

Design principles:
  - Logical chunking: keep related rows together (tables stay intact).
  - Two-pass: first *inspect* (survey sheets, named ranges, tables),
              then *extract* (pull values, formulas, options).
  - Strict retrieval: only data present in the Excel is surfaced.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.utils.cell import range_boundaries, column_index_from_string
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.models.schemas import (
    FieldOption,
    FieldType,
    FormulaMapping,
    LookupTable,
    RaterField,
    RaterSchema,
    SheetInfo,
    SheetRole,
    ValidationRule,
)
from app.config import (
    PARSER_INSTRUCTION_KEYWORDS,
    PARSER_FINAL_OUTPUT_KEYWORDS,
    PARSER_MIN_FIELD_NAME_LENGTH,
)


# ── helpers ──────────────────────────────────────────────────────────────

_XINPUT_RE = re.compile(r"^[Xx][Ii]nput_(\d+)_(.+)$")
_XINPUT_UNNUMBERED_RE = re.compile(r"^[Xx][Ii]nput_(.+)$")
_XOUTPUT_RE = re.compile(r"^[Xx][Oo]utput_(.+)$")
_LABEL_COL_OFFSET = {
    # (label_col, value_col) relative patterns observed in sample raters
    "Homeowners": ("A", "E"),
    "MPL": ("A", "B"),
    "PAR": ("B", "D"),
}


def _cell_value(cell: Cell) -> Any:
    """Return the raw value of a cell (formula string if present)."""
    return cell.value


def _is_formula(cell: Cell) -> bool:
    if cell.value is None:
        return False
    s = str(cell.value)
    if not s.startswith("="):
        return False
    # "= Calculated Premium" etc. are labels, not real formulas
    # Real formulas start with = followed by a function name, cell ref, or operator
    rest = s[1:].lstrip()
    if not rest:
        return False
    # Real formula: starts with letter (function/cell ref), digit, +, -, (, '
    if rest[0] in ('+', '-', '(', "'") or rest[0].isdigit():
        return True
    # Check if it starts with a function name or cell reference (A1, Sheet!A1, etc.)
    if re.match(r'^[A-Za-z]', rest):
        # If it looks like "= Some Label Text", it's not a formula
        # Real formulas have ( or ! or operators soon after the first word
        if re.match(r'^[A-Z]{1,3}\d{1,7}', rest, re.IGNORECASE):
            return True  # Cell reference like =A1
        if re.match(r'^[A-Za-z_]+\s*\(', rest):
            return True  # Function call like =SUM(
        if re.match(r'^[A-Za-z_]+\s*!', rest):
            return True  # Sheet reference like =Sheet1!
        if re.match(r'^[A-Za-z_\'"]+.*[+\-*/^&=<>]', rest):
            return True  # Expression with operators
        return False  # Likely just a label
    return False


def _clean_label(raw: str) -> str:
    """Turn an Excel label into a readable string, sanitizing encoding artifacts."""
    # Replace common Windows-1252 characters that may sneak through
    cleaned = raw.replace("\u0092", "\u2019").replace("\u0093", "\u201c").replace("\u0094", "\u201d")
    return cleaned.strip().rstrip(":").strip()


def _slugify(name: str) -> str:
    """Convert human label to a machine-safe key."""
    s = re.sub(r"[^a-zA-Z0-9]+", "_", name)
    return s.strip("_")


# ── FIX 2: Garbage field rejection filter ────────────────────────────────
# Note: Keywords are now configurable via app.config (PARSER_INSTRUCTION_KEYWORDS)


def _is_garbage_field(slug: str, label: str, default_value: Any) -> bool:
    """
    Return True if a field is clearly not a real input (instruction text,
    single-char names, arrow-prefixed defaults, etc.).
    Uses configurable thresholds from app.config.
    """
    # Short slugs (configurable min length)
    if len(slug) < PARSER_MIN_FIELD_NAME_LENGTH:
        return True
    # Instruction / header text in the label (configurable keywords)
    label_lower = label.lower()
    if any(kw in label_lower for kw in PARSER_INSTRUCTION_KEYWORDS):
        return True
    # Default value starts with arrow instruction
    dv = str(default_value or "")
    if dv.startswith("<--") or dv.startswith("-->"):
        return True
    # Default value is long instruction text (not a real input value)
    if len(dv) > 80 and not isinstance(default_value, (int, float)):
        return True
    # Default value is clearly an instruction, not a value
    dv_lower = dv.lower()
    if any(kw in dv_lower for kw in ("all inputs should", "inputs are in",
                                      "leave cell blank")):
        return True
    # Default value looks like a label/header rather than a real value
    # (multi-word text with spaces that doesn't look like a dropdown option)
    if (isinstance(default_value, str) and " " in dv
            and not isinstance(default_value, (int, float))
            and len(dv) > 5
            and not any(c.isdigit() for c in dv)
            and dv_lower == slug.lower().replace("_", " ")):
        # Default value is just the slug reformatted — it's a header
        return True
    return False


def _guess_field_type(value: Any, options: list | None = None) -> FieldType:
    if options:
        return FieldType.SELECT
    if isinstance(value, bool):
        return FieldType.BOOLEAN
    if isinstance(value, (int, float)):
        return FieldType.NUMBER
    if value and re.match(r"^\d{4}-\d{2}-\d{2}", str(value)):
        return FieldType.DATE
    return FieldType.TEXT


def _detect_sheet_role(ws: Worksheet, sheet_name: str) -> SheetRole:
    """Heuristically tag a sheet's role."""
    name_lower = sheet_name.lower()
    if any(k in name_lower for k in ("input", "rater", "application", "rating step")):
        return SheetRole.INPUT
    if any(k in name_lower for k in ("pick list", "code", "rate table", "lookup", "index")):
        return SheetRole.LOOKUP
    if any(k in name_lower for k in ("output", "premium", "result", "final", "report", "illustration")):
        return SheetRole.OUTPUT
    if any(k in name_lower for k in ("calc", "solve", "cashflow", "formula", "factor", "endorsement")):
        return SheetRole.CALCULATION
    return SheetRole.UNKNOWN


# ── Main Parsing Class ───────────────────────────────────────────────────

class ExcelRaterParser:
    """
    Two-phase parser for insurance rater Excel workbooks.
    Phase 1 – Inspect: survey sheets, named ranges, detect tables.
    Phase 2 – Extract: pull input fields, output fields, lookup tables, formulas.
    """

    def __init__(self, file_path: str | Path):
        self.file_path = Path(file_path)
        # Use read_only mode for faster loading of large files
        self.wb: Workbook = openpyxl.load_workbook(
            str(self.file_path), data_only=False, read_only=True
        )
        self.wb_data: Workbook = openpyxl.load_workbook(
            str(self.file_path), data_only=True, read_only=True
        )
        self._named_ranges: dict[str, dict] = {}
        self._input_fields: list[RaterField] = []
        self._output_fields: list[RaterField] = []
        self._lookup_tables: list[LookupTable] = []
        self._lookup_mapping_sources: dict[str, str] = {}
        self._sheet_dropdown_candidates: dict[str, dict[str, list[Any]]] = {}
        self._workbook_dropdown_candidates: list[dict[str, Any]] = []
        self._formula_mappings: list[FormulaMapping] = []
        self._sheet_infos: list[SheetInfo] = []

    # ── Phase 1: Inspect ─────────────────────────────────────────────────

    def inspect(self) -> list[SheetInfo]:
        """Survey every sheet and catalogue named ranges."""
        for sn in self.wb.sheetnames:
            ws = self.wb[sn]
            role = _detect_sheet_role(ws, sn)
            self._sheet_infos.append(SheetInfo(
                sheet_name=sn,
                role=role,
                row_count=ws.max_row or 0,
                col_count=ws.max_column or 0,
            ))

        # Catalogue defined names
        for name, defn in self.wb.defined_names.items():
            try:
                for title, coord in defn.destinations:
                    ws = self.wb[title]
                    cell = ws[coord]
                    ws_data = self.wb_data[title]
                    cell_data = ws_data[coord]
                    self._named_ranges[name] = {
                        "sheet": title,
                        "coord": coord,
                        "formula_value": cell.value,
                        "computed_value": cell_data.value,
                        "is_formula": _is_formula(cell),
                    }
            except Exception:
                # Named range may reference a deleted or external sheet
                pass

        return self._sheet_infos

    # ── Sheet connectivity clustering (FIX 1) ────────────────────────────

    def _find_connected_sheet_clusters(self) -> list[set[str]]:
        """
        Build a formula-based connectivity graph between sheets and return
        connected components.  This lets us filter out unrelated sheets
        (e.g. D&O sheets embedded in an Excess Follow workbook).
        """
        all_sheets = {si.sheet_name for si in self._sheet_infos}
        graph: dict[str, set[str]] = {s: set() for s in all_sheets}

        for si in self._sheet_infos:
            ws = self.wb[si.sheet_name]
            max_row = min(si.row_count, 200)
            max_col = min(si.col_count, 20)
            for row in ws.iter_rows(min_row=1, max_row=max_row,
                                     min_col=1, max_col=max_col):
                for cell in row:
                    if _is_formula(cell):
                        formula_str = str(cell.value)
                        # Extract sheet references: 'Sheet Name'!A1 or SheetName!A1
                        refs = re.findall(r"'([^']+)'!", formula_str)
                        refs += re.findall(r"(?<!')([A-Za-z_][A-Za-z0-9_ ]*?)!", formula_str)
                        for ref in refs:
                            ref_clean = ref.strip("'").strip()
                            if ref_clean in all_sheets and ref_clean != si.sheet_name:
                                graph[si.sheet_name].add(ref_clean)
                                graph[ref_clean].add(si.sheet_name)

        # BFS to find connected components
        visited: set[str] = set()
        clusters: list[set[str]] = []
        for sheet in all_sheets:
            if sheet not in visited:
                cluster: set[str] = set()
                queue = [sheet]
                while queue:
                    s = queue.pop(0)
                    if s in visited:
                        continue
                    visited.add(s)
                    cluster.add(s)
                    queue.extend(graph[s] - visited)
                clusters.append(cluster)
        return clusters

    def _get_primary_cluster_sheets(self) -> set[str] | None:
        """
        Identify the primary sheet cluster (the one containing the most
        INPUT + OUTPUT role sheets for the main rater).  Returns None if
        there's only one cluster (no filtering needed).
        """
        clusters = self._find_connected_sheet_clusters()
        if len(clusters) <= 1:
            return None  # Only one cluster — all sheets are connected

        # Score each cluster: INPUT and OUTPUT sheets count more than others
        input_output_sheets = {
            si.sheet_name for si in self._sheet_infos
            if si.role in (SheetRole.INPUT, SheetRole.OUTPUT)
        }
        best_cluster = None
        best_score = -1
        for cluster in clusters:
            # Primary score: number of INPUT + OUTPUT sheets
            score = len(cluster & input_output_sheets)
            if score > best_score or (score == best_score and
                                       best_cluster is not None and
                                       len(cluster) > len(best_cluster)):
                best_score = score
                best_cluster = cluster

        return best_cluster

    # ── Phase 2: Extract ─────────────────────────────────────────────────

    def extract(self) -> RaterSchema:
        """
        Pull inputs, outputs, lookup tables, and formula mappings
        from the inspected workbook.
        """
        if not self._sheet_infos:
            self.inspect()

        self._extract_named_range_fields()
        self._extract_label_value_fields()
        self._extract_empty_input_cells()  # FIX 3: Detect empty cells referenced by formulas
        self._extract_lookup_tables()
        lookup_mappings = self.extract_lookup_mappings()
        if lookup_mappings:
            self._attach_lookup_mappings(lookup_mappings)
            self._apply_lookup_mappings_to_fields(lookup_mappings)
        self._apply_fallback_dropdowns()
        self._extract_formula_mappings()
        self._deduplicate_fields()
        self._classify_outputs_by_dag()

        rater_name = self.file_path.stem
        return RaterSchema(
            rater_name=rater_name,
            file_name=self.file_path.name,
            sheets=self._sheet_infos,
            input_fields=sorted(self._input_fields, key=lambda f: f.order),
            output_fields=sorted(self._output_fields, key=lambda f: f.order),
            lookup_tables=self._lookup_tables,
            formula_mappings=self._formula_mappings,
        )

    # ── Named range extraction ───────────────────────────────────────────

    @staticmethod
    def _clean_label(label: str) -> str:
        """Expand common abbreviations in a label produced by .title()."""
        label = label.replace(" W ", " with ")
        label = re.sub(r"\bAnnualprem\b", "Annualized Premium", label)
        label = re.sub(r"\bPremtarget\b", "Premium Target", label)
        label = re.sub(r"\bPrem Freq\b", "Premium Frequency", label)
        label = re.sub(r"\bPrem Term\b", "Premium Term", label)
        label = re.sub(r"\bBenterm\b", "Benefit Term", label)
        label = re.sub(r"\bPrem\b", "Premium", label)
        label = re.sub(r"\bSumassured\b", "Sum Assured", label)
        label = re.sub(r"\bSa\b", "Sum Assured", label)
        label = re.sub(r"\bMat Age\b", "Maturity Age", label)
        label = re.sub(r"\bDb Option\b", "DB Option", label)
        label = re.sub(r"\bDb Xtpp\b", "DB xTPP", label)
        label = re.sub(r"\bDod Int\b", "DoD Interest", label)
        label = re.sub(r"\bCalcby\b", "Calculate By", label)
        # Full-string overrides (must run after abbreviation expansion)
        label = re.sub(r"^Modal Premium with Discount$", "Premium After Discount", label)
        return label

    def _extract_named_range_fields(self):
        # Track max order for unnumbered inputs
        max_order = 0
        for name, info in self._named_ranges.items():
            m_in = _XINPUT_RE.match(name)
            m_out = _XOUTPUT_RE.match(name)

            if m_in:
                order = int(m_in.group(1))
                max_order = max(max_order, order)
                label = self._clean_label(m_in.group(2).replace("_", " ").title())
                slug = _slugify(m_in.group(2))
                value = info["computed_value"]
                options = self._find_options_for_cell(info["sheet"], info["coord"])
                ft = _guess_field_type(value, options)
                validation = self._find_validation(info["sheet"], info["coord"])

                self._input_fields.append(RaterField(
                    name=slug,
                    label=label,
                    field_type=ft,
                    default_value=value,
                    options=options,
                    validation=validation,
                    sheet=info["sheet"],
                    cell_ref=info["coord"],
                    is_output=False,
                    order=order,
                    group=self._guess_group(label, info["sheet"]),
                ))

            elif m_out:
                raw_suffix = m_out.group(1)
                # Strip leading numeric ordering prefix (e.g. "01_" or "05_")
                clean_suffix = re.sub(r"^\d+_", "", raw_suffix)
                label = self._clean_label(clean_suffix.replace("_", " ").title())
                slug = _slugify(m_out.group(1))
                value = info["computed_value"]
                formula = str(info["formula_value"]) if info["is_formula"] else None

                self._output_fields.append(RaterField(
                    name=slug,
                    label=label,
                    field_type=FieldType.NUMBER if isinstance(value, (int, float)) else FieldType.TEXT,
                    default_value=value,
                    sheet=info["sheet"],
                    cell_ref=info["coord"],
                    is_output=True,
                    formula=formula,
                    group="Premium Output",
                ))

            else:
                # Fallback: unnumbered xInput_ (e.g. xInput_Rider_Purchase)
                m_in_unnum = _XINPUT_UNNUMBERED_RE.match(name)
                if m_in_unnum:
                    max_order += 1
                    label = self._clean_label(m_in_unnum.group(1).replace("_", " ").title())
                    slug = _slugify(m_in_unnum.group(1))
                    value = info["computed_value"]
                    options = self._find_options_for_cell(info["sheet"], info["coord"])
                    ft = _guess_field_type(value, options)
                    validation = self._find_validation(info["sheet"], info["coord"])

                    self._input_fields.append(RaterField(
                        name=slug,
                        label=label,
                        field_type=ft,
                        default_value=value,
                        options=options,
                        validation=validation,
                        sheet=info["sheet"],
                        cell_ref=info["coord"],
                        is_output=False,
                        order=max_order,
                        group=self._guess_group(label, info["sheet"]),
                    ))

    # ── Label/value pair extraction (fallback for sheets without Xinput) ──

    def _extract_label_value_fields(self):
        """
        Scan sheets tagged as INPUT, OUTPUT, or CALCULATION for label/value
        cell pairs.  INPUT sheets produce both input and output fields;
        OUTPUT / CALCULATION sheets only produce output fields (formula
        cells).  Sheets that already have Xinput_ named-range fields only
        get scanned for ADDITIONAL output fields (formula cells) that
        weren't captured by named range extraction.

        FIX 1: Only scans sheets in the *primary* formula-connected cluster,
               skipping unrelated embedded sheets (e.g. D&O in Excess Follow).
        FIX 2: Rejects garbage fields (single-char names, instruction text,
               arrow-prefixed defaults).
        """
        sheets_with_named_inputs = {f.sheet for f in self._input_fields}
        # Track which output cell_refs are already captured by named ranges
        existing_output_cells = set()
        for f in self._output_fields:
            if f.sheet and f.cell_ref:
                existing_output_cells.add(
                    f"{f.sheet}!{f.cell_ref.replace('$', '')}".upper()
                )

        # FIX 1: Determine which sheets belong to the primary cluster
        primary_cluster = self._get_primary_cluster_sheets()

        # Scan INPUT sheets for inputs+outputs,
        # and OUTPUT/CALCULATION sheets for formula-based outputs
        _SCAN_ROLES = (SheetRole.INPUT, SheetRole.OUTPUT, SheetRole.CALCULATION)

        for si in self._sheet_infos:
            if si.role not in _SCAN_ROLES:
                continue
            # For sheets with named inputs, only extract additional outputs
            has_named_inputs = si.sheet_name in sheets_with_named_inputs

            # FIX 1: Skip sheets not in the primary cluster
            if primary_cluster is not None and si.sheet_name not in primary_cluster:
                continue

            ws = self.wb[si.sheet_name]
            ws_data = self.wb_data[si.sheet_name]
            # For OUTPUT/CALCULATION sheets, or sheets with named inputs,
            # only extract formula cells as outputs (skip input extraction)
            output_only = (
                si.role in (SheetRole.OUTPUT, SheetRole.CALCULATION)
                or has_named_inputs
            )
            order = 0

            for row in ws.iter_rows(min_row=1, max_row=min(si.row_count, 200),
                                     min_col=1, max_col=min(si.col_count, 12)):
                for i, cell in enumerate(row):
                    if cell.value is None or _is_formula(cell):
                        continue
                    label_text = str(cell.value).strip()
                    if not label_text or len(label_text) > 120:
                        continue
                    # Look for a value cell to the right
                    val_cell = None
                    val_cell_data = None
                    for j in range(i + 1, min(i + 4, len(row))):
                        candidate = row[j]
                        if candidate.value is not None:
                            val_cell = candidate
                            val_cell_data = ws_data[candidate.coordinate]
                            break
                    if val_cell is None:
                        continue
                    # Heuristic: labels usually end with ":" or are short text
                    if not (label_text.endswith(":") or label_text.endswith("?")
                            or (isinstance(cell.value, str) and not _is_formula(cell)
                                and len(label_text) < 80
                                and not label_text.startswith("="))):
                        continue

                    order += 1
                    slug = _slugify(_clean_label(label_text))
                    if not slug:
                        continue

                    computed_val = val_cell_data.value if val_cell_data else val_cell.value

                    # FIX 2: Reject garbage fields
                    if _is_garbage_field(slug, label_text, computed_val):
                        continue

                    is_formula = _is_formula(val_cell)
                    options = self._find_options_for_cell(si.sheet_name, val_cell.coordinate)
                    ft = _guess_field_type(computed_val, options)

                    if is_formula:
                        # Skip if this output cell is already captured by a named range
                        out_key = f"{si.sheet_name}!{val_cell.coordinate}".upper().replace("$", "")
                        if out_key in existing_output_cells:
                            continue
                        self._output_fields.append(RaterField(
                            name=slug,
                            label=_clean_label(label_text),
                            field_type=ft,
                            default_value=computed_val,
                            sheet=si.sheet_name,
                            cell_ref=val_cell.coordinate,
                            is_output=True,
                            formula=str(val_cell.value),
                            group="Premium Output" if si.role == SheetRole.INPUT else si.sheet_name,
                            order=order,
                        ))
                    elif not output_only:
                        # Only add non-formula cells as inputs on INPUT sheets
                        # FIX 2: Ensure numeric inputs have non-null defaults
                        default_val = computed_val
                        if default_val is None and ft == FieldType.NUMBER:
                            default_val = 0

                        self._input_fields.append(RaterField(
                            name=slug,
                            label=_clean_label(label_text),
                            field_type=ft,
                            default_value=default_val,
                            options=options,
                            sheet=si.sheet_name,
                            cell_ref=val_cell.coordinate,
                            is_output=False,
                            group=si.sheet_name,
                            order=order,
                        ))

    # ── FIX 3: Empty input cell extraction ───────────────────────────────

    def _extract_empty_input_cells(self):
        """
        Detect empty cells in INPUT sheets that are referenced by output formulas.
        These are critical inputs that were missed because they have no default value.
        
        Strategy:
        1. Scan all output formulas to find cell references in INPUT sheets
        2. For each referenced cell NOT already in input_fields:
           - Check if it has an adjacent label (to the left)
           - Add it as an input field with None default
        
        This fixes the "Select Percentage Factor" (C38) problem where the cell
        is empty but the formula chain B20 = B6 × B15 × B10 depends on B10 = C38.
        """
        # Build set of already-extracted input cells (normalized to uppercase for comparison)
        existing_input_cells: set[str] = set()
        for f in self._input_fields:
            if f.sheet and f.cell_ref:
                key = f"{f.sheet}!{f.cell_ref}".upper().replace("$", "")
                existing_input_cells.add(key)
        
        # Get primary cluster sheets (for filtering)
        primary_cluster = self._get_primary_cluster_sheets()
        input_sheets = {
            si.sheet_name for si in self._sheet_infos
            if si.role == SheetRole.INPUT
            and (primary_cluster is None or si.sheet_name in primary_cluster)
        }
        # Build case-insensitive lookup for sheet names
        input_sheets_upper = {s.upper(): s for s in input_sheets}
        
        # Collect all cell references from output formulas
        # Store as tuple: (original_sheet_name, cell_ref, normalized_key)
        referenced_cells: dict[str, tuple[str, str, set[str]]] = {}
        
        for f in self._output_fields:
            if not f.formula:
                continue
            formula_str = str(f.formula)
            
            # Extract 'Sheet Name'!$A$1 references
            sheet_refs = re.findall(r"'([^']+)'!\$?([A-Z]+)\$?(\d+)", formula_str)
            for sheet_name, col, row_num in sheet_refs:
                if sheet_name in input_sheets:
                    norm_key = f"{sheet_name}!{col}{row_num}".upper()
                    if norm_key not in existing_input_cells:
                        if norm_key not in referenced_cells:
                            referenced_cells[norm_key] = (sheet_name, f"{col}{row_num}", set())
                        referenced_cells[norm_key][2].add(f.name)
            
            # Extract unquoted SheetName!A1 references
            unquoted_refs = re.findall(r"(?<!')([A-Za-z][A-Za-z0-9_ ]*?)!\$?([A-Z]+)\$?(\d+)", formula_str)
            for sheet_name, col, row_num in unquoted_refs:
                sheet_name_clean = sheet_name.strip()
                if sheet_name_clean in input_sheets:
                    norm_key = f"{sheet_name_clean}!{col}{row_num}".upper()
                    if norm_key not in existing_input_cells:
                        if norm_key not in referenced_cells:
                            referenced_cells[norm_key] = (sheet_name_clean, f"{col}{row_num}", set())
                        referenced_cells[norm_key][2].add(f.name)
            
            # Extract same-sheet bare cell references (e.g. C27 in VLOOKUP(C27,...))
            # These are refs on the same sheet as the output formula, without a Sheet! prefix.
            # Only extract refs that appear as VLOOKUP/HLOOKUP/INDEX first argument
            # to avoid false positives from column/row labels.
            if f.sheet and f.sheet in input_sheets:
                # Match VLOOKUP(C27,...) or VLOOKUP($C$27,...)
                bare_vlookup_refs = re.findall(
                    r"(?:VLOOKUP|HLOOKUP|INDEX|MATCH)\s*\(\s*\$?([A-Z]+)\$?(\d+)\s*[,)]",
                    formula_str,
                    re.IGNORECASE,
                )
                for col, row_num in bare_vlookup_refs:
                    norm_key = f"{f.sheet}!{col}{row_num}".upper()
                    if norm_key not in existing_input_cells:
                        if norm_key not in referenced_cells:
                            referenced_cells[norm_key] = (f.sheet, f"{col}{row_num}", set())
                        referenced_cells[norm_key][2].add(f.name)
        
        # For each referenced empty cell, try to create an input field
        order_offset = max((f.order for f in self._input_fields), default=0) + 1
        
        for norm_key, (sheet_name, cell_ref, referencing_outputs) in referenced_cells.items():
            
            try:
                ws = self.wb[sheet_name]
                wb_data = self._get_wb_data()
                ws_data = wb_data[sheet_name] if wb_data else None
                cell = ws[cell_ref]
                cell_data = ws_data[cell_ref] if ws_data else None
                
                # Skip if the cell has a formula (it's an intermediate calculation)
                if _is_formula(cell):
                    continue
                
                # Get the cell's value (may be None/empty - that's OK)
                computed_val = cell_data.value
                
                # Look for a label to the left
                col_idx = cell.column - 1  # 0-indexed column to the left
                row_idx = cell.row
                label_text = None
                
                # Check up to 3 cells to the left for a label
                for offset in range(1, 4):
                    if col_idx - offset + 1 < 1:
                        break
                    label_cell = ws.cell(row=row_idx, column=col_idx - offset + 1)
                    if label_cell.value and isinstance(label_cell.value, str):
                        potential_label = str(label_cell.value).strip()
                        # Labels typically end with : or ? or are short descriptive text
                        if (potential_label.endswith(":") or potential_label.endswith("?")
                                or (len(potential_label) < 60 and not potential_label.startswith("="))):
                            label_text = potential_label
                            break
                
                if not label_text:
                    # No label found - skip this cell
                    continue
                
                # Create a slug from the label
                slug = _slugify(_clean_label(label_text))
                if not slug or len(slug) < 3:
                    continue
                
                # Skip if this name already exists
                if any(f.name == slug for f in self._input_fields):
                    continue
                
                # Skip garbage fields
                if _is_garbage_field(slug, label_text, computed_val):
                    continue
                
                # Determine field type
                ft = _guess_field_type(computed_val, None)
                if ft == FieldType.TEXT and computed_val is None:
                    # Empty numeric input - guess NUMBER since it's likely a factor/rate
                    ft = FieldType.NUMBER
                
                # FIX 2: Ensure numeric inputs have non-null defaults
                default_val = computed_val
                if default_val is None and ft == FieldType.NUMBER:
                    default_val = 0

                # Add the input field
                self._input_fields.append(RaterField(
                    name=slug,
                    label=_clean_label(label_text),
                    field_type=ft,
                    default_value=default_val,
                    options=[],
                    sheet=sheet_name,
                    cell_ref=cell_ref,
                    is_output=False,
                    group=sheet_name,
                    order=order_offset,
                ))
                order_offset += 1
                
            except Exception as e:
                # Skip cells we can't process
                continue

    # ── Lookup table extraction ──────────────────────────────────────────

    def extract_lookup_mappings(self) -> dict[str, list[tuple[Any, str]]]:
        """
        Scan all sheets (including hidden) for 2-column mappings and return
        a dict: {"field_name": [(value, label), ...]}.
        """
        mappings: dict[str, list[tuple[Any, str]]] = {}
        self._lookup_mapping_sources = {}

        input_fields = list(self._input_fields)
        if not input_fields:
            return mappings

        def _normalize_name(name: str) -> str:
            return re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")

        def _pick_field_name(candidates: list[str]) -> str | None:
            best_name = None
            best_score = 0
            for field in input_fields:
                fname = field.name.lower()
                for cand in candidates:
                    cn = _normalize_name(cand)
                    if not cn:
                        continue
                    if fname == cn:
                        return field.name
                    if fname in cn or cn in fname:
                        score = min(len(fname), len(cn))
                        if score > best_score:
                            best_score = score
                            best_name = field.name
            if best_score >= 3:
                return best_name
            return None

        def _is_garbage_column(values: list[Any]) -> bool:
            if not values:
                return True
            nulls = sum(1 for v in values if v is None or str(v).strip() == "")
            return (nulls / max(len(values), 1)) > 0.8

        def _looks_like_mapping(codes: list[Any], labels: list[Any]) -> bool:
            if len(codes) < 3 or len(labels) < 3:
                return False
            if _is_garbage_column(codes) or _is_garbage_column(labels):
                return False
            unique_codes = {c for c in codes if c is not None and str(c).strip() != ""}
            if len(unique_codes) == 0 or len(unique_codes) >= 50:
                return False
            for lbl in labels:
                if lbl is None or str(lbl).strip() == "":
                    continue
                if not isinstance(lbl, str):
                    return False
            return True

        def _add_mapping(field_name: str, pairs: list[tuple[Any, str]], sheet_name: str) -> None:
            if not pairs:
                return
            existing = mappings.get(field_name, [])
            seen = {v for v, _ in existing}
            for val, lbl in pairs:
                if val in seen:
                    continue
                existing.append((val, lbl))
                seen.add(val)
            mappings[field_name] = existing
            if field_name not in self._lookup_mapping_sources:
                self._lookup_mapping_sources[field_name] = sheet_name

        # 1) Named range extraction
        try:
            for name, defn in self.wb.defined_names.items():
                for title, coord in defn.destinations:
                    if not coord or ":" not in coord:
                        continue
                    try:
                        min_col, min_row, max_col, max_row = range_boundaries(coord)
                    except Exception:
                        continue
                    if (max_col - min_col) != 1:
                        continue
                    ws = self.wb_data[title]
                    rows = list(ws[coord])
                    if not rows:
                        continue

                    header_row = rows[0]
                    header_a = header_row[0].value
                    header_b = header_row[1].value
                    has_headers = isinstance(header_a, str) and isinstance(header_b, str)
                    data_rows = rows[1:] if has_headers else rows

                    codes = []
                    labels = []
                    for r in data_rows:
                        if len(r) < 2:
                            continue
                        codes.append(r[0].value)
                        labels.append(r[1].value)

                    if not _looks_like_mapping(codes, labels):
                        continue

                    candidate_names = [name, str(header_a or ""), str(header_b or ""), title]
                    field_name = _pick_field_name(candidate_names)
                    if not field_name:
                        continue

                    pairs = []
                    for val, lbl in zip(codes, labels):
                        if val is None or str(val).strip() == "":
                            continue
                        if lbl is None or str(lbl).strip() == "":
                            continue
                        pairs.append((val, str(lbl)))

                    _add_mapping(field_name, pairs, title)
        except Exception:
            pass

        # 2) Sheet scanning for 2-column mappings
        for sheet_name in self.wb_data.sheetnames:
            ws = self.wb_data[sheet_name]
            max_row = min(ws.max_row or 0, 500)
            max_col = min(ws.max_column or 0, 40)
            if max_row < 3 or max_col < 2:
                continue

            # Preload row values for light-weight scanning
            rows = list(ws.iter_rows(min_row=1, max_row=max_row,
                                     min_col=1, max_col=max_col,
                                     values_only=True))
            if not rows:
                continue

            for col_idx in range(0, max_col - 1):
                col_a = [r[col_idx] if col_idx < len(r) else None for r in rows]
                col_b = [r[col_idx + 1] if (col_idx + 1) < len(r) else None for r in rows]

                if _is_garbage_column(col_a) or _is_garbage_column(col_b):
                    continue

                header_a = col_a[0]
                header_b = col_b[0]
                has_headers = isinstance(header_a, str) and isinstance(header_b, str)

                data_a = col_a[1:] if has_headers else col_a
                data_b = col_b[1:] if has_headers else col_b

                if not _looks_like_mapping(data_a, data_b):
                    continue

                candidate_names = [str(header_a or ""), str(header_b or ""), sheet_name]
                field_name = _pick_field_name(candidate_names)
                if not field_name:
                    continue

                pairs = []
                for val, lbl in zip(data_a, data_b):
                    if val is None or str(val).strip() == "":
                        continue
                    if lbl is None or str(lbl).strip() == "":
                        continue
                    pairs.append((val, str(lbl)))

                _add_mapping(field_name, pairs, sheet_name)

        return mappings

    def _attach_lookup_mappings(self, mappings: dict[str, list[tuple[Any, str]]]) -> None:
        """Attach lookup mappings as lookup tables without removing existing ones."""
        for field_name, pairs in mappings.items():
            if not pairs:
                continue
            sheet_name = self._lookup_mapping_sources.get(field_name, "")
            rows = [{"value": val, "label": lbl} for val, lbl in pairs]
            self._lookup_tables.append(LookupTable(
                name=f"mapping_{field_name}",
                sheet=sheet_name,
                columns=["value", "label"],
                rows=rows,
                cell_range="",
            ))

    def _apply_lookup_mappings_to_fields(self, mappings: dict[str, list[tuple[Any, str]]]) -> None:
        """Populate missing dropdowns using value/label mappings."""
        for field in self._input_fields:
            if field.options:
                continue
            pairs = mappings.get(field.name)
            if not pairs:
                continue
            seen = set()
            for val, lbl in pairs:
                if val in seen:
                    continue
                field.options.append(FieldOption(label=str(lbl), value=val))
                seen.add(val)
            if field.options:
                field.field_type = FieldType.SELECT

    def _apply_fallback_dropdowns(self) -> None:
        """Fallback dropdown extraction without data validation."""
        for field in self._input_fields:
            if field.options:
                continue
            if not field.sheet or not field.cell_ref:
                continue
            if not self._should_apply_fallback(field):
                continue

            options = self._extract_workbook_fallback_options(field)
            if not options:
                options = self._extract_column_options_near_cell(field)
            if not options:
                options = self._extract_sheet_column_options(field)

            if options:
                field.options = options
                field.field_type = FieldType.SELECT
                if field.default_value is None:
                    field.default_value = field.options[0].value

    def _should_apply_fallback(self, field: RaterField) -> bool:
        """Apply fallback only to rating-impact fields and skip known non-rating fields."""
        if not field.impacts_output:
            return False

        name_lower = field.name.lower()
        label_lower = field.label.lower()
        skip_names = {
            "name_of_insured",
            "insured_name",
            "business_address",
            "business_address_city",
            "business_address_state",
            "business_address_zip",
            "business_phone",
            "business_email",
            "business_web_url",
        }
        if name_lower in skip_names:
            return False

        if any(k in name_lower or k in label_lower for k in (
            "address", "phone", "email", "url", "web", "insured", "contact"
        )):
            return False

        return True

    def _extract_workbook_fallback_options(self, field: RaterField) -> list[FieldOption]:
        """Match field to workbook-wide dropdown candidates and build options."""
        candidates = self._get_workbook_dropdown_candidates()
        if not candidates:
            return []

        for candidate in candidates:
            header = candidate.get("header", "")
            if not self._candidate_matches_field(field, candidate, header):
                continue

            values = candidate.get("values", [])
            label_values = candidate.get("label_values", [])
            paired_rows = candidate.get("paired_rows", [])
            options = self._build_options_from_candidate(values, label_values, field, paired_rows)
            if options:
                return options

        return []

    def _get_workbook_dropdown_candidates(self) -> list[dict[str, Any]]:
        """Scan all sheets for dropdown-friendly columns once per parser."""
        if self._workbook_dropdown_candidates:
            return self._workbook_dropdown_candidates

        candidates: list[dict[str, Any]] = []
        try:
            for sheet_name in self.wb_data.sheetnames:
                ws = self.wb_data[sheet_name]
                max_row = min(ws.max_row or 0, 500)
                max_col = min(ws.max_column or 0, 60)
                if max_row < 2 or max_col < 1:
                    continue

                rows = list(ws.iter_rows(min_row=1, max_row=max_row,
                                         min_col=1, max_col=max_col,
                                         values_only=True))
                if not rows:
                    continue

                header_row = rows[0]
                for col_idx in range(0, max_col):
                    header = header_row[col_idx] if col_idx < len(header_row) else None
                    header_row_idx = 0
                    if not isinstance(header, str) or not header.strip():
                        header = None
                        for idx in range(0, min(5, len(rows))):
                            candidate_header = rows[idx][col_idx] if col_idx < len(rows[idx]) else None
                            if isinstance(candidate_header, str) and candidate_header.strip():
                                header = candidate_header
                                header_row_idx = idx
                                break

                    data_rows = rows[header_row_idx + 1:] if header is not None else rows
                    col_vals = [r[col_idx] if col_idx < len(r) else None for r in data_rows]
                    non_empty = [v for v in col_vals if v is not None and str(v).strip() != ""]
                    if not non_empty:
                        continue
                    non_empty_ratio = len(non_empty) / max(len(col_vals), 1)
                    if non_empty_ratio < 0.6:
                        continue

                    unique_vals = self._unique_values(non_empty)
                    if len(unique_vals) < 2 or len(unique_vals) > 50:
                        continue

                    avg_len = self._average_string_length(unique_vals)
                    if avg_len is not None and avg_len >= 40:
                        continue

                    if not self._values_consistent(unique_vals):
                        continue

                    label_values = []
                    paired_rows = []
                    if col_idx + 1 < max_col:
                        right_col = [r[col_idx + 1] if (col_idx + 1) < len(r) else None for r in data_rows]
                        label_values = [v for v in right_col if v is not None and str(v).strip() != ""]
                        for idx, val in enumerate(col_vals):
                            lbl = right_col[idx] if idx < len(right_col) else None
                            if val is None or str(val).strip() == "":
                                continue
                            if lbl is None or str(lbl).strip() == "":
                                continue
                            paired_rows.append((val, lbl))

                    candidates.append({
                        "sheet": sheet_name,
                        "col_idx": col_idx,
                        "header": str(header).strip() if header is not None else "",
                        "values": unique_vals,
                        "label_values": label_values,
                        "paired_rows": paired_rows,
                    })

                # Headerless list-block scanning (fallback)
                for col_idx in range(1, max_col + 1):
                    block_start = None
                    block_values = []
                    for row_idx in range(1, max_row + 1):
                        cell_val = ws.cell(row=row_idx, column=col_idx).value
                        is_empty = cell_val is None or (isinstance(cell_val, str) and cell_val.strip() == "")
                        if not is_empty:
                            if block_start is None:
                                block_start = row_idx
                                block_values = []
                            block_values.append(cell_val)
                        if is_empty or row_idx == max_row:
                            if block_start is not None:
                                if len(block_values) >= 2:
                                    unique_vals = self._unique_values(block_values)
                                    if 2 <= len(unique_vals) <= 50 and self._values_consistent(unique_vals):
                                        header = self._infer_block_header(ws, col_idx, block_start)
                                        label_values = []
                                        paired_rows = []
                                        if col_idx + 1 <= max_col:
                                            for offset, val in enumerate(block_values):
                                                label_cell = ws.cell(row=block_start + offset, column=col_idx + 1).value
                                                if label_cell is None or str(label_cell).strip() == "":
                                                    continue
                                                label_values.append(label_cell)
                                                paired_rows.append((val, label_cell))
                                        candidates.append({
                                            "sheet": sheet_name,
                                            "col_idx": col_idx - 1,
                                            "header": header,
                                            "values": unique_vals,
                                            "label_values": label_values,
                                            "paired_rows": paired_rows,
                                        })
                                block_start = None
                                block_values = []
        except Exception:
            pass

        self._workbook_dropdown_candidates = candidates
        return candidates

    def _infer_block_header(self, ws: Worksheet, col_idx: int, start_row: int) -> str:
        """Infer a header label for a list block by scanning nearby cells."""
        for offset in range(1, 4):
            row_idx = start_row - offset
            if row_idx < 1:
                break
            cell_val = ws.cell(row=row_idx, column=col_idx).value
            if isinstance(cell_val, str) and cell_val.strip():
                return cell_val.strip()
            left_val = ws.cell(row=row_idx, column=max(1, col_idx - 1)).value
            if isinstance(left_val, str) and left_val.strip():
                return left_val.strip()

        left_val = ws.cell(row=start_row, column=max(1, col_idx - 1)).value
        if isinstance(left_val, str) and left_val.strip():
            return left_val.strip()

        return ""

    def _build_options_from_candidate(
        self,
        values: list[Any],
        label_values: list[Any],
        field: RaterField,
        paired_rows: list[tuple[Any, Any]] | None = None,
    ) -> list[FieldOption]:
        """Build FieldOption list with value-label mapping if available."""
        filtered_values = self._filter_dropdown_values(values)
        if len(filtered_values) < 2 or len(filtered_values) > 50:
            return []
        if self._looks_like_header_list(filtered_values):
            return []

        if self._values_are_small_ints(filtered_values):
            if paired_rows:
                options = []
                seen = set()
                for val, lbl in paired_rows:
                    if val in seen:
                        continue
                    if lbl is None or str(lbl).strip() == "":
                        continue
                    options.append(FieldOption(label=str(lbl), value=val))
                    seen.add(val)
                if options:
                    return options

            labels = self._filter_dropdown_values(label_values, allow_numeric=False)
            if labels and len(labels) >= len(filtered_values):
                options = []
                for idx, val in enumerate(filtered_values):
                    lbl = labels[idx] if idx < len(labels) else None
                    if lbl is None:
                        continue
                    options.append(FieldOption(label=str(lbl), value=val))
                return options

        return [FieldOption(label=str(v), value=v) for v in filtered_values]

    def _candidate_matches_field(
        self,
        field: RaterField,
        candidate: dict[str, Any],
        header: str,
    ) -> bool:
        """Match field to a candidate using header text or default value presence."""
        if header and self._header_matches_field(field, header):
            return True

        values = candidate.get("values", [])
        if self._field_has_keyword(field, "state") and self._looks_like_state_codes(values):
            return True
        if self._field_has_keyword(field, "deductible") and self._looks_like_currency_values(values):
            return True

        if not header:
            default_val = field.default_value
            if default_val is not None and default_val in values:
                return True
            label_values = candidate.get("label_values", [])
            if isinstance(default_val, str) and default_val in label_values:
                return True
            return False

        default_val = field.default_value
        if default_val is not None and default_val in values:
            return True

        label_values = candidate.get("label_values", [])
        if isinstance(default_val, str) and default_val in label_values:
            return True

        return False

    def _field_has_keyword(self, field: RaterField, keyword: str) -> bool:
        name_lower = field.name.lower()
        label_lower = field.label.lower()
        return keyword in name_lower or keyword in label_lower

    def _looks_like_state_codes(self, values: list[Any]) -> bool:
        codes = [v for v in values if isinstance(v, str) and v.strip()]
        if len(codes) < 2:
            return False
        valid = 0
        for v in codes:
            text = v.strip()
            if len(text) == 2 and text.isalpha() and text.upper() == text:
                valid += 1
        return (valid / max(len(codes), 1)) >= 0.6

    def _looks_like_currency_values(self, values: list[Any]) -> bool:
        if not values:
            return False
        hits = 0
        for v in values:
            if isinstance(v, (int, float)):
                if v >= 0:
                    hits += 1
                continue
            if isinstance(v, str):
                text = v.strip()
                if any(ch.isdigit() for ch in text) and ("$" in text or "-" in text):
                    hits += 1
        return (hits / max(len(values), 1)) >= 0.6

    def _looks_like_header_list(self, values: list[Any]) -> bool:
        """Detect header-like lists to avoid misclassifying column headers as options."""
        if not values:
            return False
        string_vals = [v for v in values if isinstance(v, str)]
        if len(string_vals) < 2:
            return False

        long_wordy = sum(1 for v in string_vals if len(v.split()) > 4)
        if (long_wordy / max(len(string_vals), 1)) >= 0.6:
            return True

        header_terms = (
            "state of risk", "class description", "base rate", "rating codes",
            "class", "rate", "rating", "coverage", "deductible", "premium",
        )
        header_like = 0
        matched_terms: set[str] = set()
        for v in string_vals:
            text = v.strip().lower()
            for term in header_terms:
                if term in text:
                    header_like += 1
                    matched_terms.add(term)
                    break

        deductible_like = sum(1 for v in string_vals if "deductible" in v.lower() and not any(ch.isdigit() for ch in v))
        if (deductible_like / max(len(string_vals), 1)) >= 0.6:
            return True

        ratio = header_like / max(len(string_vals), 1)
        return ratio >= 0.4 and len(matched_terms) >= 3

    def _extract_column_options_near_cell(self, field: RaterField) -> list[FieldOption]:
        """Collect unique values from the same column near the input cell."""
        try:
            ws = self.wb_data[field.sheet]
            cell_ref = field.cell_ref.replace("$", "")
            m = re.match(r"^([A-Z]+)(\d+)$", cell_ref)
            if not m:
                return []
            col_letters, row_str = m.group(1), m.group(2)
            col_idx = column_index_from_string(col_letters)
            row_idx = int(row_str)

            max_row = ws.max_row or row_idx
            min_row = max(1, row_idx - 50)
            max_row = min(max_row, row_idx + 50)

            values = []
            for r in range(min_row, max_row + 1):
                if r == row_idx:
                    continue
                val = ws.cell(row=r, column=col_idx).value
                if val is None:
                    continue
                if isinstance(val, str) and val.strip() == "":
                    continue
                values.append(val)

            return self._values_to_options(values, field)
        except Exception:
            return []

    def _extract_sheet_column_options(self, field: RaterField) -> list[FieldOption]:
        """Scan the entire sheet for matching header columns and extract options."""
        candidates = self._get_sheet_dropdown_candidates(field.sheet)
        if not candidates:
            return []

        for header, values in candidates.items():
            if self._header_matches_field(field, header):
                return self._values_to_options(values, field)

        return []

    def _get_sheet_dropdown_candidates(self, sheet_name: str) -> dict[str, list[Any]]:
        """Build or reuse column candidates with dropdown-friendly values."""
        if sheet_name in self._sheet_dropdown_candidates:
            return self._sheet_dropdown_candidates[sheet_name]

        candidates: dict[str, list[Any]] = {}
        try:
            ws = self.wb_data[sheet_name]
            max_row = min(ws.max_row or 0, 500)
            max_col = min(ws.max_column or 0, 50)
            if max_row < 2 or max_col < 1:
                self._sheet_dropdown_candidates[sheet_name] = candidates
                return candidates

            rows = list(ws.iter_rows(min_row=1, max_row=max_row,
                                     min_col=1, max_col=max_col,
                                     values_only=True))
            if not rows:
                self._sheet_dropdown_candidates[sheet_name] = candidates
                return candidates

            header_row = rows[0]
            for col_idx in range(0, max_col):
                header = header_row[col_idx] if col_idx < len(header_row) else None
                if not isinstance(header, str) or not header.strip():
                    continue

                col_vals = [r[col_idx] if col_idx < len(r) else None for r in rows[1:]]
                non_empty = [v for v in col_vals if v is not None and str(v).strip() != ""]
                if not non_empty:
                    continue
                empty_ratio = 1.0 - (len(non_empty) / max(len(col_vals), 1))
                if empty_ratio > 0.8:
                    continue

                unique_vals = self._unique_values(non_empty)
                if len(unique_vals) > 100:
                    continue
                if len(unique_vals) < 2 or len(unique_vals) > 50:
                    continue
                if not self._values_consistent(unique_vals):
                    continue

                candidates[str(header).strip()] = unique_vals
        except Exception:
            pass

        self._sheet_dropdown_candidates[sheet_name] = candidates
        return candidates

    def _header_matches_field(self, field: RaterField, header: str) -> bool:
        """Match field name/label to a column header string."""
        def _norm(text: str) -> str:
            return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")

        header_norm = _norm(header)
        if not header_norm:
            return False

        name_norm = _norm(field.name)
        label_norm = _norm(field.label)

        return (
            name_norm == header_norm
            or label_norm == header_norm
            or name_norm in header_norm
            or header_norm in name_norm
            or label_norm in header_norm
            or header_norm in label_norm
        )

    def _filter_dropdown_values(self, values: list[Any], allow_numeric: bool = True) -> list[Any]:
        """Filter out label-like or long values before building options."""
        filtered = []
        for v in values:
            if v is None:
                continue
            if isinstance(v, str):
                text = v.strip()
                if not text:
                    continue
                if text.endswith(":"):
                    continue
                if len(text) > 50:
                    continue
                if re.match(r"^_+$", text):
                    continue
                if sum(c.isalnum() for c in text) < 2:
                    continue
                if len(text.split()) > 4:
                    continue
                if self._contains_blocked_words(text):
                    continue
                if self._looks_like_sentence(text):
                    continue
                filtered.append(text)
            else:
                if not allow_numeric:
                    continue
                filtered.append(v)
        return filtered

    def _contains_blocked_words(self, text: str) -> bool:
        lowered = text.lower()
        return any(word in lowered for word in (
            "address", "phone", "email", "policy", "coverage", "signature",
            "profile", "history", "changes", "industry", "internal",
            "management", "regulatory", "credentials", "disciplinary",
            "staff", "operations",
        ))

    def _looks_like_sentence(self, text: str) -> bool:
        words = [w for w in text.split() if w]
        if len(words) >= 6:
            return True
        return False

    def _values_are_small_ints(self, values: list[Any]) -> bool:
        if not values:
            return False
        for v in values:
            if isinstance(v, bool):
                return False
            if not isinstance(v, (int, float)):
                return False
            if float(v) != int(v):
                return False
            if abs(int(v)) > 1000:
                return False
        return True

    def _average_string_length(self, values: list[Any]) -> float | None:
        lengths = [len(v.strip()) for v in values if isinstance(v, str) and v.strip()]
        if not lengths:
            return None
        return sum(lengths) / len(lengths)

    def _unique_values(self, values: list[Any]) -> list[Any]:
        seen = set()
        unique_vals = []
        for v in values:
            if v in seen:
                continue
            seen.add(v)
            unique_vals.append(v)
        return unique_vals

    def _values_consistent(self, values: list[Any]) -> bool:
        if not values:
            return False

        has_str = any(isinstance(v, str) for v in values)
        has_num = any(isinstance(v, (int, float)) and not isinstance(v, bool) for v in values)

        if has_str and has_num:
            return False

        if has_str:
            for v in values:
                if not isinstance(v, str):
                    return False
                if len(v.strip()) > 60:
                    return False
            return True

        if has_num:
            for v in values:
                if not isinstance(v, (int, float)) or isinstance(v, bool):
                    return False
                if abs(float(v)) > 1000:
                    return False
            return True

        return False

    def _values_to_options(self, values: list[Any], field: RaterField) -> list[FieldOption]:
        """Convert values into FieldOption list if dropdown-safe."""
        unique_vals = self._unique_values(values)
        if len(unique_vals) < 2 or len(unique_vals) > 50:
            return []
        if not self._values_consistent(unique_vals):
            return []

        filtered_vals = self._filter_dropdown_values(unique_vals)
        if len(filtered_vals) < 2:
            return []
        if self._looks_like_header_list(filtered_vals):
            return []

        options = []
        for v in filtered_vals:
            if isinstance(v, str) and field.label and v.strip().lower() == field.label.strip().lower():
                continue
            options.append(FieldOption(label=str(v), value=v))
        return options

    def _extract_lookup_tables(self):
        """
        Detect rectangular data tables in sheets tagged as LOOKUP or UNKNOWN.
        A table is identified by a header row followed by >= 3 data rows.
        """
        for si in self._sheet_infos:
            if si.role not in (SheetRole.LOOKUP, SheetRole.UNKNOWN):
                continue
            ws = self.wb_data[si.sheet_name]
            tables = self._find_tables_in_sheet(ws, si)
            self._lookup_tables.extend(tables)

    def _find_tables_in_sheet(self, ws: Worksheet, si: SheetInfo) -> list[LookupTable]:
        tables: list[LookupTable] = []
        max_row = min(si.row_count, 500)
        max_col = min(si.col_count, 50)

        if ws is None:
            return []

        header_row = None
        headers: list[str] = []
        data_rows: list[dict[str, Any]] = []
        start_row = 0

        # Use iter_rows with values_only=True for efficient streaming
        # (ws.cell() random access is O(n²) in read_only mode)
        for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=max_row,
                                                  min_col=1, max_col=max_col,
                                                  values_only=True), start=1):
            row_vals = list(row)
            non_none = [v for v in row_vals if v is not None]

            if header_row is None:
                # Potential header: >=2 non-None string values
                str_vals = [v for v in non_none if isinstance(v, str)]
                if len(str_vals) >= 2:
                    header_row = r_idx
                    headers = []
                    for v in row_vals:
                        if v is not None:
                            headers.append(str(v).strip())
                        else:
                            break
                    start_row = r_idx
                    data_rows = []
            else:
                if len(non_none) >= len(headers) * 0.5 and len(non_none) > 0:
                    row_dict = {}
                    for idx, h in enumerate(headers):
                        cell_val = row_vals[idx] if idx < len(row_vals) else None
                        row_dict[h] = cell_val
                    data_rows.append(row_dict)
                else:
                    # End of this table
                    if len(data_rows) >= 2:
                        end_row = r_idx - 1
                        cell_range = f"A{start_row}:{chr(64 + len(headers))}{end_row}"
                        tables.append(LookupTable(
                            name=f"{si.sheet_name}_table_{len(tables) + 1}",
                            sheet=si.sheet_name,
                            columns=headers,
                            rows=data_rows,
                            cell_range=cell_range,
                        ))
                    header_row = None
                    headers = []
                    data_rows = []

        # Flush remaining
        if header_row and len(data_rows) >= 2:
            end_row = start_row + len(data_rows)
            cell_range = f"A{start_row}:{chr(64 + min(len(headers), 26))}{end_row}"
            tables.append(LookupTable(
                name=f"{si.sheet_name}_table_{len(tables) + 1}",
                sheet=si.sheet_name,
                columns=headers,
                rows=data_rows,
                cell_range=cell_range,
            ))

        return tables

    # ── Formula mapping ──────────────────────────────────────────────────

    def _extract_formula_mappings(self):
        """Build dependency graph: for each output formula, find which input cells it references."""
        input_cells = {}
        for f in self._input_fields:
            if f.cell_ref:
                # Normalise to sheet!cell
                key = f"{f.sheet}!{f.cell_ref}".replace("$", "")
                input_cells[key] = f.name
                input_cells[f.cell_ref.replace("$", "")] = f.name

        for f in self._output_fields:
            if f.formula:
                deps = []
                # Simple regex to find cell references in formula
                refs = re.findall(r"[A-Z]{1,3}\$?\d+", f.formula)
                for ref in refs:
                    clean_ref = ref.replace("$", "")
                    if clean_ref in input_cells:
                        deps.append(input_cells[clean_ref])
                self._formula_mappings.append(FormulaMapping(
                    output_name=f.name,
                    cell_ref=f.cell_ref,
                    formula=f.formula,
                    depends_on=deps,
                ))

    # ── FIX 3: Formula-DAG output classification ───────────────────────

    def _classify_outputs_by_dag(self):
        """
        Mark outputs as 'final' vs 'intermediate' using the formula reference
        graph.  An output is "final" if NO other output's formula references
        its cell.  Intermediate outputs get group="intermediate" so the
        frontend can hide them by default.

        Additionally, outputs whose name contains premium/final/total keywords
        are always kept as final.
        """
        if not self._output_fields:
            return

        # Keywords are configurable via app.config (PARSER_FINAL_OUTPUT_KEYWORDS)

        # Build lookup: "SheetName!CellRef" → field name
        output_cell_map: dict[str, str] = {}
        for f in self._output_fields:
            if f.sheet and f.cell_ref:
                key = f"{f.sheet}!{f.cell_ref.replace('$', '')}"
                output_cell_map[key] = f.name

        # Find which outputs are referenced by other outputs' formulas
        referenced_by_other: set[str] = set()
        for f in self._output_fields:
            if not f.formula:
                continue
            formula_str = str(f.formula)
            # Extract sheet-qualified references: 'Sheet Name'!A1
            sheet_refs = re.findall(r"'([^']+)'!\$?([A-Z]+)\$?(\d+)", formula_str)
            for sheet_ref, col, row_num in sheet_refs:
                clean_key = f"{sheet_ref}!{col}{row_num}"
                if clean_key in output_cell_map:
                    referenced_by_other.add(output_cell_map[clean_key])

            # Extract unquoted references: SheetName!A1
            unquoted_refs = re.findall(r"(?<!')([A-Za-z_]\w*?)!\$?([A-Z]+)\$?(\d+)", formula_str)
            for sheet_ref, col, row_num in unquoted_refs:
                clean_key = f"{sheet_ref}!{col}{row_num}"
                if clean_key in output_cell_map:
                    referenced_by_other.add(output_cell_map[clean_key])

            # Extract same-sheet references (just CellRef without sheet prefix)
            same_sheet_refs = re.findall(r"(?<![A-Za-z!])\$?([A-Z]{1,3})\$?(\d{1,7})(?!\w)", formula_str)
            for col, row_num in same_sheet_refs:
                same_key = f"{f.sheet}!{col}{row_num}"
                if same_key in output_cell_map:
                    referenced_by_other.add(output_cell_map[same_key])

        # Classify: not referenced by others = final, referenced = intermediate
        for f in self._output_fields:
            name_lower = f.name.lower()
            # Keyword override: always keep premium/final/total fields as final
            if any(kw in name_lower for kw in PARSER_FINAL_OUTPUT_KEYWORDS):
                if f.group == "intermediate":
                    f.group = f.sheet or "Premium Output"
                continue
            # DAG-based classification
            if f.name in referenced_by_other:
                f.group = "intermediate"

    # ── Helpers ──────────────────────────────────────────────────────────

    def _find_options_for_cell(self, sheet_name: str, coord: str) -> list[FieldOption]:
        """
        Try to find dropdown/validation options for a cell.
        Checks data validations and also scans matching pick-list columns.
        """
        options: list[FieldOption] = []
        try:
            ws = self.wb[sheet_name]
            # Check data validations
            if ws.data_validations and ws.data_validations.dataValidation:
                for dv in ws.data_validations.dataValidation:
                    coord_clean = coord.replace("$", "")
                    for cell_range in dv.sqref.ranges:
                        if coord_clean in str(cell_range):
                            if dv.type == "list" and dv.formula1:
                                formula = dv.formula1
                                if formula.startswith('"') and formula.endswith('"'):
                                    items = formula.strip('"').split(",")
                                    for item in items:
                                        options.append(FieldOption(label=item.strip(), value=item.strip()))
                                else:
                                    # Formula references a range — try to resolve
                                    resolved = self._resolve_range_values(formula)
                                    for v in resolved:
                                        options.append(FieldOption(label=str(v), value=v))
        except Exception:
            pass
        return options

    def _resolve_range_values(self, range_ref: str) -> list[Any]:
        """Resolve a named range or sheet!range to a list of values."""
        values = []
        try:
            # Try as sheet!range notation
            if "!" in range_ref:
                parts = range_ref.split("!")
                sname = parts[0].replace("'", "").replace("$", "")
                crange = parts[1].replace("$", "")
                ws = self._get_wb_data()
                if ws is None:
                    return values
                ws_sheet = ws[sname]
                for row in ws_sheet[crange]:
                    for cell in row:
                        if cell.value is not None:
                            values.append(cell.value)
        except Exception:
            pass
        return values

    def _find_validation(self, sheet_name: str, coord: str) -> ValidationRule | None:
        """Check named ranges like boundary conditions for min/max."""
        # Some raters (PAR Model) have boundary condition columns
        # For now return default required validation
        return ValidationRule(required=True)

    def _guess_group(self, label: str, sheet_name: str) -> str:
        """Assign a UI section/group based on the label or sheet name."""
        label_lower = label.lower()
        if any(k in label_lower for k in ("wildfire", "fire", "zone", "site")):
            return "Wildfire"
        if any(k in label_lower for k in ("deductible", "ded")):
            return "Deductible"
        if any(k in label_lower for k in ("coverage", "limit", "building")):
            return "Coverage"
        if any(k in label_lower for k in ("burglar", "alarm", "security", "lien")):
            return "Credits & Surcharges"
        if any(k in label_lower for k in ("renovation", "construction", "age", "year")):
            return "Property Details"
        if any(k in label_lower for k in ("premium", "rate")):
            return "Premium"
        return sheet_name if sheet_name else "General"

    def _deduplicate_fields(self):
        """
        Remove duplicate fields (same name) and resolve name collisions
        between inputs and outputs.

        FIX 1: When an input field and output field share the same name
        (e.g. Side_A_with_DIC_Coverage exists as both user input B9 and
        formula output C9), the output is renamed with a _calculated suffix
        to prevent the output from overwriting the user's input value in the
        calculation response.
        """
        # --- Step 1: Deduplicate inputs ---
        seen_inputs: set[str] = set()
        deduped_inputs: list[RaterField] = []
        for f in self._input_fields:
            if f.name not in seen_inputs:
                seen_inputs.add(f.name)
                deduped_inputs.append(f)
        self._input_fields = deduped_inputs

        # --- Step 2: Deduplicate outputs, resolving input/output collisions ---
        input_names = {f.name for f in self._input_fields}
        seen_outputs: set[str] = set()
        deduped_outputs: list[RaterField] = []
        for f in self._output_fields:
            original_name = f.name
            # FIX 1: If output name collides with an input, suffix it
            if f.name in input_names:
                new_name = f"{f.name}_calculated"
                f.name = new_name
                f.label = f"{f.label} (Calculated)"
                import logging as _log
                _log.getLogger(__name__).debug(
                    "Renamed output '%s' → '%s' to avoid input collision",
                    original_name, new_name,
                )
            if f.name not in seen_outputs:
                seen_outputs.add(f.name)
                deduped_outputs.append(f)
        self._output_fields = deduped_outputs
