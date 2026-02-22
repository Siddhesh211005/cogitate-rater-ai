"""
Excel Parsing Pipeline
======================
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


# ── helpers ──────────────────────────────────────────────────────────────

_XINPUT_RE = re.compile(r"^[Xx]input_(\d+)_(.+)$")
_XOUTPUT_RE = re.compile(r"^[Xx]output_(.+)$")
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
    return str(cell.value).startswith("=")


def _clean_label(raw: str) -> str:
    """Turn an Excel label into a readable string, sanitizing encoding artifacts."""
    # Replace common Windows-1252 characters that may sneak through
    cleaned = raw.replace("\u0092", "\u2019").replace("\u0093", "\u201c").replace("\u0094", "\u201d")
    return cleaned.strip().rstrip(":").strip()


def _slugify(name: str) -> str:
    """Convert human label to a machine-safe key."""
    s = re.sub(r"[^a-zA-Z0-9]+", "_", name)
    return s.strip("_")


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
    if any(k in name_lower for k in ("calc", "solve", "cashflow", "formula")):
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
        self.wb: Workbook = openpyxl.load_workbook(
            str(self.file_path), data_only=False
        )
        self.wb_data: Workbook = openpyxl.load_workbook(
            str(self.file_path), data_only=True
        )
        self._named_ranges: dict[str, dict] = {}
        self._input_fields: list[RaterField] = []
        self._output_fields: list[RaterField] = []
        self._lookup_tables: list[LookupTable] = []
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
        self._extract_lookup_tables()
        self._extract_formula_mappings()
        self._deduplicate_fields()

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

    def _extract_named_range_fields(self):
        for name, info in self._named_ranges.items():
            m_in = _XINPUT_RE.match(name)
            m_out = _XOUTPUT_RE.match(name)

            if m_in:
                order = int(m_in.group(1))
                label = m_in.group(2).replace("_", " ").title()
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
                label = m_out.group(1).replace("_", " ").title()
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

    # ── Label/value pair extraction (fallback for sheets without Xinput) ──

    def _extract_label_value_fields(self):
        """
        Scan sheets tagged as INPUT for label/value cell pairs when
        no Xinput_ named ranges are found for that sheet.
        """
        sheets_with_named_inputs = {f.sheet for f in self._input_fields}

        for si in self._sheet_infos:
            if si.role not in (SheetRole.INPUT,) or si.sheet_name in sheets_with_named_inputs:
                continue

            ws = self.wb[si.sheet_name]
            ws_data = self.wb_data[si.sheet_name]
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
                    is_formula = _is_formula(val_cell)
                    options = self._find_options_for_cell(si.sheet_name, val_cell.coordinate)
                    ft = _guess_field_type(computed_val, options)

                    if is_formula:
                        self._output_fields.append(RaterField(
                            name=slug,
                            label=_clean_label(label_text),
                            field_type=ft,
                            default_value=computed_val,
                            sheet=si.sheet_name,
                            cell_ref=val_cell.coordinate,
                            is_output=True,
                            formula=str(val_cell.value),
                            group=si.sheet_name,
                            order=order,
                        ))
                    else:
                        self._input_fields.append(RaterField(
                            name=slug,
                            label=_clean_label(label_text),
                            field_type=ft,
                            default_value=computed_val,
                            options=options,
                            sheet=si.sheet_name,
                            cell_ref=val_cell.coordinate,
                            is_output=False,
                            group=si.sheet_name,
                            order=order,
                        ))

    # ── Lookup table extraction ──────────────────────────────────────────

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

        header_row = None
        headers: list[str] = []
        data_rows: list[dict[str, Any]] = []
        start_row = 0

        for r in range(1, max_row + 1):
            row_vals = []
            for c in range(1, max_col + 1):
                cell = ws.cell(row=r, column=c)
                row_vals.append(cell.value)

            non_none = [v for v in row_vals if v is not None]

            if header_row is None:
                # Potential header: >=2 non-None string values
                str_vals = [v for v in non_none if isinstance(v, str)]
                if len(str_vals) >= 2:
                    header_row = r
                    headers = []
                    for c in range(1, max_col + 1):
                        v = ws.cell(row=r, column=c).value
                        if v is not None:
                            headers.append(str(v).strip())
                        else:
                            break
                    start_row = r
                    data_rows = []
            else:
                if len(non_none) >= len(headers) * 0.5 and len(non_none) > 0:
                    row_dict = {}
                    for idx, h in enumerate(headers):
                        cell_val = ws.cell(row=r, column=idx + 1).value
                        row_dict[h] = cell_val
                    data_rows.append(row_dict)
                else:
                    # End of this table
                    if len(data_rows) >= 2:
                        end_row = r - 1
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
                ws = self.wb_data[sname]
                for row in ws[crange]:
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
        """Remove duplicate fields (same name)."""
        seen_inputs: set[str] = set()
        deduped_inputs: list[RaterField] = []
        for f in self._input_fields:
            if f.name not in seen_inputs:
                seen_inputs.add(f.name)
                deduped_inputs.append(f)
        self._input_fields = deduped_inputs

        seen_outputs: set[str] = set()
        deduped_outputs: list[RaterField] = []
        for f in self._output_fields:
            if f.name not in seen_outputs:
                seen_outputs.add(f.name)
                deduped_outputs.append(f)
        self._output_fields = deduped_outputs
