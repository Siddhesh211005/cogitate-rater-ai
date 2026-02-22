"""
Calculation Engine
==================
Evaluates Excel rater formulas in Python using the `formulas` library.
Loads an ExcelModel, maps user inputs to cell references, calculates,
and extracts output values.

Key discovery from testing:
  - formulas.ExcelModel().loads(path).finish() → compiled model
  - xl.calculate(inputs={key: value}) → Solution dict
  - Keys format: "'[filename]SHEETNAME'!CELL"
  - Values are Ranges objects: [[value]]

See docs/ARCHITECTURE.md §4 and docs/IMPLEMENTATION_PLAN.md §1.3.
"""

from __future__ import annotations

import datetime
import logging
import shutil
import tempfile
import threading
import time
from pathlib import Path
from typing import Any

import formulas
import numpy as np
import openpyxl

from app.models.schemas import CalculationResult, RaterField, RaterSchema

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _ranges_to_value(val: Any) -> Any:
    """
    Extract a scalar from a formulas Ranges object.
    Ranges wraps values as numpy arrays, e.g. [[17199.0]].
    """
    if val is None:
        return None
    # If it's a Ranges object, get the underlying value
    if hasattr(val, "value"):
        inner = val.value
    else:
        inner = val

    # Unwrap numpy arrays
    if isinstance(inner, np.ndarray):
        if inner.size == 1:
            return _convert_numpy(inner.flat[0])
        return [_convert_numpy(x) for x in inner.flat]

    # Unwrap nested lists/tuples
    if isinstance(inner, (list, tuple)):
        flat = inner
        while isinstance(flat, (list, tuple)) and len(flat) == 1:
            flat = flat[0]
        return _convert_numpy(flat)

    return _convert_numpy(inner)


def _convert_numpy(val: Any) -> Any:
    """Convert numpy scalars and datetime to Python natives for JSON serialization."""
    if isinstance(val, (np.integer,)):
        return int(val)
    if isinstance(val, (np.floating,)):
        return float(val)
    if isinstance(val, np.bool_):
        return bool(val)
    if isinstance(val, np.ndarray):
        if val.size == 1:
            return _convert_numpy(val.flat[0])
        return [_convert_numpy(x) for x in val.flat]
    if isinstance(val, datetime.datetime):
        return val.strftime("%m/%d/%Y")
    if isinstance(val, datetime.date):
        return val.strftime("%m/%d/%Y")
    return val


def _build_cell_key(filename: str, sheet: str, cell_ref: str) -> str:
    """
    Build the key format that formulas library expects:
      "'[filename]SHEETNAME'!CELL"
    formulas uppercases sheet names and strips dollar signs from cell refs.
    """
    clean_ref = cell_ref.replace("$", "")
    return f"'[{filename}]{sheet.upper()}'!{clean_ref}"


def _normalize_key(key: str) -> str:
    """Normalize a solution key for case-insensitive, dollar-sign-free comparison."""
    return key.upper().replace("$", "")


# Regex patterns that identify unresolved formula / cell-reference strings
import re as _re

_EXCEL_FUNC_RE = _re.compile(
    r"\b(VLOOKUP|HLOOKUP|INDEX|MATCH|IF|SUM|SUMIF|SUMIFS|COUNTIF|COUNTIFS|"
    r"AVERAGE|MIN|MAX|LEFT|RIGHT|MID|LEN|CONCATENATE|ROUND|IFERROR|AND|OR|"
    r"NOT|TRIM|UPPER|LOWER|CHOOSE|OFFSET|INDIRECT|LOOKUP|TEXT|VALUE|DATE|"
    r"YEAR|MONTH|DAY|TODAY|NOW|EOMONTH|DATEDIF|NETWORKDAYS|LARGE|SMALL|"
    r"RANK|PERCENTILE|STDEV|VAR|ABS|CEILING|FLOOR|MOD|POWER|SQRT|LOG|"
    r"EXP|SUBSTITUTE|REPLACE|FIND|SEARCH|EXACT|PROPER|REPT|CHAR|CODE|"
    r"ROWS|COLUMNS|COUNTA|COUNTBLANK|SUMPRODUCT|TRANSPOSE|HYPERLINK|"
    r"ISNUMBER|ISTEXT|ISBLANK|ISERROR|NA|TYPE)\s*\(",
    _re.IGNORECASE,
)
_CELL_REF_FORMULA_RE = _re.compile(
    r"^[A-Za-z_!',\[\]\s]*[A-Z]{1,3}\d{1,7}\s*[\*\+\-\/\^]\s*[A-Z]{1,3}\d{1,7}",
    _re.IGNORECASE,
)
_SHEET_REF_RE = _re.compile(
    r"[A-Za-z0-9_ ]+![A-Z]{1,3}\d{1,7}",
    _re.IGNORECASE,
)


def _is_unresolved_formula(val: Any) -> bool:
    """Return True if the value looks like a raw formula/cell-reference string
    that was NOT evaluated by the calculation engine."""
    if not isinstance(val, str):
        return False
    s = val.strip()
    if not s:
        return False
    # Excel function calls
    if _EXCEL_FUNC_RE.search(s):
        return True
    # Cell reference arithmetic like C36*B33*C23, B38*B13
    if _CELL_REF_FORMULA_RE.match(s):
        return True
    # Sheet!Cell references like Rater!B1, 'Pick List'!A44
    if _SHEET_REF_RE.search(s) and len(s) < 80:
        return True
    return False


# ---------------------------------------------------------------------------
# Engine
# ---------------------------------------------------------------------------

class CalculationEngine:
    """
    Manages loaded Excel models and performs formula-based calculations.

    Thread-safe model cache keeps loaded models in memory so we don't
    re-parse on every request.
    """

    def __init__(self) -> None:
        self._models: dict[str, Any] = {}  # rater_id → ExcelModel
        self._filenames: dict[str, str] = {}  # rater_id → original filename
        self._wb_paths: dict[str, Path] = {}  # rater_id → workbook path
        self._cached_values: dict[str, dict[str, Any]] = {}  # rater_id → {"Sheet!Cell": value}
        self._lock = threading.Lock()

    # ── Model loading ────────────────────────────────────────────────

    @staticmethod
    def _sanitize_workbook(workbook_path: Path) -> Path:
        """
        Create a sanitised copy of the workbook so that the formulas library
        can parse every cell.  Two-pass approach:
          1. Replace Unicode operators (× → *, ÷ → /, − → -, smart quotes).
          2. Validate every formula-looking cell; convert unparseable ones to
             plain text so the model loader doesn't crash.
        Returns the original path if no changes are needed.
        """
        from formulas.errors import FormulaError as _FE

        wb = openpyxl.load_workbook(str(workbook_path))
        modified = False
        replacements = {
            "\u00d7": "*",   # ×  → *
            "\u00f7": "/",   # ÷  → /
            "\u2212": "-",   # −  → -
            "\u2018": "'",   # '  → '
            "\u2019": "'",   # '  → '
            "\u201c": '"',   # "  → "
            "\u201d": '"',   # "  → "
        }

        prs = None  # lazy-loaded parser

        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if (
                        cell.value
                        and isinstance(cell.value, str)
                        and cell.value.startswith("=")
                    ):
                        original = cell.value
                        sanitised = original
                        # Pass 1: Unicode operator replacements
                        for old_char, new_char in replacements.items():
                            sanitised = sanitised.replace(old_char, new_char)

                        # Pass 2: validate with the formulas parser
                        try:
                            if prs is None:
                                from formulas.parser import Parser
                                prs = Parser()
                            prs.ast(sanitised)
                        except (_FE, Exception):
                            # Not a real formula — strip the leading '=' to
                            # make it plain text so the model can still load.
                            sanitised = sanitised[1:].strip()
                            logger.debug(
                                "Converted pseudo-formula to text: %s → %s",
                                original, sanitised,
                            )

                        if sanitised != original:
                            cell.value = sanitised
                            modified = True

        if modified:
            # Save to a temp dir, keeping the original filename so that
            # formulas cell-key generation stays consistent.
            tmp_dir = Path(tempfile.mkdtemp(prefix="rater_"))
            sanitised_path = tmp_dir / workbook_path.name
            wb.save(str(sanitised_path))
            wb.close()
            logger.info("Sanitised workbook saved to %s", sanitised_path)
            return sanitised_path
        wb.close()
        return workbook_path

    def load_model(self, rater_id: str, workbook_path: Path) -> None:
        """Load and compile an Excel model, caching it by rater_id."""
        with self._lock:
            if rater_id in self._models:
                return  # already loaded
        logger.info("Loading Excel model for rater %s from %s", rater_id, workbook_path)

        # Sanitise non-standard Unicode in formulas before loading
        effective_path = self._sanitize_workbook(workbook_path)

        t0 = time.perf_counter()
        xl = formulas.ExcelModel().loads(str(effective_path)).finish()
        elapsed = time.perf_counter() - t0
        logger.info(
            "Model loaded for rater %s in %.2fs (%d nodes)",
            rater_id, elapsed, len(xl.dsp.nodes),
        )
        # Pre-load cached (last-calculated) values from Excel for #REF! fallback
        cached = self._load_cached_values(workbook_path)

        with self._lock:
            self._models[rater_id] = xl
            self._filenames[rater_id] = workbook_path.name
            self._wb_paths[rater_id] = workbook_path
            self._cached_values[rater_id] = cached

    @staticmethod
    def _load_cached_values(workbook_path: Path) -> dict[str, Any]:
        """
        Load the last-calculated values from the workbook using openpyxl's
        data_only mode.  These serve as fallbacks when the formulas library
        can't resolve external workbook references ([1]Sheet!Cell → #REF!).
        Returns a dict of "Sheet!Cell" → cached_value.
        """
        cached: dict[str, Any] = {}
        try:
            wb = openpyxl.load_workbook(str(workbook_path), data_only=True)
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.value is not None:
                            key = f"{ws.title}!{cell.coordinate}"
                            cached[key] = cell.value
            wb.close()
            logger.info(
                "Loaded %d cached values from %s",
                len(cached), workbook_path.name,
            )
        except Exception as e:
            logger.warning("Failed to load cached values: %s", e)
        return cached

    def unload_model(self, rater_id: str) -> None:
        """Remove a cached model."""
        with self._lock:
            self._models.pop(rater_id, None)
            self._filenames.pop(rater_id, None)
            self._wb_paths.pop(rater_id, None)
            self._cached_values.pop(rater_id, None)

    def is_loaded(self, rater_id: str) -> bool:
        return rater_id in self._models

    # ── Calculation ──────────────────────────────────────────────────

    def calculate(
        self,
        rater_id: str,
        schema: RaterSchema,
        user_inputs: dict[str, Any],
        workbook_path: Path | None = None,
    ) -> CalculationResult:
        """
        Run the rater calculation with the given user inputs.

        Parameters
        ----------
        rater_id : str
            Identifier for the cached model.
        schema : RaterSchema
            The parsed schema (provides cell_ref mappings).
        user_inputs : dict[str, Any]
            Field name → value, as submitted from the UI form.
        workbook_path : Path, optional
            If the model hasn't been loaded yet, load from this path.

        Returns
        -------
        CalculationResult
            Computed output values plus any warnings.
        """
        # Ensure model is loaded
        if not self.is_loaded(rater_id) and workbook_path:
            self.load_model(rater_id, workbook_path)

        with self._lock:
            xl = self._models.get(rater_id)
            filename = self._filenames.get(rater_id)

        if xl is None:
            raise RuntimeError(f"Model not loaded for rater {rater_id}")

        warnings: list[str] = []

        # --- Build input overrides dict ---
        input_map = self._map_inputs(schema, user_inputs, filename, warnings)

        # --- Build targeted output keys for faster calculation ---
        output_keys = self._build_output_keys(schema, filename)

        # --- Run calculation ---
        try:
            calc_kwargs: dict[str, Any] = {}
            if input_map:
                calc_kwargs["inputs"] = input_map
            if output_keys:
                calc_kwargs["outputs"] = output_keys

            t_start = time.perf_counter()
            solution = xl.calculate(**calc_kwargs)
            t_elapsed = time.perf_counter() - t_start
            logger.info(
                "Calculation for rater %s completed in %.2fs (%d solution keys, %d targeted outputs)",
                rater_id, t_elapsed, len(solution), len(output_keys),
            )
        except Exception as e:
            logger.error("Calculation failed for rater %s: %s", rater_id, e)
            raise RuntimeError(f"Calculation error: {e}") from e

        # --- Get cached values for fallback ---
        with self._lock:
            cached = self._cached_values.get(rater_id, {})

        # --- Extract outputs ---
        outputs = self._extract_outputs(schema, solution, filename, warnings, cached)

        return CalculationResult(
            rater_id=rater_id,
            outputs=outputs,
            warnings=warnings,
            refer=False,
        )

    # ── Internal helpers ─────────────────────────────────────────────

    def _map_inputs(
        self,
        schema: RaterSchema,
        user_inputs: dict[str, Any],
        filename: str,
        warnings: list[str],
    ) -> dict[str, Any]:
        """
        Convert {field_name: value} to {cell_key: value} for formulas lib.
        """
        input_map: dict[str, Any] = {}

        # Build a lookup from field name → RaterField
        field_lookup: dict[str, RaterField] = {
            f.name: f for f in schema.input_fields
        }

        for field_name, value in user_inputs.items():
            field = field_lookup.get(field_name)
            if not field:
                warnings.append(f"Unknown input field: {field_name}")
                continue
            if not field.cell_ref or not field.sheet:
                warnings.append(f"Field '{field_name}' has no cell reference — skipped")
                continue

            # Convert value to the appropriate type
            coerced = self._coerce_value(field, value)

            cell_key = _build_cell_key(filename, field.sheet, field.cell_ref)
            input_map[cell_key] = coerced

        return input_map

    def _extract_outputs(
        self,
        schema: RaterSchema,
        solution: dict,
        filename: str,
        warnings: list[str],
        cached_values: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """
        Pull output field values from the calculation solution.
        Uses normalized key matching to handle case/dollar-sign differences.

        When the formulas library returns #REF! (due to unresolvable external
        workbook references like [1]Input!A17), falls back to the cached
        value that was last computed in Excel.
        """
        outputs: dict[str, Any] = {}
        cached_values = cached_values or {}

        # Build a normalized lookup of solution keys for O(1) matching
        norm_to_key: dict[str, str] = {}
        for sol_key in solution:
            norm_to_key[_normalize_key(sol_key)] = sol_key

        for field in schema.output_fields:
            if not field.cell_ref or not field.sheet:
                continue

            cell_key = _build_cell_key(filename, field.sheet, field.cell_ref)
            norm = _normalize_key(cell_key)

            actual_key = norm_to_key.get(norm)
            if actual_key:
                raw = solution[actual_key]
                val = _ranges_to_value(raw)

                # --- #REF! / unresolved formula fallback ---
                # The formulas lib returns "#REF!" for unresolvable external
                # workbook references, and sometimes returns raw formula
                # strings (e.g. "VLOOKUP(...)", "B38*B13") when the formula
                # was stripped of its leading '=' during sanitization.
                # Fall back to the cached value from the Excel file.
                needs_fallback = (
                    val == "#REF!"
                    or (isinstance(val, str) and val.startswith("#"))
                    or _is_unresolved_formula(val)
                )
                if needs_fallback:
                    cache_key = f"{field.sheet}!{field.cell_ref.replace('$', '')}"
                    cached_val = cached_values.get(cache_key)
                    if cached_val is not None:
                        val = _convert_numpy(cached_val)
                        if isinstance(val, float):
                            val = round(val, 2)
                        logger.debug(
                            "Used cached value for %s (%s): %s",
                            field.name, cache_key, val,
                        )
                    else:
                        # No cached value either — keep original error but
                        # provide a friendlier representation
                        val = None
                        warnings.append(
                            f"Output '{field.name}' references external workbook — no cached value available"
                        )

                if isinstance(val, float):
                    val = round(val, 2)
                outputs[field.name] = val
            else:
                # Cell not in solution — try cached value
                cache_key = f"{field.sheet}!{field.cell_ref.replace('$', '')}"
                cached_val = cached_values.get(cache_key)
                if cached_val is not None:
                    val = _convert_numpy(cached_val)
                    if isinstance(val, float):
                        val = round(val, 2)
                    outputs[field.name] = val
                    logger.debug(
                        "Used cached value for missing output %s (%s): %s",
                        field.name, cache_key, val,
                    )
                else:
                    warnings.append(
                        f"Output '{field.name}' ({cell_key}) not found in solution"
                    )

        return outputs

    def _build_output_keys(
        self,
        schema: RaterSchema,
        filename: str,
    ) -> list[str]:
        """
        Build the list of cell keys for output fields so we can pass them
        to xl.calculate(outputs=...) for targeted (faster) computation.
        Instead of evaluating ALL 8000+ formula nodes in a large workbook,
        the library only follows dependency chains for these specific cells.
        """
        keys: list[str] = []
        for field in schema.output_fields:
            if not field.cell_ref or not field.sheet:
                continue
            keys.append(_build_cell_key(filename, field.sheet, field.cell_ref))
        return keys

    @staticmethod
    def _coerce_value(field: RaterField, value: Any) -> Any:
        """Coerce a user input to the type expected by formulas."""
        from app.models.schemas import FieldType

        if field.field_type == FieldType.NUMBER:
            try:
                return float(value)
            except (TypeError, ValueError):
                return value
        if field.field_type == FieldType.BOOLEAN:
            if isinstance(value, str):
                return value.lower() in ("true", "yes", "1")
            return bool(value)
        # TEXT and SELECT: pass through as-is
        return value


# ---------------------------------------------------------------------------
# Module-level singleton (imported by routers)
# ---------------------------------------------------------------------------
engine = CalculationEngine()
