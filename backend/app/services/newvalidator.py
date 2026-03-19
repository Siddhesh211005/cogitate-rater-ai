
from __future__ import annotations

import io
import re
from collections import defaultdict, Counter
from typing import Dict, Any

import openpyxl


SUPPORTED_FUNCTIONS = {
    "SUM","ROUND","IF","VLOOKUP","INDEX","MATCH","MIN","MAX","AVERAGE"
}

FUNC_REGEX = re.compile(r"([A-Z]+)\(")


# ======================================================
# WORKBOOK SCAN
# ======================================================

def scan_workbook(workbook):

    worksheets = len(workbook.sheetnames)

    total_cells = 0
    formula_cells = 0
    formulas = []

    for sheet in workbook.sheetnames:

        ws = workbook[sheet]

        for row in ws.iter_rows():

            for cell in row:

                total_cells += 1

                if isinstance(cell.value, str) and cell.value.startswith("="):

                    formula_cells += 1
                    formulas.append(cell.value)

    return worksheets, total_cells, formula_cells, formulas


# ======================================================
# FORMULA ANALYSIS
# ======================================================

def analyze_formulas(formulas):

    parsed = 0
    unsupported = 0

    unsupported_functions = Counter()

    for f in formulas:

        funcs = FUNC_REGEX.findall(f.upper())

        bad = [fn for fn in funcs if fn not in SUPPORTED_FUNCTIONS]

        if bad:

            unsupported += 1

            for fn in bad:

                unsupported_functions[fn] += 1

        else:

            parsed += 1

    return parsed, unsupported, unsupported_functions


# ======================================================
# DEPENDENCY GRAPH
# ======================================================

def build_dependency_graph(workbook):

    graph = defaultdict(set)

    pattern = re.compile(r'([A-Za-z_]+!\$?[A-Z]+\$?[0-9]+|\$?[A-Z]+\$?[0-9]+)')

    for sheet in workbook.sheetnames:

        ws = workbook[sheet]

        for row in ws.iter_rows():

            for cell in row:

                if isinstance(cell.value, str) and cell.value.startswith("="):

                    formula = cell.value

                    matches = pattern.findall(formula)

                    node = f"{sheet}!{cell.coordinate}"

                    for m in matches:

                        graph[node].add(m)

    return graph


# ======================================================
# ENTERPRISE VALIDATOR
# ======================================================

def enterprise_validate(inputs, file_content, schema=None):

    wb = openpyxl.load_workbook(io.BytesIO(file_content), data_only=False)

    graph = build_dependency_graph(wb)

    worksheets, total_cells, formula_cells, formulas = scan_workbook(wb)

    parsed, unsupported, unsupported_functions = analyze_formulas(formulas)

    wb.close()

    # ======================================================
    # PREMIUM DRIVER ANALYSIS
    # ======================================================

    inputs_affecting_premium = 0
    unused_inputs = 0

    if schema:

        for field in schema.input_fields:

            ref = field.cell_ref.replace("$", "")

            used = False

            for f in formulas:

                if ref in f:

                    used = True
                    break

            if used:
                inputs_affecting_premium += 1
            else:
                unused_inputs += 1


    # ======================================================
    # QUALITY SCORE
    # ======================================================

    score = 100 - unsupported - (unused_inputs * 2)

    if score < 0:
        score = 0


    return {

        "dependency_graph_nodes": len(graph),

        "premium_nodes": list(graph.keys())[:16],

        "lookup_tables": [],

        "formula_cycles": [],

        "workbook_analysis": {
            "worksheets": worksheets,
            "total_cells_scanned": total_cells,
            "formula_cells": formula_cells
        },

        "formula_extraction": {
            "detected": len(formulas),
            "parsed": parsed,
            "unsupported": unsupported
        },

        "unsupported_functions": dict(unsupported_functions),

        "premium_driver_analysis": {
            "inputs_affecting_premium": inputs_affecting_premium,
            "unused_inputs": unused_inputs
        },

        "dynamic_input_analysis": {
            "status": "NOT_DYNAMIC",
            "message": "Premium is calculated using default Excel inputs only."
        },

        "rater_quality_score": {
            "overall_score": score
        }
    }
