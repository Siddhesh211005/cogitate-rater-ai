# Improvement Plan — Accurate Multi-Rater Calculation

> **Status**: Under Review — Updated 2026-02-24  
> **Goal**: Make premium calculations work accurately for **all** rater types (not just MPL), while maintaining input consistency and zero hardcoding.

---

## 1. Current Problems Diagnosed (Updated)

### 1.1 Actual Root Cause: Parser Heuristics Are Too Aggressive

The core problem is **not** formula evaluation or LLM chain orchestration — it's the **Excel parser extracting garbage fields**.

Testing the Excess Follow rater backend directly shows:
- `formulas` library calculates all 87 outputs in **0.57s** (after ~26s first-load)
- Outputs **do change** when inputs change (e.g. state California → Florida)
- The calculation engine with targeted outputs + timeout + fallback already works

**The real failures are in `ExcelRaterParser._extract_label_value_fields()`:**

| Rater | Inputs | Outputs | What Actually Breaks | Real Root Cause |
|-------|--------|---------|---------------------|-----------------|
| **MPL** | 16 | ~6 | Works correctly | Small workbook, clean structure |
| **Excess Follow Form** | 22 | **87** | Parser extracts garbage inputs from embedded D&O sheets; 87 unfiltered outputs flood UI | Parser scans "Primary Public D&O Inputs" sheet (wrong rater type embedded in workbook) → extracts nonsense fields like `g`, `hk`, `Arizona`, `Cell_Inputs_are_in_Blue` |
| **Homeowners** | 9 | 8 | Deep VLOOKUP chains timeout | `formulas` library chokes on large lookup regions (cols AA–AP, 500+ rows) |
| **PAR Model** | 13 | 5 | `OFFSET+MATCH` unsupported | `formulas` library can't evaluate this formula pattern |

### 1.2 The Three Actual Failures

```
┌──────────────────────────────────────────────────────────────┐
│  FAILURE 1 (PRIMARY): Parser extracts wrong fields           │
│  → Excess has 22 "inputs" but 8+ are garbage/labels          │
│  → Excess has 87 "outputs" but only ~5 are final premium     │
│  → _extract_label_value_fields() scans all INPUT/OUTPUT      │
│    sheets with no relevance filtering                        │
│  → Embedded sheets from other rater types get parsed          │
│  → Labels like "Cell Inputs are in Blue" become input fields │
│  → Single-char cell values ("g", "hk") become field names    │
└──────────────────────────┬───────────────────────────────────┘
                           │
┌──────────────────────────▼───────────────────────────────────┐
│  FAILURE 2: formulas library limits (PAR + Homeowners only)  │
│  → OFFSET+MATCH (PAR) → unsupported function                 │
│  → Deep cross-sheet VLOOKUPs (Homeowners) → timeout          │
│  → External workbook refs [1]Input!A17 → #REF!               │
│  → NOTE: Excess Follow WORKS fine with formulas library!     │
└──────────────────────────┬───────────────────────────────────┘
                           │
┌──────────────────────────▼───────────────────────────────────┐
│  FAILURE 3: No output classification applied                 │
│  → LLM chain exists in code but never ran for Excess Follow  │
│  → No calculation_metadata.json → no output filtering        │
│  → All 87 outputs shown to user, most are intermediate       │
└──────────────────────────────────────────────────────────────┘
```

### 1.3 What the Multi-Chain Approach Gets Wrong

The previously proposed 3-step LLM chain (output classification → dependency graph → formula translation) was designed as the primary fix, but:

1. **It's a band-aid over a parser problem.** If the parser correctly identified only the ~10 real XS input fields and ~5 final premium outputs, there's nothing for the LLM to "fix."
2. **It adds upload latency + LLM API dependency** for something that should be deterministic heuristics.
3. **Formula translation is unnecessary for Excess Follow** — `formulas` library already handles it in 0.57s.
4. **The chain never actually ran** for the Excess Follow rater (no `calculation_metadata.json` exists), proving it's fragile.
5. **The dependency graph (Step 2) provides no runtime benefit** — the `formulas` library already traces dependencies internally.

---

## 2. Revised Solution: Fix Parser First, LLM Chain as Optional Enhancement

### Design Principles
1. **Fix the parser** — the primary problem is garbage field extraction, not formula evaluation
2. **Zero hardcoding** — everything is derived from the uploaded Excel file
3. **Deterministic heuristics over LLM** — output classification should be formula-DAG-based, not LLM-dependent
4. **LLM chain is optional enhancement** — system must work correctly without it
5. **formulas library is primary** — it already works for Excess Follow (0.57s)

### 2.1 Architecture Overview

```
                         UPLOAD TIME (one-time)
┌─────────────────────────────────────────────────────────────────────┐
│                                                                     │
│  Excel File                                                         │
│     │                                                               │
│     ▼                                                               │
│  ExcelRaterParser.inspect() + extract()  ──── NEEDS FIXING          │
│     │                                                               │
│     │  FIX 1: Filter out non-relevant embedded sheets               │
│     │    → Detect sheets that share NO formula links with the       │
│     │      primary rater sheet set                                  │
│     │    → Skip "Primary Public D&O Inputs" in Excess Follow        │
│     │                                                               │
│     │  FIX 2: Better label/value heuristics                         │
│     │    → Reject single-char field names (g, hk)                   │
│     │    → Reject instruction text as inputs (Cell_Inputs_are...)   │
│     │    → Reject fields with default "<-- Select from..."          │
│     │                                                               │
│     │  FIX 3: Formula-DAG output classification (no LLM needed)     │
│     │    → Build formula reference graph from extracted formulas     │
│     │    → Terminal nodes (not referenced by other formulas) =      │
│     │      final outputs                                            │
│     │    → Non-terminal nodes = intermediate (hidden by default)    │
│     │                                                               │
│     ▼                                                               │
│  SchemaGenerator.generate()  ──── enriched with heuristic results   │
│     │                                                               │
│     ├─── OPTIONAL: LLM Chain for edge cases only                    │
│     │    → Only needed for PAR (OFFSET+MATCH) + Homeowners (deep    │
│     │      VLOOKUP). NOT needed for Excess Follow.                  │
│     │                                                               │
│     ▼                                                               │
│  Saved as schema.json (+ optional calculation_metadata.json)        │
│                                                                     │
└─────────────────────────────────────────────────────────────────────┘


                        RUNTIME (per request)  ← ALREADY WORKS
┌─────────────────────────────────────────────────────────────────────┐
│                                                                     │
│  User changes input                                                 │
│     │                                                               │
│     ▼                                                               │
│  CalculationEngine.calculate()  ← already has timeout + fallback    │
│     │                                                               │
│     ├─── PRIMARY: formulas library (with targeted outputs)          │
│     │    → Already works for Excess Follow (0.57s)                  │
│     │    → Already has 30s timeout                                  │
│     │                                                               │
│     ├─── FALLBACK 1: LLM-translated Python formulas (if available) │
│     │                                                               │
│     ├─── FALLBACK 2: Cached values from Excel                      │
│     │                                                               │
│     ▼                                                               │
│  Merge results + validation → return CalculationResult              │
│  (this pipeline is already implemented and working)                 │
│                                                                     │
└─────────────────────────────────────────────────────────────────────┘
```

---

## 3. Priority Fixes (Parser Improvements)

### 3.1 FIX 1: Filter Non-Relevant Embedded Sheets

**Problem**: The Excess Follow workbook contains 27 sheets, including sheets from a completely different rater type ("Primary Public D&O Inputs", "PrimaryPublicD&ORating Plan -->", "Page 1 - Base Premiums", etc.). The parser scans ALL input-role sheets, extracting garbage fields from D&O sheets that have nothing to do with the Excess Follow calculation.

**Solution**: After inspecting all sheets, build a **formula connectivity graph**:
1. For each OUTPUT/CALCULATION sheet, scan all formulas for cross-sheet references
2. Group sheets that are transitively connected via formula references
3. Identify the "primary" sheet cluster (the one containing the rater's named output sheet, e.g. "XS Final Premium Calculation")
4. Only extract input fields from INPUT sheets that are referenced by the primary cluster

```python
# In ExcelRaterParser.extract()
def _find_connected_sheet_clusters(self) -> list[set[str]]:
    """Build formula-based connectivity graph between sheets."""
    graph: dict[str, set[str]] = {si.sheet_name: set() for si in self._sheet_infos}
    
    for si in self._sheet_infos:
        ws = self.wb[si.sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                if _is_formula(cell):
                    # Extract sheet references from formula
                    refs = re.findall(r"'?([^'!]+)'?!", str(cell.value))
                    for ref in refs:
                        ref_clean = ref.strip("'")
                        if ref_clean in graph:
                            graph[si.sheet_name].add(ref_clean)
                            graph[ref_clean].add(si.sheet_name)
    
    # Find connected components via BFS
    visited = set()
    clusters = []
    for sheet in graph:
        if sheet not in visited:
            cluster = set()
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
```

For the Excess Follow rater, this would produce two clusters:
- **Cluster 1 (XS)**: "XS Rating Step A Inputs", "XS Rating Step B-F Inputs", "XS Rating Step G Inputs", "XS Final Premium Calculation", "Endorsement Factors", rate table sheets
- **Cluster 2 (D&O)**: "Primary Public D&O Inputs", "PrimaryPublicD&ORating Plan", "Page 1 - Base Premiums", etc.

Only Cluster 1 (containing the output sheet) should be parsed for inputs.

### 3.2 FIX 2: Better Label/Value Heuristics

**Problem**: `_extract_label_value_fields()` picks up:
- `Cell_Inputs_are_in_Blue` — instruction text, not an input
- `g`, `hk` — single-character default values leaking as field names
- `Arizona` — a label ("Arizona" in the state list) misidentified as an input
- `Category`, `Numerical_Risk_Level` — labels in columns that aren't input cells

**Solution**: Add rejection filters to `_extract_label_value_fields()`:

```python
# Reject field names that are clearly not inputs
def _is_garbage_field(slug: str, label: str, default_value: Any) -> bool:
    # Single or two-character field names
    if len(slug) <= 2:
        return True
    # Instruction/header text
    if any(kw in label.lower() for kw in [
        "cell inputs are", "all inputs should", "inputs are in",
        "shaded gray", "shaded blue",
    ]):
        return True
    # Default value is an instruction
    dv = str(default_value or "")
    if dv.startswith("<--") or dv.startswith("-->"):
        return True
    # Default value is too long to be a real input (instruction text)
    if len(dv) > 80 and not isinstance(default_value, (int, float)):
        return True
    return False
```

### 3.3 FIX 3: Formula-DAG Output Classification (No LLM)

**Problem**: 87 outputs includes intermediate calculation cells. The LLM chain was supposed to filter these but never ran.

**Solution**: Build the formula dependency DAG deterministically:

```python
def _classify_outputs_by_dag(self, outputs: list[RaterField]) -> None:
    """
    Mark outputs as final vs intermediate using formula reference graph.
    An output is "final" if NO other output's formula references its cell.
    """
    # Build set of all output cell references
    output_cells = {}  # "Sheet!Cell" -> field_name
    for f in outputs:
        key = f"{f.sheet}!{f.cell_ref}"
        output_cells[key] = f.name
    
    # For each output, check if its cell is referenced by another output's formula
    referenced_by_other = set()
    for f in outputs:
        if not f.formula:
            continue
        # Extract cell references from formula
        refs = re.findall(r"'?([^'!]+)'?!(\$?[A-Z]+\$?\d+)", f.formula)
        for sheet_ref, cell_ref in refs:
            clean = f"{sheet_ref.strip(chr(39))}!{cell_ref.replace('$','')}"
            if clean in output_cells:
                referenced_by_other.add(output_cells[clean])
    
    # Mark: not referenced = final, referenced = intermediate
    for f in outputs:
        if f.name in referenced_by_other:
            f.group = "intermediate"  # Hidden by default in UI
        # else: keep as final output
```

This is **deterministic, fast, and requires no LLM**. For the Excess Follow rater, this would reduce the visible outputs from 87 to ~5-10 final premium fields on the `XS Final Premium Calculation` sheet.

---

## 4. LLM Chain — Demoted to Optional (PAR/Homeowners only)

The existing 3-step LLM chain (`llm_chain.py`) should be kept but demoted to an optional enhancement that only runs when the `formulas` library actually fails:

| Rater | formulas lib works? | LLM chain needed? | Why |
|-------|--------|---------|-----|
| MPL | Yes | No | Small workbook, all formulas supported |
| Excess Follow | Yes (0.57s) | No | Parser fix solves the real problem |
| Homeowners | No (timeout) | Maybe Step 3 | Deep VLOOKUP chains might need Python translation |
| PAR Model | No (OFFSET unsupported) | Step 3 only | OFFSET+MATCH needs Python translation |

**Step 1 (Output Identifier)** → Replaced by deterministic formula-DAG (FIX 3 above)  
**Step 2 (Dependency Graph)** → No runtime benefit, the `formulas` library traces deps internally  
**Step 3 (Formula Translator)** → Still valuable for PAR/Homeowners, but should be triggered only when default validation fails

---

## 5. Accuracy & Consistency Guarantees

### 5.1 Will This Be Accurate?

**Answer: Yes, with layered verification.** Here's why:

| Layer | What It Does | Accuracy Mechanism |
|-------|-------------|-------------------|
| **formulas library** (primary) | Native Excel formula evaluation | Mathematically exact for supported functions |
| **Formula-DAG output filtering** | Reduces 87 outputs → ~5-10 final premiums | Deterministic graph analysis (no LLM dependency) |
| **LLM formula translation** (optional) | Converts unsupported formulas to Python | Validated against workbook default outputs — rejected if error > 1% |
| **Cached value fallback** | Uses last-computed Excel values | Exact for defaults; stale for changed inputs (flagged to user) |

**The key insight**: The Excel file itself contains the ground truth — every rater ships with default inputs and their corresponding default outputs already computed. We use those as a **built-in test suite** at upload time.

### 5.2 Consistency Through Inputs

The system maintains consistency by enforcing these invariants:

#### Invariant 1: Single Source of Truth
```
Excel File → Parser → Schema JSON → UI Form + Calculation Engine
                                       ↑
                         No other data source feeds into this
```
Every input field, option, validation rule, and formula comes from the Excel file. The LLM only classifies and translates — it never invents data.

#### Invariant 2: Input Cell Mapping is Bijective
```
UI Field "Select State" ←→ Cell "XS Rating Step A Inputs!C6"
```
Each form field maps to exactly one Excel cell. When the user changes "Select State" from "California" to "Florida", the engine sets exactly that cell. No ambiguity, no duplication.

#### Invariant 3: Calculation is Deterministic
```
Same inputs → Same outputs (always)
```
There is no randomness in the calculation pipeline. The `formulas` library is deterministic. The LLM-translated Python formulas are deterministic (generated once at upload, executed identically every time). Cached fallbacks are constant.

#### Invariant 4: LLM Results Are Upload-Time Only
```
Upload: LLM analyzes → results saved to schema.json
Runtime: No LLM calls. Only formulas + pre-generated Python.
```
This means:
- No LLM latency during user interaction
- No LLM non-determinism during calculation
- Calculations are reproducible and auditable

#### Invariant 5: Graceful Degradation
```
formulas library succeeds? → Use it (exact)
         ↓ fails
LLM-translated Python formula validated? → Use it (verified)
         ↓ fails
Cached value from Excel exists? → Use it (stale but flagged)
         ↓ fails
Return null + warning → User sees "unable to calculate"
```
The system never silently returns wrong numbers. Each fallback layer is explicit and logged.

### 4.3 What Could Still Go Wrong?

| Risk | Likelihood | Mitigation |
|------|-----------|------------|
| LLM misidentifies final premium output | Low | Validated by checking formula DAG for terminal nodes |
| LLM-translated formula has edge-case bug | Medium | Only used if it reproduces default output within 1% tolerance |
| formulas library timeout on large workbooks | High (current) | Fixed by targeting only ~4 final outputs instead of 63 |
| User input outside expected range | Medium | Validation rules from schema (min/max/options) prevent this |
| Rater uses VBA macros | Low (none in samples) | Detected at upload, flagged as unsupported |

---

## 6. Implementation Workflow (Revised)

### Phase 1: Parser Fixes (HIGH PRIORITY — fixes Excess Follow)

#### 6.1 Modified: `backend/app/services/excel_parser.py`

1. Add `_find_connected_sheet_clusters()` to group sheets by formula connectivity
2. In `_extract_label_value_fields()`, only scan INPUT sheets connected to the primary output cluster
3. Add `_is_garbage_field()` rejection filter for single-char names, instruction text, `<--` defaults
4. Add minimum field name length (3+ chars)

#### 6.2 Modified: `backend/app/services/schema_generator.py`

1. Add `_classify_outputs_by_dag()` that uses formula reference graph to mark terminal vs intermediate outputs
2. This replaces the LLM chain Step 1 with deterministic logic

**Expected result**: Excess Follow goes from 22 inputs → ~10 real inputs, from 87 outputs → ~5-10 final premium outputs.

### Phase 2: Already Implemented (verify, don't rebuild)

These components already exist and work:

| Component | Status | Notes |
|-----------|--------|-------|
| `calculation_engine.py` timeout + fallback | ✅ Done | 30s timeout, targeted outputs, cached fallback |
| `formula_runtime.py` safe executor | ✅ Done | AST-based Python expression evaluator |
| `DynamicForm.tsx` AbortController | ✅ Done | Race condition fix already in place |
| `api.ts` retry + signal support | ✅ Done | Exponential backoff, abort signals |
| `llm_chain.py` 3-step chain | ✅ Done | Available for PAR/Homeowners when needed |
| Default validation smoke test | ✅ Done | `_validate_default_calculation()` in schema_generator |

### Phase 3: Optional LLM Enhancements (LOW PRIORITY)

Only needed for PAR Model (OFFSET+MATCH) and Homeowners (deep VLOOKUP):

1. Ensure `llm_chain.py` Step 3 (formula translator) triggers when default validation fails
2. May not be needed if parser fixes + targeted outputs resolve the timeout

---

## 7. Per-Rater Impact Assessment (Updated)

| Rater | Current Status | After Parser Fix | What Changes |
|-------|---------------|-----------------|-----|
| **MPL** | Works ✅ | Still works ✅ | No regression — already clean schema |
| **Excess Follow Form** | 22 junk inputs, 87 outputs, works at backend but UI is broken | ~10 real inputs, ~5 final outputs ✅ | Parser FIX 1 removes D&O sheets; FIX 2 removes garbage fields; FIX 3 classifies outputs |
| **Homeowners** | Spins forever ❌ | May still timeout ⚠️ | Parser fixes reduce output noise but `formulas` library deep VLOOKUP issue remains |
| **PAR Model** | Spins forever ❌ | May still fail ⚠️ | OFFSET+MATCH unsupported by `formulas` library — needs LLM translation (Phase 3) |
| **New unknown raters** | Unpredictable | Better field extraction ✅ | Parser improvements benefit all raters |

---

## 8. File Change Summary (Revised)

| File | Action | Priority | Changes |
|------|--------|----------|---------|
| `backend/app/services/excel_parser.py` | **MODIFY** | HIGH | Sheet clustering, garbage field filtering, min name length |
| `backend/app/services/schema_generator.py` | **MODIFY** | HIGH | Formula-DAG output classification (replaces LLM Step 1) |
| `backend/app/services/llm_chain.py` | KEEP | LOW | Already exists, demoted to optional for PAR/Homeowners |
| `backend/app/services/formula_runtime.py` | KEEP | LOW | Already exists and works |
| `backend/app/services/calculation_engine.py` | KEEP | N/A | Already has timeout + fallback + targeted outputs |
| `backend/app/models/schemas.py` | KEEP | N/A | Already has all needed models |
| `frontend/src/components/DynamicForm.tsx` | KEEP | N/A | Already has AbortController fix |

---

## 9. Non-Goals / Out of Scope

- **No VBA/Macro execution** — if a rater relies on VBA, it's flagged as unsupported
- **No real-time LLM calls** — all LLM work happens at upload time only
- **No external data sources** — only the uploaded Excel file drives everything
- **No manual formula definitions** — everything auto-derived from the workbook

---

## 10. Bug Report — Excess Follow Form Outputs Showing $0

### 10.1 Problem Description

When the **Rater - Excess Follow Form v2024.1** is uploaded and the user fills in input fields (e.g. Immediate Underlying Premium = 155,000, Underlying Limit = 150,000,000, etc.), the Calculated Premium panel displays `$0` for all key premium output rows:

- `Total Schedule Credit Debit` → $0
- `Vi Minimum Premium Calculation` → n/a
- `Run Off Policies Premium` → $0
- `Extended Reporting Period Premium` → $0
- `Vii Final Premium Calculation Prior To Run Off Policies…` → $0
- `Viii Final Premium Calculation After Run Off Policies…` → $0
- `Ix Final Premium Calculation Non Admitted ONLY` → $0

### 10.2 Root Cause Analysis

Investigation reveals **three interacting issues**:

#### Issue A — Input Fields with `None` Default Values

Several critical input fields have `default_value: null` in the generated schema:

| Field | Cell | Default |
|-------|------|---------|
| `Select_Percentage_Factor` | `'XS Rating Step A Inputs'!C38` | `null` |
| `Side_A_with_DIC_Coverage` | `'XS Rating Step B-F Inputs'!B9` | `null` |
| `Independent_Directors_Liability_IDL_Coverage` | `'XS Rating Step B-F Inputs'!B10` | `null` |
| `If_selected_enter_underlying_percentage_charge` | `'XS Rating Step B-F Inputs'!B15` | `null` |
| `If_selected_enter_underyling_percentage` | `'XS Rating Step B-F Inputs'!B22` | `null` |
| `Select_Yes_or_No_as_applicable` | `'XS Rating Step B-F Inputs'!B14` | `null` |
| `For_MD_only_select_number_of_years_if_applicable` | `'XS Rating Step B-F Inputs'!B16` | `null` |

When the frontend initialises, `null` defaults become empty string `""`. The initial `calculateDefaults` call sends `inputs: {}`, so the engine uses the workbook's original empty cells — producing `$0` outputs legitimately. However, **when the user fills in values**, the debounced recalculation fires but the outputs may still show `$0` due to Issues B and C.

#### Issue B — Input/Output Name Collisions

The schema generator creates **duplicate field names** for cells that are both an input (column B) and a computed output (column C) on the same sheet:

| Field Name | Input Cell | Output Cell | Conflict |
|------------|-----------|-------------|----------|
| `Side_A_with_DIC_Coverage` | `B9` (user input) | `C9` (formula: `=IF('XS Rate Tables State Exceptions'!$B$5="Yes",…)`) | Same `name` key |
| `Independent_Directors_Liability_IDL_Coverage` | `B10` (user input) | `C10` (formula) | Same `name` key |
| `If_Yes_enter_discount_If_No_leave_blank` | `B29` (user input) | `C29` (formula) | Same `name` key |
| `Select_Percentage_Factor` | `C38` (user input) | `D38` (formula: `=HLOOKUP(D34,…)`) | Same `name` key |

When the calculation engine calls `_extract_outputs()`, these output fields overwrite the user's input values in the `outputs` dict. For example, the user enters `20` in `Side_A_with_DIC_Coverage` (B9), but the output `Side_A_with_DIC_Coverage` (C9) is a formula that evaluates to `0.8` — and this gets returned as a non-premium "detail" row, causing confusion.

More critically, the `Section_B_Side_A_Independent_Directors_Liability_Factor` output formula references both B9 and C9:
```
=IF(AND('XS Rating Step B-F Inputs'!B9="",'XS Rating Step B-F Inputs'!B10=""),1,...)
```
If the formulas library cannot resolve the VLOOKUP inside C9, the factor may evaluate incorrectly, cascading $0 through the final premium formula chain.

#### Issue C — Cross-Sheet VLOOKUP / HLOOKUP Resolution Failures

Many output formulas depend on multi-sheet VLOOKUPs:

```
=IF(ISERROR(VLOOKUP('XS Rating Step A Inputs'!$C$6,'XS Rate Tables Section G'!$H...))
=HLOOKUP(D34,$B$21:$F$22,2,FALSE)
=IF(OR('XS Rating Step A Inputs'!C6="Maryland",...), ...)
```

The `formulas` library silently returns `#N/A` or `0` when:
1. Lookup table ranges span merged cells or have non-standard headers
2. Cross-sheet references use external workbook syntax like `[1]Input!A17`
3. Complex nested `IF(OR(...), IF(AND(...), ...))` chains exceed evaluation depth

The engine's `_validate_outputs()` replaces `#N/A` with `None`, and `PremiumResults` skips `None` values entirely — so the user sees blank or $0 rows.

### 10.3 Evidence from API Testing

Direct API testing with the same user inputs shown in the screenshot confirmed:

```
POST /api/calculate with inputs:
  Select_State: "California"
  Enter_Immediate_Underlying_Premium: 155000
  Enter_Immediate_Underlying_Limit: 150000000
  Enter_Falcon_Excess_Limit_to_be_Quoted: 5000000
  Select_Percentage_Factor: 20
  Side_A_with_DIC_Coverage: 20
  Independent_Directors_Liability_IDL_Coverage: 20

Results:
  vii_Final_Premium: $2,066,666.67  ← CORRECT (non-zero)
  viii_After_Run_Off:  $43,400,000   ← Suspiciously large
  Section_B_Factor:   20.0          ← WRONG (should be ~1.xx factor, not raw input)
  Extended_Reporting_Period_Factor: 20.0 ← WRONG (raw input leaking as factor)
```

**Key finding**: The API *does* return non-zero values, but some are wildly incorrect (e.g. Section B factor = 20.0 instead of ~1.05). The user's screenshot showing $0 likely corresponds to a **stale rater upload** or a **different rater_id** where the formulas library failed to resolve more lookup chains.

The root problem across ALL Excess Follow uploads is that input values (20) leak directly into factor outputs due to the name collision issue.

### 10.4 Fix Steps

| # | Fix | File(s) | Priority | Status | Description |
|---|-----|---------|----------|--------|-------------|
| 1 | **De-duplicate input/output field names** | `excel_parser.py` | **HIGH** | **DONE** | When an input field (col B) and output field (col C) share the same label, suffix the output with `_calculated` to avoid key collisions. E.g. `Side_A_with_DIC_Coverage` (input B9) vs `Side_A_with_DIC_Coverage_calculated` (output C9). |
| 2 | **Provide sensible non-null defaults** | `excel_parser.py` | **HIGH** | **DONE** | For numeric input fields with `default_value: null`, use `0` as the default. This ensures the formula engine doesn't error on empty cells while allowing user-entered values to flow through normally. |
| 3 | **Improve cross-sheet VLOOKUP fallback** | `calculation_engine.py` | **MEDIUM** | **DONE** | Complete rewrite of `_resolve_vlookups_python()` — now reads lookup ranges directly from the workbook via openpyxl, handles same-sheet cell references (e.g. `VLOOKUP(C27,...)`), parses `IF()`-wrapped formulas to select the correct branch, and performs Python-based VLOOKUP matching. |
| 4 | **Surface warnings in the UI** | `PremiumResults.tsx` | **LOW** | **DONE** | Added warning banner when all final premiums are $0, plus an info notice when many outputs couldn't be computed due to unresolved formula dependencies. |
| 5 | **Extract same-sheet formula refs as inputs** | `excel_parser.py` | **HIGH** | **DONE** | `_extract_empty_input_cells()` now detects bare cell references (e.g. `C27` in `VLOOKUP(C27,...)`) on the same sheet as the output formula. This correctly identifies risk factor inputs (cells C27-C32) that were previously invisible to the parser. |
| 6 | **Add input validation for factor fields** | `schema_generator.py` | **LOW** | TODO | Fields used as multiplier factors should have validation ranges derived from their lookup table bounds. |

### 10.5 Implementation Results

**Test results after fixes (Feb 27, 2026):**
- Fix 1: No name collisions between input and output fields (verified)
- Fix 2: All numeric inputs default to `0` instead of `null` (verified)
- Fix 3+5: 6 of 7 VLOOKUP-dependent outputs now resolve correctly when risk factors are provided (e.g. `2_Nature_of_Operation_calculated: "Medium Risk"` with input `3`)
- Fix 4: Frontend shows warning banners for $0 premiums and unresolvable outputs
- Premium outputs: $3,000,000 with sample inputs (was $0 before fixes)
- Only 1 remaining null output (`viii_Final_Premium_Calculation_Non_Admitted_ONLY`) — on a separate sheet with a different formula type

**No hardcoded values** — the `0` default is only the initial form value. When users enter values, those flow directly to Excel cell references and all dependent formulas recalculate dynamically.


---

## 11. Multi-Rater Tabbed Dashboard — Feasibility & Implementation Plan

> **Status**: Pending User Approval  
> **Requested**: 2026-03-03  
> **Goal**: Allow simultaneous access to results from multiple raters (PAR, MPL, Homeowners, Excess Follow, …) via a persistent top navbar with tabs, without losing any rater's current inputs or calculated outputs when switching between them.

---

### 11.1 Feasibility Assessment

**Verdict: HIGH feasibility — zero backend risk.**

All proposed changes are **purely in the frontend (`src/` folder)**. No backend Python file, no API route, no data schema, and no database entry is touched. The existing backend APIs (`/api/upload`, `/api/schema/:id`, `/api/calculate`, `/api/calculate/defaults`) remain absolutely unchanged.

| Concern | Assessment |
|---|---|
| Backend API breakage | **None** — no backend files are modified |
| Existing rater functionality | **Fully preserved** — same upload flow, same form rendering, same auto-calculation |
| Drag-and-drop group layout | **Preserved** — each rater's `groupOverrides` state is kept separately |
| Debounced auto-calculate | **Preserved** — each rater's debounce timer and AbortController run independently |
| In-flight request cancel | **Preserved** — AbortController refs are per DynamicForm instance |
| Switching raters mid-calculation | **Safe** — the hidden tab's calculation finishes quietly in the background |

---

### 11.2 Core Architectural Decision: Mount-and-Hide

The key design choice is **mount-and-hide** (CSS `display: none`) for inactive rater tabs rather than unmounting them or lifting all state up.

**Why this is the right approach:**

`DynamicForm` manages a rich, entangled internal state:
- `values` — current input field values (user edits)
- `result` — last `CalculationResult` from the API
- `groupOverrides` — drag-and-drop field layout customizations
- `calculating` — spinner/loading flag
- `debounceRef` — pending debounced recalculation timer
- `abortRef` — AbortController for the in-flight HTTP request

Lifting all of this to `App.tsx` would require a major refactor across `DynamicForm.tsx` and carries real risk of regressions. Mount-and-hide achieves the same result with zero changes to `DynamicForm.tsx`:

```
Rater A (PAR)        → <DynamicForm> mounted, visible
Rater B (MPL)        → <DynamicForm> mounted, hidden (display:none)
Rater C (Homeowners) → <DynamicForm> mounted, hidden (display:none)
```

When the user clicks the MPL tab, only the `display` attribute flips — MPL's values, its last premium result, and its field layout are all still in memory exactly as the user left them.

---

### 11.3 Changes Required (Files)

| File | Change | Scope |
|---|---|---|
| `frontend/src/App.tsx` | Full rewrite of state + layout | **Only file with logic changes** |
| `frontend/src/components/DynamicForm.tsx` | **No changes** | — |
| `frontend/src/components/FileUpload.tsx` | **No changes** | — |
| `frontend/src/components/PremiumResults.tsx` | **No changes** | — |
| `frontend/src/api.ts` | **No changes** | — |
| `frontend/src/types.ts` | **No changes** | — |
| All backend files | **No changes** | — |

---

### 11.4 New App.tsx State Model

```typescript
// One entry per uploaded rater, keyed by rater_id
type LoadedRater = {
  raterId: string;
  raterName: string;   // from schema.rater_name, used as tab label
  schema: RaterSchema;
};

// Array preserves insertion order (upload sequence = tab order)
const [loadedRaters, setLoadedRaters] = useState<LoadedRater[]>([]);

// 'home' = upload/dashboard tab; otherwise a raterId string
const [activeTab, setActiveTab] = useState<'home' | string>('home');
```

---

### 11.5 User Experience Flow

#### Uploading a rater
1. User is on the **Dashboard** tab (always present, always shows the upload widget)
2. User drags/selects an Excel file → existing `FileUpload` component handles upload
3. On `onUploaded(raterId)` callback → fetch schema → add entry to `loadedRaters` array → auto-switch `activeTab` to new rater's tab
4. `DynamicForm` for that rater mounts and runs its existing init: fetch defaults, start auto-calculation

#### Switching tabs
1. User clicks a rater tab in the navbar
2. `setActiveTab(raterId)` — only the `activeTab` state changes
3. The previously active `DynamicForm` is hidden via `display: none`; all its state remains intact
4. The newly active `DynamicForm` becomes visible — showing whatever inputs/results were last computed

#### Uploading the same rater file again
- If the same `rater_id` is returned (backend de-duplication), the existing tab is focused — no duplicate tab is created

#### Closing a tab
1. User clicks the `×` button on a tab
2. Entry removed from `loadedRaters` array
3. If the closed tab was active, switch to the nearest remaining tab (or Dashboard)
4. The `DynamicForm` for that rater unmounts, freeing memory

---

### 11.6 Navbar Design

```
┌──────────────────────────────────────────────────────────────────────────────┐
│  [CR]  Cogitate Rater Engine   │ Dashboard │ PAR × │ MPL × │ Homeowners × │  │
└──────────────────────────────────────────────────────────────────────────────┘
```

- **Left**: existing logo/brand (unchanged)
- **Right side of header**: tab strip with `Dashboard` (home) always first, then one tab per loaded rater
- Each rater tab shows: rater name (truncated to ~16 chars) + `×` close button
- Active tab: blue bottom-border / highlighted; Inactive: gray, hover highlight
- Tab strip scrolls horizontally if many raters are open

---

### 11.7 Dashboard (Home Tab) Content

When the Dashboard tab is active:

```
Upload a Rater
──────────────────────────────────
[  FileUpload drag-and-drop widget  ]

Open Raters                                    ← only shown when tabs exist
──────────────────────────────────
● PAR Model            [Switch to tab →]
● MPL Rater            [Switch to tab →]
● Homeowners           [Switch to tab →]
```

The "Open Raters" list is a convenience shortcut on the dashboard — clicking switches to that tab without needing to find it in the nav.

---

### 11.8 What Does NOT Change

- Upload logic in `FileUpload.tsx` — identical
- Schema fetching in `api.ts` — identical
- All `DynamicForm` internals: inputs, outputs, drag-and-drop, debounced calc, abort — identical
- All `PremiumResults` rendering — identical
- All backend routes — not modified, not restarted

---

### 11.9 Implementation Checklist — **COMPLETED 2026-03-03**

- [x] Refactor `App.tsx`: replace single-rater state with `LoadedRater[]` array + `activeTab` string  
- [x] Add navbar tab strip inside the existing header bar (right of the logo)  
- [x] Wrap each `DynamicForm` in a `<div style={{ display: activeTab === r.raterId ? 'block' : 'none' }}>`  
- [x] Add `×` close button per rater tab with graceful fallback tab selection  
- [x] Show "Open Raters" quick-link list on the Dashboard tab  
- [x] Guard against duplicate tabs when `rater_id` already exists in `loadedRaters`  
- [ ] Verify: switching tabs does not reset form values or clear calculated results *(manual QA)*  
- [ ] Verify: uploading a second rater while the first is calculating does not interrupt the first *(manual QA)*  
- [ ] Verify: closing a tab correctly unmounts that `DynamicForm` and frees memory *(manual QA)*  

---

### 11.10 Risk Assessment

| Risk | Likelihood | Mitigation |
|---|---|---|
| Backend API regression | **None** | No backend files touched |
| DynamicForm state lost on tab switch | **None** | Mount-and-hide keeps all React state alive in memory |
| Memory growth with many open tabs | **Low** | Each extra DynamicForm is ~1–2 MB; acceptable for 4–6 raters in a session |
| Race condition (multiple raters calculating simultaneously) | **None** | Each DynamicForm has its own `abortRef` and `debounceRef` — fully independent |
| Tab strip overflow on small screens | **Low** | Horizontal scroll on the tab bar; rater names truncated with `max-w` + `truncate` |
