# Implementation Plan

> **Purpose**: Step-by-step implementation guide with exact file paths, function signatures,  
> and code specifications. An AI agent or developer can follow this to build the entire project.  
> Read `RATER_ANALYSIS.md` and `ARCHITECTURE.md` first.

---

## Current State

### All Components Implemented

All phases are **complete and functional**. The system is fully operational with:
- Backend: FastAPI server with Excel parsing, formula-based calculation, LLM analysis
- Frontend: React 19 + TypeScript + Tailwind CSS 4 dynamic form UI
- LLM Integration: One-time parse-time analysis via Google Gemini or OpenAI

| File | Status |
|------|--------|
| `backend/app/models/schemas.py` | ✅ Complete — all Pydantic models incl. LLM types |
| `backend/app/services/excel_parser.py` | ✅ Complete — 2-phase parser |
| `backend/app/services/calculation_engine.py` | ✅ Complete — formulas-based calculation |
| `backend/app/services/schema_generator.py` | ✅ Complete — heuristic + LLM enrichment |
| `backend/app/services/rater_store.py` | ✅ Complete — file-based storage |
| `backend/app/services/llm_analyzer.py` | ✅ Complete — one-time LLM analysis (Gemini/OpenAI) |
| `backend/app/services/llm_chain.py` | ✅ Complete — 3-step upload-time LLM chain |
| `backend/app/services/formula_runtime.py` | ✅ Complete — AST-safe Python executor for translated formulas |
| `backend/app/services/guardrails.py` | ✅ Complete — input/output validation |
| `backend/app/config.py` | ✅ Complete — all config incl. LLM + .env |
| `backend/app/main.py` | ✅ Complete — FastAPI with CORS + routers |
| `backend/app/routers/upload.py` | ✅ Complete — upload, list, delete |
| `backend/app/routers/calculate.py` | ✅ Complete — calculate + defaults |
| `backend/app/routers/schema.py` | ✅ Complete — get schema |
| `frontend/src/types.ts` | ✅ Complete — TypeScript interfaces |
| `frontend/src/api.ts` | ✅ Complete — native fetch + retry |
| `frontend/src/App.tsx` | ✅ Complete — **multi-rater tabbed dashboard** (updated 2026-03-03) |
| `frontend/src/components/*.tsx` | ✅ Complete — all 5 components |

---

## Phase 1 — Backend Core Services (Python)

### 1.1 `backend/app/config.py` ✅ Complete
```python
# Configuration — loads .env, defines paths, limits, LLM settings
DATA_DIR = PROJECT_ROOT / "backend" / "data" / "raters"
UPLOAD_MAX_SIZE = 50 * 1024 * 1024  # 50MB
ALLOWED_EXTENSIONS = {".xlsx", ".xls"}
CALCULATION_TIMEOUT = 30  # seconds

# LLM settings (optional, loaded from .env)
LLM_PROVIDER = "google"  # or "openai"
LLM_API_KEY = ""  # from env
LLM_MODEL_GOOGLE = "gemini-2.0-flash"
LLM_MODEL_OPENAI = "gpt-4o-mini"
LLM_ENABLED = True  # set to False to skip LLM analysis

# CORS origins
CORS_ORIGINS = ["http://localhost:5173", "http://localhost:3000", "http://127.0.0.1:5173"]
```

### 1.2 `backend/app/services/rater_store.py` ✅ Complete
Manages storage of uploaded rater files and parsed schemas.

**Implemented methods**:
```python
class RaterStore:
    def __init__(self, base_dir: Path = None):  # defaults to DATA_DIR from config
        ...
    
    def save_rater(self, rater_id: str, file_bytes: bytes, filename: str) -> Path:
        """Save uploaded Excel file to data/raters/<rater_id>/original.xlsx"""
        
    def save_schema(self, rater_id: str, schema: RaterSchema) -> Path:
        """Save parsed schema JSON to data/raters/<rater_id>/schema.json"""
    
    def load_schema(self, rater_id: str) -> RaterSchema:
        """Load and return the cached schema for a rater"""
    
    def get_workbook_path(self, rater_id: str) -> Path:
        """Return path to the original Excel file"""
    
    def list_raters(self) -> list[dict]:
        """List all uploaded raters with metadata"""
    
    def delete_rater(self, rater_id: str) -> bool:
        """Delete a rater and all its data"""
```

### 1.3 `backend/app/services/calculation_engine.py` ✅ Complete
The most critical service — executes premium calculations using the `formulas` library.

**Strategy**: The `formulas` library compiles the entire Excel workbook into an
in-memory model. User inputs are mapped to cell references and the model is
recalculated deterministically.

**Implemented methods**:
```python
class CalculationEngine:
    def __init__(self):
        self._models: dict[str, Any] = {}      # rater_id → ExcelModel
        self._filenames: dict[str, str] = {}    # rater_id → original filename
        self._wb_paths: dict[str, Path] = {}    # rater_id → workbook path
        self._cached_values: dict[str, dict] = {} # rater_id → default cell values
        self._lock = threading.Lock()
    
    def load_model(self, rater_id: str, workbook_path: Path) -> None:
        """Compile an Excel workbook into a formulas ExcelModel (cached)."""
    
    def calculate(self, rater_id: str, schema: RaterSchema,
                  user_inputs: dict[str, Any], workbook_path: Path) -> CalculationResult:
        """
        Main calculation method:
        1. Load model (or use cached)
        2. Map field names → cell keys using schema cell_refs
        3. Call model.calculate(inputs={cell_key: value})
        4. Extract output values from Solution dict
        5. Return CalculationResult with outputs, warnings, refer flag
        """
    
    def unload_model(self, rater_id: str) -> None:
        """Remove a cached model when rater is deleted."""
```

**Key implementation details**:
- Cell keys format: `'[filename]SHEETNAME'!CELL` (formulas library convention)
- Values are wrapped in `formulas.Ranges` objects; helper `_ranges_to_value()` extracts scalars
- Workbook sanitization replaces Unicode operators (×→*, ÷→/) before compilation
- Thread-safe model cache with `threading.Lock()`
- Unresolved formula detection filters out raw formula strings from outputs

### 1.4 `backend/app/services/schema_generator.py` ✅ Complete
Orchestrator that takes raw parser output, enriches it with heuristics,
and optionally merges LLM analysis results.

**Implemented methods**:
```python
class SchemaGenerator:
    def generate(self, file_path: str | Path, use_llm: bool = True) -> RaterSchema:
        """
        Full pipeline: parse → enrich → (optional) LLM analysis → return.
        1. ExcelRaterParser(file_path).extract() — raw extraction
        2. Heuristic enrichment (always runs):
           - _enrich_options() — populate SELECT options from lookup tables
           - _apply_boundary_conditions() — min/max from rater data
           - _ensure_yes_no_selects() — detect Yes/No fields
           - _enrich_groups() — assign semantic field groups
           - _mark_impacts_output() — formula dependency + keyword analysis
        3. LLM analysis (optional, one-time):
           - LLMSchemaAnalyzer.analyze(schema) — classify fields
           - _merge_llm_results() — overlay where confidence ≥ 0.8
        """
```

### 1.5 `backend/app/services/llm_analyzer.py` ✅ Complete
One-time LLM analysis of parsed schemas at upload time.

```python
class LLMSchemaAnalyzer:
    def analyze(self, schema: RaterSchema) -> dict | None:
        """Call LLM once to classify fields, trace dependencies.
        Returns validated analysis dict or None if unavailable."""
```

### 1.6 `backend/app/services/guardrails.py` ✅ Complete
Input/output validation for LLM calls.

```python
class InputGuardrail:
    def build_prompt_data(self, schema: RaterSchema) -> dict:
        """Sanitize schema into compact dict safe for LLM consumption."""

class OutputGuardrail:
    def validate_and_parse(self, raw_text: str, schema: RaterSchema) -> dict | None:
        """Parse LLM JSON output, validate field names exist in schema."""
```

---

## Phase 2 — API Layer (FastAPI) ✅ Complete

### 2.1 `backend/app/main.py` ✅ Complete
```python
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from app.config import CORS_ORIGINS

app = FastAPI(title="Cogitate Rater Engine", version="0.1.0")

app.add_middleware(CORSMiddleware, 
    allow_origins=CORS_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"], allow_headers=["*"])

from app.routers import upload, schema, calculate
app.include_router(upload.router, prefix="/api")
app.include_router(schema.router, prefix="/api")
app.include_router(calculate.router, prefix="/api")

@app.get("/health")
def health_check():
    return {"status": "ok"}
```

### 2.2 `backend/app/routers/upload.py` ✅ Complete
```python
@router.post("/upload", response_model=UploadResponse)
async def upload_rater(file: UploadFile):
    """Upload, parse, persist, pre-load model in background."""

@router.get("/raters")
def list_raters():
    """List all uploaded raters."""

@router.delete("/raters/{rater_id}")
def delete_rater(rater_id: str):
    """Delete a rater and all related data."""
```

### 2.3 `backend/app/routers/calculate.py` ✅ Complete
```python
@router.post("/calculate", response_model=CalculationResult)
def calculate(req: CalculationRequest):
    """Calculate premiums given input values."""

@router.post("/calculate/defaults", response_model=CalculationResult)
def calculate_defaults(req: CalculationRequest):
    """Return default outputs using workbook defaults (no overrides)."""
```

### 2.4 `backend/app/routers/schema.py` ✅ Complete
```python
@router.get("/schema/{rater_id}", response_model=RaterSchema)
def get_schema(rater_id: str):
    """Load and return the parsed schema for a rater."""
```

---

## Phase 3 — Frontend (React 19 + TypeScript + Tailwind CSS 4) ✅ Complete

### 3.1 Project Setup
Built with Vite 8, React 19, TypeScript ~5.9, Tailwind CSS 4.
No axios — uses native `fetch` with automatic retry logic.

### 3.2 `frontend/src/types.ts` ✅ Complete
TypeScript interfaces that mirror the backend Pydantic models:
```typescript
interface RaterField {
    name: string;
    label: string;
    field_type: "text" | "number" | "select" | "date" | "boolean";
    default_value: unknown;
    options: FieldOption[];
    validation?: ValidationRule | null;
    sheet: string;
    cell_ref: string;
    is_output: boolean;
    formula?: string | null;
    group: string;
    order: number;
    impacts_output: boolean;
}
interface RaterSchema {
    rater_name: string;
    file_name: string;
    version: string;
    sheets: SheetInfo[];
    input_fields: RaterField[];
    output_fields: RaterField[];
    lookup_tables: LookupTable[];
    formula_mappings: FormulaMapping[];
    llm_analysis?: LLMAnalysisResult | null;
}
interface CalculationResult {
    rater_id: string;
    outputs: Record<string, unknown>;
    warnings: string[];
    refer: boolean;
}
interface RaterMeta {
    rater_id: string;
    rater_name?: string;
    original_filename?: string;
    uploaded_at?: string;
}
```

### 3.3 `frontend/src/api.ts` ✅ Complete
```typescript
const BASE = "/api";  // proxied via Vite config

// Native fetch with automatic retry (3 retries, exponential backoff)
async function fetchWithRetry(input: RequestInfo, init?: RequestInit): Promise<Response>

export async function uploadRater(file: File): Promise<UploadResponse>
export async function listRaters(): Promise<RaterMeta[]>
export async function fetchSchema(raterId: string): Promise<RaterSchema>
export async function calculate(req: CalculationRequest): Promise<CalculationResult>
export async function calculateDefaults(raterId: string): Promise<CalculationResult>
```

### 3.4 `frontend/src/components/FileUpload.tsx` ✅ Complete
- Drag-and-drop zone using native HTML5 drag events
- Accepts only .xlsx files
- Shows upload progress
- On success: passes the returned `rater_id` to parent

### 3.5 `frontend/src/components/DynamicForm.tsx` ✅ Complete
The heart of the UI. Takes a `RaterSchema` and `raterId`, renders a complete form.
- Initializes form values from `schema.input_fields[].default_value`
- Groups fields by `group` property into collapsible sections
- Filters by `impacts_output` to show only relevant fields
- Calls calculation on form changes
- Renders `PremiumResults` alongside the form

### 3.6 `frontend/src/components/FormField.tsx` ✅ Complete
Renders one field based on `field_type`:
- `text` → `<input type="text">`
- `number` → `<input type="number" step="any" min={} max={}>`
- `select` → `<select>` with `<option>` from `field.options`
- `boolean` → Yes/No select
- `date` → `<input type="date">`

### 3.7 `frontend/src/components/PremiumResults.tsx` ✅ Complete
Displays calculation outputs with formatted values, warnings, and referral flags.

### 3.8 `frontend/src/components/RaterSelector.tsx` ✅ Complete
Dropdown to pick from previously uploaded raters.

### 3.9 `frontend/src/App.tsx` ✅ Complete — Updated 2026-03-03
Multi-rater tabbed dashboard. Multiple raters can be open simultaneously as tabs;
state (inputs, results, drag-drop layout) for each rater is preserved across tab switches.

```
┌──────────────────────────────────────────────────────────────────┐
│  Header: "Cogitate Rater Engine"  [CR logo]                      │
│  Tab strip: │ Dashboard │ PAR × │ MPL × │ Homeowners × │ ...     │
├──────────────────────────────────────────────────────────────────┤
│  (Dashboard tab active):                                         │
│    FileUpload zone                                               │
│    Open Raters quick-link cards (one per open tab)               │
│                                                                  │
│  (Rater tab active):                                             │
│    DynamicForm + PremiumResults for that rater                   │
│    (all other DynamicForms hidden via display:none, not unmounted)│
├──────────────────────────────────────────────────────────────────┤
│  Footer: version info                                            │
└──────────────────────────────────────────────────────────────────┘
```

**State model:**
```typescript
interface LoadedRater { raterId: string; raterName: string; schema: RaterSchema; }
const [loadedRaters, setLoadedRaters] = useState<LoadedRater[]>([]);
const [activeTab, setActiveTab] = useState<'home' | string>('home');
```

**Mount-and-hide**: All `DynamicForm` instances are rendered simultaneously inside
`<div style={{ display: activeTab === r.raterId ? 'block' : 'none' }}>` wrappers.
This preserves each rater's React state (values, result, groupOverrides, debounce timers,
AbortController) without any changes to `DynamicForm.tsx`.

**Duplicate guard**: If `onUploaded` receives a `rater_id` that already exists in
`loadedRaters`, the tab is focused without creating a duplicate.

**Tab close**: Removing a tab falls back to the nearest sibling tab, or Dashboard if none remain.

---

## Phase 4 — LLM Integration ✅ Complete

Instead of a full LangChain/LangGraph agent, the LLM integration uses a
simpler and more effective **parse-time-only** approach:

### 4.1 `backend/app/services/llm_analyzer.py` ✅ Complete
Layer 1 — single structured LLM call at upload time. Supports Google Gemini and OpenAI.
- Receives sanitized schema data (never raw Excel)
- Returns field classifications, dependency graph, boundary conditions
- Results validated by guardrails before merging (confidence ≥ 0.8 threshold)

### 4.2 `backend/app/services/llm_chain.py` ✅ Complete
Layer 2 — 3-step upload-time LLM chain (controlled by `CHAIN_ENABLED`):

```python
class LLMChain:
    def run(self, schema: RaterSchema, wb_path: Path) -> ChainResult:
        """
        Step 1: SmartOutputIdentifier
          → Classify each detected output as: final | intermediate | display
          → Terminal formula nodes (not referenced by other outputs) = final
        Step 2: DependencyGraphBuilder
          → Map each input field → output fields it drives via formula chains
        Step 3: FormulaTranslator
          → Convert unsupported formulas (OFFSET+MATCH, deep VLOOKUP) to Python
          → Validate translation against workbook default outputs
          → Discard translations with error > FORMULA_TRANSLATION_MIN_CONFIDENCE
        """
```

Results are persisted as `calculation_metadata.json` next to `schema.json`.

### 4.3 `backend/app/services/formula_runtime.py` ✅ Complete
AST-based safe executor for LLM-translated Python expressions.
- Whitelist: arithmetic, comparisons, math functions, list indexing only
- Forbidden: `eval`, `exec`, `__import__`, globals, locals
- Provides lookup table dicts as namespace
- Used as fallback when `formulas` library cannot resolve a cell

```python
class FormulaRuntime:
    def execute(self, expression: str, inputs: dict, lookups: dict) -> Any:
        """Safely evaluate a Python expression with AST parsing."""
```

### 4.4 `backend/app/services/guardrails.py` ✅ Complete
Input and output validation:
- `InputGuardrail`: Strips file paths, limits token count, sanitizes schema data
- `OutputGuardrail`: Validates LLM field names against actual schema, enforces confidence thresholds

See `docs/LANGCHAIN_INTEGRATION.md` for the full design rationale.

---

## Phase 5 — Testing & Validation

### Root-level test files
- `test_api.py` — API integration tests (uploads Homeowners rater, tests calculate)
- `test_all_raters.py` — Batch test across all 4 sample raters
- `bench_calc.py` — Calculation performance benchmarking

---

## Phase 6 — Dependencies & Running

### Python Dependencies (install via pip)
```
fastapi>=0.104.0
uvicorn>=0.24.0
python-multipart>=0.0.6
openpyxl>=3.1.2
pydantic>=2.5.0
formulas>=1.2.0
numpy
# Optional LLM support:
langchain-core>=0.3
langchain-google-genai    # for Google Gemini
# OR
langchain-openai>=0.2     # for OpenAI
```

Note: No `requirements.txt` file exists — dependencies are installed directly into the `.venv`.

### Frontend Dependencies (from `package.json`)
```json
{
  "dependencies": {
    "@tailwindcss/vite": "^4.2.0",
    "react": "^19.2.0",
    "react-dom": "^19.2.0",
    "tailwindcss": "^4.2.0"
  },
  "devDependencies": {
    "@vitejs/plugin-react": "^5.1.1",
    "typescript": "~5.9.3",
    "vite": "^8.0.0-beta.13"
  }
}
```

Note: No axios — the API client uses native `fetch` with retry logic.

### Running the Project
```bash
# Backend
cd backend
pip install fastapi uvicorn python-multipart openpyxl formulas pydantic numpy
uvicorn app.main:app --reload --port 8000

# Frontend
cd frontend  
npm install
npm run dev  # starts on http://localhost:5173
```

### Environment Variables (backend/.env)
```
LLM_PROVIDER=google                     # or "openai"
LLM_API_KEY=your-api-key-here
LLM_MODEL_GOOGLE=gemini-2.0-flash
LLM_MODEL_OPENAI=gpt-4o-mini
LLM_ENABLED=true                        # set false to skip both LLM layers
CHAIN_ENABLED=true                      # set false to skip 3-step chain (keeps llm_analyzer)
FORMULA_TRANSLATION_MIN_CONFIDENCE=0.7  # discard chain Step 3 translations below this
VALIDATION_TOLERANCE=0.01               # max relative error for formula validation (1%)
HEAVY_SHEET_FORMULA_THRESHOLD=500       # freeze sheets with > N formula cells
CALCULATION_TIMEOUT=30                  # seconds before calculation request is aborted
```

---

## Implementation Order (All Complete)

1. ✅ `backend/app/models/schemas.py`
2. ✅ `backend/app/services/excel_parser.py`
3. ✅ `backend/app/config.py`
4. ✅ `backend/app/services/rater_store.py`
5. ✅ `backend/app/services/schema_generator.py`
6. ✅ `backend/app/services/calculation_engine.py`
7. ✅ `backend/app/services/llm_analyzer.py`
8. ✅ `backend/app/services/llm_chain.py`
9. ✅ `backend/app/services/formula_runtime.py`
10. ✅ `backend/app/services/guardrails.py`
11. ✅ `backend/app/main.py`
12. ✅ `backend/app/routers/upload.py`
13. ✅ `backend/app/routers/schema.py`
14. ✅ `backend/app/routers/calculate.py`
15. ✅ `frontend/src/types.ts`
16. ✅ `frontend/src/api.ts`
17. ✅ `frontend/src/components/FormField.tsx`
18. ✅ `frontend/src/components/DynamicForm.tsx`
19. ✅ `frontend/src/components/FileUpload.tsx`
20. ✅ `frontend/src/components/PremiumResults.tsx`
21. ✅ `frontend/src/components/RaterSelector.tsx`
22. ✅ `frontend/src/App.tsx` — **updated 2026-03-03** (multi-rater tabbed dashboard)
23. ✅ `test_api.py`
24. ✅ `test_all_raters.py`
25. ✅ `bench_calc.py`

---

## Critical Notes for Future Sessions

1. **Python environment**: `.venv` at project root, Python 3.14. Activate with: `C:/Users/Siddhesh/Cogitate-project-v2/.venv/Scripts/python.exe`

2. **The `formulas` library is key**: It compiles the entire Excel workbook into an in-memory model. Usage: `formulas.ExcelModel().loads(path).finish()` then `.calculate(inputs=...)`. Cell keys follow the format `'[filename]SHEETNAME'!CELL`.

3. **LLM is optional**: Set `LLM_ENABLED=false` in `.env` to skip LLM analysis. The system falls back to heuristics with zero degradation.

4. **Two-layer LLM integration**: `llm_analyzer.py` (Layer 1, single structured call) and `llm_chain.py` (Layer 2, 3-step chain). Both run in a background thread after upload. Both are optional — set `LLM_ENABLED=false` to skip both, or `CHAIN_ENABLED=false` to keep Layer 1 only. The original plan for a LangGraph agent was dropped in favour of these simpler targeted calls.

5. **Frontend uses native fetch**: No axios. The `api.ts` client has built-in retry logic with exponential backoff for transient network errors.

6. **The Excess rater is hardest to parse**: 27 sheets, no Xinput_ convention, complex cross-sheet formulas. The label-value scanner handles it.

7. **Some named ranges reference deleted sheets**: MPL Rater's named ranges point to `[1]Input` which doesn't exist. The parser handles this gracefully.

8. **PAR Model has a solver** (xSolve sheet): Xinput_12_CalcBy and Xinput_13_PremTarget support a goal-seek feature. This is advanced and deferred.

9. **Sample rater files in `docs/sample rater inputs/`** are reference-only. They are NOT used by the application at runtime. Actual raters are uploaded via the API and stored in `backend/data/raters/<uuid>/`.

10. **No `requirements.txt`**: Dependencies are installed directly into the venv. Consider creating one for reproducibility.

11. **Multi-rater tabs**: `App.tsx` now uses a `LoadedRater[]` array and a tab strip. All `DynamicForm` instances are mounted simultaneously and hidden/shown with `display:none`. No backend changes were required. Each rater's form state (values, calculation result, drag-drop layout) persists across tab switches.

---

## Recent Bug Fixes (Feb 27, 2026)

All of these are **resolved and merged** into the current codebase:

| # | File | Fix | Description |
|---|------|-----|-------------|
| 1 | `excel_parser.py` | De-duplicate input/output field names | When an input (col B) and formula output (col C) share the same label, the output is now suffixed `_calculated`. Prevents key collisions that caused raw user inputs to appear in output rows. |
| 2 | `excel_parser.py` | Non-null numeric defaults | Numeric input fields now default to `0` instead of `null`. Prevents empty-cell formula errors on first load. |
| 3 | `calculation_engine.py` | Python VLOOKUP fallback | `_resolve_vlookups_python()` rewritten to read lookup ranges directly from openpyxl, handle same-sheet cell references (e.g. `VLOOKUP(C27,...)`), and parse `IF()`-wrapped formulas to select the correct branch. |
| 4 | `PremiumResults.tsx` | Zero-premium warning banner | Added warning when all final premiums are $0, plus an info notice when many outputs cannot be computed due to unresolved formula dependencies. |
| 5 | `excel_parser.py` | Empty input cell detection | `_extract_empty_input_cells()` now scans output formulas for same-sheet bare cell references (e.g. `C27` in `VLOOKUP(C27,...)`) and registers them as input fields — previously these risk-factor cells were invisible to the parser. |

**Test results after fixes**: Excess Follow Form now returns $3,000,000 with sample inputs (was $0 before); 6 of 7 VLOOKUP-dependent outputs resolve correctly.
