# Architecture Document

> **Purpose**: Complete architecture reference for the Dynamic Insurance Rater UI project.  
> Read `RATER_ANALYSIS.md` first for context on the Excel files this system processes.

---

## 1. System Overview

```
┌─────────────────────────────────────────────────────────────────────┐
│                        USER BROWSER                                 │
│  ┌──────────────┐  ┌──────────────┐  ┌────────────────────────┐    │
│  │ File Upload   │  │ Dynamic Form │  │ Premium Results Panel  │    │
│  │ Component     │  │ (generated   │  │ (live-updating)        │    │
│  │               │  │  from schema)│  │                        │    │
│  └──────┬───────┘  └──────┬───────┘  └────────────┬───────────┘    │
│         │                 │                        │                │
└─────────┼─────────────────┼────────────────────────┼────────────────┘
          │                 │                        │
          ▼                 ▼                        ▲
┌─────────────────────────────────────────────────────────────────────┐
│                     FastAPI BACKEND                                  │
│                                                                     │
│  POST /api/upload          POST /api/calculate     GET /api/schema   │
│       │                         │                       │           │
│       ▼                         ▼                       ▼           │
│  ┌──────────┐  ┌──────────────────────┐  ┌───────────────────┐     │
│  │  Excel   │  │  Calculation Engine  │  │  Schema Registry  │     │
│  │  Parser  │  │  (formulas library)  │  │  (in-memory/disk) │     │
│  │  Service │  │                      │  │                   │     │
│  └────┬─────┘  └──────────┬───────────┘  └─────────┬─────────┘     │
│       │                   │                        │               │
│       ▼                   ▼                        ▼               │
│  ┌──────────────────────────────────────────────────────────┐      │
│  │              Rater Store (workbook + schema cache)       │      │
│  │              stored in: data/raters/<rater_id>/          │      │
│  └──────────────────────────────────────────────────────────┘      │
│                                                                     │
│  Optional (parse-time only):                                        │
│  ┌──────────────────────────────────────────────────────────┐      │
│  │  LLM Schema Analyzer (llm_analyzer.py + guardrails.py)  │      │
│  │  One-time at upload: field classification & dependency   │      │
│  │  tracing via Google Gemini or OpenAI                     │      │
│  └──────────────────────────────────────────────────────────┘      │
└─────────────────────────────────────────────────────────────────────┘
```

---

## 2. Technology Stack

| Layer | Technology | Rationale |
|-------|-----------|-----------|
| **Frontend** | React 19 + TypeScript | Component-driven, excellent for dynamic form generation |
| **Styling** | Tailwind CSS 4 | Rapid UI, utility-first, no custom CSS needed |
| **State** | React hooks (useState/useCallback) | Simple enough for form state; no Redux needed |
| **Backend** | Python 3.11+ FastAPI | Async, auto-docs (Swagger), Pydantic native |
| **Excel Parsing** | openpyxl | Read formulas + computed values, named ranges, data validations |
| **Calculation Engine** | formulas library | Compile Excel model, set inputs, recalculate, read outputs |
| **Data Models** | Pydantic v2 | JSON schema generation, validation, serialization |
| **LLM Analysis** | LangChain Core + Google Gemini / OpenAI | One-time at upload: field classification, dependency tracing |
| **API Docs** | Auto-generated OpenAPI/Swagger | Comes free with FastAPI |

---

## 3. Directory Structure

```
Cogitate-project-v2/
├── README.md                          # Project overview, setup, usage
├── test_api.py                        # API integration tests
├── test_all_raters.py                 # Batch test all sample raters
├── bench_calc.py                      # Calculation benchmarking
├── docs/
│   ├── RATER_ANALYSIS.md              # Detailed analysis of all 4 sample raters
│   ├── ARCHITECTURE.md                # This file
│   ├── IMPLEMENTATION_PLAN.md         # Phase-by-phase implementation plan
│   ├── SCHEMA_SPEC.md                 # JSON schema specification
│   ├── LANGCHAIN_INTEGRATION.md       # LLM integration design document
│   └── sample rater inputs/           # 4 sample Excel files (reference only)
│       ├── Homeowners Rater.xlsx
│       ├── MPL Rater for Old Republic v2 updated.xlsx
│       ├── PAR Model.xlsx
│       └── Rater - Excess Follow Form v2024.1.xlsx
│
├── backend/
│   ├── .env                           # Environment variables (LLM_API_KEY, etc.)
│   ├── app/
│   │   ├── __init__.py
│   │   ├── main.py                    # FastAPI app entry point
│   │   ├── config.py                  # Configuration (paths, limits, LLM settings)
│   │   ├── models/
│   │   │   ├── __init__.py
│   │   │   └── schemas.py             # Pydantic models (incl. LLMAnalysisResult)
│   │   ├── services/
│   │   │   ├── __init__.py
│   │   │   ├── excel_parser.py        # ExcelRaterParser (2-phase inspect/extract)
│   │   │   ├── calculation_engine.py  # Premium calculation via formulas library
│   │   │   ├── schema_generator.py    # Schema enrichment + LLM result merging
│   │   │   ├── rater_store.py         # File-based rater storage (save/load/list)
│   │   │   ├── llm_analyzer.py        # One-time LLM schema analysis (Gemini/OpenAI)
│   │   │   ├── llm_chain.py           # 3-step upload-time LLM chain (output classification → dependency graph → formula translation)
│   │   │   ├── formula_runtime.py     # AST-safe Python executor for LLM-translated formulas
│   │   │   └── guardrails.py          # Input/output validation for LLM calls
│   │   └── routers/
│   │       ├── __init__.py
│   │       ├── upload.py              # POST /api/upload, GET/DELETE /api/raters
│   │       ├── calculate.py           # POST /api/calculate, /api/calculate/defaults
│   │       └── schema.py              # GET /api/schema/{rater_id}
│   ├── tests/
│   └── data/
│       └── raters/                    # Uploaded rater storage (created at runtime)
│           └── <rater_id>/
│               ├── <original>.xlsx            # Uploaded workbook
│               ├── schema.json                # Parsed RaterSchema
│               ├── metadata.json              # Name, upload timestamp
│               └── calculation_metadata.json  # LLM chain output (optional)
│
├── frontend/
│   ├── package.json
│   ├── tsconfig.json
│   ├── vite.config.ts                 # Vite build config (with API proxy)
│   ├── index.html
│   ├── public/
│   └── src/
│       ├── main.tsx                   # React entry point
│       ├── App.tsx                    # Main app layout
│       ├── types.ts                   # TypeScript interfaces matching backend schemas
│       ├── api.ts                     # Native fetch wrapper with retry logic
│       └── components/
│           ├── FileUpload.tsx         # Drag-and-drop Excel upload
│           ├── DynamicForm.tsx        # Renders form fields from schema JSON
│           ├── FormField.tsx          # Individual field renderer (text/number/select/date/boolean)
│           ├── PremiumResults.tsx     # Displays calculated premiums
│           └── RaterSelector.tsx      # Select from previously uploaded raters
│
└── .gitignore
```

---

## 4. Data Flow

### 4.1 Upload Flow
```
User uploads Excel → POST /api/upload (multipart/form-data)
  → Validate extension + size
  → Save file to data/raters/<uuid>/<original_filename>.xlsx
  → ExcelRaterParser.inspect() — survey sheets, named ranges
  → ExcelRaterParser.extract() — pull fields, tables, formulas (fast, heuristic-only)
  → SchemaGenerator.generate(use_llm=False) — produce RaterSchema JSON
  → Save schema to data/raters/<uuid>/schema.json
  → Return { rater_id, rater_name, schema }  ← FAST response here

  [Background thread — non-blocking]
  → SchemaGenerator.run_llm_enrichment(schema)
      → LLMSchemaAnalyzer.analyze()           # field classification
      → LLMChain.run() (if CHAIN_ENABLED)     # 3-step chain
          → Step 1: classify outputs (final/intermediate/display)
          → Step 2: build input→output dependency graph
          → Step 3: translate unsupported formulas to Python
      → Save enriched schema.json + calculation_metadata.json
  → CalculationEngine.load_model()            # precompile Excel model
```

### 4.2 Form Rendering Flow
```
Frontend receives RaterSchema JSON
  → Groups input_fields by "group" property
  → For each field:
      - field_type="text" → <input type="text">
      - field_type="number" → <input type="number" min={} max={}>
      - field_type="select" → <select> with options from field.options[]
      - field_type="boolean" → <input type="checkbox"> or toggle
      - field_type="date" → <input type="date">
  → Pre-fills with default_value from schema
  → Shows output_fields in a read-only premium results panel
```

### 4.3 Calculation Flow
```
User changes any input → collect all input values into dict
  → POST /api/calculate { rater_id, inputs: { field_name: value, ... } }
  → Backend loads original.xlsx (cached in memory)
  → CalculationEngine:
      1. Clone the workbook (don't modify original)
      2. For each input field in schema: write value to cell_ref
      3. Trigger recalculation (using formulas library or openpyxl)
      4. Read output cells → collect premium values
      5. Check referral flags
  → Return { outputs: { Premium_Total: 12345, ... }, warnings, refer }
  → Frontend updates PremiumResults panel
```

### 4.4 Calculation Engine — Detailed Strategy

The Excel raters use complex formula chains (VLOOKUP, OFFSET, MATCH, IF/nested IF, etc.).
The engine uses a **5-stage pipeline** — each stage is a fallback for the one before it.

#### Stage 1 — Workbook Sanitisation (pre-load, one-time per rater)
Before the `formulas` library touches the workbook, `_sanitize_workbook()` runs three passes:

- **Pass 0 — Heavy sheet freezing**: Sheets with more formula cells than `HEAVY_SHEET_FORMULA_THRESHOLD` (default 500) have every formula replaced with its last-saved scalar value. Prevents unbounded dependency-graph expansion on actuarial cashflow sheets.
- **Pass 0.5 — OFFSET → INDEX rewrite**: `OFFSET(ref, rows, cols)` is rewritten to an equivalent `INDEX()` expression in-memory, because the `formulas` library does not implement `OFFSET`.
- **Pass 1+2 — Unicode sanitation & formula validation**: Unicode operators (`×` → `*`, `÷` → `/`, curly quotes, etc.) are normalised. Formulas the `formulas` parser cannot handle have their `=` stripped so they become plain text instead of crashing.

#### Stage 2 — Primary: `formulas` library
The sanitised workbook is compiled to an `ExcelModel` (cached in memory per rater). User inputs are mapped to cell keys (`'[filename]SHEETNAME'!CELL`) and `.calculate()` is called. The solution dict is read for all output cells.

#### Stage 3 — Python VLOOKUP Fallback (`_resolve_vlookups_python()`)
When the `formulas` library returns `#N/A` or `0` for a cell whose formula contains a VLOOKUP/HLOOKUP, the engine reads the lookup range directly via `openpyxl`, resolves same-sheet cell references, parses any wrapping `IF()` to select the correct branch, and performs the match in pure Python.

#### Stage 4 — LLM-Translated Formula Fallback (`formula_runtime.py`)
If `calculation_metadata.json` exists and contains a validated Python translation for the failing cell (produced by the 3-step LLM chain at upload time), `FormulaRuntime` executes it via an AST-based evaluator — no `eval()` or `exec()`. Only translations that reproduced the workbook's default output within `VALIDATION_TOLERANCE` (1%) are used.

#### Stage 5 — Cached Value Fallback
Last resort: the engine uses the last-computed Excel values loaded from `data_only=True` at model-preload time. These are exact for default inputs; stale for changed inputs (a warning is returned to the UI).

**Accuracy contract**: The engine never silently returns a wrong number. Each fallback is logged. If all stages fail, the output is `null` and a warning is included in the response.

---

## 5. API Endpoints

### `POST /api/upload`
Upload an Excel rater file and parse it.

**Request**: `multipart/form-data` with file field  
**Response** (returned immediately after fast heuristic parsing — LLM enrichment and model preload run in a background thread):
```json
{
  "rater_id": "uuid-string",
  "rater_name": "Homeowners Rater",
  "schema": { ... RaterSchema object ... }
}
```

### `GET /api/raters`
List all uploaded raters.

**Response**:
```json
[
  { "rater_id": "uuid1", "rater_name": "Homeowners Rater", "uploaded_at": "..." },
  { "rater_id": "uuid2", "rater_name": "MPL Rater", "uploaded_at": "..." }
]
```

### `DELETE /api/raters/{rater_id}`
Delete a rater and all its stored data.

**Response**: `{ "deleted": true }`

### `GET /api/schema/{rater_id}`
Get the parsed schema for a rater.

**Response**: Full `RaterSchema` JSON object.

### `POST /api/calculate`
Calculate premiums for given inputs.

**Request**:
```json
{
  "rater_id": "uuid-string",
  "inputs": {
    "Year_Built": 2005,
    "Building_limit": 750000,
    "Coverage_type": "Basic house/basic contents",
    "Territory": 5
  }
}
```

**Response**:
```json
{
  "rater_id": "uuid-string",
  "outputs": {
    "Premium_WindHail": 1234.56,
    "Premium_Wildfire": 789.01,
    "Premium_AllOther": 2345.67,
    "Premium_Total": 5678.90
  },
  "output_fields_meta": [
    { "name": "Premium_Total", "label": "Total Premium", "group": "Premiums", "order": 0, "field_type": "number" }
  ],
  "warnings": [],
  "refer": false
}
```
`output_fields_meta` carries display metadata (label, group, order) for each output field, used by `PremiumResults.tsx` to render sorted, grouped premium rows without re-fetching the schema.

### `POST /api/calculate/defaults`
Return the default calculation outputs (using workbook defaults, no user overrides).
Same response format as `/api/calculate`.

### `GET /health`
Health check. Returns `{ "status": "ok" }`.

---

## 6. Component Architecture (Frontend)

### 6.1 Layout Overview

```
┌──────────────────────────────────────────────────────────────────┐
│  Header: "Cogitate Rater Engine"  [CR logo]                      │
│  Tab strip: │ Dashboard │ PAR × │ MPL × │ Homeowners × │ ...     │
├──────────────────────────────────────────────────────────────────┤
│  (Dashboard tab active):                                         │
│    FileUpload zone                                               │
│    Open Raters quick-links (if any tabs are open)                │
│                                                                  │
│  (Rater tab active):                                             │
│    DynamicForm + PremiumResults for that rater                   │
├──────────────────────────────────────────────────────────────────┤
│  Footer: version info                                            │
└──────────────────────────────────────────────────────────────────┘
```

### 6.2 Component Tree

```
App.tsx                             // Manages LoadedRater[] + activeTab state
├── Header (tab strip)              // Dashboard tab + one tab per loaded rater
├── [Dashboard tab]                 // Always mounted, shown when activeTab === 'home'
│   ├── FileUpload                  // Drag-drop zone for new Excel upload
│   └── Open Raters quick-links    // Cards linking to each open rater tab
├── [Rater tab: PAR]                // display:block when activeTab === PAR rater_id
│   └── DynamicForm (PAR)
│       ├── FormField (field 1)
│       ├── FormField (field 2 - select)
│       └── PremiumResults          // Read-only output panel
│           ├── OutputField (Premium: $X)
│           └── ReferralBadge       // shown if refer=true
├── [Rater tab: MPL]                // display:none (hidden, state preserved)
│   └── DynamicForm (MPL)          // Mounted but invisible — keeps full state
└── [Rater tab: Homeowners]         // display:none (hidden, state preserved)
    └── DynamicForm (Homeowners)
```

**Key**: All `DynamicForm` instances are mounted simultaneously. Inactive tabs are
hidden with `display: none` (not unmounted), so each rater's input values, last
calculation result, and drag-drop field layout are preserved across tab switches.

### 6.3 App.tsx State Model

```typescript
interface LoadedRater {            // One entry per open rater tab
  raterId: string;
  raterName: string;              // Used as the tab label
  schema: RaterSchema;
}

// Array preserves upload order (= tab order)
const [loadedRaters, setLoadedRaters] = useState<LoadedRater[]>([]);
// 'home' = Dashboard; any other string = open rater's raterId
const [activeTab, setActiveTab] = useState<'home' | string>('home');
```

### 6.4 Dynamic Form Generation Algorithm
```typescript
// In DynamicForm.tsx — unchanged; renders all input fields from schema
function DynamicForm({ raterId, schema }) {
  // 1. Filter to impacting input fields
  const fields = schema.input_fields.filter(f => f.impacts_output);
  
  // 2. Group fields by their "group" property
  const groups = groupBy(fields, f => f.group);
  
  // 3. For each group, render draggable FormField components
  return groups.map(([groupName, fields]) => (
    <section>
      <h3>{groupName}</h3>
      {fields.sort(byOrder).map(field => (
        <FormField 
          key={field.name}
          field={field}
          value={values[field.name]}
          onChange={handleChange}
        />
      ))}
    </section>
  ));

  // PremiumResults panel shown alongside the form inputs
}
```

---

## 7. Guardrails & Constraints

### Strict Retrieval-Only Policy
- The system uses **ONLY** data from the uploaded Excel file
- No external rate databases, no internet lookups, no hardcoded rates
- If an Excel file is missing expected data: return `"Insufficient data"` warning
- All lookup tables, rates, and factors come from the Excel itself

### Validation Rules
- Input validation enforced from Excel data validations + schema constraints
- `min_value`/`max_value` from boundary condition cells (when present)
- `required` flag for all named-range inputs (default: true)
- `options` list enforced for SELECT fields (populated from data validations or pick lists)

### Calculation Accuracy
- Premium calculations must match Excel to within ±$0.01 (rounding tolerance)
- Test suite compares Python-calculated outputs against Excel's `data_only=True` values
- If a formula can't be evaluated, return a warning rather than a wrong number

---

## 8. LLM Integration (Upload-Time Only)

Two complementary LLM layers run **once at upload time** in a background thread.
No LLM calls happen at runtime — premium calculation is fully deterministic.

### 8.1 Layer 1 — LLM Schema Analyzer (`llm_analyzer.py`)

Improves the heuristic extraction with semantic understanding:

```
ExcelRaterParser.extract()            → raw RaterSchema
LLMSchemaAnalyzer.analyze(schema)     → field classifications + dependency graph
SchemaGenerator._merge_llm_results()  → overlay LLM data where confidence ≥ 0.8
RaterStore.save_schema()              → persist enriched schema
```

**What it does:**
1. Classifies input fields as rating-inputs vs informational (e.g. address, agent name)
2. Traces formula dependency chains for premium calculation
3. Suggests boundary conditions from lookup table data
4. Assigns semantic field groupings

### 8.2 Layer 2 — 3-Step LLM Chain (`llm_chain.py`)

Optional chain (controlled by `CHAIN_ENABLED`) that runs after Layer 1:

```
Step 1 — Output Identifier
  → Classify all detected outputs as: final | intermediate | display
  → Terminal nodes in the formula DAG (not referenced by other outputs) = final
  → Results saved to CalculationMetadata.final_output_names etc.

Step 2 — Dependency Graph Builder
  → Maps each input field to the output fields it drives
  → Stored in CalculationMetadata.dependency_graph

Step 3 — Formula Translator
  → Converts unsupported Excel formulas (OFFSET+MATCH, deep VLOOKUPs)
    into equivalent Python expressions
  → Validated against known workbook defaults (must match within VALIDATION_TOLERANCE)
  → Stored in CalculationMetadata.formula_translations

All results → saved to data/raters/<uuid>/calculation_metadata.json
```

**Runtime use of chain results (`formula_runtime.py`):**
When the `formulas` library fails to evaluate a cell, `CalculationEngine` falls back to
the LLM-translated Python expression. Execution uses `formula_runtime.py` — an AST-based
safe evaluator (no `eval()` / `exec()`) with a whitelisted set of math operations.

### 8.3 Common Guardrails (both layers)
- Input: Only the parsed schema JSON is sent to the LLM (never raw Excel or file paths)
- Output: LLM results are validated against actual field names and formula references
- Confidence threshold: Layer 1 only overrides heuristics when confidence ≥ 0.8; Layer 2 formula translations discarded below `FORMULA_TRANSLATION_MIN_CONFIDENCE`
- Graceful fallback: If LLM is unavailable or the chain fails, system uses heuristics only

See `docs/LANGCHAIN_INTEGRATION.md` for the full design document.

---

## 9. Implementation Status

All components are **fully implemented and functional**:

| File | Status | Description |
|------|--------|-------------|
| `backend/app/models/schemas.py` | ✅ Complete | All Pydantic models incl. LLMAnalysisResult |
| `backend/app/services/excel_parser.py` | ✅ Complete | ExcelRaterParser with 2-phase inspect/extract |
| `backend/app/services/calculation_engine.py` | ✅ Complete | formulas-based calculation with model caching |
| `backend/app/services/schema_generator.py` | ✅ Complete | Heuristic + LLM enrichment pipeline |
| `backend/app/services/rater_store.py` | ✅ Complete | File-based storage (save/load/list/delete) |
| `backend/app/services/llm_analyzer.py` | ✅ Complete | One-time LLM schema analysis (Gemini/OpenAI) |
| `backend/app/services/llm_chain.py` | ✅ Complete | 3-step upload-time chain: output classification, dependency graph, formula translation |
| `backend/app/services/formula_runtime.py` | ✅ Complete | AST-safe Python executor for LLM-translated formulas |
| `backend/app/services/guardrails.py` | ✅ Complete | Input/output validation for LLM calls |
| `backend/app/config.py` | ✅ Complete | All config incl. LLM settings, .env loading |
| `backend/app/main.py` | ✅ Complete | FastAPI app with CORS + 3 routers |
| `backend/app/routers/upload.py` | ✅ Complete | Upload, list, delete raters |
| `backend/app/routers/calculate.py` | ✅ Complete | Calculate + calculate defaults |
| `backend/app/routers/schema.py` | ✅ Complete | Get schema by rater_id |
| `frontend/src/types.ts` | ✅ Complete | TypeScript interfaces matching backend |
| `frontend/src/api.ts` | ✅ Complete | Native fetch with retry + error handling |
| `frontend/src/App.tsx` | ✅ Complete | **Multi-rater tabbed dashboard** — `LoadedRater[]` + tab strip + mount-and-hide `DynamicForm` instances |
| `frontend/src/components/FileUpload.tsx` | ✅ Complete | Drag-and-drop Excel upload |
| `frontend/src/components/DynamicForm.tsx` | ✅ Complete | Schema-driven form + calculation |
| `frontend/src/components/FormField.tsx` | ✅ Complete | Field renderer (all types) |
| `frontend/src/components/PremiumResults.tsx` | ✅ Complete | Premium output display |
| `frontend/src/components/RaterSelector.tsx` | ✅ Complete | Rater picker dropdown (retained; superseded by tab navigation) |

**Key Pydantic models added since initial implementation:**

| Model | Description |
|-------|-------------|
| `OutputClassification` | LLM chain Step 1: final/intermediate/display tag for each output |
| `FormulaTranslation` | LLM chain Step 3: Python expression + validation status for one formula |
| `DependencyInfo` | LLM chain Step 2: direct + transitive input dependencies for one output |
| `ChainResult` | Bundled output of all 3 chain steps |
| `CalculationMetadata` | Persisted chain results (saved as `calculation_metadata.json`) |
| `OutputFieldMeta` | Display metadata (label, group, order) returned with every `CalculationResult` |

---

## 10. Key Design Decisions

1. **UUID-based rater storage**: Each uploaded rater gets a UUID. The original Excel + parsed schema are stored together under `backend/data/raters/<uuid>/`.

2. **Schema-driven UI**: The frontend never hardcodes any fields. Everything comes from the JSON schema. This makes the UI truly dynamic — any rater file automatically gets a form.

3. **formulas library for calculation**: Rather than translating Excel formulas to Python (error-prone), the engine compiles the entire workbook into a model and evaluates formulas deterministically. This preserves 100% accuracy.

4. **Field grouping**: The parser assigns fields to logical groups using label heuristics + optional LLM analysis. The frontend renders sections per group.

5. **Debounced calculation**: The frontend debounces input changes before sending calculation requests. This prevents overwhelming the backend while still feeling "live".

6. **No database needed**: Rater data is stored as files on disk (JSON schema + xlsx workbook). A database can be added later for multi-user scenarios.

7. **LLM is optional**: The LLM analysis at upload time is entirely optional. If `LLM_ENABLED=false` or no API key is set, the system falls back to pure heuristic extraction with zero degradation in functionality.
