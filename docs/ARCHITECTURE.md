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
│  │  Parser  │  │  (openpyxl-based)    │  │  (in-memory/disk) │     │
│  │  Service │  │                      │  │                   │     │
│  └────┬─────┘  └──────────┬───────────┘  └─────────┬─────────┘     │
│       │                   │                        │               │
│       ▼                   ▼                        ▼               │
│  ┌──────────────────────────────────────────────────────────┐      │
│  │              Rater Store (workbook + schema cache)       │      │
│  │              stored in: data/raters/<rater_id>/          │      │
│  └──────────────────────────────────────────────────────────┘      │
│                                                                     │
│  Optional:                                                          │
│  ┌──────────────────────────────────────────────────────────┐      │
│  │  LangChain/LangGraph Orchestration Agent                 │      │
│  │  (for AI-assisted parsing of unknown rater formats)      │      │
│  └──────────────────────────────────────────────────────────┘      │
└─────────────────────────────────────────────────────────────────────┘
```

---

## 2. Technology Stack

| Layer | Technology | Rationale |
|-------|-----------|-----------|
| **Frontend** | React 18 + TypeScript | Component-driven, excellent for dynamic form generation |
| **Styling** | Tailwind CSS | Rapid UI, utility-first, no custom CSS needed |
| **State** | React hooks (useState/useEffect) | Simple enough for form state; no Redux needed |
| **Backend** | Python 3.11+ FastAPI | Async, auto-docs (Swagger), Pydantic native |
| **Excel Parsing** | openpyxl | Read formulas + computed values, named ranges, data validations |
| **Calculation Engine** | openpyxl (write-back) + formulas lib | Set inputs → recalculate → read outputs |
| **Data Models** | Pydantic v2 | JSON schema generation, validation, serialization |
| **AI Orchestration** | LangChain + LangGraph (optional) | For AI-assisted analysis of unknown rater formats |
| **API Docs** | Auto-generated OpenAPI/Swagger | Comes free with FastAPI |

---

## 3. Directory Structure

```
Cogitate-project-v2/
├── README.md                          # Project overview, setup, usage
├── docs/
│   ├── RATER_ANALYSIS.md              # Detailed analysis of all 4 sample raters
│   ├── ARCHITECTURE.md                # This file
│   ├── IMPLEMENTATION_PLAN.md         # Phase-by-phase implementation plan
│   ├── SCHEMA_SPEC.md                 # JSON schema specification
│   └── sample rater inputs/           # 4 sample Excel files
│       ├── Homeowners Rater.xlsx
│       ├── MPL Rater for Old Republic v2 updated.xlsx
│       ├── PAR Model.xlsx
│       └── Rater - Excess Follow Form v2024.1.xlsx
│
├── backend/
│   ├── requirements.txt               # Python dependencies
│   ├── app/
│   │   ├── __init__.py
│   │   ├── main.py                    # FastAPI app entry point
│   │   ├── config.py                  # Configuration (paths, settings)
│   │   ├── models/
│   │   │   ├── __init__.py
│   │   │   └── schemas.py             # Pydantic models (RaterSchema, RaterField, etc.) ✅ DONE
│   │   ├── services/
│   │   │   ├── __init__.py
│   │   │   ├── excel_parser.py        # ExcelRaterParser class ✅ DONE (needs refinement)
│   │   │   ├── calculation_engine.py  # Premium calculation via openpyxl write-back
│   │   │   ├── schema_generator.py    # Converts parsed data → canonical JSON schema
│   │   │   └── rater_store.py         # Manages uploaded raters (save/load/list)
│   │   ├── routers/
│   │   │   ├── __init__.py
│   │   │   ├── upload.py              # POST /api/upload
│   │   │   ├── calculate.py           # POST /api/calculate
│   │   │   └── schema.py             # GET /api/schema/{rater_id}
│   │   └── langchain_agent/           # Optional AI orchestration
│   │       ├── __init__.py
│   │       ├── agent.py               # LangGraph agent definition
│   │       └── tools.py               # Custom tools (inspect_excel, extract_fields, etc.)
│   ├── tests/
│   │   ├── test_parser.py
│   │   ├── test_calculation.py
│   │   └── test_api.py
│   └── data/
│       └── raters/                    # Uploaded rater storage (created at runtime)
│
├── frontend/
│   ├── package.json
│   ├── tsconfig.json
│   ├── vite.config.ts                 # Vite build config
│   ├── index.html
│   ├── public/
│   └── src/
│       ├── main.tsx                   # React entry point
│       ├── App.tsx                    # Main app layout
│       ├── types/
│       │   └── rater.ts              # TypeScript interfaces matching backend schemas
│       ├── hooks/
│       │   ├── useRaterSchema.ts      # Fetch and cache rater schema
│       │   └── useCalculation.ts      # Submit inputs, get premium results
│       ├── components/
│       │   ├── FileUpload.tsx         # Drag-and-drop Excel upload
│       │   ├── DynamicForm.tsx        # Renders form fields from schema JSON
│       │   ├── FormField.tsx          # Individual field renderer (text/number/select/date)
│       │   ├── PremiumResults.tsx     # Displays calculated premiums
│       │   ├── FieldGroup.tsx         # Groups related fields with collapsible sections
│       │   └── RaterSelector.tsx      # Select from previously uploaded raters
│       └── api/
│           └── client.ts             # Axios/fetch wrapper for backend API
│
└── .gitignore
```

---

## 4. Data Flow

### 4.1 Upload Flow
```
User uploads Excel → POST /api/upload (multipart/form-data)
  → Save file to data/raters/<uuid>/original.xlsx
  → ExcelRaterParser.inspect() — survey sheets, named ranges
  → ExcelRaterParser.extract() — pull fields, tables, formulas
  → SchemaGenerator.generate() — produce RaterSchema JSON
  → Save schema to data/raters/<uuid>/schema.json
  → Return { rater_id, rater_name, schema }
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

The Excel raters use complex formula chains (VLOOKUP, OFFSET, MATCH, IF/nested IF, etc.). Two approaches for calculation:

#### Approach A: openpyxl Write-Back + External Engine (Recommended)
1. Load workbook with `data_only=False` (keeps formulas)
2. Write user inputs to the correct cells
3. Save to a temp file
4. Use **xlcalc** or **formulas** Python library to evaluate all formulas
5. Read the output cells

**Pros**: Preserves 100% of Excel logic. No manual formula translation.  
**Cons**: Requires a formula evaluation library (xlcalc, formulas, or pycel).

#### Approach B: Python Translation (Fallback)
1. Parse formulas from the workbook
2. Translate VLOOKUP/IF/etc. into Python functions
3. Extract lookup tables as Python dicts
4. Run calculation in pure Python

**Pros**: Fast, no Excel dependency at runtime.  
**Cons**: Manual work per rater; fragile if formulas change.

#### Approach C: Hybrid (Best for Production)
1. Try Approach A first (preserves accuracy)
2. If formula evaluation fails for certain functions, fall back to Approach B for those specific cells
3. Cache the translated calculation functions

**We will implement Approach A as the primary strategy, with Approach C elements for robustness.**

---

## 5. API Endpoints

### `POST /api/upload`
Upload an Excel rater file and parse it.

**Request**: `multipart/form-data` with file field  
**Response**:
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
  "warnings": [],
  "refer": false
}
```

---

## 6. Component Architecture (Frontend)

```
App.tsx
├── RaterSelector          // Dropdown to pick uploaded rater (or upload new)
├── FileUpload             // Drag-drop zone for new Excel upload
├── DynamicForm            // Main form container
│   ├── FieldGroup ("Property Details")
│   │   ├── FormField (Year Built - number)
│   │   ├── FormField (Building Limit - number)
│   │   └── FormField (Coverage Type - select)
│   ├── FieldGroup ("Wildfire")
│   │   ├── FormField (Zone Hazard - select)
│   │   └── FormField (Site Hazard - select)
│   ├── FieldGroup ("Credits & Surcharges")
│   │   ├── FormField (Burglar Alarm - select yes/no)
│   │   └── FormField (Lien Free - select yes/no)
│   └── ... (more groups)
└── PremiumResults         // Read-only output panel
    ├── OutputField (Premium WindHail: $1,234.56)
    ├── OutputField (Premium Wildfire: $789.01)
    ├── OutputField (Premium Total: $5,678.90)  // highlighted
    └── ReferralBadge (if refer=true: "⚠ Referral Required")
```

### Dynamic Form Generation Algorithm
```typescript
function renderForm(schema: RaterSchema) {
  // 1. Group fields by their "group" property
  const groups = groupBy(schema.input_fields, f => f.group);
  
  // 2. Sort groups (Property Details first, Premium last)
  const sortedGroups = sortGroups(groups);
  
  // 3. For each group, render a collapsible FieldGroup
  return sortedGroups.map(([groupName, fields]) => (
    <FieldGroup title={groupName}>
      {fields.sort(byOrder).map(field => (
        <FormField 
          key={field.name}
          field={field}
          value={values[field.name]}
          onChange={handleChange}
        />
      ))}
    </FieldGroup>
  ));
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

## 8. LangChain/LangGraph Integration (Optional Enhancement)

For raters that don't follow known patterns, an AI agent can assist with parsing:

```
LangGraph Agent (ExcelAnalyzer)
│
├── Tool: inspect_workbook(path) → sheet names, named ranges, dimensions
├── Tool: read_cells(sheet, range) → cell values and formulas
├── Tool: identify_inputs() → AI-detected input fields
├── Tool: identify_outputs() → AI-detected output fields  
├── Tool: extract_lookup_table(sheet, range) → structured table data
└── Tool: generate_schema() → RaterSchema JSON

Agent Flow:
  1. DataInspector node → surveys workbook (calls inspect_workbook)
  2. Planner node → decides which sheets to focus on
  3. Extractor node → extracts fields and tables
  4. Validator node → cross-checks extracted schema against workbook
  5. Output → RaterSchema
```

### Guardrail Prompt
```
You must answer using ONLY the provided Excel data. Do NOT use outside knowledge
or the internet. If any required information is missing from the Excel context,
say "Insufficient data to provide a reliable answer."
```

This ensures the agent never hallucinates rates or formulas.

---

## 9. Files Already Implemented

| File | Status | Description |
|------|--------|-------------|
| `backend/app/models/schemas.py` | ✅ Complete | All Pydantic models (RaterSchema, RaterField, etc.) |
| `backend/app/services/excel_parser.py` | ✅ Complete (needs testing) | ExcelRaterParser with 2-phase inspect/extract |
| `backend/app/__init__.py` | ✅ Created | Empty init |
| `backend/app/services/__init__.py` | ✅ Created | Empty init |
| `backend/app/models/__init__.py` | ✅ Created | Empty init |
| `backend/app/routers/__init__.py` | ✅ Created | Empty init |

---

## 10. Key Design Decisions

1. **UUID-based rater storage**: Each uploaded rater gets a UUID. The original Excel + parsed schema are stored together. This allows multiple versions.

2. **Schema-driven UI**: The frontend never hardcodes any fields. Everything comes from the JSON schema. This makes the UI truly dynamic — any rater file automatically gets a form.

3. **openpyxl for calculation**: Rather than translating Excel formulas to Python (error-prone), we write inputs back to the actual Excel file and use a formula evaluator. This preserves 100% accuracy.

4. **Field grouping**: The parser assigns fields to logical groups using label heuristics. The frontend renders collapsible sections per group.

5. **Debounced calculation**: The frontend debounces input changes (300ms) before sending calculation requests. This prevents overwhelming the backend while still feeling "live".

6. **No database needed**: For MVP, rater data is stored as files on disk (JSON + xlsx). A database can be added later for multi-user scenarios.
