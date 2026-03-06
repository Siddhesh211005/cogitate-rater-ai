# Cogitate Rater Engine

> A configuration-driven system that accepts **any Excel-based insurance rater workbook**,
> automatically parses its structure, and generates a dynamic web form for premium calculation.

---

## Quick Start

### Prerequisites
- Python 3.11+ (tested with 3.14)
- Node.js 18+
- Git

### Backend
```bash
cd backend
python -m venv .venv
.venv\Scripts\activate        # Windows
# source .venv/bin/activate   # Mac/Linux

pip install fastapi uvicorn python-multipart openpyxl formulas pydantic numpy
pip install langchain-core langchain-google-genai  # optional, for LLM analysis
uvicorn app.main:app --reload --port 8000
```
API available at `http://localhost:8000` — Swagger docs at `http://localhost:8000/docs`

### Frontend
```bash
cd frontend
npm install
npm run dev
```
UI available at `http://localhost:5173`

---

## What This Does

1. **Upload** any Excel rater file (.xlsx)
2. **Auto-detect** input fields, output fields, lookup tables, and formulas
3. **Generate** a dynamic web form with appropriate field types (text, number, dropdown, etc.)
4. **Calculate** premiums in real-time as user changes inputs — using the actual Excel formulas
5. **Display** premium breakdown, warnings, and referral flags

### Supported Rater Patterns
- Raters with `Xinput_`/`Xoutput_` named ranges (e.g., Homeowners, PAR Model)
- Raters with label/value cell pairs (e.g., MPL Rater, Excess Follow Form)
- Multi-sheet raters with lookup tables, cross-sheet references, VLOOKUPs
- State-specific rate tables and conditional logic

---

## Project Structure

```
├── docs/                              # Full documentation (READ THESE FIRST)
│   ├── RATER_ANALYSIS.md              # Detailed analysis of all 4 sample rater files
│   ├── ARCHITECTURE.md                # System architecture, data flow, component design
│   ├── IMPLEMENTATION_PLAN.md         # Phase-by-phase build plan with specs
│   ├── SCHEMA_SPEC.md                 # JSON schema contract between backend & frontend
│   ├── LANGCHAIN_INTEGRATION.md       # LLM integration design document
│   └── sample rater inputs/           # 4 sample Excel rater files (reference only)
│
├── backend/                           # Python FastAPI backend
│   ├── .env                           # Environment variables (LLM keys, etc.)
│   ├── app/
│   │   ├── main.py                    # FastAPI app + CORS + router registration
│   │   ├── config.py                  # Configuration (paths, limits, LLM settings)
│   │   ├── models/schemas.py          # Pydantic data models (incl. LLM result types)
│   │   ├── services/
│   │   │   ├── excel_parser.py        # Two-phase Excel parsing pipeline
│   │   │   ├── calculation_engine.py  # Premium calculation (formulas library)
│   │   │   ├── schema_generator.py    # Enriched schema generation + LLM merge
│   │   │   ├── rater_store.py         # File-based rater storage
│   │   │   ├── llm_analyzer.py        # One-time LLM schema analysis at upload
│   │   │   ├── llm_chain.py           # 3-step upload-time LLM chain (output classification, dependency graph, formula translation)
│   │   │   ├── formula_runtime.py     # AST-safe Python expression executor for LLM-translated formulas
│   │   │   └── guardrails.py          # Input/output validation for LLM calls
│   │   └── routers/                   # API endpoints (upload, calculate, schema)
├── data/raters/                   # Uploaded rater storage (created at runtime)
│   │       │   ├── schema.json            # Parsed RaterSchema
│   │       │   ├── metadata.json          # Upload timestamp and rater name
│   │       │   └── calculation_metadata.json  # LLM chain output: final outputs, translations (optional)
│   └── tests/
│
├── frontend/                          # React 19 + TypeScript + Tailwind CSS 4
│   └── src/
│       ├── types.ts                   # TypeScript interfaces matching backend models
│       ├── api.ts                     # Backend API client (native fetch + retry)
│       ├── components/
│       │   ├── FileUpload.tsx         # Drag-and-drop file upload
│       │   ├── DynamicForm.tsx        # Schema-driven form generator
│       │   ├── FormField.tsx          # Individual field renderer
│       │   ├── PremiumResults.tsx     # Premium output display
│       │   └── RaterSelector.tsx      # Rater picker dropdown
│       └── App.tsx                    # Main layout
│
├── test_api.py                        # API integration tests
├── test_all_raters.py                 # Batch test all sample raters
└── bench_calc.py                      # Calculation benchmarking
```

---

## Architecture

```
Excel File → Parser → JSON Schema → Dynamic Form → User Inputs → Calculation Engine → Premiums
```

**Key design principle**: The UI is entirely **configuration-driven**. No field is hardcoded.
The frontend renders forms dynamically from the JSON schema produced by the parser.
This means any new rater file automatically gets a fully functional UI.

### Calculation Accuracy
Premium calculations use the **original Excel formulas** — not hand-translated Python code.
The engine writes user inputs back into the workbook, evaluates all formulas using the
`formulas` library, and reads the output cells. This ensures the calculated premiums
match the Excel to within rounding tolerance (±$0.01).

---

## API Endpoints

| Method | Path | Description |
|--------|------|-------------|
| POST | `/api/upload` | Upload an Excel rater file; returns schema immediately, LLM enrichment + model preload run in background |
| GET | `/api/raters` | List all uploaded raters |
| DELETE | `/api/raters/{rater_id}` | Delete an uploaded rater and all related data |
| GET | `/api/schema/{rater_id}` | Get the parsed schema for a specific rater |
| POST | `/api/calculate` | Calculate premiums given input values; response includes `output_fields_meta` for display ordering |
| POST | `/api/calculate/defaults` | Calculate with workbook defaults (no overrides) |
| GET | `/health` | Health check endpoint |

See Swagger docs at `/docs` for full request/response schemas.

---

## Documentation Guide

If you're continuing development (or are an AI agent picking up this project):

1. **Start with** [RATER_ANALYSIS.md](docs/RATER_ANALYSIS.md) — detailed analysis of all 4 sample Excel files, their structures, named ranges, formulas, and calculation flows
2. **Then read** [ARCHITECTURE.md](docs/ARCHITECTURE.md) — system design, data flow, technology choices, component architecture
3. **For implementation** [IMPLEMENTATION_PLAN.md](docs/IMPLEMENTATION_PLAN.md) — exact file paths, function signatures, code specs, and build order
4. **For the API contract** [SCHEMA_SPEC.md](docs/SCHEMA_SPEC.md) — JSON schema examples for each rater type

---

## Sample Rater Files

| File | Domain | Complexity |
|------|--------|-----------|
| Homeowners Rater.xlsx | Property Insurance | Medium — single sheet, Xinput_ named ranges |
| MPL Rater v2 updated.xlsx | Professional Liability | Medium — multi-sheet, VLOOKUP chains |
| PAR Model.xlsx | Life Insurance | High — 13 sheets, actuarial tables |
| Rater - Excess Follow Form.xlsx | Excess D&O | High — 27 sheets, state-specific logic |

---

## Technology Stack

| Component | Technology |
|-----------|-----------|
| Backend | Python 3.11+, FastAPI, openpyxl, formulas, numpy |
| Frontend | React 19, TypeScript ~5.9, Tailwind CSS 4, Vite 8 |
| Data Models | Pydantic v2 |
| LLM Analysis (optional) | LangChain Core, Google Gemini / OpenAI (parse-time only) |

---

## Guardrails

- **Strict retrieval-only**: All rates, factors, and logic come from the uploaded Excel file only
- **No external data**: The system never uses internet lookups or hardcoded rates
- **Missing data handling**: If required data isn't in the Excel, the system returns "Insufficient data" warnings
- **Formula accuracy**: Outputs are validated against Excel's own calculated values

### LLM Analysis (Upload-Time Only)

Two complementary LLM layers run **once at upload** — no LLM calls happen during premium calculation:

| Layer | File | What it does |
|-------|------|-------------|
| Schema Analyzer | `llm_analyzer.py` | Classifies input fields as rating-relevant vs informational; suggests field groupings |
| 3-Step Chain | `llm_chain.py` | Step 1: classifies outputs as final/intermediate/display; Step 2: builds input→output dependency graph; Step 3: translates unsupported Excel formulas (OFFSET+MATCH) to validated Python expressions |

The 3-step chain results are saved to `calculation_metadata.json` alongside `schema.json`.
At runtime, LLM-translated Python formulas are executed by `formula_runtime.py` via a safe AST-based evaluator — no `eval()` or `exec()`.

Environment variables (`.env` in `backend/`):

```env
LLM_PROVIDER=google           # or "openai"
LLM_API_KEY=your-api-key
LLM_MODEL_GOOGLE=gemini-2.0-flash
LLM_ENABLED=true              # set false to skip both LLM layers
CHAIN_ENABLED=true            # set false to skip the 3-step chain only
FORMULA_TRANSLATION_MIN_CONFIDENCE=0.7   # discard translations below this score
VALIDATION_TOLERANCE=0.01     # max relative error for formula validation (1%)
HEAVY_SHEET_FORMULA_THRESHOLD=500        # freeze sheets with more formula cells than this
```

---

## License

Private / Internal Use
