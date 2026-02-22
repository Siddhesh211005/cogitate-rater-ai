# Dynamic Insurance Rater UI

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

pip install -r requirements.txt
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
│   └── sample rater inputs/           # 4 sample Excel rater files
│
├── backend/                           # Python FastAPI backend
│   ├── app/
│   │   ├── main.py                    # FastAPI app + CORS + router registration
│   │   ├── config.py                  # Configuration (paths, limits)
│   │   ├── models/schemas.py          # Pydantic data models
│   │   ├── services/
│   │   │   ├── excel_parser.py        # Two-phase Excel parsing pipeline
│   │   │   ├── calculation_engine.py  # Premium calculation (openpyxl + formulas)
│   │   │   ├── schema_generator.py    # Enriched schema generation
│   │   │   └── rater_store.py         # File-based rater storage
│   │   ├── routers/                   # API endpoints (upload, calculate, schema)
│   │   └── langchain_agent/           # Optional AI-assisted parsing
│   └── tests/                         # Parser, calculation, and API tests
│
├── frontend/                          # React + TypeScript + Tailwind
│   └── src/
│       ├── types/rater.ts             # TypeScript interfaces
│       ├── api/client.ts              # Backend API client
│       ├── components/
│       │   ├── FileUpload.tsx         # Drag-and-drop file upload
│       │   ├── DynamicForm.tsx        # Schema-driven form generator
│       │   ├── FormField.tsx          # Individual field renderer
│       │   ├── FieldGroup.tsx         # Collapsible field groups
│       │   ├── PremiumResults.tsx     # Premium output display
│       │   └── RaterSelector.tsx      # Rater picker dropdown
│       └── App.tsx                    # Main layout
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
| POST | `/api/upload` | Upload an Excel rater file, returns parsed schema |
| GET | `/api/raters` | List all uploaded raters |
| GET | `/api/schema/{rater_id}` | Get the parsed schema for a specific rater |
| POST | `/api/calculate` | Calculate premiums given input values |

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
| Backend | Python 3.11+, FastAPI, openpyxl, formulas |
| Frontend | React 18, TypeScript, Tailwind CSS, Vite |
| Data Models | Pydantic v2 |
| AI (optional) | LangChain, LangGraph |

---

## Guardrails

- **Strict retrieval-only**: All rates, factors, and logic come from the uploaded Excel file only
- **No external data**: The system never uses internet lookups or hardcoded rates
- **Missing data handling**: If required data isn't in the Excel, the system returns "Insufficient data" warnings
- **Formula accuracy**: Outputs are validated against Excel's own calculated values

---

## License

Private / Internal Use
