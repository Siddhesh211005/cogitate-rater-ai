# Implementation Plan

> **Purpose**: Step-by-step implementation guide with exact file paths, function signatures,  
> and code specifications. An AI agent or developer can follow this to build the entire project.  
> Read `RATER_ANALYSIS.md` and `ARCHITECTURE.md` first.

---

## Current State (as of session start)

### Completed Files
| File | Lines | Status |
|------|-------|--------|
| `backend/app/models/schemas.py` | ~125 | ✅ Complete — all Pydantic models |
| `backend/app/services/excel_parser.py` | ~514 | ✅ Complete — 2-phase parser |
| `backend/app/__init__.py` | empty | ✅ Created |
| `backend/app/services/__init__.py` | empty | ✅ Created |
| `backend/app/models/__init__.py` | empty | ✅ Created |
| `backend/app/routers/__init__.py` | empty | ✅ Created |

### Directory Structure Created
```
backend/app/, backend/app/services/, backend/app/models/, backend/app/routers/
backend/tests/
frontend/src/components/, frontend/src/hooks/, frontend/src/types/, frontend/public/
```

---

## Phase 1 — Backend Core Services (Python)

### 1.1 `backend/app/config.py`
```python
# Configuration constants
DATA_DIR = Path("backend/data/raters")  # where uploaded raters are stored
UPLOAD_MAX_SIZE = 50 * 1024 * 1024  # 50MB
ALLOWED_EXTENSIONS = {".xlsx", ".xls"}
CALCULATION_TIMEOUT = 30  # seconds
```

### 1.2 `backend/app/services/rater_store.py`
Manages storage of uploaded rater files and parsed schemas.

**Functions to implement**:
```python
class RaterStore:
    def __init__(self, base_dir: Path):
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

### 1.3 `backend/app/services/calculation_engine.py`
The most critical service — executes premium calculations.

**Strategy**: Use openpyxl to write input values back to the workbook, then use the `formulas` library (or `xlcalc`) to evaluate all formulas and read output values.

**Functions to implement**:
```python
class CalculationEngine:
    def __init__(self):
        self._workbook_cache: dict[str, Workbook] = {}
    
    def calculate(self, workbook_path: Path, schema: RaterSchema, 
                  inputs: dict[str, Any]) -> CalculationResult:
        """
        Main calculation method:
        1. Load workbook (or use cached copy)
        2. Clone it (don't modify cached version)
        3. Write each input value to the correct cell
        4. Evaluate formulas (using formulas lib or xlcalc)
        5. Read output cells
        6. Return CalculationResult
        """
    
    def _write_inputs(self, wb: Workbook, schema: RaterSchema, 
                      inputs: dict[str, Any]) -> None:
        """Write user-provided input values to the correct cells in the workbook"""
    
    def _evaluate_formulas(self, wb: Workbook) -> Workbook:
        """
        Evaluate all formulas in the workbook.
        Options:
          - formulas library: pip install formulas
          - xlcalc: pip install xlcalc  
          - openpyxl save + reload with data_only=True (requires LibreOffice)
        """
    
    def _read_outputs(self, wb: Workbook, schema: RaterSchema) -> dict[str, Any]:
        """Read computed output values from the evaluated workbook"""
    
    def _check_referral(self, outputs: dict[str, Any], schema: RaterSchema) -> bool:
        """Check if any referral flags are triggered"""
```

**Important considerations for the formula evaluator**:
- The `formulas` library (`pip install formulas`) can evaluate Excel formulas in Python
- Usage: `import formulas; xl_model = formulas.ExcelModel().loads(path).finish(); sol = xl_model.calculate()`
- It supports VLOOKUP, IF, SUM, AVERAGE, ROUND, OFFSET, MATCH, INDEX, and most common functions
- For the write-back approach: modify the model's inputs, then recalculate
- Alternative: use `xlcalc` which has similar capabilities

### 1.4 `backend/app/services/schema_generator.py`
Thin wrapper that takes raw parser output and enriches it for the UI.

**Functions to implement**:
```python
class SchemaGenerator:
    def generate(self, parser: ExcelRaterParser) -> RaterSchema:
        """
        1. Run parser.inspect() + parser.extract() to get raw RaterSchema
        2. Enrich with UI hints (field grouping, ordering, validation messages)
        3. Resolve dropdown options from lookup tables
        4. Add boundary conditions as validation rules
        5. Return enriched RaterSchema
        """
    
    def _enrich_options(self, schema: RaterSchema) -> None:
        """For SELECT fields without options, scan lookup tables for possible values"""
    
    def _apply_boundary_conditions(self, schema: RaterSchema) -> None:
        """If the rater has boundary condition rows (like PAR Model), apply min/max to validation"""
```

---

## Phase 2 — API Layer (FastAPI)

### 2.1 `backend/app/main.py`
```python
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

app = FastAPI(title="Dynamic Insurance Rater API", version="1.0.0")

# CORS for frontend dev server
app.add_middleware(CORSMiddleware, 
    allow_origins=["http://localhost:5173"],  # Vite dev server
    allow_methods=["*"], allow_headers=["*"])

# Include routers
from app.routers import upload, calculate, schema
app.include_router(upload.router, prefix="/api")
app.include_router(calculate.router, prefix="/api")
app.include_router(schema.router, prefix="/api")
```

### 2.2 `backend/app/routers/upload.py`
```python
@router.post("/upload", response_model=UploadResponse)
async def upload_rater(file: UploadFile):
    """
    1. Validate file extension (.xlsx)
    2. Generate UUID rater_id
    3. Save file via RaterStore
    4. Parse with ExcelRaterParser
    5. Generate schema with SchemaGenerator
    6. Save schema via RaterStore
    7. Return rater_id + schema
    """
```

### 2.3 `backend/app/routers/calculate.py`
```python
@router.post("/calculate", response_model=CalculationResult)
async def calculate_premium(request: CalculationRequest):
    """
    1. Load schema from RaterStore
    2. Validate inputs against schema
    3. Run CalculationEngine.calculate()
    4. Return CalculationResult
    """
```

### 2.4 `backend/app/routers/schema.py`
```python
@router.get("/schema/{rater_id}", response_model=RaterSchema)
async def get_schema(rater_id: str):
    """Load and return the parsed schema for a rater"""

@router.get("/raters")
async def list_raters():
    """List all uploaded raters"""
```

---

## Phase 3 — Frontend (React + TypeScript)

### 3.1 Project Setup
```bash
cd frontend
npm create vite@latest . -- --template react-ts
npm install axios tailwindcss @headlessui/react
npx tailwindcss init
```

### 3.2 `frontend/src/types/rater.ts`
TypeScript interfaces that mirror the backend Pydantic models:
```typescript
interface FieldOption { label: string; value: any; }
interface ValidationRule { min_value?: number; max_value?: number; required: boolean; }
interface RaterField {
    name: string;
    label: string;
    field_type: "text" | "number" | "select" | "date" | "boolean";
    default_value: any;
    options: FieldOption[];
    validation?: ValidationRule;
    group: string;
    order: number;
    is_output: boolean;
    formula?: string;
}
interface RaterSchema {
    rater_name: string;
    file_name: string;
    input_fields: RaterField[];
    output_fields: RaterField[];
    // ... etc
}
interface CalculationResult {
    outputs: Record<string, any>;
    warnings: string[];
    refer: boolean;
}
```

### 3.3 `frontend/src/api/client.ts`
```typescript
const API_BASE = "http://localhost:8000/api";

export async function uploadRater(file: File): Promise<{ rater_id: string; schema: RaterSchema }> { ... }
export async function calculatePremium(raterId: string, inputs: Record<string, any>): Promise<CalculationResult> { ... }
export async function getSchema(raterId: string): Promise<RaterSchema> { ... }
export async function listRaters(): Promise<Array<{ rater_id: string; rater_name: string }>> { ... }
```

### 3.4 `frontend/src/components/FileUpload.tsx`
- Drag-and-drop zone using native HTML5 drag events
- Accepts only .xlsx files
- Shows upload progress
- On success: passes the returned `rater_id` and `schema` to parent

### 3.5 `frontend/src/components/DynamicForm.tsx`
The heart of the UI. Takes a `RaterSchema` and renders a complete form.
```typescript
function DynamicForm({ schema, onCalculate }: Props) {
    // 1. Initialize form values from schema.input_fields[].default_value
    const [values, setValues] = useState(initFromSchema(schema));
    
    // 2. Group fields by "group" property
    const groups = useMemo(() => groupFields(schema.input_fields), [schema]);
    
    // 3. Debounce calculation requests
    useEffect(() => {
        const timer = setTimeout(() => onCalculate(values), 300);
        return () => clearTimeout(timer);
    }, [values]);
    
    // 4. Render field groups
    return (
        <div>
            {groups.map(([groupName, fields]) => (
                <FieldGroup key={groupName} title={groupName}>
                    {fields.map(field => (
                        <FormField key={field.name} field={field} value={values[field.name]}
                            onChange={(v) => setValues({...values, [field.name]: v})} />
                    ))}
                </FieldGroup>
            ))}
        </div>
    );
}
```

### 3.6 `frontend/src/components/FormField.tsx`
Renders one field based on `field_type`:
- `text` → `<input type="text">`
- `number` → `<input type="number" step="any" min={} max={}>`
- `select` → `<select>` with `<option>` from `field.options`
- `boolean` → Toggle switch or Yes/No select
- `date` → `<input type="date">`

All fields show:
- Label (from `field.label`)
- Current value
- Validation error (if min/max violated)

### 3.7 `frontend/src/components/PremiumResults.tsx`
Displays calculation outputs:
- Each output field shows label + formatted dollar value
- `Premium_Total` is highlighted/enlarged
- If `refer=true`, show a warning badge: "⚠ Manual Referral Required"
- Loading spinner while calculation is in progress

### 3.8 `frontend/src/App.tsx`
Top-level layout:
```
┌─────────────────────────────────────────┐
│  Header: "Dynamic Insurance Rater"      │
│  [RaterSelector dropdown] [Upload btn]  │
├─────────────────┬───────────────────────┤  
│                 │                       │
│  DynamicForm    │   PremiumResults      │
│  (left 60%)     │   (right 40%)         │
│                 │                       │
│                 │                       │
└─────────────────┴───────────────────────┘
```

---

## Phase 4 — LangChain Agent (Optional)

### 4.1 `backend/app/langchain_agent/tools.py`
Custom LangChain tools:
```python
@tool
def inspect_workbook(file_path: str) -> str:
    """Lists all sheets, named ranges, and dimensions of an Excel workbook."""

@tool  
def read_cell_range(file_path: str, sheet: str, cell_range: str) -> str:
    """Reads values from a specific cell range in the workbook."""

@tool
def identify_input_fields(file_path: str) -> str:
    """Uses ExcelRaterParser to identify input fields and returns them as JSON."""

@tool
def generate_rater_schema(file_path: str) -> str:
    """Runs the full parsing pipeline and returns the RaterSchema JSON."""
```

### 4.2 `backend/app/langchain_agent/agent.py`
LangGraph agent with nodes:
1. **DataInspector** — calls `inspect_workbook`
2. **Planner** — decides parsing strategy based on inspection
3. **Extractor** — calls parsing tools
4. **Validator** — verifies completeness of schema

System prompt includes guardrail:
```
You must answer using ONLY the provided Excel data. Do NOT use outside knowledge.
If information is missing, say "Insufficient data to provide a reliable answer."
```

---

## Phase 5 — Testing & Validation

### 5.1 `backend/tests/test_parser.py`
Test the parser against all 4 sample raters:
```python
def test_homeowners_parser():
    """Verify Homeowners Rater parses 9 inputs, 7 outputs"""
    parser = ExcelRaterParser("docs/sample rater inputs/Homeowners Rater.xlsx")
    schema = parser.extract()
    assert len(schema.input_fields) >= 9
    assert len(schema.output_fields) >= 6
    assert any(f.name == "Year_Built" for f in schema.input_fields)
    assert any(f.name == "Premium_Total" for f in schema.output_fields)

def test_mpl_parser():
    """Verify MPL Rater parses inputs from label/value pairs"""
    parser = ExcelRaterParser("docs/sample rater inputs/MPL Rater for Old Republic v2 updated.xlsx")
    schema = parser.extract()
    assert len(schema.input_fields) > 5
    assert len(schema.lookup_tables) > 0

def test_par_parser():
    """Verify PAR Model parses 13 inputs, 7 outputs with boundary conditions"""
    ...

def test_excess_parser():
    """Verify Excess rater parses multi-sheet inputs"""
    ...
```

### 5.2 `backend/tests/test_calculation.py`
Compare Python-computed outputs against Excel's computed values:
```python
def test_homeowners_calculation_matches_excel():
    """Verify default inputs produce the same premium as the Excel file"""
    engine = CalculationEngine()
    schema = load_test_schema("Homeowners")
    default_inputs = {f.name: f.default_value for f in schema.input_fields}
    result = engine.calculate(workbook_path, schema, default_inputs)
    
    # Compare against data_only=True values from the Excel
    wb_data = openpyxl.load_workbook(path, data_only=True)
    expected_total = wb_data["Homeowners"]["J11"].value
    assert abs(result.outputs["Premium_Total"] - expected_total) < 0.02
```

### 5.3 `backend/tests/test_api.py`
Integration tests for API endpoints.

---

## Phase 6 — Deployment & Polish

### 6.1 `backend/requirements.txt`
```
fastapi>=0.104.0
uvicorn>=0.24.0
python-multipart>=0.0.6
openpyxl>=3.1.2
pandas>=2.1.0
pydantic>=2.5.0
formulas>=1.2.0
langchain>=0.1.0
langchain-openai>=0.0.5
langgraph>=0.0.20
```

### 6.2 `frontend/package.json` dependencies
```json
{
  "dependencies": {
    "react": "^18.2.0",
    "react-dom": "^18.2.0",
    "axios": "^1.6.0"
  },
  "devDependencies": {
    "typescript": "^5.3.0",
    "vite": "^5.0.0",
    "@vitejs/plugin-react": "^4.2.0",
    "tailwindcss": "^3.4.0",
    "autoprefixer": "^10.4.0",
    "postcss": "^8.4.0"
  }
}
```

### 6.3 `.gitignore`
```
__pycache__/
*.pyc
.venv/
backend/data/raters/
node_modules/
dist/
.env
```

### 6.4 Running the Project
```bash
# Backend
cd backend
pip install -r requirements.txt
uvicorn app.main:app --reload --port 8000

# Frontend
cd frontend  
npm install
npm run dev  # starts on http://localhost:5173
```

---

## Implementation Order (Recommended)

1. ✅ `backend/app/models/schemas.py` — DONE
2. ✅ `backend/app/services/excel_parser.py` — DONE  
3. `backend/app/config.py`
4. `backend/app/services/rater_store.py`
5. `backend/app/services/schema_generator.py`
6. `backend/app/services/calculation_engine.py`
7. `backend/app/main.py`
8. `backend/app/routers/upload.py`
9. `backend/app/routers/schema.py`
10. `backend/app/routers/calculate.py`
11. `backend/tests/test_parser.py` — validate parser works
12. `frontend/` — project setup (Vite + React + TS)
13. `frontend/src/types/rater.ts`
14. `frontend/src/api/client.ts`
15. `frontend/src/components/FormField.tsx`
16. `frontend/src/components/FieldGroup.tsx`
17. `frontend/src/components/DynamicForm.tsx`
18. `frontend/src/components/FileUpload.tsx`
19. `frontend/src/components/PremiumResults.tsx`
20. `frontend/src/components/RaterSelector.tsx`
21. `frontend/src/App.tsx`
22. `backend/tests/test_calculation.py`
23. `backend/app/langchain_agent/` — optional AI agent
24. `README.md` — final documentation

---

## Critical Notes for Future Sessions

1. **Python environment**: `.venv` at project root, Python 3.14. Activate with: `C:/Users/Siddhesh/Cogitate-project-v2/.venv/Scripts/python.exe`

2. **The `formulas` library is key**: It evaluates Excel formulas in Python. Without it, the calculation engine won't work. Install with `pip install formulas`.

3. **The Excess rater is hardest to parse**: 27 sheets, no Xinput_ convention, complex cross-sheet formulas. The label-value scanner handles it, but AI-assisted parsing (LangChain) would improve accuracy.

4. **Some named ranges reference deleted sheets**: MPL Rater's named ranges point to `[1]Input` which doesn't exist. The parser must handle this gracefully (already does via try/except).

5. **Homeowners Rater has rate tables in far-right columns** (AA-AP, rows 200-700+). These aren't detected as "lookup tables" by the current parser because they're in the same sheet as inputs. The calculation engine handles this fine since it evaluates the whole workbook.

6. **PAR Model has a solver** (xSolve sheet): Xinput_12_CalcBy and Xinput_13_PremTarget support a goal-seek feature. This is advanced and can be deferred.

7. **User's priority is accuracy of premium calculation over UI polish**. Focus on getting the calculation engine right first.
