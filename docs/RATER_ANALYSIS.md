# Sample Rater Analysis

> **Purpose**: This document captures the complete analysis of all 4 sample Excel rater files.  
> It serves as persistent context for any future development session. If you're an AI agent  
> picking up this project, read this file first.

---

## Overview

We have **4 sample rater Excel files** in `docs/sample rater inputs/`:

| # | File | Sheets | Named Ranges | Domain |
|---|------|--------|-------------|--------|
| 1 | Homeowners Rater.xlsx | 1 | 17 (Xinput_/Xoutput_ pattern) | Property/Homeowners Insurance |
| 2 | MPL Rater for Old Republic v2 updated.xlsx | 5 | 13 (Coverage_/Premium_ pattern) | Miscellaneous Professional Liability |
| 3 | PAR Model.xlsx | 13 | 37 (Xinput_/Xoutput_ + domain names) | Life Insurance / Par Participating |
| 4 | Rater - Excess Follow Form v2024.1.xlsx | 27 | 26 (IQ_ financial data pattern) | Excess D&O / Follow Form |

---

## File 1: Homeowners Rater.xlsx

### Structure
- **Single sheet**: `Homeowners` (743 rows × 42 columns)
- All data in one monolithic sheet — inputs, rate tables, and outputs embedded together

### Named Ranges (Xinput_/Xoutput_ Convention)
This file uses the **Xinput_NN_FieldName** / **Xoutput_FieldName** naming convention, which is the cleanest pattern to parse:

#### Inputs (9 named ranges)
| Named Range | Cell | Default Value | Type |
|-------------|------|---------------|------|
| `Xinput_01_Year_Built` | E6 | 1999 | Number |
| `Xinput_02_Building_limit` | E8 | 1000000 | Number |
| `Xinput_03_Coverage_type` | E10 | "Deluxe house/deluxe contents" | Select |
| `Xinput_04_Territory` | E12 | 3 | Number |
| `Xinput_05_Base_deductible_factor` | E40 | 1000 | Number |
| `Xinput_06_Burglar_alarm` | E45 | "Yes" | Select (Yes/No) |
| `Xinput_07_Lien_free` | E52 | "Yes" | Select (Yes/No) |
| `Xinput_08_Security_protection` | E58 | "Yes" | Select (Yes/No) |
| `Xinput_09_Renovation_or_Construction_surcharge` | E75 | "None" | Select |

#### Outputs (7 named ranges)
| Named Range | Cell | Formula |
|-------------|------|---------|
| `Xoutput_Premium_WindHail` | J6 | `=V53` |
| `Xoutput_Premium_Wildfire` | J7 | `=W53` |
| `Xoutput_Premium_AllOther` | J8 | `=X53` |
| `Xoutput_Premium_Adjusted` | J9 | `=Y53` |
| `Xoutput_Premium_Adjustments` | J10 | `=Y66` |
| `Xoutput_Premium_Total` | J11 | `=Y68` |
| `Xoutput_Refer` | J12 | `=MAX(F92:F104)` (referral flag) |
| `Xoutput_V1` | J13 | "V1.0.0" (version, static) |

#### Additional Un-Named Input Fields (from label/value scan of col A/E)
The sheet has ~40+ additional input fields beyond the 9 named ranges. These are in column A (labels) and column E (values). Key ones:

- **Row 5**: Effective Date (E5 = 2021-07-01)
- **Row 7**: Renovation Year (E7 = 1999)
- **Row 10**: Coverage type (E10, dropdown)
- **Row 12**: Territory (E12 = 3), with VLOOKUP to rate tables in cols AA
- **Rows 14-17**: Coverage Adjustment, Contents adjustment (0.2), Other permanent structures (0.05), Actual cash value (No)
- **Rows 19-21**: Mold remediation (0), GreenWise upgrade (0)
- **Rows 23-26**: Fire protection (station=Yes, hydrant=Yes, central station=Yes)
- **Rows 28-37**: Wildfire section (Zone Hazard="Urban Unzoned", Site Hazard="No threat", reductions, shelter in place, combustible exterior, flame resistant vents, defensible space="Superior", suppression system="Auto retardant")
- **Rows 39-42**: Deductible section (Base=1000, Brush fire=10000, Wind/hail=0.005)
- **Rows 44-55**: Discounts (Burglar alarm, Gated community, Sprinkler, Fire resistive, Suburban, Payment history, Lien free, Portfolio discount, Customer tenure=3, Risk tenure=3)
- **Rows 57-68**: Superior protection discounts (Security=Yes, Full time caretaker=No, Signal continuity=No, Perimeter gate=No, Sprinkler alarm=No, Temp monitoring=No, Electrical backup=No, Gas detector=No, Seismic valve=No, Lightning protection=No, Water leak=None)
- **Rows 70-77**: Surcharges (Cancellation=Yes, Roof covering=Yes, Rented to others=Yes, Undervalue=Yes, Renovation surcharge="None", Vacant house=Yes, Claims in 3 years=0)
- **Row 79**: Liability coverage = 1000000
- **Rows 92-104**: Specialized limits (Homeowners/unit assessments=100000, Landscaping=100000, Business property=50000, Student living expenses=5000, Assisted living=5000) — these also have REFER flags in col F

### Calculation Flow
- Labels → VLOOKUP into rate tables embedded in far-right columns (AA-AP area, rows 200-700+)
- Rate tables are territory-based and coverage-type-based
- Multiple premium components: WindHail, Wildfire, AllOther premiums → adjustments → total
- Referral logic: if any value exceeds limits, F92:F104 flags trigger `Xoutput_Refer`

### Key Formulas Pattern
- `VLOOKUP(E12,$AA$298:$AB$374,2,FALSE)` — territory lookup
- `IF(E58=$AO$5,AB531,0)` — yes/no discount application
- `VLOOKUP(E68,$AD$541:$AE$544,2,FALSE)` — water leak detection factor

---

## File 2: MPL Rater for Old Republic v2 updated.xlsx

### Structure
| Sheet | Rows × Cols | Role |
|-------|-------------|------|
| Rater | 48×10 | **Primary input/calculation sheet** |
| Application | 279×11 | Application details (informational) |
| Pick List | 54×16 | **Lookup tables** (class rates, revenue bands, experience, states) |
| Concatanate | 315×9 | Helper concatenation for deductible/limit lookups |
| Code | 128×2 | **Class code → Category mapping** (128 profession codes) |

### Named Ranges (13)
These reference a sheet called `[1]Input` that doesn't exist in current file (likely from a linked workbook). All 13 named ranges fail to resolve:
`Coverage_A`, `Coverage_B`, `Coverage_C`, `Coverage_D`, `Coverage_Liability`, `Coverage_Medical`, `Premium_Liability`, `Premium_Property`, `Property_Owner_Name`, `Property_Owner_Street_Address`, `Property_Owner_Zip_Code`, `Property_Update_Roof`, `Year_Built`

### Rater Sheet — Input Fields (from label/value pairs)
| Row | Label | Cell | Value | Notes |
|-----|-------|------|-------|-------|
| 1 | Name of Insured | B1 | "TEST CLIENT" | Text |
| 2 | Business Address | B2 | "1 Main Street Suite 200" | Text |
| 3 | Business Address City | B3 | "Colorado Springs" | Text |
| 4 | Business Address State | B4 | "CO" | Select (50 states in Pick List!P col) |
| 5 | Business Address Zip | B5 | 80906 | Number |
| 6 | Business Phone | B6 | "303-900-2960" | Text |
| 7 | Business Web URL | B7 | "www.one80.com" | Text |
| 11 | STATE OF RISK | B11 | "CO" | Select |
| 12 | Class Description | B12 | "Animal Training Services" | Select (128 items from Code sheet) |
| 13 | Base Rate | B13 | 800 | Number (derived from class) |
| 16 | Revenue | B16 | "$3,000,001-$6,000,000" | Select (revenue bands from Pick List) |
| 17 | Longevity | B17 | "Less than 5 years in Business" | Select (3 options) |
| 18 | Experience | B18 | "No claims, last 5 Years" | Select (8 claim history options) |
| 19 | Risk management | B19 | "Demonstrated use of favorable contracts" | Select (3 options) |
| 20 | Sub-Contracted Work | B20 | "Subcontracted Work less than or equal to 25%" | Select (3 options) |
| 21 | Retroactive Date | B21 | "Retro Date Inception" | Select (2 options) |
| 26 | DEDUCTIBLE SELECTED | B26 | 5000 | Number |
| 31 | Limit | B31 | 1000000 | Number |
| 36 | Split Limit Option | B36 | "No Split" | Select (8 options: No Split, 500k/1M, etc.) |

### Individual Risk Assessment (Rater sheet H-J columns)
7 risk factors scored 1-5 with hazard levels:
| Factor | Default Score | Range |
|--------|--------------|-------|
| Profile of Jobs | Average hazard | Below/Average/Above/Significantly Above |
| Management Credentials | Below Average Hazard | Same |
| History of Disciplinary Actions | Average hazard | Same |
| Changes in Staff/Operations | Average hazard | Same |
| Industry Regulatory Environment | Average hazard | Same |
| Industry Issues | Average hazard | Same |
| Internal Controls | Average hazard | Same |

Hazard scoring via `VLOOKUP(I11,'Pick List'!J$21:K$24,2,FALSE)`:
- Below Average Hazard → 0.75
- Average hazard → 1.00
- Above Average Hazard → 1.25
- Significantly Above Average Hazard → 1.50

### Calculation Flow
```
Class Code → VLOOKUP(B12, Code!A1:B128, 2) → Class I-IV → Rate multiplier (C15)
Revenue Band → Pick List multiplier (C16)
Longevity → VLOOKUP → multiplier (C17)
Experience → multiplier (C18)
Risk Management → VLOOKUP → multiplier (C19)
Sub-Contracted Work → VLOOKUP → multiplier (C20)
Retroactive Date → VLOOKUP → multiplier (C21)
Individual Risk → min(max(J18, 0.5), 1.5) → multiplier (C22)

RATING MULTIPLE = C15 * C16 * C17 * C18 * C19 * C20 * C21 * C22

Deductible/Limit/Size Factor = VLOOKUP(concatenated key, Concatenate!F1:G315, 2)
Split Limit Factor = VLOOKUP(B36, 'Pick List'!A44:C51, 3)

FINAL MULTIPLIER = Split_Factor * Ded_Limit_Factor * Rating_Multiple
PREMIUM = FINAL_MULTIPLIER * Base_Rate(B13=800)
```

### Lookup Tables (Pick List sheet)
1. **Class/Rate Table** (rows 1-6): Class I=1, II=1.5, III=2, IV=3, IV(refer)=REFER
2. **Revenue Band Table** (rows 9-17): 9 bands from $0-$250K to $40M-$60M, multipliers 1-7, min deductibles
3. **Longevity Table** (rows 19-21): 10+ years=0.9, 5-10=1.0, <5=1.1
4. **Experience/Claims Table** (rows 9-16, cols F-G): 8 claim scenarios, multipliers 1-3
5. **Risk Management Table** (rows 24-26, cols F-G): 3 levels, 0.9/1.0/1.1
6. **Sub-Contracted Work Table** (rows 29-31, cols F-G): 3 levels, 1.0/1.2/1.3
7. **Retro Date Table** (rows 33-34, cols F-G): RDI=0.9, 1yr+=1.0
8. **Split Limit Options** (rows 44-51): 8 options with multipliers
9. **States List** (col P): 50 US states
10. **Individual Risk Hazard** (rows 21-24, cols J-K): 4 levels → 0.75/1.0/1.25/1.5

---

## File 3: PAR Model.xlsx

### Structure
| Sheet | Rows × Cols | Role |
|-------|-------------|------|
| Data | 3009×28 | Raw actuarial data |
| Introduction | 22×11 | Description |
| **Inputs & Outputs** | 31×13 | **Primary I/O sheet** |
| xSolve | 21×5 | Goal-seek / solver |
| xCall | 113×15 | Calculation intermediary |
| CashFlowPP | 106×17 | Cash flow projections |
| Xreport_Illustration | 30×11 | Report output |
| Index table | 17×5 | Premium frequency factors |
| GCV_fac | 491×107 | Guaranteed cash value factors |
| AD_rate | 490×106 | Accidental death rates |
| TB_rate | 490×106 | Term benefit rates |
| report_Prem_rate | 85×14 | Premium rate report table |
| Prem_Rate | 85×15 | Premium rate master table |

### Named Ranges (37 total — Xinput/Xoutput + domain aliases)
Many named ranges point to the same cells (aliases):

#### Inputs (13 — on Inputs & Outputs sheet unless noted)
| Named Range | Cell | Default | Type | Label |
|-------------|------|---------|------|-------|
| `Xinput_01_Age` / `Age` | D4 | 30 | Number | Issue Age |
| `Xinput_02_Sex` / `Sex` | D6 | "M" | Select (M/F) | Sex |
| `Xinput_03_Prem_freq` / `Prem_freq` | D8 | 1 | Select (1/2/4/12) | Premium Frequency |
| `Xinput_04_Currency` / `Currency` | D10 | "HKD" | Select | Currency |
| `Xinput_05_Smoking` / `Smoking` | D12 | "S" | Select (NS/S) | Smoking status |
| `Xinput_06_Prem_term` / `Prem_term` | D14 | 10 | Number | Premium Term |
| `Xinput_07_mat_age` / `mat_age` | D16 | 100 | Number | Maturity Age |
| `Xinput_08_SumAssured` / `SA` | D18 | 50000 | Number | Sum Assured |
| `Xinput_09_DB_option` / `DB_option` | D20 | 1 | Select (1/2) | Death Benefit Option |
| `Xinput_10_DB_xTPP` / `DB_xTPP` | D22 | 1.01 | Number | Death Benefit % of TPP |
| `Xinput_11_DoD_int` | D24 | 0.04 | Number | Interest rate on accumulated dividends |
| `Xinput_12_CalcBy` | xSolve!C2 | "Sum Assured" | Select | Calc mode |
| `Xinput_13_PremTarget` | xSolve!C3 | 10000 | Number | Premium target |
| `xInput_Rider_Purchase` | D26 | "Y" | Select (Y/N) | Rider Purchase |

#### Outputs (7)
| Named Range | Cell | Formula |
|-------------|------|---------|
| `Xoutput_01_Premium_Rate` | H4 | `=ROUND(OFFSET(report_Prem_rate!$B$4,Age+1,MATCH(...)),2)` |
| `Xoutput_02_modal_prem` / `modal_prem` | H6 | `=ROUND(H4*VLOOKUP(Prem_freq,'Index table'!$B$3:$C$6,2,0)*SA/1000,2)` |
| `Xoutput_03_BenTerm` / `ben_term` | H8 | `=+mat_age-Age` |
| `Xoutput_04_AnnualPrem` / `AP` | H10 | `=ROUND(modal_prem*Prem_freq,2)` |
| `Xoutput_05_SA` | xSolve!C5 | `=ROUND(SA,2)` |
| `xOutput_modal_prem_w_discount` | H12 | `=IF(D26="Y",modal_prem*(1-10%),modal_prem)` |
| `Xoutput_CashFlow30` | (multi-cell range) | Cash flow at year 30 |

#### Boundary Conditions (Inputs & Outputs sheet, cols J-M)
| Parameter | Min | Max |
|-----------|-----|-----|
| Issue Age | 18 | 80 |
| Benefit Term | 5 | max(mat_age-Age, 40) |
| Sum Assured | 50,000 | 1,000,000,000 |
| Breach check | `=IF(OR(Age<L6,Age>M6,ben_term<L8,...),"Y","N")` |

### Calculation Flow
```
Premium_Rate = OFFSET(report_Prem_rate table, Age+1, MATCH(Prem_term & Sex & Smoking, ...))
Modal_Premium = ROUND(Premium_Rate * VLOOKUP(Prem_freq, Index_table) * SA / 1000, 2)
Annual_Premium = Modal_Premium * Prem_freq
Benefit_Term = Maturity_Age - Issue_Age
Premium_After_Discount = IF(Rider="Y", Modal_Premium * 0.9, Modal_Premium)
```

### Key Lookup Tables
1. **Index table** (17×5): Maps premium frequency (1/2/4/12) to factors
2. **Prem_Rate** (85×15): Master premium rate table indexed by age, term, sex, smoking
3. **GCV_fac** (491×107): Guaranteed cash value factors — large actuarial table
4. **AD_rate** (490×106): Accidental death rate table
5. **TB_rate** (490×106): Term benefit rate table

---

## File 4: Rater - Excess Follow Form v2024.1.xlsx

### Structure (27 sheets!)
| Sheet | Rows × Cols | Role |
|-------|-------------|------|
| **XS Rating Step A Inputs** | 80×11 | Primary inputs (state, limits, risk factors) |
| **XS Rating Step B-F Inputs** | 55×6 | Modifiers (Side A, Run-off, ERP, Terrorism) |
| **XS Rating Step G Inputs** | 28×13 | Schedule rating |
| Endorsement Factors | 55×11 | Endorsement adjustments |
| **XS Final Premium Calculation** | 46×8 | Output/premium calc |
| Change Log | 11×5 | Version history |
| XS Rating Algorithm | 25×2 | Calculation documentation |
| XS Rate Tables Sections A-F | 157×16 | **Rate tables** (per state/risk) |
| XS Rate Tables Section G | 99×12 | Schedule rating tables |
| XS Rate Tables State Exceptions | 77×7 | State-specific overrides |
| XS RateTables SectionA-Georgia | 65×12 | Georgia-specific rate table |
| Primary Public D&O Inputs | 92×7 | Primary layer D&O inputs |
| Page 1-4 (various) | various | Primary rating plan pages |
| ILF Interpolation | 28×156 | Increased limit factor interpolation |
| Step 2, 2a, 3 | various | Primary rating steps |

### Named Ranges (26)
All are `IQ_` prefixed (financial data/time series) — not useful for rater parsing:
`IQ_CH, IQ_CQ, IQ_CY, IQ_DAILY, IQ_FH, IQ_FQ, IQ_FWD_CY...` etc.
**No Xinput_/Xoutput_ convention used here.**

### Step A Inputs (XS Rating Step A Inputs sheet)
| Row | Label | Cell | Default | Type |
|-----|-------|------|---------|------|
| 6 | Select State | C6 | "California" | Select (50 states) |
| 8 | Immediate Underlying Premium | C8 | 150000 | Number |
| 10 | Immediate Underlying Limit | C10 | 50000000 | Number |
| 12 | Falcon Excess Limit to be Quoted | C12 | 5000000 | Number |
| 14 | Falcon Attachment Point | C14 | (empty) | Number |
| 16 | Select Coverage | C16 | (empty) | Select |
| 26-32 | 7 Risk Factors (1-5 score) | C26-C32 | 3 each | Number (1-5) |
| 38 | Select Percentage Factor | C38 | (derived) | Number |

Risk factors:
1. Financial Condition (C26=3)
2. Nature of Operation (C27)
3. Acquisition History (C28)
4. Management Quality (C29)
5. Litigation History (C30)
6. Time in Business (C31)
7. Class of Business (C32)

Average Score = `ROUND(AVERAGE(C26:C32),0)`

### Step B-F Inputs
| Section | Label | Cell | Default |
|---------|-------|------|---------|
| B | Side A with DIC Coverage | B9 | (factor 0.8) |
| B | Independent Directors Liability | B10 | (factor 0.65) |
| C | Run-Off Policies | B14-B16 | Yes/No + % |
| D | Extended Reporting Period | B21-B23 | Yes/No + % |
| F | Terrorism Discount | B28-B29 | Yes/No + discount (0.01) |

### Step G — Schedule Rating (not detailed, has its own rate table)

### Premium Calculation Flow (XS Final Premium Calculation sheet)
```
i.   Rate Per Million = Underlying_Premium / (Underlying_Limit / 1,000,000)
ii.  Average Score of Risk Factors = Step A avg score
iii. Percentage of Underlying Insurance = Step A percentage factor (from rate table)
iv.  Schedule Rating Factor = Step G factor (if not Hawaii)

Calculated Premium = Rate_Per_Million 
                   × (Excess_Limit / 1,000,000) 
                   × Percentage_of_Underlying
                   × (1 - Terrorism_Discount)
                   × (1 + Schedule_Rating_Factor)

Minimum Premium = state-dependent minimum calculation

Final Premium = MAX(Calculated, Minimum) × Side_A_Factor

Then: Run-off Premium + Extended Reporting Premium → additions
Final = Base + Run-off + ERP
If Non-Admitted: × (1 + manual_risk_adj) × (1 + manual_pct_adj)
```

### Rate Tables
**XS Rate Tables Sections A-F** — Risk level (1-5) mapped to percentage factors:

**Countrywide Ranges Allowed:**
| 1 (Low) | 2 (Low/Med) | 3 (Med) | 4 (Med/High) | 5 (High) |
|---------|-------------|---------|--------------|----------|
| 40-55% | 55-65% | 65-75% | 75-85% | 85-150% |

**Countrywide Ranges Not Allowed (fixed values):**
| 1 | 2 | 3 | 4 | 5 |
|-----|-----|-----|-----|------|
| 0.48 | 0.60 | 0.70 | 0.80 | 0.93 |

**State exceptions**: Florida (all 0.70), Hawaii, Georgia, Indiana have specific tables.

---

## Common Patterns Across All 4 Raters

### 1. Input Detection Strategy
| Pattern | Files Using It | Detection Method |
|---------|---------------|-----------------|
| `Xinput_NN_FieldName` named ranges | Homeowners, PAR | Regex on named range names |
| Label/value cell pairs (col A → col B or E) | MPL, Excess, all | Scan rows for text label + adjacent value |
| Domain-specific named ranges (Age, Sex, SA) | PAR | Check all named ranges |
| Data validations (dropdowns) | All | `ws.data_validations` |

### 2. Output Detection Strategy
| Pattern | Files Using It | Detection Method |
|---------|---------------|-----------------|
| `Xoutput_FieldName` named ranges | Homeowners, PAR | Regex on named range names |
| Formula cells adjacent to output labels | MPL, Excess | Cells with `=` prefix near "Premium"/"Final" labels |
| Specific output sections (J column, Final Calc sheet) | Homeowners, Excess | Sheet role detection + known output areas |

### 3. Lookup Table Patterns
| Type | Example | Detection |
|------|---------|-----------|
| VLOOKUP target ranges | Pick List, Code, Rate Tables | Sheets tagged as LOOKUP role |
| Embedded rate tables (far-right cols) | Homeowners (AA-AP cols) | Harder — need formula analysis |
| State-specific override tables | Excess (State Exceptions) | Sheet name heuristics |
| Multi-dimensional tables (age × term × sex) | PAR (Prem_Rate, GCV_fac) | Large rectangular data blocks |

### 4. Formula Patterns
| Pattern | Example |
|---------|---------|
| `VLOOKUP(input, table_range, col, FALSE)` | Most common — used everywhere |
| `HLOOKUP(score, header_range, row, FALSE)` | Excess Step A |
| `IF(condition, value1, value2)` | Discount/surcharge application |
| `OFFSET + MATCH` | PAR premium rate lookup |
| Multiplicative chain | MPL: `C15*C16*C17*C18*C19*C20*C21*C22` |
| `MIN/MAX` clamping | MPL Individual Risk: `IF(J18<0.5, 0.5, IF(J18>1.5, 1.5, J18))` |

### 5. Premium Calculation Architecture
All raters follow a common pattern:
```
Base Rate × Factor1 × Factor2 × ... × FactorN = Premium

Where factors come from:
  - VLOOKUP into rate tables (class, territory, revenue band)
  - Direct input multipliers (deductible factor, ILF)
  - Additive/subtractive adjustments (discounts, surcharges)
  - Capping/flooring (min/max constraints)
```

---

## Implications for Parser Design

1. **Named range detection is the primary path** — when `Xinput_`/`Xoutput_` ranges exist, use them.
2. **Label-value scanning is the fallback** — for files like MPL and Excess that don't use the Xinput convention.
3. **Two workbook loads are needed** — `data_only=False` for formulas, `data_only=True` for computed values.
4. **The calculation engine uses the `formulas` library** — it loads the workbook as a `formulas.ExcelModel`, sets input cell values, then calls `calculate()` / `finish()` to recompute all dependent cells.
5. **Lookup tables must be extracted intact** — they're critical for VLOOKUP resolution in the calculation engine.
6. **State-dependent logic is common** — the UI should update available options/rates when state changes.
7. **Referral flags exist** — Homeowners has `Xoutput_Refer` that indicates when manual underwriting is needed.
