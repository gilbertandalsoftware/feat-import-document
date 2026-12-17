-----------------------------------------------------------------------
  **Epic**              *Transactions -- Human Resources*
  --------------------- -------------------------------------------------
  **Document Owner**    *Chris*

  **Application**       *Andal Kharisma -- HRMS Module*

  **Title**             *Feature Document - Transaction - Import
                        Termination*
-----------------------------------------------------------------------

# Document History

  --------------------------------------------------------------------------------------------------------------------------------------------------------------------------
                                              **Task ID**                                             **Title**                                       **PO**    **Sprint**
  ------------------------------------------------------------------------------------------------------------------------------------------------------------------- ----------------------------------------------- --------- ------------
                                                                                                      Feature Document - Import Termination             -        TBD
  --------------------------------------------------------------------------------------------------------------------------------------------------------------------------

# Goals

  ----------------------------------------------------------------------
  **Goals**
  ----------------------------------------------------------------------
  Users can use the import feature to bulk import termination transactions
  from an Excel file. The system will validate all data before import
  and allow users to correct errors inline before final import.

  ----------------------------------------------------------------------

# Menu Location

  ----------------------------------------------------------------------
      ***Transaction -- Human Resources -- Termination -- Import***
  ----------------------------------------------------------------------

# User Flow

## Main Flow

```
┌─────────────────────────────────────────────────────────────────────────┐
│                          USER FLOW - IMPORT TERMINATION                   │
├─────────────────────────────────────────────────────────────────────────┤
│                                                                          │
│  STEP 1: DOWNLOAD TEMPLATE                                              │
│  ┌─────────────────┐                                                    │
│  │ Download        │──▶ Download Template_Import_Termination.xlsx        │
│  │ Template        │──▶ Sheet: Template, Example, Dropdown             │
│  └─────────────────┘                                                    │
│                                                                          │
│  STEP 2: FILL DATA                                                      │
│  ┌─────────────────┐                                                    │
│  │ Fill Template   │──▶ HR Admin mengisi data di Excel                   │
│  │ with Data       │──▶ Kolom B (Employee Name) auto-fill from ID      │
│  └─────────────────┘                                                    │
│                                                                          │
│  STEP 3: UPLOAD FILE                                                    │
│  ┌─────────────────┐                                                    │
│  │ Upload File      │──▶ Accept: .xlsx, .xls, .csv                     │
│  │                  │──▶ Max size: 5MB                                   │
│  └────────┬────────┘                                                    │
│           │                                                              │
│           ▼                                                              │
│  ┌────────────────────────────────────────────────────────────────────┐ │
│  │                    VALIDATION PROCESS                                │ │
│  │                                                                     │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ LEVEL 1: FILE VALIDATION                                     │   │ │
│  │  │ ├── 1.1 Check file format (.xlsx/.xls/.csv)                │   │ │
│  │  │ ├── 1.2 Check file size (≤ 5MB)                           │   │ │
│  │  │ ├── 1.3 Check file not empty                               │   │ │
│  │  │ └── 1.4 Check header columns match                          │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ LEVEL 2: ROW VALIDATION (per row)                           │   │ │
│  │  │                                                              │   │ │
│  │  │ 2a. Employee ID Check                                       │   │ │
│  │  │     ├── 2a.1 Required? ──▶ ERROR if empty                  │   │ │
│  │  │     ├── 2a.2 Exists in DB? ──▶ ERROR if not found          │   │ │
│  │  │     ├── 2a.3 Already terminated? ──▶ ERROR if yes          │   │ │
│  │  │     └── 2a.4 Unique in file? ──▶ ERROR if duplicate        │   │ │
│  │  │                                                              │   │ │
│  │  │ 2b. Reference Number Check                                    │   │ │
│  │  │     ├── 2b.1 Required? ──▶ ERROR if empty                  │   │ │
│  │  │     ├── 2b.2 Unique in file? ──▶ ERROR if duplicate         │   │ │
│  │  │     └── 2b.3 Unique in DB? ──▶ ERROR if exists              │   │ │
│  │  │                                                              │   │ │
│  │  │ 2c. Termination Type Check                                   │   │ │
│  │  │     ├── 2c.1 Required? ──▶ ERROR if empty                  │   │ │
│  │  │     └── 2c.2 Valid value? ──▶ ERROR if not in list          │   │ │
│  │  │                                                              │   │ │
│  │  │ 2d. Date Check                                              │   │ │
│  │  │     ├── 2d.1 Required? ──▶ ERROR if empty                  │   │ │
│  │  │     ├── 2d.2 Valid format (DD/MM/YYYY)? ──▶ ERROR if fail  │   │ │
│  │  │     └── 2d.3 Not future (>30 days)? ──▶ WARNING if future  │   │ │
│  │  │                                                              │   │ │
│  │  │ 2e. Last Working Date Check                                  │   │ │
│  │  │     ├── 2e.1 Required? ──▶ ERROR if empty                  │   │ │
│  │  │     ├── 2e.2 Valid format (DD/MM/YYYY)? ──▶ ERROR if fail  │   │ │
│  │  │     └── 2e.3 >= Date? ──▶ ERROR if less than Date         │   │ │
│  │  │                                                              │   │ │
│  │  │ 2f. Description Check                                         │   │ │
│  │  │     └── 2f.1 Max 500 chars? ──▶ WARNING if exceed          │   │ │
│  │  │                                                              │   │ │
│  │  │ 2g. Paid BPJS Kesehatan Check                                 │   │ │
│  │  │     └── 2g.1 Y/N only? ──▶ ERROR if other value            │   │ │
│  │  │                                                              │   │ │
│  │  │ 2h. Paid BPJS Ketenagakerjaan Check                          │   │ │
│  │  │     └── 2h.1 Y/N only? ──▶ ERROR if other value            │   │ │
│  │  │                                                              │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ LEVEL 3: CROSS-ROW VALIDATION                               │   │ │
│  │  │                                                              │   │ │
│  │  │ 3a. Reference Number Per File                                │   │ │
│  │  │     └── Only 1 unique Reference Number allowed per file      │   │ │
│  │  │                                                              │   │ │
│  │  │ 3b. Date Consistency per Employee                           │   │ │
│  │  │     └── If same Employee ID appears twice, Date must match   │   │ │
│  │  │                                                              │   │ │
│  │  │ 3c. Last Working Date Consistency                           │   │ │
│  │  │     └── If same Employee ID appears twice, LWD must match   │   │ │
│  │  │                                                              │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  └──────────────────────────────┼───────────────────────────────────────┘ │
│                                 │                                          │
│                    ┌────────────┴────────────┐                              │
│                    │                         │                              │
│                    ▼                         ▼                              │
│             ┌────────────┐           ┌────────────┐                         │
│             │   VALID    │           │   INVALID  │                         │
│             │    FILE    │           │    FILE    │                         │
│             └─────┬──────┘           └─────┬───────┘                         │
│                   │                        │                                  │
│                   ▼                        ▼                                  │
│        ┌─────────────────┐      ┌─────────────────┐                        │
│        │ Display Preview │      │ Show Error      │                        │
│        │ in Import      │      │ Summary Popup    │                        │
│        │ Summary Grid   │      │ & Details        │                        │
│        │ (Success/Failed│      └─────────────────┘                        │
│        │  Tables)       │                                                  │
│        └────────┬───────┘                                                  │
│                 │                                                           │
│                 ▼                                                           │
│  ┌─────────────────────────────────────────────────────────────────────┐   │
│  │                      ACTION CHOICE                                    │   │
│  │                                                                     │   │
│  │  ┌─────────────────┐  ┌─────────────────┐  ┌─────────────────┐     │   │
│  │  │    Cancel       │  │    Validate     │  │     Import      │     │   │
│  │  │    (Always      │  │    (Enabled if  │  │    (Enabled if  │     │   │
│  │  │     Enabled)    │  │     rows edited) │  │     all valid)  │     │   │
│  │  └─────────────────┘  └─────────────────┘  └─────────────────┘     │   │
│  │                                                                     │   │
│  └─────────────────────────────────────────────────────────────────────┘   │
│                            │                                              │
│                ┌───────────┴───────────┐                                 │
│                │                       │                                  │
│                ▼                       ▼                                  │
│     ┌───────────────────┐   ┌───────────────────┐                        │
│     │   Cancel Flow     │   │  Import Process    │                        │
│     │   (Exit Modal)    │   │                   │                        │
│     └───────────────────┘   │ 1. Start          │                        │
│                             │    Transaction    │                        │
│                             │ 2. Insert         │                        │
│                             │    Termination    │                        │
│                             │    Records        │                        │
│                             │ 3. Update         │                        │
│                             │    Employee       │                        │
│                             │    Status         │                        │
│                             │ 4. Commit         │                        │
│                             │ 5. Trigger Impact │                        │
│                             │    (Roster,       │                        │
│                             │     SalComp, AC)  │                        │
│                             │ 6. Show Toast     │                        │
│                             │    Success        │                        │
│                             └───────────────────┘                        │
└─────────────────────────────────────────────────────────────────────────┘
```

## Validation Sequence Flow

```
┌─────────────────────────────────────────────────────────────────────────┐
│                    VALIDATION SEQUENCE - STEP BY STEP                   │
├─────────────────────────────────────────────────────────────────────────┤
│                                                                          │
│  ══════════════════════════════════════════════════════════════════════  │
│  LEVEL 1: FILE VALIDATION (Before parsing data)                         │
│  ══════════════════════════════════════════════════════════════════════  │
│                                                                          │
│  ┌─────────────────────────────────────────────────────────────────────┐ │
│  │ STEP 1.1: Check File Format                                         │ │
│  │                                                                          │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ IF file extension NOT IN [.xlsx, .xls, .csv] THEN           │   │ │
│  │  │     ├── Show Error: "Format file harus .xlsx, .xls, atau   │   │ │
│  │  │     │           .csv"                                       │   │ │
│  │  │     └── STOP validation, return error                       │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  └─────────────────────────────────────────────────────────────────────┘ │
│                              │                                              │
│                              ▼                                              │
│  ┌─────────────────────────────────────────────────────────────────────┐ │
│  │ STEP 1.2: Check File Size                                            │ │
│  │                                                                          │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ IF file size > 5MB THEN                                     │   │ │
│  │  │     ├── Show Error: "Ukuran file melebihi 5MB"              │   │ │
│  │  │     └── STOP validation, return error                        │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  └─────────────────────────────────────────────────────────────────────┘ │
│                              │                                              │
│                              ▼                                              │
│  ┌─────────────────────────────────────────────────────────────────────┐ │
│  │ STEP 1.3: Check File Empty                                           │ │
│  │                                                                          │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ IF file has no data rows (only header OR empty) THEN      │   │ │
│  │  │     ├── Show Error: "File tidak mengandung data"           │   │ │
│  │  │     └── STOP validation, return error                        │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  └─────────────────────────────────────────────────────────────────────┘ │
│                              │                                              │
│                              ▼                                              │
│  ┌─────────────────────────────────────────────────────────────────────┐ │
│  │ STEP 1.4: Check Header Columns                                       │ │
│  │                                                                          │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ REQUIRED HEADERS:                                           │   │ │
│  │  │ 1. Employee ID (A)                                         │   │ │
│  │  │ 2. Employee Name (B)                                       │   │ │
│  │  │ 3. Reference Number (C)                                     │   │ │
│  │  │ 4. Termination Type (D)                                     │   │ │
│  │  │ 5. Description (E)                                          │   │ │
│  │  │ 6. Date (F)                                                │   │ │
│  │  │ 7. Last Working Date (G)                                    │   │ │
│  │  │ 8. Paid BPJS Kesehatan on this period (H)                 │   │ │
│  │  │ 9. Paid BPJS Ketenagakerjaan on this period (I)            │   │ │
│  │  │                                                              │   │ │
│  │  │ IF ANY header missing OR extra header exists THEN          │   │ │
│  │  │     ├── Show Error: "Header kolom tidak sesuai template"   │   │ │
│  │  │     └── STOP validation, return error                        │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  └─────────────────────────────────────────────────────────────────────┘ │
│                              │                                              │
│                              ▼                                              │
│  ══════════════════════════════════════════════════════════════════════  │
│  LEVEL 2: ROW VALIDATION (For each row, top to bottom)                  │
│  ══════════════════════════════════════════════════════════════════════  │
│                                                                          │
│  ┌─────────────────────────────────────────────────────────────────────┐ │
│  │ FOR EACH ROW (Row 2, 3, 4, ... n):                                │ │
│  │                                                                          │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2a. EMPLOYEE ID CHECK                                         │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2a.1: IF Employee ID is EMPTY THEN                    │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Employee ID is required"         │ │   │ │
│  │  │  │       └── GOTO next row                                │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2a.2: IF Employee ID NOT EXISTS in employee_master    │ │   │ │
│  │  │  │       THEN                                            │ │   │ │
│  │  │  │       ├── Status = ERROR                              │ │   │ │
│  │  │  │       ├── Failure = "Employee ID does not exist"      │ │   │ │
│  │  │  │       └── GOTO next row                               │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2a.3: IF Employee already has termination transaction │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Employee already has termination" │ │   │ │
│  │  │  │       └── GOTO next row                                │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2a.4: IF Employee ID already in current import file   │ │   │ │
│  │  │  │       THEN (keep first occurrence, mark duplicates)   │ │   │ │
│  │  │  │       ├── Status = ERROR                              │ │   │ │
│  │  │  │       ├── Failure = "Employee ID already exists in    │ │   │ │
│  │  │  │       │           this import file"                   │ │   │ │
│  │  │  │       └── GOTO next row                               │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2b. REFERENCE NUMBER CHECK                                  │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2b.1: IF Reference Number is EMPTY THEN                │ │   │ │
│  │  │  │       ├── Status = ERROR                              │ │   │ │
│  │  │  │       ├── Failure = "Reference Number is required"    │ │   │ │
│  │  │  │       └── Continue to next check (don't skip row)     │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2b.2: IF Reference Number NOT UNIQUE in current file  │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Reference Number already exists  │ │   │ │
│  │  │  │       │           in this import file"                │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2b.3: IF Reference Number EXISTS in database THEN     │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Reference Number already exists"  │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2b.4: IF Reference Number exceeds 50 chars THEN      │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Trim to 50 characters                        │ │   │ │
│  │  │  │       └── Continue (OK, not blocking)                 │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2c. TERMINATION TYPE CHECK                                  │   │ │
│  │  │                                                               │   │ │
│  │  │  VALID VALUES: RESIGN, FIRED, CONTRACT_END, RETIREMENT,    │   │ │
│  │  │                LAYOFF, DEATH, OTHER                          │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2c.1: IF Termination Type is EMPTY THEN                │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Termination Type is required"     │ │   │ │
│  │  │  │       └── Continue to next check                        │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2c.2: IF Termination Type NOT IN valid list THEN     │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Termination Type is invalid.      │ │   │ │
│  │  │  │       │           Valid values: RESIGN, FIRED,        │ │   │ │
│  │  │  │       │           CONTRACT_END, RETIREMENT, LAYOFF,    │ │   │ │
│  │  │  │       │           DEATH, OTHER"                        │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2d. DATE CHECK                                              │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2d.1: IF Date is EMPTY THEN                           │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Date is required"                │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2d.2: IF Date format != MMM/DD/YYYY THEN              │ │   │ │
│  │  │  │       (or not a valid date)                          │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Date format is invalid.          │ │   │ │
│  │  │  │       │           Use format: MMM/DD/YYYY"             │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2d.3: IF Date > (today + 30 days) THEN              │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = WARNING (not ERROR)                │ │   │ │
│  │  │  │       ├── Failure = "Date is too far in the future"   │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2e. LAST WORKING DATE CHECK                                │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2e.1: IF Last Working Date is EMPTY THEN            │ │   │ │
│  │  │  │       ├── Status = ERROR                              │ │   │ │
│  │  │  │       ├── Failure = "Last Working Date is required"   │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2e.2: IF Last Working Date format != MMM/DD/YYYY     │ │   │ │
│  │  │  │       (or not a valid date)                          │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Last Working Date format is    │ │   │ │
│  │  │  │       │           invalid. Use format: MMM/DD/YYYY"   │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2e.3: IF Last Working Date < Date THEN               │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Last Working Date must be >=    │ │   │ │
│  │  │  │       │           Termination Date"                   │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2f. DESCRIPTION CHECK                                       │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2f.1: IF Description length > 500 chars THEN         │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Trim to 500 characters                       │ │   │ │
│  │  │  │       └── Continue (OK, not blocking)                 │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2g. PAID BPJS KESEHATAN CHECK                             │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2g.1: IF value NOT IN [Y, N, empty] THEN            │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                              │ │   │ │
│  │  │  │       ├── Failure = "Paid BPJS Kesehatan format is   │ │   │ │
│  │  │  │       │           invalid. Use Y or N"               │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2g.2: IF value is EMPTY THEN                        │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                              │ │   │ │
│  │  │  │       ├── Failure = "Paid BPJS Kesehatan is required" │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2h. PAID BPJS KETENAGAKERJAAN CHECK                       │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2h.1: IF value NOT IN [Y, N, empty] THEN            │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                               │ │   │ │
│  │  │  │       ├── Failure = "Paid BPJS Ketenagakerjaan format │ │   │ │
│  │  │  │       │           is invalid. Use Y or N"            │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  │                                                               │   │ │
│  │  │  ┌────────────────────────────────────────────────────────┐ │   │ │
│  │  │  │ 2h.2: IF value is EMPTY THEN                        │ │   │ │
│  │  │  │       THEN                                             │ │   │ │
│  │  │  │       ├── Status = ERROR                              │ │   │ │
│  │  │  │       ├── Failure = "Paid BPJS Ketenagakerjaan is    │ │   │ │
│  │  │  │       │           required"                           │ │   │ │
│  │  │  │       └── Continue to next check                       │ │   │ │
│  │  │  └────────────────────────────────────────────────────────┘ │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                              │                                       │ │
│  │                              ▼                                       │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ 2i. FINALIZE ROW STATUS                                    │   │ │
│  │  │                                                               │   │ │
│  │  │  IF any ERROR found THEN                                    │   │ │
│  │  │       Status = ERROR                                        │   │ │
│  │  │  ELSE IF any WARNING found THEN                             │   │ │
│  │  │       Status = WARNING                                      │   │ │
│  │  │  ELSE                                                       │   │ │
│  │  │       Status = SUCCESS                                      │   │ │
│  │  │                                                               │   │ │
│  │  │  GOTO next row                                              │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  │                                                                      │ │
│  │  END FOR EACH ROW                                                   │ │
│  │                                                                      │ │
│  └─────────────────────────────────────────────────────────────────────┘ │
│                              │                                              │
│                              ▼                                              │
│  ══════════════════════════════════════════════════════════════════════  │
│  LEVEL 3: DISPLAY RESULTS                                                │
│  ══════════════════════════════════════════════════════════════════════  │
│                                                                          │
│  ┌─────────────────────────────────────────────────────────────────────┐ │
│  │ SHOW IMPORT SUMMARY DIALOG                                           │ │
│  │                                                                      │ │
│  │  ┌──────────────────────────────────────────────────────────────┐   │ │
│  │  │ Total: X | Success: Y | Failed: Z | Warning: W              │   │ │
│  │  │                                                              │   │ │
│  │  │ ┌────────────────────────────────────────────────────────┐  │   │ │
│  │  │ │ Import Status: Failed (Z rows - editable)            │  │   │ │
│  │  │ │ ┌──────────────────────────────────────────────────┐  │  │   │ │
│  │  │ │ │ Employee ID | Reference | ... | Failure Desc   │  │  │   │ │
│  │  │ │ │ ────────────────────────────────────────────────│  │  │   │ │
│  │  │ │ │ 123456     | TRM/26/001 | ... | Error msg     │  │  │   │ │
│  │  │ │ └──────────────────────────────────────────────────┘  │  │   │ │
│  │  │ └────────────────────────────────────────────────────────┘  │   │ │
│  │  │                                                              │   │ │
│  │  │ ┌────────────────────────────────────────────────────────┐  │   │ │
│  │  │ │ Import Status: Warning (W rows)                       │  │   │ │
│  │  │ └────────────────────────────────────────────────────────┘  │   │ │
│  │  │                                                              │   │ │
│  │  │ ┌────────────────────────────────────────────────────────┐  │   │ │
│  │  │ │ Import Status: Success (Y rows - view only)          │  │   │ │
│  │  │ └────────────────────────────────────────────────────────┘  │   │ │
│  │  │                                                              │   │ │
│  │  │ [Cancel]  [Validate (if edited)]  [Import (if all valid)] │   │ │
│  │  └──────────────────────────────────────────────────────────────┘   │ │
│  └─────────────────────────────────────────────────────────────────────┘ │
│                                                                          │
└─────────────────────────────────────────────────────────────────────────┘
```

# Affected Systems (Optional)

+-------------------------------------+----------------------------------------------------+
| **Affected System**                 | **Description**                                    |
+:====================================:+:==================================================:+
| **Andal Kharisma**                                                                       |
+-------------------------------------+----------------------------------------------------+
| ## Core Module                     | Create termination transactions in bulk             |
+-------------------------------------+----------------------------------------------------+
| ## Employee Master                  | Update employee status to "Terminated"             |
+-------------------------------------+----------------------------------------------------+
| ## Roster Module                    | Remove terminated employees from roster schedules   |
+-------------------------------------+----------------------------------------------------+
| ## Salary Component                | Stop salary components from termination date       |
+-------------------------------------+----------------------------------------------------+
| ## Pivot Table                      | Show imported termination transactions             |
+-------------------------------------+----------------------------------------------------+
| **Andal Connect**                                                                        |
+-------------------------------------+----------------------------------------------------+
| ## Mobile Apps                      | Sync termination status, disable user access       |
+-------------------------------------+----------------------------------------------------+

# Wireframe (Optional)

  --------------------------------------------------------------------------------------------------------------------------------------------------
  **Link**    [Figma - Transaction -> Human Resources -> Termination ->
              Import](https://www.figma.com)
  ----------- --------------------------------------------------------------------------------------------------------------------------------------

  --------------------------------------------------------------------------------------------------------------------------------------------------

# Detail Information (Conditional)

## Column in Import Template

+-----------------+----------------------+-------------------------------+
| **Header**      | **Mandatory**        | **Description**               |
+=================+======================+===============================+
| Employee ID     | Yes                  | Employee identification number|
|                 |                      | (must exist in master data)   |
+-----------------+----------------------+-------------------------------+
| Employee Name   | No                   | Auto-fill from Employee ID    |
|                 |                      | (read-only in system)         |
+-----------------+----------------------+-------------------------------+
| Reference       | Yes                  | Unique termination reference  |
| Number          |                      | (max 50 characters)          |
+-----------------+----------------------+-------------------------------+
| Termination     | Yes                  | Type of termination           |
| Type            |                      | (from dropdown list)         |
+-----------------+----------------------+-------------------------------+
| Description     | No                   | Additional information        |
|                 |                      | (max 500 characters)         |
+-----------------+----------------------+-------------------------------+
| Date            | Yes                  | Termination date              |
|                 |                      | (format: DD/MM/YYYY)         |
+-----------------+----------------------+-------------------------------+
| Last Working    | Yes                  | Last day of work              |
| Date            |                      | (format: DD/MM/YYYY,        |
|                 |                      | must be >= Date)              |
+-----------------+----------------------+-------------------------------+
| Paid BPJS       | Yes                  | Boolean: Y or N               |
| Kesehatan on    |                      |                               |
| this period     |                      |                               |
+-----------------+----------------------+-------------------------------+
| Paid BPJS       | Yes                  | Boolean: Y or N               |
| Ketenagakerjaan |                      |                               |
| on this period  |                      |                               |
+-----------------+----------------------+-------------------------------+

## Dropdown Values for Termination Type

+-----------------+----------------------------+
| **Code**        | **Description**            |
+=================+============================+
| RESIGN          | Pengunduran diri           |
+-----------------+----------------------------+
| FIRED           | Dipecat / Dismiss          |
+-----------------+----------------------------+
| CONTRACT_END    | Akhir masa kontrak         |
+-----------------+----------------------------+
| RETIREMENT      | Pensiun                    |
+-----------------+----------------------------+
| LAYOFF          | PHK karena kondisi empresa |
+-----------------+----------------------------+
| DEATH           | Meninggal dunia            |
+-----------------+----------------------------+
| OTHER           | Lainnya                    |
+-----------------+----------------------------+

## Rules of Import Summary Dialog

Each component for import dialog

  --------------------------------------------------------------------
   **No.**   **Component**              **Description**
  ---------- ------------------------- -----------------------------------
      1      Total                      Number of rows of imported data

      2      Success                    Number of rows classified as valid
                                        (no errors)

      3      Failed                     Number of rows with errors
                                        (must be corrected or skipped)

      4      Warning                    Number of rows with warnings
                                        (can be imported)

      5      Import Status: Failed      Grid showing rows with errors
                                        - Rows are editable
                                        - User must correct data
                                        - Failure Description column
                                          shows what to fix

      6      Import Status: Warning     Grid showing rows with warnings
                                        - Rows are view-only
                                        - Can be imported

      7      Import Status: Success     Grid showing valid rows
                                        - Rows are view-only
                                        - Ready to import

      8      Button Validate            Re-validate edited data in Failed
                                        section

      9      Button Import              Import all valid data to database
                                        (enabled when all rows are valid)

     10      Button Cancel              Cancel import, close dialog
  --------------------------------------------------------------------

## Rules for Import Summary Table

+-----------------+-----------------------------------------------------------------------+
| **Default       | Employee ID ascending (ASC)                                           |
| Sorting By**    |                                                                       |
+=================+============+=============+===========+============+===================+
| **Horizontal    | Yes                                                                     |
| Virtual         |                                                                         |
| Scroll**        |                                                                         |
+-----------------+-----------------------------------------------------------------------+
| **Vertical      | Yes                                                                     |
| Infinite        |                                                                         |
| Scroll**        |                                                                         |
+-----------------+-----------------------------------------------------------------------+
| **Paging**      | Yes, page size = 20 (Pagination appears if > 20 rows)                   |
|                 |                                                                         |
|                 | Options: 10, 20, 40, 80                                               |
+-----------------+------------+-------------+-----------+------------+-------------------+
| **Header**      | **Sort**   | **Filter    | **Filter  | **Filter   | **Description**
                  |            | Search**    | Row**     | Header**   |
+-----------------+------------+-------------+-----------+------------+-------------------+
| Employee ID     | No         | No          | No        | No         | Mandatory field
+-----------------+------------+-------------+-----------+------------+-------------------+
| Employee Name   | No         | No          | No        | No         | Optional (auto-fill)
+-----------------+------------+-------------+-----------+------------+-------------------+
| Reference       | No         | No          | No        | No         | Mandatory, unique
| Number          |            |             |           |            |
+-----------------+------------+-------------+-----------+------------+-------------------+
| Termination     | No         | No          | No        | No         | Mandatory, dropdown
| Type            |            |             |           |            |
+-----------------+------------+-------------+-----------+------------+-------------------+
| Description     | No         | No          | No        | No         | Optional, max 500
+-----------------+------------+-------------+-----------+------------+-------------------+
| Date            | No         | No          | No        | No         | Mandatory, DD/MM/YYYY
+-----------------+------------+-------------+-----------+------------+-------------------+
| Last Working    | No         | No          | No        | No         | Mandatory, >= Date
| Date            |            |             |           |            |
+-----------------+------------+-------------+-----------+------------+-------------------+
| Paid BPJS       | No         | No          | No        | No         | Mandatory, Y/N
| Kesehatan       |            |             |           |            |
+-----------------+------------+-------------+-----------+------------+-------------------+
| Paid BPJS       | No         | No          | No        | No         | Mandatory, Y/N
| Ketenagakerjaan  |            |             |           |            |
+-----------------+------------+-------------+-----------+------------+-------------------+
| Failure         | No         | No          | No        | No         | Fixed column,
| Description     |            |             |           |            | view-only
+-----------------+------------+-------------+-----------+------------+-------------------+

## Action Buttons

  --------------------------------------------------------------------------------------
   **Action**                        **Icon**                        **Description**
  ------------ ----------------------------------------------------- -------------------
     Import     Button                             Click this button to import data
                                                   into the database. Creates new
                                                   termination transactions and
                                                   assigns them to employees.

     Export     Button                             Click this button to download
    Template                                      the Excel template. Template
                                                   contains Template sheet,
                                                   Example sheet, and Dropdown
                                                   sheet with valid values.

    Validate   Button                             Click this button to revalidate
                                                   data that was edited in the
                                                   Failed section.

     Cancel     Button                             Click this button to cancel
                                                   the import process and close
                                                   the dialog.

     Import     Button                             Click to import valid data.
     (on dialog)                                   This button only appears when
                                                   all rows are valid (no errors).
  --------------------------------------------------------------------------------------

# Validation & Rules

## Terms of Failure on Import Termination Transaction

This check is done over each line in the excel from top to bottom row.

**1st check: Employee ID Required**

+----------------------+-----------------------------------+
| **Validation**       | **Result**                        |
+======================+===================================+
| Is Employee ID       | True:                             |
| empty?               |                                   |
|                      | - Status: ERROR                   |
|                      | - Failure: Employee ID is         |
|                      |   required                        |
|                      | - GOTO next row                   |
|                      +-----------------------------------+
|                      | False:                            |
|                      |                                   |
|                      | - Proceed to 2nd check            |
+----------------------+-----------------------------------+

**2nd check: Employee ID Exists**

+----------------------+-----------------------------------+
| **Validation**       | **Result**                        |
+======================+===================================+
| Is Employee ID not   | True:                             |
| in master employee?  |                                   |
|                      | - Status: ERROR                   |
|                      | - Failure: Employee ID does not   |
|                      |   exist                           |
|                      | - GOTO next row                   |
|                      +-----------------------------------+
|                      | False:                            |
|                      |                                   |
|                      | - Proceed to 3rd check            |
+----------------------+-----------------------------------+

**3rd check: Employee Not Already Terminated**

+----------------------+-----------------------------------+
| **Validation**       | **Result**                        |
+======================+===================================+
| Does Employee ID     | True:                             |
| already have         |                                   |
| termination          | - Status: ERROR                   |
| transaction?         | - Failure: Employee already has    |
|                      |   termination transaction          |
|                      | - GOTO next row                   |
|                      +-----------------------------------+
|                      | False:                            |
|                      |                                   |
|                      | - Proceed to 4th check            |
+----------------------+-----------------------------------+

**4th check: Employee ID Unique in File**

+----------------------+-----------------------------------+
| **Validation**       | **Result**                        |
+======================+===================================+
| Is this Employee ID  | True (duplicate found):           |
| not unique in        |                                   |
| current import file? | - Keep first occurrence (SUCCESS) |
|                      | - Mark subsequent as ERROR        |
|                      | - Failure: Employee ID already    |
|                      |   exists in this import file     |
|                      | - GOTO next row                   |
|                      +-----------------------------------+
|                      | False (unique):                   |
|                      |                                   |
|                      | - Proceed to 5th check           |
+----------------------+-----------------------------------+

**5th check: Column-by-Column Validation**

+-----------------+--------------------+-----------------+------------+-----------------+
| **Header**      | **Input/Content**  | **Validation**  | **Import   | **Failure       |
|                 |                    |                 | Result**   | Description**   |
+=================+====================+=================+============+=================+
| Employee Name   | Filled properly     | OK              | Same as    | -               |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Empty               | OK              | Same as    | -               |
|                 |                    |                 | xlsx       |                 |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Not match with      | OK              | Same as    | -               |
|                 | Employee ID         |                 | xlsx       |                 |
+-----------------+--------------------+-----------------+------------+-----------------+
| Reference       | Empty               | Error           | Empty      | Reference       |
| Number          |                    |                 |            | Number is       |
|                 |                    |                 |            | required        |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Same as other       | Error           | Empty      | Reference       |
|                 | existing            |                 |            | Number already  |
|                 | transactions        |                 |            | exists          |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Same as in current  | Error           | Empty      | Reference       |
|                 | import file         |                 |            | Number already  |
|                 |                     |                 |            | exists in this  |
|                 |                     |                 |            | import file     |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Exceed 50 chars     | Warning         | Trim       | -               |
|                 |                     |                 | to 50      |                 |
+-----------------+--------------------+-----------------+------------+-----------------+
| Termination     | Empty               | Error           | Empty      | Termination     |
| Type            |                    |                 |            | Type is         |
|                 |                    |                 |            | required        |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Invalid value       | Error           | Empty      | Termination     |
|                 | (not in list)       |                 |            | Type is         |
|                 |                    |                 |            | invalid         |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Valid value         | OK              | Same as    | -               |
|                 | (RESIGN, FIRED,     |                 | xlsx       |                 |
|                 | CONTRACT_END,       |                 |            |                 |
|                 | RETIREMENT,         |                 |            |                 |
|                 | LAYOFF, DEATH,      |                 |            |                 |
|                 | OTHER)              |                 |            |                 |
+-----------------+--------------------+-----------------+------------+-----------------+
| Description     | Empty               | OK              | Same as    | -               |
|                 |                    |                 | xlsx       |                 |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Filled              | OK              | Same as    | -               |
|                 |                    |                 | xlsx       |                 |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Exceed 500 chars    | Warning         | Trim       | -               |
|                 |                     |                 | to 500     |                 |
+-----------------+--------------------+-----------------+------------+-----------------+
| Date            | Empty               | Error           | Empty      | Date is         |
|                 |                    |                 |            | required        |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Wrong format        | Error           | Empty      | Date format is  |
|                 | (not DD/MM/YYYY)    |                 |            | invalid         |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Valid format        | OK              | Same as    | -               |
|                 | (DD/MM/YYYY)        |                 | xlsx       |                 |
|                 +--------------------+-----------------+------------+-----------------+
|                 | > today + 30 days   | Warning         | Same as    | Date is too far |
|                 |                     |                 | xlsx       | in the future   |
+-----------------+--------------------+-----------------+------------+-----------------+
| Last Working    | Empty               | Error           | Empty      | Last Working    |
| Date            |                    |                 |            | Date is         |
|                 |                    |                 |            | required        |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Wrong format        | Error           | Empty      | Last Working    |
|                 | (not DD/MM/YYYY)    |                 |            | Date format is  |
|                 |                    |                 |            | invalid         |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Valid format        | OK              | Same as    | -               |
|                 | (DD/MM/YYYY)        |                 | xlsx       |                 |
|                 +--------------------+-----------------+------------+-----------------+
|                 | < Date              | Error           | Empty      | Last Working    |
|                 |                     |                 |            | Date must be    |
|                 |                     |                 |            | >= Termination  |
|                 |                     |                 |            | Date            |
+-----------------+--------------------+-----------------+------------+-----------------+
| Paid BPJS       | Empty               | Error           | Empty      | Paid BPJS       |
| Kesehatan on    |                    |                 |            | Kesehatan is    |
| this period     |                    |                 |            | required        |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Y                   | OK              | Y          | -               |
|                 +--------------------+-----------------+------------+-----------------+
|                 | N                   | OK              | N          | -               |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Other value         | Error           | Empty      | Paid BPJS       |
|                 | (Yes, 1, True, etc) |                 |            | Kesehatan must  |
|                 |                    |                 |            | be Y or N       |
+-----------------+--------------------+-----------------+------------+-----------------+
| Paid BPJS       | Empty               | Error           | Empty      | Paid BPJS       |
| Ketenagakerjaan |                    |                 |            | Ketenagakerjaan |
| on this period  |                    |                 |            | is required     |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Y                   | OK              | Y          | -               |
|                 +--------------------+-----------------+------------+-----------------+
|                 | N                   | OK              | N          | -               |
|                 +--------------------+-----------------+------------+-----------------+
|                 | Other value         | Error           | Empty      | Paid BPJS       |
|                 | (Yes, 1, True, etc) |                 |            | Ketenagakerjaan |
|                 |                    |                 |            | must be Y or N  |
+-----------------+--------------------+-----------------+------------+-----------------+

**6th check: Cross-Reference Validation**

+-------------+------------------------+----------------+-----------------+
| **Header**  | **Input Content**      | **Validation** | **Failure       |
|             |                        |                | Description**   |
+=============+========================+:==============:+=================+
| Last        | Value < Date           | Error          | Last Working    |
| Working     |                        |                | Date must be >= |
| Date        |                        |                | Termination     |
|             |                        |                | Date            |
|             +------------------------+----------------+-----------------+
|             | Value >= Date         | OK             | -               |
+-------------+------------------------+----------------+-----------------+

## Rules of fields on Pop-up Import Summary

+-----------------+-----------+------------+---------------------------+
| **Header**      | **Input   | **Max      | **Description**            |
|                 | Type**    | Length**   |                           |
+=================+:==========+============+===========================+
| Employee Name   | Text      | 100        | Alphanumeric, spaces       |
|                 | input     |            | allowed. Auto-fill from   |
|                 |           |            | Employee ID               |
+-----------------+-----------+------------+---------------------------+
| Reference       | Text      | 50         | Alphanumeric, spaces      |
| Number          | input     |            | allowed. Must be unique    |
+-----------------+-----------+------------+---------------------------+
| Description     | Text      | 500        | Alphanumeric, spaces      |
|                 | input     |            | allowed                   |
+-----------------+-----------+------------+---------------------------+
| Date            | Date      | -          | Format: DD/MM/YYYY        |
|                 | picker    |            |                           |
+-----------------+-----------+------------+---------------------------+
| Termination     | Dropdown  | -          | RESIGN, FIRED,            |
| Type            |           |            | CONTRACT_END, RETIREMENT, |
|                 |           |            | LAYOFF, DEATH, OTHER      |
+-----------------+-----------+------------+---------------------------+
| Last Working    | Date      | -          | Format: DD/MM/YYYY        |
| Date            | picker    |            | Must be >= Date           |
+-----------------+-----------+------------+---------------------------+
| Paid BPJS       | Checkbox/ | -          | Boolean: Y or N           |
| Kesehatan on    | Dropdown  |            |                           |
| this period     |           |            |                           |
+-----------------+-----------+------------+---------------------------+
| Paid BPJS       | Checkbox/ | -          | Boolean: Y or N           |
| Ketenagakerjaan | Dropdown  |            |                           |
| on this period  |           |            |                           |
+-----------------+-----------+------------+---------------------------+

## Button States on Import Summary

+-------------------------------------+------------------------------------------------------------+
| **Condition**                       | **Button State**                                           |
+=====================================+============================================================+
| Initial state (has errors)          | [Validate] - DISABLED                                      |
|                                     | [Import] - DISABLED                                        |
|                                     | [Cancel] - ENABLED                                         |
+-------------------------------------+------------------------------------------------------------+
| User edited failed rows             | [Validate] - ENABLED                                       |
|                                     | [Import] - DISABLED                                        |
|                                     | [Cancel] - ENABLED                                         |
+-------------------------------------+------------------------------------------------------------+
| After revalidation (no errors)      | [Validate] - HIDDEN                                        |
|                                     | [Import] - ENABLED                                         |
|                                     | [Cancel] - ENABLED                                         |
+-------------------------------------+------------------------------------------------------------+
| All rows valid from start           | [Validate] - HIDDEN                                        |
|                                     | [Import] - ENABLED                                         |
|                                     | [Cancel] - ENABLED                                         |
+-------------------------------------+------------------------------------------------------------+
| User clicks Cancel                  | Show confirmation dialog                                   |
+-------------------------------------+------------------------------------------------------------+
| Import successful                   | Show success toast: "Termination Transaction Imported"     |
+-------------------------------------+------------------------------------------------------------+

## Error Dialogs

+-------------------------------------+------------------------------------------------------------+
| **Condition**                       | **Dialog Content**                                         |
+=====================================+============================================================+
| Extra or missing columns            | Alert: "Template columns do not match. Please download a   |
|                                     | new template and fill in the data accordingly."            |
+-------------------------------------+------------------------------------------------------------+
| Empty file or all rows empty        | Alert: "The file contains no data rows. Please check the  |
|                                     | file and try again."                                       |
+-------------------------------------+------------------------------------------------------------+

# Cross-Module Impact Flow

```
┌─────────────────────────────────────────────────────────────────────────┐
│                    CROSS-MODULE IMPACT - AFTER IMPORT                    │
├─────────────────────────────────────────────────────────────────────────┤
│                                                                          │
│  ┌─────────────────────────────────────────────────────────────────┐   │
│  │ 1. UPDATE EMPLOYEE MASTER                                         │   │
│  │     ├── Change employee status to "TERMINATED"                   │   │
│  │     ├── Set termination_date                                     │   │
│  │     ├── Set last_working_date                                    │   │
│  │     ├── Set termination_type                                     │   │
│  │     ├── Set reference_number                                     │   │
│  │     └── Set paid_bpjs fields                                     │   │
│  └─────────────────────────────────────────────────────────────────┘   │
│                              │                                           │
│                              ▼                                           │
│  ┌─────────────────────────────────────────────────────────────────┐   │
│  │ 2. UPDATE ROSTER MODULE                                           │   │
│  │     ├── Remove employee from future roster schedules             │   │
│  │     ├── Keep historical roster data                              │   │
│  │     └── Effective from termination_date                           │   │
│  └─────────────────────────────────────────────────────────────────┘   │
│                              │                                           │
│                              ▼                                           │
│  ┌─────────────────────────────────────────────────────────────────┐   │
│  │ 3. UPDATE SALARY COMPONENT                                       │   │
│  │     ├── Stop active salary components                            │   │
│  │     ├── Set effective_end_date = last_working_date              │   │
│  │     ├── Process prorata for current period (if applicable)      │   │
│  │     └── Finalize BPJS contributions                              │   │
│  └─────────────────────────────────────────────────────────────────┘   │
│                              │                                           │
│                              ▼                                           │
│  ┌─────────────────────────────────────────────────────────────────┐   │
│  │ 4. SYNC TO ANDAL CONNECT                                        │   │
│  │     ├── Update employee status on mobile                        │   │
│  │     ├── Disable user login access                               │   │
│  │     └── Show "Akun Anda sudah tidak aktif" on login attempt    │   │
│  └─────────────────────────────────────────────────────────────────┘   │
│                                                                          │
└─────────────────────────────────────────────────────────────────────────┘
```

# QA Test Scenarios

## Functional Test Cases

+----------+------------------------------------------+-----------------------------------+---------------------------+
| **Test   | **Scenario**                             | **Steps**                        | **Expected Result**       |
| ID**     |                                          |                                   |                           |
+==========+==========================================+===================================+===========================+
| TC-01    | Download template                        | Click "Download Template" button  | Template_Import_Termination|
|          |                                          |                                   | .xlsx downloaded          |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-02    | Upload valid file                       | Upload file with 10 valid rows    | All rows show SUCCESS     |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-03    | Upload file with invalid format          | Upload .pdf file                  | Error: "Format file harus |
|          |                                          |                                   | .xlsx, .xls, atau .csv"   |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-04    | Upload file exceeding size limit         | Upload file > 5MB                | Error: "Ukuran file       |
|          |                                          |                                   | melebihi 5MB"             |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-05    | Upload file with wrong headers            | Upload file with missing columns  | Error: "Header kolom tidak |
|          |                                          |                                   | sesuai template"          |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-06    | Upload empty file                        | Upload file with no data          | Error: "File tidak        |
|          |                                          |                                   | mengandung data"          |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-07    | Validation: Empty Employee ID            | Leave Employee ID empty in row    | Row shows ERROR with      |
|          |                                          |                                   | "Employee ID is required" |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-08    | Validation: Employee ID not found         | Enter non-existent Employee ID    | Row shows ERROR with      |
|          |                                          |                                   | "Employee ID does not     |
|          |                                          |                                   | exist"                    |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-09    | Validation: Already terminated            | Use Employee ID with existing     | Row shows ERROR with      |
|          |                                          | termination                       | "Employee already has     |
|          |                                          |                                   | termination"              |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-10    | Validation: Duplicate Employee ID        | Enter same Employee ID in 2 rows  | First: SUCCESS            |
|          | in file                                 |                                   | Second: ERROR "already    |
|          |                                          |                                   | exists in this file"      |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-11    | Validation: Empty Reference Number       | Leave Reference Number empty     | Row shows ERROR with      |
|          |                                          |                                   | "Reference Number is      |
|          |                                          |                                   | required"                 |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-12    | Validation: Reference Number exists       | Use existing Reference Number     | Row shows ERROR with      |
|          | in database                             |                                   | "Reference Number already |
|          |                                          |                                   | exists"                   |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-13    | Validation: Invalid Termination Type      | Enter "RESIGNED" instead of       | Row shows ERROR with      |
|          |                                          | "RESIGN"                          | "Termination Type is      |
|          |                                          |                                   | invalid"                  |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-14    | Validation: Empty Termination Type       | Leave Termination Type empty       | Row shows ERROR with      |
|          |                                          |                                   | "Termination Type is      |
|          |                                          |                                   | required"                 |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-15    | Validation: Empty Date                   | Leave Date empty                  | Row shows ERROR with      |
|          |                                          |                                   | "Date is required"        |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-16    | Validation: Invalid Date format          | Enter "2026/04/30" instead of     | Row shows ERROR with      |
|          |                                          | "30/04/2026"                      | "Date format is invalid"  |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-17    | Validation: Date too far in future       | Enter date > today + 30 days    | Row shows WARNING with    |
|          |                                          |                                   | "Date is too far in the   |
|          |                                          |                                   | future" (can still import)|
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-18    | Validation: Empty Last Working Date     | Leave Last Working Date empty      | Row shows ERROR with      |
|          |                                          |                                   | "Last Working Date is     |
|          |                                          |                                   | required"                 |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-19    | Validation: Last Working Date < Date     | Date = 30/04, Last Working =      | Row shows ERROR with      |
|          |                                          | 15/04                             | "Last Working Date must   |
|          |                                          |                                   | be >= Date"               |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-20    | Validation: Invalid BPJS Kesehatan       | Enter "Yes" instead of "Y"        | Row shows ERROR with      |
|          | value                                   |                                   | "Paid BPJS Kesehatan must |
|          |                                          |                                   | be Y or N"                |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-21    | Validation: Empty BPJS Kesehatan         | Leave column empty                | Row shows ERROR with      |
|          |                                          |                                   | "Paid BPJS Kesehatan is   |
|          |                                          |                                   | required"                 |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-22    | Validation: Invalid BPJS Ketenagakerjaan | Enter "True" instead of "Y"       | Row shows ERROR with      |
|          | value                                   |                                   | "Paid BPJS Ketenagakerjaan|
|          |                                          |                                   | must be Y or N"           |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-23    | Edit failed row and validate              | Edit cell in Failed section,      | Row moves to Success or   |
|          |                                          | click Validate                    | stays in Failed if still  |
|          |                                          |                                   | invalid                   |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-24    | Import all valid data                    | Click Import button              | Termination transactions   |
|          |                                          |                                   | created, employee status   |
|          |                                          |                                   | updated, toast shown      |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| TC-25    | Cancel import                            | Click Cancel button              | Dialog closes, no data    |
|          |                                          |                                   | imported                  |
+----------+------------------------------------------+-----------------------------------+---------------------------+

## Cross-Module Impact Test Cases

+----------+------------------------------------------+-----------------------------------+---------------------------+
| **Test   | **Scenario**                             | **Steps**                        | **Expected Result**       |
| ID**     |                                          |                                   |                           |
+==========+==========================================+===================================+===========================+
| CM-01    | Roster update after import               | Import termination, open Roster   | Employee removed from     |
|          |                                          | module                           | future roster schedules   |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| CM-02    | Salary component stopped                | Import termination, open Salary   | Components marked as      |
|          |                                          | Component for employee           | inactive, effective_end   |
|          |                                          |                                   | date = last_working_date  |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| CM-03    | Andal Connect sync                       | Import termination, attempt login | Login denied, message      |
|          |                                          | to AC as terminated employee     | "Akun Anda sudah tidak   |
|          |                                          |                                   | aktif"                    |
+----------+------------------------------------------+-----------------------------------+---------------------------+

## Edge Case Test Cases

+----------+------------------------------------------+-----------------------------------+---------------------------+
| **Test   | **Scenario**                             | **Steps**                        | **Expected Result**       |
| ID**     |                                          |                                   |                           |
+==========+==========================================+===================================+===========================+
| EC-01    | Large file (1000 rows)                   | Upload file with 1000 rows       | File processed correctly, |
|          |                                          |                                   | grid shows pagination     |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| EC-02    | Special characters in name               | Employee name with &, (), etc.    | Name saved correctly      |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| EC-03    | Date = Today                             | Enter today's date               | Valid, no warning         |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| EC-04    | Last Working Date = Date                 | Enter same date for both fields   | Valid, no error           |
+----------+------------------------------------------+-----------------------------------+---------------------------+
| EC-05    | All BPJS = Y, short notice period        | Both Y, Last Working = 5 days    | Warning: "BPJS dibayarkan |
|          |                                          | from Date                         | untuk periode kurang dari |
|          |                                          |                                   | 1 bulan"                  |
+----------+------------------------------------------+-----------------------------------+---------------------------+

# Note (Optional)

  --------------------------------------------------------------------------
   **No**  **Description**
  -------- -----------------------------------------------------------------
   1       Reference Number format is free text (not enforced to TRM/YYYY/NNNN
           format in this version)

   2       Cross-module impact (Roster, SalComp, AC) runs asynchronously after
           import commit

   3       No rollback capability for partial imports - all or nothing

   4       Import is processed in transaction - if any critical error occurs,
           entire import is rolled back
  --------------------------------------------------------------------------

# Supporting Documents (Optional)

  ------------------------------------------------------------------------
   **Title**                    **Reference**                     **Sprint**
  ---------------------------- --------------------------------- ------------
   Existing Termination        [[30639]](https://...)            Sprint 22
   Export Import Task
  ------------------------------------------------------------------------
