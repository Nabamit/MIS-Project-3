# EGLC Attendance MIS Report — Executive & Junior MIS User Manual (Pure Excel Menus)

This step-by-step manual shows how to build and operate [EGLC_MIS_Report.xlsx](file:///C:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/EGLC/Output/EGLC_MIS_Report.xlsx) using **only Excel Ribbon clicks and GUI wizards**—zero Power Query M code or manual programming required.

---

## 1. Plain-English Overview of the Input Data

Every month, HR exports an Excel workbook into [1.INPUT - EGLC](file:///C:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/EGLC/1.INPUT%20-%20EGLC) (12 files for Jan–Dec 2026, **50,655 daily attendance rows**). Each file has:
- **`Sheet0`**: The daily attendance log (15 columns).
- **`Information`**: Report title, organization name, and `Report generated at` timestamp (`15-Dec-2026 12:15 PM`).
- **`Filters`**: Export date range and employee category used in HRMS.

### Input Table Columns Explained in Plain English

| Column | What It Means in Business Terms |
|---|---|
| `Site Code` | Factory or office branch (`SMJ_AMTA`, `SMJ_KDP_U2`, `SMJ_KDP_U3`, `SMJ_KDP_U4`, `SMJ_BRLI`, `SMJ_HO`, `NBKS`) |
| `WorkGroup Name` | Employee's department (`SALES`, `KOFFICE`, `TLROOM`, `P8AMTA`, etc.) |
| `Employee Number` | Unique HR staff ID (`E0015`, `E0471`, etc.) |
| `Employee Name` | Full name of the employee (e.g., `ABHIK AICH`) |
| `Attendance In Date` | The calendar date the shift started |
| `Attendance Out Date` | The calendar date the employee punched out (next day for Night Shifts) |
| `Shift Type` | `Day Shift` or `Night Shift` |
| `Shift Code` | Text label of the shift timing (e.g., `9.30am to 6.30pm`) |
| `Shift Start Time` | Official start time of the shift |
| `Attendance In Time` | Actual biometric punch-in time (`00:00:00` if absent/holiday/rest day) |
| `Shift End Time` | Official end time of the shift |
| `Attendance Out Time` | Actual biometric punch-out time (`00:00:00` if absent/holiday/rest day) |
| `Attendance Status` | Daily status: `Present`, `HalfDay`, `Absent`, `Rest Day`, or `Holiday` |
| `Attendance Remarks` | Remarks logged in HRMS (`NA`, `P`, `#illness`, etc.) |
| `Leave Type` | Leave code (`NA`, `EL`, `SICK LEAVE`, `LWP`) |

---

## 2. Preparing Data via Excel Ribbon Menus (No Code Needed)

1. **Combine All Monthly Files:** Go to **Data → Get Data → From File → From Folder** → select `1.INPUT - EGLC` → click **Combine & Transform Data** → select `Sheet0` → click **OK**.
2. **Clean Rows & Blanks:**
   - Click the `Employee Number` filter dropdown → uncheck `(null)`, `(blank)`, `Total`, and `Grand Total`.
   - Select `WorkGroup Name` → **Transform → Replace Values** → replace blank `""` with `(Unassigned)`.
   - Select text columns → **Transform → Format → Trim** to strip extra spaces.
   - Set data types via column header icons: `Attendance In Date` / `Out Date` = **Date**; the 4 time columns = **Time**.
   - Double-click column headers to rename: `WorkGroup Name` → `Dept`, `Employee Name` → `Name`, `Attendance Status` → `Atte Status`, `Attendance In Date` → `Atte In Date`, `Attendance Out Date` → `Atte Out Date`, `Attendance In Time` → `Atte In Time`, `Attendance Out Time` → `Atte Out Time`, `Attendance Remarks` → `Remarks`, `Leave Type` → `Lea Type`.
3. **Add Helper Columns Using GUI Wizards:**
   - **Day & Month:** Select `Atte In Date` → **Add Column → Date → Name of Day** (shortened to `Mon`, `Tue`, etc.) and **Month** (`MMM-yyyy` + `YYYYMM` sort key).
   - **Site Group:** **Add Column → Conditional Column** → If `Site Code` *begins with* `SMJ_KDP` then `KDPA`; else if `SMJ_AMTA` then `AMTA`; else if `SMJ_BRLI` then `BRLI`; else if `SMJ_HO` then `HO`; else `Site Code`.
   - **Merge Date + Time:** Hold `Ctrl`, click `Atte In Date` then `Shift Start Time` → **Add Column → Merge Date & Time** (`ShiftStartDT`). Repeat for `AtteInDT`, `AtteOutDT`, and next-day-adjusted `ShiftEndDT`.
   - **Late (`LC`), Early (`EG`), Extra Flags & Durations:** Use **Add Column → Conditional Column** (checking `Atte Status` = `Present` or `HalfDay` and time `<> 00:00:00`) and **Add Column → Subtract Date/Time** to create `LC`, `EG`, `Extra`, `LC Dur 1`, `LC Dur 2`, `LC Dur`, `EG Dur`, `Extra Hours`, and minutes.
   - **Severity Buckets (`LC Bucket`, `EG Bucket`, `Extra Bucket`):** Use **Add Column → Conditional Column** to bucket minutes into `01. On Time`, `02. 1-15 Mins`, `03. 16-30 Mins`, `04. 31-60 Mins`, `05. > 60 Mins`.
4. **Save as Master & Branch Child Tables:**
   - Click **Home → Close & Load → Close & Load To… → Only Create Connection** (name it `EGLC_Master`).
   - Open **Queries & Connections** pane → Right-click `EGLC_Master` → **Reference** 4 times to create `Fact_Details`, `Fact_Early_Hours` (filter `EG = "EG"`), `Fact_Extra_Hours` (filter `Extra = "Extra"`), and `Fact_Late_Hours` (filter `LC = "LC"`).
   - Load each child query to its worksheet (`Details`, `Early Hours`, `Extra Hours`, `Late Hours`), and load `qMetadata` + the 6 Dimension tables (`Dim_Site`, `Dim_Dept`, `Dim_Month`, `Dim_Status`, `Dim_LC_Bucket`, `Dim_Employee`) to `Data_Staging` (then right-click `Data_Staging` tab → **Hide**).
5. **Build Star Schema in Power Pivot (How to Join All Tables Step by Step):**
   - Select each of the 10 tables (`4` Fact tables on their report tabs + `6` Dimension tables on `Data_Staging`) → press `Ctrl + T` (if not already a Table) → click **Power Pivot → Add to Data Model**.

#### Understanding Which Table Joins to Which Table (The Golden Rule)
If you ever feel confused about which table to connect to which in Power Pivot, follow **one simple rule**:
- **Fact Tables (Transaction Tables — Many `*` side):** `tbl_Details` (50,655 rows), `tbl_Early_Hours` (4,575 rows), `tbl_Extra_Hours` (24,378 rows), `tbl_Late_Hours` (13,864 rows). These have **repeated** employee names, dates, sites, and departments.
- **Dimension Tables (Lookup Lists — One `1` side):** `tbl_Dim_Site` (7 unique sites), `tbl_Dim_Dept` (20 unique depts), `tbl_Dim_Month` (12 unique months), `tbl_Dim_Status` (5 unique statuses), `tbl_Dim_LC_Bucket` (5 unique late buckets), `tbl_Dim_Employee` (192 unique names). These have **zero duplicates**.
- **Always join FROM a Fact Table (`*`) TO a Dimension Table (`1`).**
- **NEVER join a Fact Table directly to another Fact Table** (e.g., never join `tbl_Details` to `tbl_Early_Hours`). Because both tables link to the same Dimension tables (`tbl_Dim_Site`, `tbl_Dim_Month`, etc.), one Slicer on a Dimension table filters **all** Fact tables at once!

```text
                        ┌──────────────────────┐
                        │    tbl_Dim_Site (1)  │ [Site Code]
                        └──────────▲───────────┘
                                   │
   ┌──────────────────┐            │            ┌───────────────────────┐
   │ tbl_Dim_Dept (1) ├─────┐      │      ┌─────┤ tbl_Dim_Month (1)     │
   └──────────────────┘     │      │      │     └───────────────────────┘
        [Dept]              ▼      │      ▼            [Month]
                       ┌───────────────────────┐
                       │     FACT TABLES (*)   │
                       │  • tbl_Details        │
                       │  • tbl_Early_Hours    │
                       │  • tbl_Extra_Hours    │
                       │  • tbl_Late_Hours     │
                       └────▲──────▲──────▲────┘
                            │      │      │
          ┌─────────────────┘      │      └─────────────────┐
          │                        │                        │
┌─────────┴──────────┐  ┌──────────┴───────────┐  ┌─────────┴───────────┐
│ tbl_Dim_Status (1) │  │ tbl_Dim_Employee (1) │  │ tbl_Dim_LC_Bucket(1)│
│   [Atte Status]    │  │       [Name]         │  │    [LC Bucket]*     │
└────────────────────┘  └──────────────────────┘  └─────────────────────┘
  * tbl_Dim_LC_Bucket joins ONLY to tbl_Details and tbl_Late_Hours
```

#### Exact Table-by-Table Join Checklist (All 22 Relationships)

Create these **22 joins** using **either** method below:
- **Method A — Diagram View (Drag & Drop):** Click **Power Pivot → Manage → Diagram View**. Arrange the 6 `tbl_Dim_*` boxes at the top/sides and the 4 Fact tables in the center. Click the column name inside the **Fact table** and drag-and-drop it directly onto the matching column name inside the **Dimension table**.
- **Method B — Manage Relationships Dialog (Easiest if tables are off-screen):** In Power Pivot, click **Design → Manage Relationships → New…**. In the **Table** dropdown (top), pick the **Fact table**; highlight its join column. In the **Related Lookup Table** dropdown (bottom), pick the **Dimension table**; highlight its matching column, then click **OK**.

| Join # | Drag FROM (Fact Table — `*` Many) | Column in Fact Table | Join Type | Drop ONTO (Dimension Table — `1` One) | Column in Dimension Table |
|---:|---|---|---|---|---|
| 1 | `tbl_Details` | `Site Code` | `* → 1` | `tbl_Dim_Site` | `Site Code` |
| 2 | `tbl_Details` | `Dept` | `* → 1` | `tbl_Dim_Dept` | `Dept` |
| 3 | `tbl_Details` | `Month` | `* → 1` | `tbl_Dim_Month` | `Month` |
| 4 | `tbl_Details` | `Atte Status` | `* → 1` | `tbl_Dim_Status` | `Atte Status` |
| 5 | `tbl_Details` | `Name` | `* → 1` | `tbl_Dim_Employee` | `Name` |
| 6 | `tbl_Details` | `LC Bucket` | `* → 1` | `tbl_Dim_LC_Bucket` | `LC Bucket` |
| 7 | `tbl_Early_Hours` | `Site Code` | `* → 1` | `tbl_Dim_Site` | `Site Code` |
| 8 | `tbl_Early_Hours` | `Dept` | `* → 1` | `tbl_Dim_Dept` | `Dept` |
| 9 | `tbl_Early_Hours` | `Month` | `* → 1` | `tbl_Dim_Month` | `Month` |
| 10 | `tbl_Early_Hours` | `Atte Status` | `* → 1` | `tbl_Dim_Status` | `Atte Status` |
| 11 | `tbl_Early_Hours` | `Name` | `* → 1` | `tbl_Dim_Employee` | `Name` |
| 12 | `tbl_Extra_Hours` | `Site Code` | `* → 1` | `tbl_Dim_Site` | `Site Code` |
| 13 | `tbl_Extra_Hours` | `Dept` | `* → 1` | `tbl_Dim_Dept` | `Dept` |
| 14 | `tbl_Extra_Hours` | `Month` | `* → 1` | `tbl_Dim_Month` | `Month` |
| 15 | `tbl_Extra_Hours` | `Atte Status` | `* → 1` | `tbl_Dim_Status` | `Atte Status` |
| 16 | `tbl_Extra_Hours` | `Name` | `* → 1` | `tbl_Dim_Employee` | `Name` |
| 17 | `tbl_Late_Hours` | `Site Code` | `* → 1` | `tbl_Dim_Site` | `Site Code` |
| 18 | `tbl_Late_Hours` | `Dept` | `* → 1` | `tbl_Dim_Dept` | `Dept` |
| 19 | `tbl_Late_Hours` | `Month` | `* → 1` | `tbl_Dim_Month` | `Month` |
| 20 | `tbl_Late_Hours` | `Atte Status` | `* → 1` | `tbl_Dim_Status` | `Atte Status` |
| 21 | `tbl_Late_Hours` | `Name` | `* → 1` | `tbl_Dim_Employee` | `Name` |
| 22 | `tbl_Late_Hours` | `LC Bucket` | `* → 1` | `tbl_Dim_LC_Bucket` | `LC Bucket` |

> **Why don't `tbl_Early_Hours` and `tbl_Extra_Hours` connect to `tbl_Dim_LC_Bucket`?**  
> Because `tbl_Early_Hours` tracks Early Going (`EG Bucket`) and `tbl_Extra_Hours` tracks Overtime (`Extra Bucket`)—neither table has an `LC Bucket` column, so only `tbl_Details` and `tbl_Late_Hours` join to `tbl_Dim_LC_Bucket`.

> **Quick Check If a Join Fails:**  
> If Excel says *"The relationship cannot be created because each column contains duplicate values"*, it means you tried to join two Fact tables together, or your Dimension table still has duplicates (make sure **Remove Duplicates** was applied in Power Query on every `Dim_*` table, and blank `WorkGroup Name` was replaced with `(Unassigned)`).

6. **Create DAX Measures:**
   - In **Power Pivot → Measures → New Measure**, create the KPI measures (`Total Records`, `Present Days`, `Half Days`, `Absent Days`, `LC Count`, `Total LC Hrs`, `EG Count`, `Total EG Hrs`, `Extra Hrs Count`, `Total Extra Hrs`, `Net Hrs Variance`, `Punctuality %`).

---

## 3. Sheet-by-Sheet Guide (Complete Self-Contained Reference)

---

### Sheet 1: `Summary` (Executive MIS Dashboard)

1. **Sheet Header & Top KPI Bar Formulas/Totals:**
   - `A1`: `="Report generated at " & INDEX(Data_Staging!$B:$B, MATCH("Report generated at", Data_Staging!$A:$A, 0))` → **Report generated at 15-Dec-2026 12:15 PM**
   - `L1`: `="Last Run on - " & TEXT(NOW(), "dd-mm-yyyy hh:mm")` (Purple text)
   - KPI Cards (`Rows 4–5`, using `SUBTOTAL(9, ...)` over `pt_Summary_SiteDept`):
     - **Total Records (`A5`):** `=SUBTOTAL(9, D9:D38)` → **50,655**
     - **Present Days (`C5`):** `=SUBTOTAL(9, E9:E38)` → **34,182**
     - **Absent Days (`E5`):** `=SUBTOTAL(9, G9:G38)` → **8,249**
     - **Late Coming Hrs (`G5`):** `=SUBTOTAL(9, J9:J38)` → **6,804.05**
     - **Early Going Hrs (`I5`):** `=SUBTOTAL(9, L9:L38)` → **8,091.07**
     - **Extra Hours (`K5`):** `=SUBTOTAL(9, N9:N38)` → **18,102.33**
     - **Net Hrs Variance (`M5`):** `=SUBTOTAL(9, O9:O38)` → **3,207.22**
     - **Overall Punctuality % (`O5`):** `=IF((C5+SUBTOTAL(9,F9:F38))>0, ((C5+SUBTOTAL(9,F9:F38))-SUBTOTAL(9,I9:I38))/(C5+SUBTOTAL(9,F9:F38)), 0)` → **59.8%**

2. **Why This Sheet Was Created from the Input Data:**
   With 50,655 daily rows across 7 sites, 20 departments, and 12 months, executives cannot read raw daily logs to spot problem areas. `Summary` rolls up all attendance, late coming, early going, and extra hours into one interactive dashboard.

3. **Step-by-Step GUI Build & Formatting:**
   - **Insert → PivotTable → From Data Model** at `A8` (`pt_Summary_SiteDept`).
   - Drag `Site Group`, `Site Code`, `Dept` into **Rows**; drag all 13 measures into **Values**.
   - **Design → Report Layout → Show in Tabular Form** → **Repeat All Item Labels** → **Subtotals → Do Not Show Subtotals** → **Grand Totals → Off for Rows and Columns** → apply **Pivot Style Medium 9**.
   - Repeat at `A41` for `pt_Summary_Monthly` (`Month Sort`, `Month` in Rows; Grand Totals ON for Columns).
   - Select `Net Hrs Variance` (`O9:O38`) → **Home → Conditional Formatting → Color Scales → Red-White-Green**; select `Punctuality %` (`P9:P38`) → **Red-Yellow-Green Color Scale**.
   - **Page Layout → Orientation → Landscape → Width: 1 page, Height: 1 page**, Print Area `A1:P54`.

4. **Exact Slicers Added on `Summary`:**
   Click inside `pt_Summary_SiteDept` → **PivotTable Analyze → Insert Slicer**, then right-click each Slicer → **Report Connections** and check both `pt_Summary_SiteDept` and `pt_Summary_Monthly`:
   - `Site Group` (`KDPA`, `AMTA`, `BRLI`, `HO`, `NBKS`) — compare plant clusters.
   - `Site Code` (`NBKS`, `SMJ_AMTA`, `SMJ_BRLI`, `SMJ_HO`, `SMJ_KDP_U2`, `SMJ_KDP_U3`, `SMJ_KDP_U4`) — drill into specific units.
   - `Month` (2 cols: `Jan-2026`..`Dec-2026`) — isolate payroll months.
   - `Dept` (2 cols: 20 departments) — pinpoint departmental punctuality.
   - `Atte Status` (`Present`, `HalfDay`, `Absent`, `Rest Day`, `Holiday`) — filter by attendance type.
   - `LC Bucket` (`01. On Time`..`05. > 60 Mins`) — separate minor grace delays from chronic lateness.
   - `Employee Name` (3 cols: 192 employees) — inspect any individual employee's scorecard.

5. **Output Preview (Headers & Top 5 Rows of `pt_Summary_SiteDept`):**

| Site Group | Site Code | Dept | Total Records | Present Days | Half Days | Absent Days | Rest & Holiday | LC Count | Total LC Hrs | EG Count | Total EG Hrs | Extra Hrs Count | Total Extra Hrs | Net Hrs Variance | Punctuality % |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| `AMTA` | `SMJ_AMTA` | `AOFFICE` | 4,390 | 3,235 | 34 | 383 | 738 | 1,529 | 646.77 | 603 | 787.63 | 2,060 | 363.48 | -1,070.92 | 53.2% |
| `AMTA` | `SMJ_AMTA` | `APLASTIC` | 5,078 | 3,698 | 20 | 522 | 838 | 504 | 393.57 | 615 | 1,465.48 | 3,005 | 530.53 | -1,328.52 | 86.4% |
| `AMTA` | `SMJ_AMTA` | `CERAMIC` | 484 | 320 | 7 | 71 | 86 | 89 | 53.65 | 71 | 109.07 | 240 | 442.57 | 279.85 | 72.2% |
| `AMTA` | `SMJ_AMTA` | `MISC` | 18 | 14 | | 1 | 3 | 1 | 0.70 | | | 6 | 10.25 | 9.55 | 92.9% |
| `AMTA` | `SMJ_AMTA` | `P12AMTA` | 2,031 | 1,562 | 19 | 94 | 356 | 550 | 126.30 | 149 | 270.90 | 1,171 | 260.30 | -136.90 | 65.2% |

6. **Column-by-Column Description (`pt_Summary_SiteDept`):**
   - `Site Group`: Rolled-up plant group so KDPA units can be viewed together.
   - `Site Code`: Specific HRMS plant/office code.
   - `Dept`: Department name (`WorkGroup Name`) for accountability.
   - `Total Records`: Total scheduled calendar-day rows in the group.
   - `Present Days`: Count of full `Present` shifts.
   - `Half Days`: Count of `HalfDay` shifts.
   - `Absent Days`: Count of `Absent` days.
   - `Rest & Holiday`: Combined weekly `Rest Day` and `Holiday` count.
   - `LC Count`: Number of Late Coming occurrences.
   - `Total LC Hrs`: Sum of late arrival hours.
   - `EG Count`: Number of Early Going occurrences.
   - `Total EG Hrs`: Sum of early departure hours.
   - `Extra Hrs Count`: Number of shifts with post-shift overtime/extra minutes.
   - `Total Extra Hrs`: Sum of extra hours worked after shift end.
   - `Net Hrs Variance`: `Total Extra Hrs - Total LC Hrs - Total EG Hrs` (shows whether extra time offsets lost time).
   - `Punctuality %`: Percentage of worked shifts (`Present + HalfDay`) where the employee arrived on or before shift start.

---

### Sheet 2: `Details` (Full Attendance & EGLC Audit Log)

1. **Sheet Header & Top KPI Bar Formulas/Totals:**
   - The printable report starts directly at Row 1 (`A1:Q1`) to match `KDPA Details ABHIK AICH.pdf`.
   - Live KPI strip in `AG1:AJ2` (outside Print Area): `Visible Records = 50,655` (`=SUBTOTAL(3, B2:B50656)`), `Total LC Hrs = 6804:03` (`=SUBTOTAL(9, Y2:Y50656)`), `Total EG Hrs = 8091:04` (`=SUBTOTAL(9, Q2:Q50656)`), `Total Extra Hrs = 18102:20` (`=SUBTOTAL(9, X2:X50656)`). (Filtered to `ABHIK AICH` in `Nov-2026`: `30` rows, `LC = 00:25`, `EG = 03:46`, `Extra = 02:21`).

2. **Why This Sheet Was Created from the Input Data:**
   HR and plant supervisors need a complete day-by-day audit sheet showing every shift, punch, leave type, and late/early duration side-by-side—especially when verifying individual payroll or disciplinary cases.

3. **Step-by-Step GUI Build & Formatting:**
   - Load `Fact_Details` to `Details!A1`; select helper columns `R:AE`, right-click → **Hide**.
   - Select `A1:Q1`: Fill `#9BC2E6`, Calibri 10pt, Wrap Text ON, Row Height `43.5`.
   - Select `A1:Q50656`: **Home → Borders → All Borders**.
   - Select `A2:A50656` (`Dept`): **Format Cells → Fill → Fill Effects → Vertical Gradient** (`#FFFFFF` top to `#7030A0` purple bottom).
   - Format `D` & `F` as `dd-mm-yyyy`; `G:J` & `O:Q` as `hh:mm`.
   - Select `C2:C50656` → **Conditional Formatting → New Rule → Use a formula**:
     - `=$C2="Rest Day"` → Cyan vertical gradient (`#FFFFFF` to `#00B0F0`), **Stop If True unchecked**.
     - `=$C2="Holiday"` → Green vertical gradient (`#FFFFFF` to `#548235`), **Stop If True unchecked**.
     - `=$C2="Absent"` → Light peach `#FCE4D6`, **Stop If True unchecked**.
     - `=$C2="HalfDay"` → Light yellow `#FFF2CC`, **Stop If True unchecked**.
   - **Page Layout → Landscape → Fit 1 Page Wide**, Set Print Area `A1:Q50656`, Print Titles `$1:$1`.

4. **Exact Slicers Added on `Details` (`AG4+`):**
   Click inside `tbl_Details` → **Table Design → Insert Slicer**: `Site Group`, `Site Code`, `Month` (2 cols), `Dept` (2 cols), `Atte Status`, `LC Bucket`, and `Employee Name` (3 cols).

5. **Output Preview (Headers & Top 5 Rows of `tbl_Details`):**

| Dept | Name | Atte Status | Atte In Date | Day | Atte Out Date | Shift Start Time | Shift End Time | Atte In Time | Atte Out Time | Remarks | Lea Type | LC | EG | LC Dur 1 | LC Dur 2 | EG Dur |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| `MISC` | `ASHWINI MAHATO` | `Present` | `31-12-2026` | `Thu` | `31-12-2026` | `10:00` | `19:00` | `10:00` | `19:00` | `NA` | `NA` | | | | | |
| `SALES` | `RADHESHYAM JAISWAL` | `Present` | `31-12-2026` | `Thu` | `31-12-2026` | `10:00` | `19:00` | `10:00` | `19:00` | `NA` | `NA` | | | | | |
| `MISC` | `ASHWINI MAHATO` | `Present` | `30-12-2026` | `Wed` | `30-12-2026` | `10:00` | `19:00` | `10:00` | `19:00` | `NA` | `NA` | | | | | |
| `SALES` | `RADHESHYAM JAISWAL` | `Present` | `30-12-2026` | `Wed` | `30-12-2026` | `10:00` | `19:00` | `10:00` | `19:00` | `NA` | `NA` | | | | | |
| `MISC` | `ASHWINI MAHATO` | `Present` | `29-12-2026` | `Tue` | `29-12-2026` | `10:00` | `19:00` | `10:00` | `19:00` | `NA` | `NA` | | | | | |

6. **Column-by-Column Description (`tbl_Details` visible `A:Q`):**
   - `Dept`: Employee department (`WorkGroup Name`).
   - `Name`: Employee full name.
   - `Atte Status`: Daily status (`Present`, `HalfDay`, `Absent`, `Rest Day`, `Holiday`).
   - `Atte In Date`: Shift start date (`dd-mm-yyyy`).
   - `Day`: Three-letter weekday (`Mon`–`Sun`) to spot weekend/Monday patterns.
   - `Atte Out Date`: Punch-out date (critical for Night Shifts).
   - `Shift Start Time` / `Shift End Time`: Scheduled shift window (`hh:mm`).
   - `Atte In Time` / `Atte Out Time`: Actual biometric punches (`hh:mm`).
   - `Remarks`: HRMS remarks (`NA`, `P`, `#illness`, etc.).
   - `Lea Type`: Leave type (`NA`, `EL`, `SICK LEAVE`, `LWP`).
   - `LC` / `EG`: Flag (`"LC"` / `"EG"`) highlighting late arrivals or early departures.
   - `LC Dur 1` / `LC Dur 2`: Late coming duration split by Day Shift (`LC Dur 1`) and Night Shift (`LC Dur 2`).
   - `EG Dur`: Early going duration (`hh:mm`).

---

### Sheet 3: `Early Hours` (Early Going Exception Report)

1. **Sheet Header & Top KPI Bar Formulas/Totals:**
   - `A1`: `="Report generated at " & INDEX(Data_Staging!$B:$B, MATCH("Report generated at", Data_Staging!$A:$A, 0))` → **Report generated at 15-Dec-2026 12:15 PM**
   - `G1`: `="Last Run on - " & TEXT(NOW(), "dd-mm-yyyy hh:mm")` (Purple `#7030A0`)
   - `S1:T2` (outside Print Area): `Visible Records = 4,575` (`=SUBTOTAL(3, G3:G4577)`), `Total Hours = 8091:04` (`=SUBTOTAL(9, H3:H4577)`). (`ABHIK AICH` `Nov-2026`: `3` rows, `03:46`).

2. **Why This Sheet Was Created from the Input Data:**
   Only **4,575** of 50,655 rows involve leaving early. Isolating them into a focused portrait exception sheet lets managers review unauthorized early departures without sifting through 46,000 normal days.

3. **Step-by-Step GUI Build & Formatting:**
   - Load `Fact_Early_Hours` at `A2`; hide helper columns `K:Q`.
   - Format `A2:J2`: Fill `#5B9BD5`, White Bold wrapped text, Top Border `#2F75B5` (Medium), Row Height `46.5`.
   - Remove body borders; apply purple vertical gradient (`#FFFFFF` → `#7030A0`) to `A3:A4577`; bold columns `C`, `E`, `G`, `I`; format `C` as `dd-mm-yyyy` and `E`, `F`, `H` as `hh:mm`.
   - **Page Layout → Portrait → Fit 1 Page Wide**, Print Area `A1:J4577`, Print Titles `$1:$2`.

4. **Exact Slicers Added on `Early Hours` (`S4+`):**
   `Site Group`, `Site Code`, `Month` (2 cols), `Dept` (2 cols), `Atte Status` (`Present`, `HalfDay`), `EG Bucket` (`02. 1-30 Mins`, `03. 31-60 Mins`, `04. > 60 Mins`), and `Employee Name` (3 cols).

5. **Output Preview (Headers & Top 5 Rows of `tbl_Early_Hours`):**

| Dept | Atte Status | Atte In Date | Day | Shift End Time | Atte Out Time | Name | EG Dur | Remarks | Remarks 2 |
|---|---|---|---|---|---|---|---|---|---|
| `P12AMTA` | `HalfDay` | `14-12-2026` | `Mon` | `20:00` | `13:10` | `AMALENDU BARIK` | `06:50` | `NA` | |
| `ScP12AMTA` | `HalfDay` | `14-12-2026` | `Mon` | `20:00` | `13:29` | `AMAR MAITY, SCAMTA` | `06:31` | `NA` | |
| `TLROOM` | `Present` | `14-12-2026` | `Mon` | `20:00` | `19:01` | `AMIT KUMAR PANDA` | `00:59` | `NA` | |
| `P8AMTA` | `HalfDay` | `14-12-2026` | `Mon` | `20:00` | `13:01` | `ARCHANA DAS` | `06:59` | `NA` | |
| `APLASTIC` | `Present` | `14-12-2026` | `Mon` | `20:00` | `18:26` | `ASHOKE DAS` | `01:34` | `NA` | |

6. **Column-by-Column Description (`tbl_Early_Hours` visible `A:J`):**
   - `Dept`: Department name.
   - `Atte Status`: Distinguishes intentional `HalfDay` exits from full `Present` early departures.
   - `Atte In Date`: Date of the shift (`dd-mm-yyyy`).
   - `Day`: Weekday (`Mon`–`Sun`).
   - `Shift End Time`: Scheduled shift end (`hh:mm`).
   - `Atte Out Time`: Actual early punch-out (`hh:mm`).
   - `Name`: Employee name.
   - `EG Dur`: Minutes/hours left early (`ShiftEndDT - AtteOutDT`).
   - `Remarks`: System remarks from HRMS.
   - `Remarks 2`: Blank review column for HR/manager sign-off notes.

---

### Sheet 4: `Extra Hours` (Post-Shift Extra Hours Report)

1. **Sheet Header & Top KPI Bar Formulas/Totals:**
   - `A1`: `="Report generated at " & INDEX(Data_Staging!$B:$B, MATCH("Report generated at", Data_Staging!$A:$A, 0))` → **Report generated at 15-Dec-2026 12:15 PM**
   - `G1`: `="Last Run on - " & TEXT(NOW(), "dd-mm-yyyy hh:mm")` (Purple `#7030A0`)
   - `S1:T2` (outside Print Area): `Visible Records = 24,378` (`=SUBTOTAL(3, G3:G24380)`), `Total Hours = 18102:20` (`=SUBTOTAL(9, H3:H24380)`). (`ABHIK AICH` `Nov-2026`: `14` rows, `02:21`).

2. **Why This Sheet Was Created from the Input Data:**
   Tracking the **24,378** records where employees stayed beyond `Shift End Time` helps HR validate overtime claims, measure workload spikes, and offset minor late arrivals against extra time contributed.

3. **Step-by-Step GUI Build & Formatting:**
   - Load `Fact_Extra_Hours` at `A2`; hide helper columns `J:P`.
   - Format `A2:I2` identical to `Early Hours` (`#5B9BD5` fill, `#2F75B5` top border, white bold wrapped text, height `46.5`).
   - Apply purple vertical gradient to `A3:A24380`; bold columns `C`, `E`, `G`; format `C` as `dd-mm-yyyy` and `E`, `F`, `H` as `hh:mm`.
   - **Page Layout → Portrait → Fit 1 Page Wide**, Print Area `A1:I24380`, Print Titles `$1:$2`.

4. **Exact Slicers Added on `Extra Hours` (`S4+`):**
   `Site Group`, `Site Code`, `Month` (2 cols), `Dept` (2 cols), `Atte Status`, `Extra Bucket` (`02. 1-30 Mins`, `03. 31-60 Mins`, `04. > 60 Mins`), and `Employee Name` (3 cols).

5. **Output Preview (Headers & Top 5 Rows of `tbl_Extra_Hours`):**

| Dept | Atte Status | Atte In Date | Day | Shift End Time | Atte Out Time | Name | Extra Hours | Remarks |
|---|---|---|---|---|---|---|---|---|
| `SALES` | `Present` | `14-12-2026` | `Mon` | `18:30` | `18:32` | `ABHIK AICH` | `00:02` | `NA` |
| `KOFFICE` | `Present` | `14-12-2026` | `Mon` | `19:00` | `19:02` | `ASHOK KUMAR DAS` | `00:02` | `NA` |
| `TLROOM` | `Present` | `14-12-2026` | `Mon` | `18:00` | `18:04` | `BISWAJIT MANDAL TR` | `00:04` | `NA` |
| `TLROOM` | `Present` | `14-12-2026` | `Mon` | `17:30` | `18:02` | `DHANANJAY KUMAR` | `00:32` | `NA` |
| `ScMisc` | `Present` | `14-12-2026` | `Mon` | `19:00` | `19:01` | `MADHUSUDAN KUNDU, SCKDPA` | `00:01` | `NA` |

6. **Column-by-Column Description (`tbl_Extra_Hours` visible `A:I`):**
   - `Dept`: Department name.
   - `Atte Status`: `Present` or `HalfDay`.
   - `Atte In Date`: Date of the shift (`dd-mm-yyyy`).
   - `Day`: Weekday (`Mon`–`Sun`).
   - `Shift End Time`: Scheduled shift end (`hh:mm`).
   - `Atte Out Time`: Actual punch-out (`hh:mm`).
   - `Name`: Employee name.
   - `Extra Hours`: Time worked past shift end (`AtteOutDT - ShiftEndDT`).
   - `Remarks`: HRMS remarks (`NA`, `P`, etc.).

---

### Sheet 5: `Late Hours` (Late Coming Exception Report)

1. **Sheet Header & Top KPI Bar Formulas/Totals:**
   - `A1`: `="Report generated at " & INDEX(Data_Staging!$B:$B, MATCH("Report generated at", Data_Staging!$A:$A, 0))` → **Report generated at 15-Dec-2026 12:15 PM**
   - `G1`: `="Last Run on - " & TEXT(NOW(), "dd-mm-yyyy hh:mm")` (Purple `#7030A0`)
   - `S1:T2` (outside Print Area): `Visible Records = 13,864` (`=SUBTOTAL(3, G3:G13866)`), `Total Hours = 6804:03` (`=SUBTOTAL(9, H3:H13866)`). (`ABHIK AICH` `Nov-2026`: `2` rows, `00:25`).

2. **Why This Sheet Was Created from the Input Data:**
   With **13,864** late arrivals across the year, HR needs a dedicated disciplinary and punctuality sheet showing exact arrival delays (`LC Dur`) vs. shift start times (`Start Time`).

3. **Step-by-Step GUI Build & Formatting:**
   - Load `Fact_Late_Hours` at `A2`; hide helper columns `K:Q`.
   - Format `A2:J2` identical to `Early Hours` (`#5B9BD5` fill, `#2F75B5` top border, white bold wrapped text, height `46.5`).
   - Apply purple vertical gradient to `A3:A13866`; bold columns `C`, `E`, `G`, `I`; format `C` as `dd-mm-yyyy` and `E`, `F`, `H` as `hh:mm`.
   - **Page Layout → Portrait → Fit 1 Page Wide**, Print Area `A1:J13866`, Print Titles `$1:$2`.

4. **Exact Slicers Added on `Late Hours` (`S4+`):**
   `Site Group`, `Site Code`, `Month` (2 cols), `Dept` (2 cols), `Atte Status`, `LC Bucket` (`02. 1-15 Mins`, `03. 16-30 Mins`, `04. 31-60 Mins`, `05. > 60 Mins`), and `Employee Name` (3 cols).

5. **Output Preview (Headers & Top 5 Rows of `tbl_Late_Hours`):**

| Dept | Atte Status | Atte In Date | Day | Start Time | Atte In Time | Name | LC Dur | Remarks | Remarks 2 |
|---|---|---|---|---|---|---|---|---|---|
| `SALES` | `Present` | `14-12-2026` | `Mon` | `09:30` | `09:33` | `ABHIK AICH` | `00:03` | `NA` | |
| `P12AMTA` | `HalfDay` | `14-12-2026` | `Mon` | `08:00` | `08:03` | `AMALENDU BARIK` | `00:03` | `NA` | |
| `ScP12AMTA` | `HalfDay` | `14-12-2026` | `Mon` | `08:00` | `08:05` | `AMAR MAITY, SCAMTA` | `00:05` | `NA` | |
| `TLROOM` | `Present` | `14-12-2026` | `Mon` | `08:00` | `09:11` | `AMIT KUMAR PANDA` | `01:11` | `NA` | |
| `P8AMTA` | `HalfDay` | `14-12-2026` | `Mon` | `08:00` | `08:03` | `ARCHANA DAS` | `00:03` | `NA` | |

6. **Column-by-Column Description (`tbl_Late_Hours` visible `A:J`):**
   - `Dept`: Department name.
   - `Atte Status`: `Present` or `HalfDay`.
   - `Atte In Date`: Date of the shift (`dd-mm-yyyy`).
   - `Day`: Weekday (`Mon`–`Sun`).
   - `Start Time`: Official shift start time (`hh:mm`).
   - `Atte In Time`: Actual late punch-in time (`hh:mm`).
   - `Name`: Employee name.
   - `LC Dur`: Exact delay after shift start (`AtteInDT - ShiftStartDT`).
   - `Remarks`: HRMS remarks (`NA`, `P`, `#traffic jam`, etc.).
   - `Remarks 2`: Blank column for HR/manager follow-up notes.
