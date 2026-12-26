# EGLC Attendance MIS — Student Walkthrough (Every "What" & "Why")

Welcome! If you already know basic Power Query and Power Pivot (like promoting headers, simple merges, and `SUM()`), this guide walks you through **how and why** a real-world corporate MIS attendance workbook ([EGLC_MIS_Report.xlsx](file:///C:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/EGLC/Output/EGLC_MIS_Report.xlsx)) is architected from raw HRMS exports.

---

## 1. Why Raw HRMS Exports Cannot Be Used Directly

Inside [1.INPUT - EGLC](file:///C:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/EGLC/1.INPUT%20-%20EGLC), there are **12 separate monthly Excel files** (`202601` through `202611` plus `EGLC REPORT  PQ - 1.xlsx` for December), totaling **50,655 rows**. You cannot build management reports straight on those files because:

1. **Fragmented monthly files:** Management wants year-to-date trends AND individual month drill-downs in one place. Copy-pasting 12 workbooks manually every month invites human error and breaks when a new month's export drops into the folder.
2. **Metadata lives on separate tabs:** The export timestamp (`15-Dec-2026 12:15 PM`) and filter criteria sit on `Information` and `Filters` sheets, not inside `Sheet0`.
3. **Times are stored as text strings, and Night Shifts cross midnight:** `Shift Start Time` (`"08:00:00"`) and `Attendance Out Time` (`"08:17:00"`) are text in raw exports, and **2,183 rows** are Night Shifts where `Attendance Out Date` is the *next day*.
4. **No pre-calculated Late Coming (`LC`), Early Going (`EG`), or `Extra Hours` columns:** The raw export only gives scheduled vs. actual timestamps; management needs exact `hh:mm` durations and severity buckets.

---

## 2. Why We Filter Blank/Total Rows & Clean `WorkGroup Name`

- **Blank & Subtotal Rows:** ERP/HRMS exports often append blank rows or `"Total"` / `"Grand Total"` summary rows at the bottom. Filtering `[Employee Number] <> null and [Employee Number] <> "" and [Employee Number] <> "Grand Total" and [Employee Number] <> "Total"` prevents double-counting and type-conversion errors.
- **Blank `WorkGroup Name`:** In `SMJ_HO`, 304 rows for `Org Admin` have an empty string `""` in `WorkGroup Name`. Power Pivot **1-to-Many relationships** fail or produce confusing `(blank)` rows when a key column contains blanks/nulls, so we replace empty department names with `"(Unassigned)"`.
- **Trimming `Shift Code`:** Some codes like `' 8am to 5pm'` or `'9am to 7pm '` have leading/trailing spaces; `Text.Trim` stops identical labels from splitting into two separate slicer items.

---

## 3. Why We Compute `LC` / `EG` / `Extra` from `Date + Time` (and Ignore Misleading Flags)

### Why NOT trust `Attendance Remarks` (`NALC` / `NAEG`)?
In raw exports, `Attendance Remarks` contains codes like `NALC` (410 rows) and `NAEG` (1,019 rows). However, inspecting **ABHIK AICH** in November 2026 proves why relying on `Attendance Remarks` fails:
- On **06-11-2026**, `Shift Start Time = 09:30` and `Attendance In Time = 09:34` (4 minutes late), yet `Attendance Remarks` was `NA` (not `NALC`).
- On **16-11-2026**, `Attendance In Time = 09:51` (21 minutes late), and `Attendance Remarks` was `P` (not `NALC`).

Therefore, **we calculate `LC`, `EG`, and `Extra Hours` directly from the timestamps** (`13,864` LC rows, `4,575` EG rows, `24,378` Extra rows).

### Why check `Atte Status` (`Present` / `HalfDay`) first?
Across the dataset, **210 rows** have `Attendance Status` = `Rest Day`, `Holiday`, or `Absent` *while still having non-zero clock punches* (for example, someone swiping in on a Rest Day). Counting those against a regular shift would falsely flag employees as Late Coming or Early Going on their day off. Gating on `Atte Status = "Present" or Atte Status = "HalfDay"` (with non-`00:00:00` punches) keeps exception counts clean.

### Why combine `Date + Time` (`DateTime`) for Night Shifts?
Consider a Night Shift worker scheduled `14:00` to `02:00` (next day) who clocks out at `23:59` on the same evening:
- **Naive `Time - Time` subtraction:** `02:00 - 23:59` gives **`-21 hours 59 minutes`** (broken negative time!).
- **Combined `DateTime` subtraction:** `ShiftEndDT` detects `Shift End Time < Shift Start Time` and adds 1 day (`Date.AddDays([Atte In Date], 1) & [Shift End Time]`). Then `ShiftEndDT - AtteOutDT` accurately computes **`02:01` Early Going**!

### Why `LC Dur 1` and `LC Dur 2`?
`Details` splits Late Coming durations into `LC Dur 1` (Day Shift) and `LC Dur 2` (Night Shift), while `Late Hours` consolidates both into `LC Dur` for executive exception tracking.

---

## 4. Why `Reference` Is Used Instead of `Duplicate` in Power Query

We build **one** connection-only master query (`EGLC_Master`) that reads the folder, cleans types, and computes all DateTime columns. Then `Fact_Details`, `Fact_Early_Hours`, `Fact_Extra_Hours`, and `Fact_Late_Hours` **Reference** `EGLC_Master`:
- **Single source of truth:** If HR changes the late-grace threshold from `0` minutes to `5` minutes tomorrow, you edit **one** line in `EGLC_Master` and all 4 fact tables update automatically.
- **No connection-clutter or duplicated M logic:** Unlike `Duplicate`, `Reference` chains cleanly without copying 30 transformation steps 4 times.

---

## 5. Why Chronological Prefixes & Dimension Tables Are Essential

### Chronological Prefixes (`01. On Time`, `02. 1-15 Mins`, ..., `05. > 60 Mins` & `Month Sort`)
PivotTables and Slicers sort text **alphabetically** by default (`> 60 Mins` would sort before `1-15 Mins`, and `Apr-2026` would sort before `Jan-2026`!).
- Prefixing buckets with `01.`, `02.`, `03.` forces Slicers into exact severity order.
- Adding `Month Sort` (`YYYYMM`, e.g., `202601`..`202612`) forces `pt_Summary_Monthly` into true Jan–Dec chronological order.

### Why Power Pivot Star Schema & Dimension Tables (`Dim_Status`, `Dim_LC_Bucket`, `Dim_Employee`)?
1. **Complete Slicer Options on Filtered Subsets:** In `Fact_Late_Hours`, every row is late, so `"01. On Time"` never exists in that subset; similarly `Fact_Early_Hours` only has `Present` and `HalfDay` (never `Absent`, `Rest Day`, or `Holiday`). Putting `Dim_Status` (all 5 statuses) and `Dim_LC_Bucket` (all 5 buckets) on the **1-side** of a 1-to-Many relationship ensures Slicers always show the complete master menu.
2. **Choosing the Right Employee Key (`Name` vs `Employee Number`):** Data profiling revealed that `SOUMEN SANTRA` appears under **two** Employee Numbers (`E0063` and `E0559`). Keying `Dim_Employee` on distinct `Name` guarantees a valid 1-to-Many relationship without duplicate-key errors.

---

## 6. Why DAX `CALCULATE` & `DIVIDE` Beat Plain `SUM` / `COUNT`

- Plain `COUNT` cannot isolate `Present Days` (`34,182`) vs `Absent Days` (`8,249`) vs `LC Count` (`13,864`) in the same PivotTable side-by-side. **`CALCULATE(COUNTROWS(tbl_Details), ...)`** modifies the filter context per measure so every metric sits cleanly in one tabular PivotTable.
- **`Punctuality %` Edge Case Caught During Verification:** Initially dividing `([Present Days] - [LC Count]) / [Present Days]` produced **`-1.5%`** for `NBKS | ScP8AMTA` (`269` Present, `6` HalfDay, `273` LC — because HalfDay shifts can also be late!). Adding `[Half Days]` to the denominator (`DIVIDE(([Present Days] + [Half Days]) - [LC Count], [Present Days] + [Half Days], BLANK())`) corrected `NBKS | ScP8AMTA` to **`0.7%`** and prevented division-by-zero errors on `SMJ_HO` (`Org Admin`, 0 Present days).

---

## 7. Why `SUBTOTAL(9, ...)` + `Grand Totals OFF` + `INDEX/MATCH` + `NOW()`

- **`SUBTOTAL(9, ...)` + Grand Totals OFF:** On `Summary`, turning `Grand Totals OFF` on `pt_Summary_SiteDept` lets the top KPI cards use `=SUBTOTAL(9, D9:D38)` without double-counting a Grand Total row. Whenever you click any Slicer, the PivotTable shrinks/filters and the KPI cards recalculate immediately!
- **`INDEX/MATCH` on `tbl_Metadata`:** Pulling `"Report generated at " & INDEX(Data_Staging!$B:$B, MATCH("Report generated at", Data_Staging!$A:$A, 0))` keeps the HRMS extraction timestamp (`15-Dec-2026 12:15 PM`) dynamic instead of hardcoding text.
- **`TEXT(NOW(), "dd-mm-yyyy hh:mm")`:** Shows the exact date and time the Excel report was last recalculated/run.

---

## 8. Why `Stop If True` Must Be Unchecked in Conditional Formatting

On `Details`, `Atte Status` (`C2:C50656`) has 4 stacked rules (`Rest Day` cyan gradient, `Holiday` green gradient, `Absent` peach, `HalfDay` amber), each anchored to `=$C2="..."` (matching the active cell `C2` when applied so the row reference shifts down cleanly for `C3`, `C4`, etc.). Unchecking **Stop If True** (`StopIfTrue = False`) ensures Excel evaluates every formatting rule independently without silently short-circuiting later rules (especially when combined with Color Scales on `Summary`).

---

## 9. Why Each Slicer Exists for Management

| Slicer | Management Question It Answers |
|---|---|
| `Site Group` (`KDPA`, `AMTA`, `BRLI`, `HO`, `NBKS`) | Compare plant clusters (e.g., all KDPA units `U2`/`U3`/`U4` together) |
| `Site Code` | Drill into a specific plant unit (e.g., `SMJ_KDP_U2` vs `SMJ_KDP_U3`) |
| `Month` | Isolate a single payroll/attendance month (e.g., `Nov-2026`) |
| `Dept` (`WorkGroup Name`) | Spot chronic late-coming departments (e.g., `KOFFICE` at `19.3%` punctuality vs `ScMisc` at `96.4%`) |
| `Atte Status` | Separate full `Present` shifts from `HalfDay` early departures |
| `LC Bucket` / `EG Bucket` / `Extra Bucket` | Distinguish minor 1–15 min grace delays from > 60 min severe violations |
| `Employee Name` | Generate an individual employee audit sheet (e.g., `ABHIK AICH` in `Nov-2026`) |

---

## 10. Common Student Mistakes Checklist

- [ ] Subtracting `Attendance Out Time - Shift End Time` without dates (breaks all 2,183 Night Shift rows).
- [ ] Not checking `Atte Status` = `Present`/`HalfDay` before flagging `LC`/`EG` (falsely flags 210 `Rest Day`/`Holiday`/`Absent` punch rows).
- [ ] Leaving blank `""` in `WorkGroup Name` (`SMJ_HO`), breaking Power Pivot relationships.
- [ ] Using `Duplicate` instead of `Reference` in Power Query (4× maintenance burden).
- [ ] Forgetting `Month Sort` (`YYYYMM`) or bucket prefixes (`01.`, `02.`), causing alphabetical sorting (`Apr` before `Jan`).
- [ ] Leaving `Grand Totals ON` underneath a `SUBTOTAL(9, ...)` KPI formula (doubles all totals!).
- [ ] Writing Conditional Formatting formulas like `=$C$2="Holiday"` (locked row `$2` paints the whole column identically!) instead of `=$C2="Holiday"`.
- [ ] Leaving `Stop If True` checked across multiple Conditional Formatting rules.
