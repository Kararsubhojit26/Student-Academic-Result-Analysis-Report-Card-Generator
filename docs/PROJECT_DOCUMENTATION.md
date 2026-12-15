# Student Academic Result Analysis & Report Card Generator

**Project documentation**
Authors: Subhojit Karar, B.Tech CSE (2022–2026), Durgapur Institute of Advanced Technology and Management (DIATM), and Kumar Shaurya, B.Tech CSE, ICFAI University  
Repository: github.com/Kararsubhojit26/Student-Academic-Result-Analysis-Report-Card-Generator  
File: `Student_Academic_Result_Analysis_and_Report_Card.xlsx`

---

## 1. What this project is

This is an Excel workbook that takes a messy list of 150 students, cleans it, calculates every result, prints a university-style grade card for any student, and shows the whole class on a one-page dashboard.

I built it around the MAKAUT (Maulana Abul Kalam Azad University of Technology, West Bengal) grade card format: subject code, letter grade, grade points, credits, credit points, SGPA and semester result.

**What you can do with it**

- Type an admission number and get that student's full grade card.
- Pick a class from a drop-down and see every KPI and chart on the dashboard change.
- Add up to 300 students without touching a formula.

**Headline numbers from the data (all 150 students)**

| Measure | Value |
|---|---|
| Students | 150 (B.Tech CSE 38, IT 38, EE 37, ME 37) |
| Passed / Failed | 129 / 21 (pass rate 86.0%) |
| Average SGPA | 7.24 (lowest 4.42, highest 9.21) |
| Average attendance | 80.9% |
| Top ranker | Jyoti Nautiyal, B.Tech IT, SGPA 9.21 |

**Pass rate by class**

| Class | Students | Passed | Pass rate |
|---|---|---|---|
| B.Tech CSE | 38 | 35 | 92.1% |
| B.Tech IT | 38 | 34 | 89.5% |
| B.Tech EE | 37 | 32 | 86.5% |
| B.Tech ME | 37 | 28 | 75.7% |

The project was also presented as a 15-slide deck, included in `docs/presentation/`.

## 2. Why I built it

A result sheet looks simple until you open the raw file. The data I started with had names in capitals and lower case, marks stored as text, attendance written three different ways and the same class typed eleven different ways. Nothing could be calculated from it directly. So the project had two parts: first make the data trustworthy, then build the result logic on top of it.

## 3. Workbook structure

| Sheet | Purpose | Formulas |
|---|---|---|
| `Raw_Data` | The original 150 rows, left untouched | none |
| `Clean_Data` | Cleaned values, 6 data-validation rules, room for 300 students | none (values) |
| `Rating` | Settings: grade scale, subject master (codes, credits), program master, star rating, report settings | 15 |
| `ReportCard` | Printable grade card plus a control panel (J:K, not printed) | 90 |
| `Final_Data_Sheet` | The record sheet: totals, SGPA, result, rank for every student | 6,318 |
| `Analysis` | The dashboard: 10 charts, KPI cards, class filter | 2,333 |

How data moves: `Raw_Data` → cleaning → `Clean_Data` → `Final_Data_Sheet` → `ReportCard` and `Analysis`. All grading rules sit in `Rating`, so a rule is changed in one place only.

## 4. Data cleaning

### 4.1 What was wrong

![Data cleaning overview](screenshots/detail/01_Data_Cleaning_Overview.png)

I did not trust the data, so I first counted the problems cell by cell. Of the 2,100 cells in `Raw_Data`:

| Problem | Cells | Fix |
|---|---|---|
| Extra spaces (leading, trailing, double) | 1,388 | `TRIM` |
| Non-breaking spaces (copied from web/PDF) | 102 | `SUBSTITUTE(…,CHAR(160)," ")` |
| Wrong capitalisation in names | 206 | `PROPER` |
| Numbers stored as text (IDs, marks) | 771 | `VALUE` |
| Attendance as text ("70%" or "85") | 105 | `SUBSTITUTE` + `VALUE` ÷ 100 |
| Class & Section in 11 different spellings | 95 | `INDEX` + `MATCH` on the Program Master |
| Phone numbers with "-" or spaces | 79 | `SUBSTITUTE` |
| Blank cells | 30 | typed by hand |

The non-breaking space was the sneaky one. `TRIM` does not remove it, so a name like `rajesh¤bisht` looks fine but a lookup on it fails. I had to find it with `CHAR(160)`.

### 4.2 How I cleaned each column

Formulas were written against `Raw_Data` and filled down. The cleaned result lives in `Clean_Data` as plain values.

![Cleaning formulas, text columns](screenshots/detail/03_Cleaning_Formulas_Text_Columns.png)

![Cleaning formulas, number columns](screenshots/detail/04_Cleaning_Formulas_Number_Columns.png)

| Column | Formula (for the first data row) |
|---|---|
| Admission No. | `=VALUE(TRIM(SUBSTITUTE(Raw_Data!A2,CHAR(160)," ")))` |
| Student / Father's / Mother's name | `=PROPER(TRIM(SUBSTITUTE(Raw_Data!B2,CHAR(160)," ")))` |
| Address | `=SUBSTITUTE(TRIM(SUBSTITUTE(Raw_Data!E2,CHAR(160)," "))," ,",",")` |
| Class & Section | `=INDEX(Rating!$I$25:$I$28,MATCH(UPPER(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM(Raw_Data!F2),".","")," ",""),"-","")),Rating!$J$25:$J$28,0))` |
| Contact No. | `=SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(Raw_Data!G2,CHAR(160),"")," ",""),"-","")` |
| Attendance | `=IF(ISNUMBER(Raw_Data!H2),Raw_Data!H2,VALUE(SUBSTITUTE(TRIM(Raw_Data!H2),"%",""))/100)` |
| Marks (6 subjects) | `=VALUE(TRIM(Raw_Data!I2))` |

For the class column I did not write 11 `IF` conditions. The Program Master on the `Rating` sheet already stores a clean key for each class (dots, spaces and hyphens removed, upper case). I build the same key from the raw text and look it up, so all eleven spellings end up as one of `B.Tech CSE / IT / EE / ME`.

### 4.3 Row by row

The ten images below show every one of the 150 rows, Raw_Data on top and Clean_Data below. Stray spaces are shown as orange dots, non-breaking spaces as pink ¤, changed cells in amber, and the cleaning steps used for the row on the right.

| Part | Records | Image |
|---|---|---|
| 1 | 1–15 | ![](screenshots/detail/02_Cleaning_Rows_Part01_of_10.png) |
| 2 | 16–30 | ![](screenshots/detail/02_Cleaning_Rows_Part02_of_10.png) |
| 3 | 31–45 | ![](screenshots/detail/02_Cleaning_Rows_Part03_of_10.png) |
| 4 | 46–60 | ![](screenshots/detail/02_Cleaning_Rows_Part04_of_10.png) |
| 5 | 61–75 | ![](screenshots/detail/02_Cleaning_Rows_Part05_of_10.png) |
| 6 | 76–90 | ![](screenshots/detail/02_Cleaning_Rows_Part06_of_10.png) |
| 7 | 91–105 | ![](screenshots/detail/02_Cleaning_Rows_Part07_of_10.png) |
| 8 | 106–120 | ![](screenshots/detail/02_Cleaning_Rows_Part08_of_10.png) |
| 9 | 121–135 | ![](screenshots/detail/02_Cleaning_Rows_Part09_of_10.png) |
| 10 | 136–150 | ![](screenshots/detail/02_Cleaning_Rows_Part10_of_10.png) |

### 4.4 The 30 blank cells

No formula can invent a missing address or a missing mark, so I entered those values myself and marked them in yellow. Three of them are admission numbers (149, 208, 218) which continue the running sequence. Because some of these are marks, they do affect SGPA, so I list them openly:

![Blank cells filled](screenshots/detail/05_Cleaning_Blank_Fills.png)

### 4.5 Keeping it clean: data validation

`Clean_Data` has six validation rules (unique numeric admission number, name length, address length, 10-character contact, attendance 0–1, marks 0–100), each with an error message.

![Data validation rules](screenshots/detail/06_Cleaning_Data_Validation_Rules.png)

### 4.6 Checking the cleaning

I rebuilt the formulas on a copy of `Raw_Data` and compared them with `Clean_Data`. All 2,070 non-blank cells matched exactly, with 0 differences. The 30 blanks are the manual entries above.

## 5. Grading logic (the `Rating` sheet)

Everything that is a rule lives here so nothing is hard-coded in a formula.

- **10-point grade scale** (used with `LOOKUP`): 0 → F (0 points), 40 → D (5), 50 → C (6), 60 → B (7), 70 → A (8), 80 → E (9), 90 → O (10).
- **Subject master:** six subjects with code, credits and max marks. DSA is 4 credits, the other five are 3 credits each, so 19 credits and 600 marks in total.
- **Program master:** class list, lookup key, branch code, and the full program title printed on the card.
- **Star rating on SGPA:** 0 → 1 star, 5 → 2, 6 → 3, 7.5 → 4, 9 → 5.
- **Report settings:** institution, exam title, semester label, pass marks (40), minimum attendance (75%), place and date of issue, QR and barcode numbers.

![Control panel and grade tables](screenshots/detail/12_ReportCard_Control_Panel_and_Grade_Scale.png)

**SGPA** = Σ(grade points × credits) ÷ Σ credits, rounded to 2 places. A student **fails** the semester if any subject is below 40 (grade F). **Rank** counts students with a higher SGPA, plus students with the same SGPA but higher total marks, plus one.

## 6. Record sheet (`Final_Data_Sheet`)

This is the engine. It pulls each student from `Clean_Data` and calculates total, percentage, credit points, SGPA, backlogs, result, overall grade, rank, section rank, stars and a unique sort key. Both the Report Card and the dashboard read from here.

![Record sheet formulas](screenshots/detail/18_Record_Sheet_Formulas.png)

A neat part is the credit-point column: one `SUMPRODUCT` multiplies the credit row by the `LOOKUP`-ed grade points of all six subjects together, so there are no helper columns per subject.

## 7. Report Card

### 7.1 How it works

I type an admission number in `K3` of the control panel. `K6` finds its row in `Clean_Data` with `MATCH`. Every other cell uses `VLOOKUP` (student details) or `LOOKUP` (grades) and is wrapped in `IF($K$6="","",…)`, so an unknown number gives a blank card instead of #N/A errors. The marks column finds its field with `MATCH` on the header row instead of a typed column number.

![Report card, student 125](screenshots/detail/07_ReportCard_Sheet_Screenshot.png)

### 7.2 Which formula is where

![Report card formula map](screenshots/detail/08_ReportCard_Formula_Map.png)

| # | Block | Cells | Formulas |
|---|---|---|---|
| 1 | Exam title, QR, barcode | B9, G9, B11 | reads Rating settings |
| 2 | Student details | B12:E16 | `VLOOKUP` on admission no. |
| 3 | Program | B17 | `VLOOKUP` inside `VLOOKUP` |
| 4 | Institution | B18 | text join with `Rating!C27` |
| 5 | Subject code, name, credits | B21:C26, F21:F26 | from Subject Master |
| 6 | Letter grade, points | D21:E26 | `LOOKUP` on marks |
| 7 | Credit points, totals | G21:G26, F27, G27 | product, `SUM` |
| 8 | SGPA, semester result | B29, B30 | `ROUND`, `COUNTIF` |
| 9 | Marks, %, overall grade | B32, D32, B33 | `SUM`, `LOOKUP` |
| 10 | Attendance and status | D33, B34 | `VLOOKUP`, `IF` |
| 11 | Class rank | D34 | `VLOOKUP` on Record sheet |
| 12 | Behaviour and performance stars | D35:F36 | `REPT`, `INDEX`, `LOOKUP` |
| 13 | Auto remark | B37 | `INDEX`, `MATCH`, `MAX`, `MIN` |
| 14 | Place and date | B39 | `TEXT` |

### 7.3 Formula details

![Student details formulas](screenshots/detail/09_ReportCard_Formulas_1_Student_Details.png)

![Marks, grades and credit points](screenshots/detail/10_ReportCard_Formulas_2_Marks_Grades_Points.png)

![Result, rank and remarks](screenshots/detail/11_ReportCard_Formulas_3_Result_Summary_Rank_Remarks.png)

**Worked example (Admission No. 125, Sagar Panwar):** marks 98, 80, 96, 59, 77, 59 → total 469 / 600 (78.17%). Grades O, E, O, C, A, C → points 10, 9, 10, 6, 8, 6. Credit points = 40 + 27 + 30 + 18 + 24 + 18 = 157. SGPA = 157 ÷ 19 = 8.26. No F, so the result is P. Rank 25 of 150. Attendance 66% is below 75%, so the card says "Shortage".

## 8. Dashboard (`Analysis` sheet)

### 8.1 Layout

![Dashboard](screenshots/detail/13_Dashboard_Screenshot.png)

The header shows Students, Passed and Pass %. On the left are the filter and three KPI boxes (SGPA, total marks, attendance), each with average, minimum and maximum. The rest is ten charts and a Top 5 table (12 visuals in total, counting the KPI sidebar). The drop-down in `D11` filters everything by class.

### 8.2 How the filter works

`D11` is a list drop-down. `DW4` turns "All" into the wildcard `*`, so one set of `COUNTIFS` / `AVERAGEIFS` formulas serves both "All" and a single class. Charts do not read the Record sheet directly; they read small tables in hidden columns `DV:EL` on the same sheet.

![Dashboard formula map](screenshots/detail/14_Dashboard_Formula_Map.png)

### 8.3 Formula details

![KPIs and filter](screenshots/detail/15_Dashboard_Formulas_1_KPIs_Filter.png)

![Chart data tables](screenshots/detail/16_Dashboard_Formulas_2_Chart_Data.png)

![Pass/fail, grades, heat table, top 5](screenshots/detail/17_Dashboard_Formulas_3_Charts_Ranks_Grades.png)

![Chart to data map](screenshots/detail/19_Dashboard_Chart_Data_Map.png)

For the scatter chart, a student outside the filter returns `NA()`. Charts skip #N/A, so those dots disappear. For the Top 5, I add a tiny row-based number to SGPA × 10000 + total marks so every student has a unique key, then `LARGE`, `MATCH` and `INDEX` pick the 1st to 5th.

## 9. Excel functions used

| Category | Functions |
|---|---|
| Lookup & reference | `VLOOKUP`, `LOOKUP`, `INDEX`, `MATCH`, `ROW` |
| Logical | `IF`, `IFERROR`, `AND`, `OR` |
| Statistical | `AVERAGE`, `AVERAGEIFS`, `COUNT`, `COUNTIF`, `COUNTIFS`, `MAX`, `MIN`, `LARGE` |
| Math | `SUM`, `SUMPRODUCT`, `ROUND` |
| Text | `UPPER`, `SUBSTITUTE`, `LEFT`, `RIGHT`, `MID`, `LEN`, `FIND`, `TEXT`, `REPT` |
| Information | `ISNUMBER`, `NA` |
| Date | `TEXT(date,"d mmmm, yyyy")` for the issue date |
| Cleaning (used on Raw_Data) | `TRIM`, `PROPER`, `VALUE`, `CHAR`, `SUBSTITUTE` |

Also used: Data Validation (lists and custom rules), Conditional Formatting (colour scale, fail highlighting), and 10 native charts.

## 10. Testing

- **Cleaning:** 2,070 of 2,070 non-blank cells reproduced exactly by formulas.
- **Results:** I recalculated total marks, SGPA, backlogs and rank for all 150 students outside Excel. Every value matched the workbook (0 differences).
- **Dashboard numbers:** 129 passed, 86% pass rate, average SGPA 7.24, minimum 4.42, maximum 9.21 all matched the recalculation.
- **Report card:** worked example in 7.3 checked by hand.

## 11. Things to know / limitations

- `Clean_Data` holds values, not formulas. If `Raw_Data` changes, the cleaning has to be run again.
- The 30 hand-entered cells (section 4.4) are not derived from anything. Marks among them change those students' SGPA.
- "Student's Behaviour" on the card is a manual 1–5 choice (`K4`), not data-driven.
- Attendance shortage is shown but does not change pass or fail.
- Two grade scales exist. Subjects use the university scale (O, E, A, B, C, D, F) and the overall grade on percentage uses another (A1 to E). The letter **E** means *Excellent* in the first and *lowest band* in the second. The dashboard's "Students by Letter Grade" chart uses the second scale.
- The attendance-vs-SGPA scatter shows up to 250 students, while the formulas support up to 300.
- `#N/A` values in the hidden chart-data columns are intentional. They keep unused or filtered-out rows off the scatter chart.
- If the class names on `Rating` change, the class filter list on `Analysis` (Data Validation) must be updated too.
- Student names and details in the sample data are fictional.
- The screenshots in this document were rendered from the workbook, so fonts and chart styling may differ slightly from Excel on screen.

## 12. How to use

1. Open `Student_Academic_Result_Analysis_and_Report_Card.xlsx`.
2. **Report card:** go to `ReportCard`, type an admission number in `K3`, choose a behaviour rating in `K4`, print the area A1:H40.
3. **Dashboard:** go to `Analysis`, click the box in `D11` and pick a class.
4. **Add students:** enter them in `Clean_Data` from row 3 (up to row 302). Validation rules will check each entry.
5. **Change rules:** edit grade scale, credits, pass marks or institution details on `Rating`.

## 13. Future work

- Put the cleaning steps into a Power Query so new raw files clean themselves.
- Add a batch export of all report cards to PDF.
- Add a semester-wise CGPA.
