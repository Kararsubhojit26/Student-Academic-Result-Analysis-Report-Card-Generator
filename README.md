<div align="center">

# Student Academic Result Analysis & Report Card Generator

**An Excel workbook that cleans raw student data, computes SGPA and results, prints MAKAUT-style grade cards and presents the whole class on an interactive dashboard.**

![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?logo=microsoftexcel&logoColor=white)
![Students](https://img.shields.io/badge/records-150-1d3d73)
![Formulas](https://img.shields.io/badge/formulas-8%2C756-1d3d73)
![Charts](https://img.shields.io/badge/charts-10-1d3d73)
![Verified](https://img.shields.io/badge/results%20verified-150%2F150-2f9e44)

</div>

<table align="center">
<tr>
<td valign="top" width="38%"><img src="docs/screenshots/04_grade_card.png" alt="Report card"></td>
<td valign="top" width="62%"><img src="docs/screenshots/06_dashboard_all_classes.png" alt="Dashboard"></td>
</tr>
</table>

---

## Table of contents

1. [Overview](#overview)
2. [Key features](#key-features)
3. [Results snapshot](#results-snapshot)
4. [How it works](#how-it-works)
5. [Workbook structure](#workbook-structure)
6. [Getting started](#getting-started)
7. [Data cleaning](#data-cleaning)
8. [Calculation rules](#calculation-rules)
9. [Report card](#report-card)
10. [Dashboard](#dashboard)
11. [Excel features used](#excel-features-used)
12. [Quality assurance](#quality-assurance)
13. [Screenshots](#screenshots)
14. [Known limitations](#known-limitations)
15. [Roadmap](#roadmap)
16. [Documentation](#documentation)
17. [Authors](#authors)

---

## Overview

Result processing usually starts with an inconsistent spreadsheet. The source data for this project contained stray and hidden spaces, mixed capitalisation, numbers stored as text, attendance in three formats and the same class written in eleven ways. None of it could be calculated reliably.

This project solves it end to end:

- **Prepare:** clean and validate the raw records.
- **Calculate:** compute totals, grade points, SGPA, result, backlogs and rank from one rules sheet.
- **Present:** generate a printable grade card for any admission number and a filterable class dashboard.

The grade card follows the layout of the MAKAUT (Maulana Abul Kalam Azad University of Technology, West Bengal) grade card.

## Key features

| Area | What it does |
|---|---|
| **Data cleaning** | Fixes spaces, non-breaking spaces, capitalisation, text-numbers, attendance formats, class names and phone numbers |
| **Data validation** | Six rules on `Clean_Data` (unique numeric ID, name, address, contact, attendance 0–1, marks 0–100) |
| **Rule-driven grading** | Grade scale, credits, pass mark and attendance limit live on one `Rating` sheet |
| **Grade card** | Enter an admission number; details, grades, SGPA, rank, stars and an auto-written remark fill in |
| **Dashboard** | KPI cards, 10 charts and a Top 5 table, driven by a class drop-down |
| **Scalable** | Capacity for 300 students without editing formulas |

## Results snapshot

Computed from the 150-student sample dataset.

| Measure | Value |
|---|---|
| Students | 150 (B.Tech CSE 38, IT 38, EE 37, ME 37) |
| Passed / Failed | 129 / 21 (86.0% pass rate) |
| Average SGPA | 7.24 (minimum 4.42, maximum 9.21) |
| Average attendance | 80.9% |
| Top ranker | Jyoti Nautiyal, B.Tech IT, SGPA 9.21 |

| Class | Students | Passed | Pass rate |
|---|---:|---:|---:|
| B.Tech CSE | 38 | 35 | 92.1% |
| B.Tech IT | 38 | 34 | 89.5% |
| B.Tech EE | 37 | 32 | 86.5% |
| B.Tech ME | 37 | 28 | 75.7% |

## How it works

```mermaid
flowchart LR
    A[Raw_Data] -->|cleaning| B[Clean_Data]
    B --> C[Final_Data_Sheet<br/>record sheet]
    C --> D[ReportCard]
    C --> E[Analysis<br/>dashboard]
    R[(Rating<br/>rules)] -.-> C
    R -.-> D
    R -.-> E
```

All grading rules are stored once in `Rating`. Changing a rule there updates the record sheet, every grade card and the dashboard.

## Workbook structure

| Sheet | Purpose | Formula cells |
|---|---|---|
| `Raw_Data` | Original 150 records, kept untouched | none |
| `Clean_Data` | Cleaned values, validation rules, rows 3–302 | none (values) |
| `Rating` | Grade scale, subject master, program master, star scale, report settings | 15 |
| `ReportCard` | Printable grade card and control panel (`J:K`) | 90 |
| `Final_Data_Sheet` | Totals, SGPA, result, rank for every student | 6,318 |
| `Analysis` | Dashboard with class filter and chart data tables | 2,333 |

**Repository layout**

```
.
├── Student_Academic_Result_Analysis_and_Report_Card.xlsx   # the workbook
├── README.md
├── .gitignore
└── docs/
    ├── PROJECT_DOCUMENTATION.md                            # full documentation
    ├── presentation/
    │   └── Student_Academic_Result_Analysis_Project.pptx   # 15-slide deck
    └── screenshots/
        ├── 01_data_cleaning.png ... 08_dashboard_preparation.png   # overview images
        └── detail/                                         # 28 row-by-row and formula images
```

## Getting started

**Requirements:** Microsoft Excel 2010 or later with calculation set to automatic. The workbook uses only classic functions, and it also opens in LibreOffice Calc, which was used to render some screenshots.

1. Download `Student_Academic_Result_Analysis_and_Report_Card.xlsx` and open it. Click **Enable Editing**.
2. **Print a grade card:** open `ReportCard`, enter an admission number in `K3`, choose a behaviour rating (1–5) in `K4`. Print area: `A1:H40`.
3. **Explore the dashboard:** open `Analysis`, click the blue filter box once (do not double-click), then use its arrow to choose a class. Hover over charts for details.
4. **Add students:** enter rows in `Clean_Data` from row 3 up to row 302. Validation checks each entry.
5. **Change rules:** edit the grade scale, credits, pass mark (40) or minimum attendance (75%) on `Rating`.

## Data cleaning

Of the 2,100 cells in `Raw_Data`, these problems were found and fixed:

| Problem | Cells | Fix |
|---|---:|---|
| Extra spaces (leading, trailing, double) | 1,388 | `TRIM` |
| Non-breaking spaces | 102 | `SUBSTITUTE(…,CHAR(160)," ")` |
| Wrong capitalisation in names | 206 | `PROPER` |
| Numbers stored as text | 771 | `VALUE` |
| Attendance typed as text (`70%`, `85`) | 105 | `SUBSTITUTE` + `VALUE` ÷ 100 |
| Class & Section in 11 spellings | 95 | `INDEX` + `MATCH` on the Program Master key |
| Phone numbers with `-` or spaces | 79 | `SUBSTITUTE` |
| Blank cells | 30 | entered manually, listed in the documentation |

Example (student name):

```excel
=PROPER(TRIM(SUBSTITUTE(Raw_Data!B2,CHAR(160)," ")))
```

The cleaning formulas reproduce all 2,070 non-blank cells of `Clean_Data` exactly. A before/after image of every row is included in the gallery.

## Calculation rules

| Item | Rule |
|---|---|
| Grade scale | 90+ `O` (10), 80+ `E` (9), 70+ `A` (8), 60+ `B` (7), 50+ `C` (6), 40+ `D` (5), below 40 `F` (0) |
| Credits | DSA 4, other five subjects 3 each, 19 in total (600 marks) |
| SGPA | Σ(grade points × credits) ÷ Σ credits, rounded to 2 decimals |
| Result | `FAIL` if any subject is `F`, otherwise `PASS` |
| Rank | Higher SGPA first; equal SGPA is ranked by total marks |
| Stars | SGPA 0 → 1, 5 → 2, 6 → 3, 7.5 → 4, 9 → 5 |

## Report card

The card is controlled from a panel outside the print area. `K6` finds the student with `MATCH`; every other cell uses `VLOOKUP` for details and `LOOKUP` for grades, and returns blank if the number is not found. Subject columns are located with `MATCH` on header names, so no column numbers are typed.

<p align="center">
  <img src="docs/screenshots/detail/08_ReportCard_Formula_Map.png" alt="Report card formula map" width="85%">
</p>

Worked example, Admission No. 125: marks total 469 / 600 (78.17%); credit points 157; SGPA = 157 ÷ 19 = **8.26**; result **P**; rank **25 of 150**.

## Dashboard

A class drop-down in `D11` filters every card and chart. `DW4` converts "All" to a wildcard, so one set of `COUNTIFS` and `AVERAGEIFS` formulas serves both the full class and a single branch. Charts read small helper tables in hidden columns `DV:EL`.

<p align="center">
  <img src="docs/screenshots/detail/14_Dashboard_Formula_Map.png" alt="Dashboard formula map" width="95%">
</p>

| Chart | Type |
|---|---|
| Students by SGPA band and result | Stacked bar |
| Attendance vs SGPA | Scatter with trend |
| Average SGPA by class | Bar |
| Result by attendance band | 100% stacked bar |
| Average marks by subject | Bar |
| Selected vs overall marks | Line |
| Pass vs fail | Doughnut |
| Students by star rating | Bar |
| Students by letter grade | Doughnut |
| Students by backlogs | Doughnut |

## Excel features used

| Category | Functions |
|---|---|
| Lookup & reference | `VLOOKUP`, `LOOKUP`, `INDEX`, `MATCH`, `ROW` |
| Logical | `IF`, `IFERROR`, `AND`, `OR` |
| Statistical | `AVERAGE`, `AVERAGEIFS`, `COUNT`, `COUNTIF`, `COUNTIFS`, `MAX`, `MIN`, `LARGE` |
| Math | `SUM`, `SUMPRODUCT`, `ROUND` |
| Text | `UPPER`, `SUBSTITUTE`, `LEFT`, `RIGHT`, `MID`, `LEN`, `FIND`, `TEXT`, `REPT` |
| Information | `ISNUMBER`, `NA` |
| Cleaning | `TRIM`, `PROPER`, `VALUE`, `CHAR` |

Also: Data Validation, Conditional Formatting (colour scale, highlighting) and 10 native charts.

## Quality assurance

| Check | Outcome |
|---|---|
| Cleaning formulas vs `Clean_Data` | 2,070 of 2,070 non-blank cells identical |
| Total marks, SGPA, backlogs, rank (all 150 students, recalculated independently) | 0 differences |
| Dashboard KPIs (pass count, pass rate, average, min, max SGPA) | Match the independent recalculation |

## Screenshots

### Overview

| | |
|---|---|
| **Data cleaning**<br>![Data cleaning](docs/screenshots/01_data_cleaning.png) | **Data validation**<br>![Data validation](docs/screenshots/02_data_validation.png) |
| **Formulas**<br>![Formulas](docs/screenshots/03_formulas.png) | **Report card**<br>![Grade card](docs/screenshots/04_grade_card.png) |
| **Dashboard, all classes**<br>![Dashboard all](docs/screenshots/06_dashboard_all_classes.png) | **Dashboard, CSE selected**<br>![Dashboard CSE](docs/screenshots/07_dashboard_cse_selected.png) |

**How the dashboard is prepared**

![Dashboard preparation](docs/screenshots/08_dashboard_preparation.png)

### Detailed screenshots

Row-by-row cleaning and every formula used. Click a heading to open it.

<details>
<summary><b>1. Data cleaning</b> (overview, 10 row-by-row images, formulas, blank fills, validation)</summary>

![Cleaning overview](docs/screenshots/detail/01_Data_Cleaning_Overview.png)

![Rows part 1](docs/screenshots/detail/02_Cleaning_Rows_Part01_of_10.png)
![Rows part 2](docs/screenshots/detail/02_Cleaning_Rows_Part02_of_10.png)
![Rows part 3](docs/screenshots/detail/02_Cleaning_Rows_Part03_of_10.png)
![Rows part 4](docs/screenshots/detail/02_Cleaning_Rows_Part04_of_10.png)
![Rows part 5](docs/screenshots/detail/02_Cleaning_Rows_Part05_of_10.png)
![Rows part 6](docs/screenshots/detail/02_Cleaning_Rows_Part06_of_10.png)
![Rows part 7](docs/screenshots/detail/02_Cleaning_Rows_Part07_of_10.png)
![Rows part 8](docs/screenshots/detail/02_Cleaning_Rows_Part08_of_10.png)
![Rows part 9](docs/screenshots/detail/02_Cleaning_Rows_Part09_of_10.png)
![Rows part 10](docs/screenshots/detail/02_Cleaning_Rows_Part10_of_10.png)

![Text column formulas](docs/screenshots/detail/03_Cleaning_Formulas_Text_Columns.png)

![Number column formulas](docs/screenshots/detail/04_Cleaning_Formulas_Number_Columns.png)

![Blank cells filled](docs/screenshots/detail/05_Cleaning_Blank_Fills.png)

![Validation rules](docs/screenshots/detail/06_Cleaning_Data_Validation_Rules.png)

</details>

<details>
<summary><b>2. Report card</b> (sheet, formula map, formula details, control panel)</summary>

![Report card](docs/screenshots/detail/07_ReportCard_Sheet_Screenshot.png)

![Formula map](docs/screenshots/detail/08_ReportCard_Formula_Map.png)

![Student details formulas](docs/screenshots/detail/09_ReportCard_Formulas_1_Student_Details.png)

![Marks, grades, credit points](docs/screenshots/detail/10_ReportCard_Formulas_2_Marks_Grades_Points.png)

![Result, rank, remarks](docs/screenshots/detail/11_ReportCard_Formulas_3_Result_Summary_Rank_Remarks.png)

![Control panel and grade tables](docs/screenshots/detail/12_ReportCard_Control_Panel_and_Grade_Scale.png)

</details>

<details>
<summary><b>3. Dashboard and record sheet</b> (sheet, formula map, formula details, chart map)</summary>

![Dashboard](docs/screenshots/detail/13_Dashboard_Screenshot.png)

![Dashboard formula map](docs/screenshots/detail/14_Dashboard_Formula_Map.png)

![KPIs and filter](docs/screenshots/detail/15_Dashboard_Formulas_1_KPIs_Filter.png)

![Chart data tables](docs/screenshots/detail/16_Dashboard_Formulas_2_Chart_Data.png)

![Pass/fail, grades, heat table, top 5](docs/screenshots/detail/17_Dashboard_Formulas_3_Charts_Ranks_Grades.png)

![Chart to data map](docs/screenshots/detail/19_Dashboard_Chart_Data_Map.png)

![Record sheet formulas](docs/screenshots/detail/18_Record_Sheet_Formulas.png)

</details>

> Screenshots are rendered from the workbook; fonts and chart styling may differ slightly from Excel on screen.

## Known limitations

- `Clean_Data` stores values, so cleaning must be repeated if `Raw_Data` changes.
- 30 blank cells were filled manually. Marks among them affect those students' SGPA.
- The behaviour rating on the card is a manual input.
- Attendance shortage is displayed but does not change pass or fail.
- The attendance-vs-SGPA scatter shows up to 250 students, while the formulas support up to 300.
- `#N/A` values in the hidden chart-data columns (`DV` onward) are intentional. They keep unused or filtered-out rows off the scatter chart.
- If the class names on `Rating` change, update the class filter list on `Analysis` (Data Validation) too.
- Student names and details in the sample data are fictional.
- Subjects use the university grade scale (`O` to `F`) while the overall percentage grade uses a separate scale (`A1` to `E`). The letter `E` means *Excellent* in the first and the lowest band in the second.

## Roadmap

- Automate cleaning with Power Query so new raw files clean themselves.
- Batch export of all grade cards to PDF.
- Semester-wise CGPA.

## Documentation

- Full project documentation: [`docs/PROJECT_DOCUMENTATION.md`](docs/PROJECT_DOCUMENTATION.md)
- Project presentation (15 slides): [`docs/presentation/Student_Academic_Result_Analysis_Project.pptx`](docs/presentation/Student_Academic_Result_Analysis_Project.pptx)
- Every formula, with sample values, is explained in the screenshots above.


## Authors

| Name | Programme | Institution |
|---|---|---|
| **Subhojit Karar** | B.Tech Computer Science and Engineering (2022–2026) | Durgapur Institute of Advanced Technology and Management (DIATM) |
| **Kumar Shaurya** | B.Tech Computer Science and Engineering | ICFAI University |

Subhojit: [GitHub](https://github.com/Kararsubhojit26) · [LinkedIn](https://linkedin.com/in/subhojit-karar) · [Portfolio](https://subhojitportfolio-three.vercel.app)
