# Student Academic Result Analysis & Report Card Generator

An Excel project that turns messy student records into clean data, validated entries, an automatic **MAKAUT-style grade card**, a ranked result register and an **interactive dashboard**.

> Built by Subhojit Karar (B.Tech CSE, DIATM). 150 sample students, 4 classes (CSE, IT, EE, ME), 6 subjects. Student names and details in the sample data are fictional.

---

## Contents
1. [Features](#features)
2. [Screenshots](#screenshots)
3. [Workbook sheets](#workbook-sheets)
4. [How to use](#how-to-use)
5. [Project structure](#project-structure)
6. [Notes and limits](#notes-and-limits)

## Features

| Area | What it does |
|---|---|
| **Data cleaning** | `Raw_Data` holds the records as received (extra spaces, wrong case, `70%` vs `0.7`, dashes in phone numbers). `Clean_Data` holds the cleaned version: trimmed text, proper-case names, standard class names, attendance as a fraction, 10-character contact numbers. |
| **Data validation** | Rules on every input column: unique numeric Admission No., names of 2+ characters, address 5-120 characters, class from a drop-down list, 10-character contact number, attendance 0-100%, marks 0-100. Input tips and error pop-ups explain each rule. |
| **Rating / settings sheet** | One place for the 10-point grade scale, star ratings, percentage grades, subject master (code, credits, max marks), program names, pass mark (40), minimum attendance (75%), institution, exam title and issue date. |
| **Formulas** | Lookups (`VLOOKUP`, `LOOKUP`, `INDEX/MATCH`), logic (`IF`, `IFERROR`), counting (`COUNTIF`, `COUNTIFS`), maths (`SUMPRODUCT`, `ROUND`), text (`UPPER`, `TEXT`, `REPT`, `MID`) and statistics (`AVERAGE`, `MAX`, `MIN`). |
| **Report card generator** | Pick an Admission No. from a drop-down and the grade card fills itself: letter grade, points, credits, credit points, SGPA, result (P/F), percentage, overall grade, attendance status, class rank, star ratings and an automatic remark. |
| **Final data sheet** | Every student's totals, percentage, credit points, SGPA, backlogs, PASS/FAIL, grade, overall rank, rank within class and star rating, with colour-coded results. |
| **Dashboard (Analysis sheet)** | 12 visuals in a Power BI style: KPI cards, SGPA bands, attendance vs SGPA scatter (hover a dot to see the student), class comparison, subject averages, pass/fail, star ratings, letter grades, backlogs, class x subject heat map and a top-5 list. The MAKAUT gate image is the background. |
| **Class filter** | A drop-down (All / CSE / IT / EE / ME) changes the whole dashboard to that class. |

## Screenshots

### 1. Data cleaning: Raw_Data to Clean_Data
The first 10 of 150 records, before and after cleaning. Red dots mark stray spaces; orange marks cells that changed. Names, addresses, contact numbers and attendance (`70%`, `85`, `0.94`) are standardised, and the cleaning report counts the fixes per column: **1,623 cell fixes in total**.

![Data cleaning](docs/screenshots/01_data_cleaning.png)

### 2. Data validation
Every rule defined in the workbook (Data > Data Validation): unique Admission No., name length, address length, class drop-down, 10-character contact number, attendance 0-1, marks 0-100, plus the settings cells on `Rating` and the Report Card selectors. Input tips and error pop-ups (for example *"Marks must be between 0 and 100."*) are stored in the workbook.

![Data validation](docs/screenshots/02_data_validation.png)

### 3. Formulas
Real formulas read from the workbook with the value each returns for Admission No. 125 (`MATCH`, `VLOOKUP`, `LOOKUP`, `REPT`, `SUMPRODUCT`, `COUNTIF/COUNTIFS`, `INDEX/MATCH/TEXT`), plus a count of every function used across the workbook.

![Formulas](docs/screenshots/03_formulas.png)

### 4. Report card (grade card)
The MAKAUT-style grade card, generated automatically for the selected Admission No. (shown: Sagar Panwar, B.Tech EE): subject-wise letter grade, points, credits and credit points, **SGPA 8.26**, semester result **P**, 469 / 600 (78.17%), overall grade B1, attendance status, **class rank 25 of 150**, star ratings and an automatic remark.

![Grade card](docs/screenshots/04_grade_card.png)

### 5. Dashboard: all classes
The `Analysis` sheet with the filter set to **All**: 150 students, 129 passed (**86.0%**), average SGPA 7.24 and average attendance 80.9%. Twelve visuals cover SGPA bands, attendance vs SGPA, class averages, attendance bands, subject averages, pass vs fail, star ratings, letter grades, backlogs, the class x subject heat map and the top 5 rankers.

![Dashboard all](docs/screenshots/06_dashboard_all_classes.png)

### 6. Dashboard: CSE selected
Every card and chart recalculates for the chosen class: **38 students, 35 passed (92.1%)**, average SGPA 7.34. The CSE row is highlighted in the comparison visuals, and the top 5 list shows only CSE students.

![Dashboard CSE](docs/screenshots/07_dashboard_cse_selected.png)

### 7. How the dashboard is prepared
Each chart reads a small helper table (hidden columns `DV` onward on the Analysis sheet), and every helper cell is a formula on `Final_Data_Sheet`. Steps shown: filter criteria cell, SGPA bands, attendance bands, class summary, subject averages, letter grades, filter-aware top 5, charts and look.

![Dashboard preparation](docs/screenshots/08_dashboard_preparation.png)

> The images are generated from this workbook's real data. The grade card and dashboard views are LibreOffice renders, so spacing can differ slightly from Excel.

## Workbook sheets

| Sheet | Purpose |
|---|---|
| `Raw_Data` | Student records exactly as received (messy). |
| `Clean_Data` | Cleaned database with data validation - the single source for all other sheets. |
| `Rating` | Grade scale, subject master, program list and report settings. |
| `ReportCard` | Printable grade card driven by the Admission No. selector (control panel on the right, not printed). |
| `Final_Data_Sheet` | Result register: totals, SGPA, result, ranks, stars. |
| `Analysis` | Interactive dashboard. Its chart data sits in hidden columns starting at `DV`. |

## How to use
1. Open `Student_Academic_Result_Analysis_and_Report_Card.xlsx` in Excel (Excel 2010 or later; keep calculation on automatic).
2. **Add or edit students** on `Clean_Data` (data validation rules protect the input). Everything else updates automatically.
3. **Print a grade card:** go to `ReportCard`, choose an Admission No. in cell `K3`, and print.
4. **Open the dashboard:** go to `Analysis`, click the blue filter box once (do not double-click), click its arrow and pick a class. Hover over charts for details.

## Project structure
```
.
├── Student_Academic_Result_Analysis_and_Report_Card.xlsx   # the workbook
├── README.md
└── docs/screenshots/                                       # images used above
    ├── 01_data_cleaning.png
    ├── 02_data_validation.png
    ├── 03_formulas.png
    ├── 04_grade_card.png
    ├── 06_dashboard_all_classes.png
    ├── 07_dashboard_cse_selected.png
    └── 08_dashboard_preparation.png
```

## Notes and limits
- The attendance-vs-SGPA scatter shows up to 250 students; the workbook formulas support up to 300.
- `#N/A` values in the hidden chart-data columns are intentional (they keep unused or filtered-out rows off the scatter chart).
- If the class names on the `Rating` sheet change, update the filter list on the `Analysis` sheet (Data Validation) too.
- Student names and details in the sample data are fictional.
