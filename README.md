# Student Academic Result Analysis & Report Card Generator (with AI Chatbot)

An Excel project that turns messy student records into clean data, validated entries, an automatic **MAKAUT-style grade card**, a ranked result register and an **interactive dashboard** - plus an **offline, pure-Python chatbot** that answers questions straight from the same workbook.

> Built by Subhojit Karar (B.Tech CSE, DIATM). 150 sample students, 4 classes (CSE, IT, EE, ME), 6 subjects.

---

## Contents
1. [Features](#features)
2. [Screenshots](#screenshots)
3. [Workbook sheets](#workbook-sheets)
4. [How to use](#how-to-use)
5. [Offline chatbot](#offline-ai-chatbot)
6. [Project structure](#project-structure)
7. [Notes and limits](#notes-and-limits)

## Features

| Area | What it does |
|---|---|
| **Data cleaning** | `Raw_Data` holds the records as received (extra spaces, wrong case, `70%` vs `0.7`, dashes in phone numbers). `Clean_Data` holds the cleaned version: trimmed text, proper-case names, standard class names, attendance as a fraction, 10-character contact numbers. |
| **Data validation** | Rules on every input column: unique numeric Admission No., names of 2+ characters, address 5-120 characters, class from a drop-down list, 10-character contact number, attendance 0-100%, marks 0-100. Input tips and error pop-ups explain each rule. |
| **Rating / settings sheet** | One place for the 10-point grade scale, star ratings, percentage grades, subject master (code, credits, max marks), program names, pass mark (40), minimum attendance (75%), institution, exam title and issue date. |
| **Formulas** | Lookups (`VLOOKUP`, `LOOKUP`, `INDEX/MATCH`), logic (`IF`, `IFERROR`), counting (`COUNTIF`, `COUNTIFS`), maths (`SUMPRODUCT`, `ROUND`), text (`UPPER`, `TEXT`, `REPT`, `MID`) and statistics (`AVERAGE`, `MAX`, `MIN`). |
| **Report card generator** | Pick an Admission No. from a drop-down and the grade card fills itself: letter grade, points, credits, credit points, SGPA, result (P/F), percentage, overall grade, attendance status, class rank, star ratings, backlog subjects and an automatic remark. |
| **Final data sheet** | Every student's totals, percentage, credit points, SGPA, backlogs, PASS/FAIL, grade, overall rank, rank within class and star rating, with colour-coded results. |
| **Dashboard (Analysis sheet)** | 12 visuals in a Power BI style: KPI cards, SGPA bands, attendance vs SGPA scatter (hover a dot to see the student), class comparison, subject averages, pass/fail, star ratings, letter grades, backlogs, class x subject heat map and a top-5 list. The MAKAUT gate image is the background. |
| **Class filter** | A drop-down (All / CSE / IT / EE / ME) changes the whole dashboard to that class. |
| **Offline chatbot** | Ask in plain English; answers come from the workbook with no internet and no API key. |

## Screenshots

### 1. Data cleaning - Raw_Data to Clean_Data
Red dots mark stray spaces, orange marks cells that changed. The report counts the fixes per column.

![Data cleaning](docs/screenshots/01_data_cleaning.png)

### 2. Data validation
All rules, with the input tip and the error pop-up text stored in the workbook (pop-ups are drawn to show the exact messages).

![Data validation](docs/screenshots/02_data_validation.png)

### 3. Formulas
Real formulas read from the workbook with the value each returns, plus a count of every function used.

![Formulas](docs/screenshots/03_formulas.png)

### 4. Report card (grade card)
Generated automatically for the selected Admission No.

![Grade card](docs/screenshots/04_grade_card.png)

### 5. Chatbot in use
Real answers from `result_chatbot.py`.

![Chatbot](docs/screenshots/05_chatbot.png)

### 6. Dashboard - all classes
![Dashboard all](docs/screenshots/06_dashboard_all_classes.png)

### 7. Dashboard - CSE selected
Every card and chart re-calculates for the chosen class; the CSE row is highlighted in the comparison visuals.

![Dashboard CSE](docs/screenshots/07_dashboard_cse_selected.png)

### 8. How the dashboard is prepared
Helper tables feed each chart, and every helper cell is a formula on the Final data sheet.

![Dashboard preparation](docs/screenshots/08_dashboard_preparation.png)

> The images are generated from this workbook's real data and the real chatbot output. Screenshots 4, 6 and 7 are LibreOffice renders, so spacing can differ slightly from Excel.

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

## Offline AI chatbot
`result_chatbot.py` uses only the Python standard library - nothing to install and no internet needed.

```bash
python result_chatbot.py          # chat window (Tkinter)
python result_chatbot.py --cli    # terminal chat
python result_chatbot.py path/to/workbook.xlsx
```

Keep the script next to the workbook, and save the workbook in Excel first so the chatbot sees your latest numbers. The chatbot reloads the file whenever it changes.

Things you can ask:

- `tell me about Muskan Saini` / `student 101` / `what is her rank`
- `top 5 students` / `top 3 in CSE` / `lowest sgpa`
- `who failed in IT` / `students with backlogs`
- `pass percentage of EE` / `compare classes`
- `highest marks in DSA` / `average of java` / `average sgpa of ME`
- `attendance shortage` / `how many students in CSE`

It matches keywords and student names (small typos are tolerated); it is not a general language model.

### Friendly AI mode (optional)
Without a key the chatbot is fully offline. Add a Google Gemini API key and it becomes a warm, conversational assistant ("Result Buddy"): it still calculates every number from your workbook, then the AI phrases the answer naturally and can handle free-form questions such as *"How is IT doing on failures?"*. It is told to use only the workbook facts and never invent marks.

**Get a free key:** open [Google AI Studio](https://aistudio.google.com/app/apikey), sign in with a Google account and click **Create API key**. Treat it like a password - never paste it into a public place such as this README, an issue or a commit.

Set the key in one of three ways (the key is **never** stored in this repository):
- Chat window: click **Set AI key** and paste it.
- Either interface: type `/key YOUR_KEY` (saved only on your computer in `gemini_key.txt`, which is git-ignored).
- Environment variable: `GEMINI_API_KEY` (Windows: `setx GEMINI_API_KEY "your-key"`).

Commands: `/ai off` / `/ai on` toggle AI mode, `/status` shows the current mode. If Google can't be reached, the chatbot automatically falls back to the offline answer. Only the question, a small results summary and the matching facts are sent to Google when AI mode is on.

### Use the chatbot from your own Python code
Put `result_chatbot.py` next to your script (or add its folder to `sys.path`) and import it:

```python
from result_chatbot import Data, Bot, Chat

bot = Bot(Data("Student_Academic_Result_Analysis_and_Report_Card.xlsx"))   # offline engine
print(bot.ask("top 3 in CSE"))

chat = Chat(bot)          # same thing plus the optional friendly AI mode
print(chat.handle("how is IT doing on failures?"))
```

Useful pieces: `Data(path)` loads the workbook (`.students` is a list of dicts), `Bot(data).ask(text)` gives offline answers, and `Chat(bot).handle(text)` also uses AI mode when a key is set.

## Project structure
```
.
├── Student_Academic_Result_Analysis_and_Report_Card.xlsx   # the workbook
├── result_chatbot.py                                       # chatbot: offline + optional friendly AI mode
├── README.md
└── docs/screenshots/                                       # images used above
```

## Notes and limits
- The attendance-vs-SGPA scatter shows up to 250 students; the workbook formulas support up to 300.
- `#N/A` values in the hidden chart-data columns are intentional (they keep unused or filtered-out rows off the scatter chart).
- If the class names on the `Rating` sheet change, update the filter list on the `Analysis` sheet (Data Validation) too.
- Student names and details in the sample data are fictional.
