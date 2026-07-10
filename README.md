# Arithmetic Aptitude MCQ Dataset — Cleaning Pipeline

A Python-based cleaning pipeline that transforms a raw, web-scraped Arithmetic Aptitude MCQ dataset (35 topics, 504 questions) into a structured, QA-flagged, exam-ready format — built during my AI/ML internship.

---

## 📌 Overview

The raw dataset was scraped from a public aptitude-question website and delivered as a single Excel workbook with 35 topic-wise sheets (Problems on Trains, Time and Work, Simple Interest, Percentage, etc.), plus a `Cleaning SOP` sheet defining the exact cleaning rules to follow.

Scraped data is inherently messy — inconsistent spacing, broken/garbled math notation (fractions lost their `/` during scraping), redundant ID/section text, and no quality-control flags. This project builds a **non-destructive, SOP-compliant cleaning pipeline** in Python, followed by a **manual QA pass** on every row the script couldn't safely auto-fix.

---

## 🎯 Problem Statement

- 35 raw sheets, 504 questions, no consistent formatting
- IDs didn't reflect their topic (`IB-MCQ-APT-AA-0001` regardless of subject)
- Section names redundantly repeated the topic name
- Many explanations were originally math **images**, so the scraper only captured scattered numbers/fractions with the structure lost
- No missing-value tracking, no answer-quality flags
- Needed a repeatable, auditable process — not a one-off manual fix

---

## 🛠️ Tech Stack

| Tool | Purpose |
|---|---|
| Python 3 | Core scripting language |
| pandas | Reading/writing Excel sheets, data transformation |
| openpyxl | Excel file I/O engine |
| re (regex) | Text cleaning, character filtering, boilerplate removal |
| Microsoft Excel | Manual QA review and correction |
| Claude (Anthropic) | Debugging assistance, script co-development, manual QA support |

---

## ⚙️ Automated Cleaning Pipeline (`clean_arithmetic_final.py`)

The script loops through all 35 topic sheets (skipping `Cleaning SOP` and `Extraction_Log`, which aren't question data) and applies an identical, non-destructive transformation to each:

| Step | What it does |
|---|---|
| **ID reconstruction** | `IB-MCQ-APT-AA-0001` → `IB-MCQ-APT-AA-Problems_on_Trains-0001` (inserts topic before the running number) |
| **Section cleanup** | Strips the redundant `"Topic - "` prefix from the Section field |
| **Text cleaning** | Trims whitespace, collapses double spaces, strips unsupported characters — while **preserving `:` for ratios** (e.g. `1 : 3`) and converting `@` → `at` |
| **Missing-value flags** | Every Question/Option/Answer gets an `OK` / `Missing` flag for fast QA filtering |
| **Boilerplate removal** | Strips the placeholder text `"No answer description is available. Let's discuss."` from explanations |
| **Extraction-failure flags** | Rows where the scraper hit an image (garbled explanation, missing option) are auto-flagged `Check manually` |
| **Schema columns** | Adds `Department`, `Topic_ID`, and placeholder columns (`difficulty`, `bloom_level`, `skill_type`, `marks`, `misconception_a–e`, etc.) for future annotation |
| **Non-destructive design** | Every original raw column is preserved *alongside* its cleaned version — nothing is overwritten or deleted |

**Result:** all 35 sheets output in one identical 49-column format, verified column-for-column consistent across every sheet.

---

## ✋ Manual Cleaning Work

The script correctly *flagged* what it couldn't fix — but couldn't fix it itself. That's where the manual QA pass came in.

### What required manual correction

**1. Garbled math explanations (the bulk of the manual work)**
354 of 504 rows (**70.2%**) had explanations that were originally rendered as math **images** on the source site. The scraper pulled only fragmented numbers with no fraction structure — e.g.:
```
Speed = 60 x 5 m/sec = 50 m/sec. 18 3
```
was manually rewritten, verified against the source, and reformatted into correct plain-text math:
```
Speed = (60 x 5/18) m/sec = (50/3) m/sec.
```

**2. Real formatting bugs found and fixed in the pipeline**
- A regex bug was stripping the `:` character, silently corrupting ratio-based answer options (`1 : 3` → `1  3`). Found via manual review, then fixed at the script level so it wouldn't recur.
- `@` characters were being deleted instead of converted (`"...directions @ 60 km/hr"` → missing word). Also fixed at the script level.

**3. Metadata annotation**
For every manually-reviewed row, the following were added by hand based on question content:
- `difficulty` (Easy / Medium / Hard)
- `bloom_level` (Recall / Apply / Analyze)
- `skill_type` (a specific label describing what the question tests)
- `exam_weightage` (Low / Medium / High)
- `ideal_time_sec` (realistic solving time)
- `misconception_a–e` (a likely reasoning error behind each *wrong* answer option — left blank for the correct option)

### Manual review breakdown by sheet

| Sheet | Total Qs | Manually Reviewed |
|---|---|---|
| Problems on Trains | 38 | 37 |
| Time and Distance | 9 | 9 |
| Height and Distance | 5 | 5 |
| Time and Work | 35 | 35 |
| Simple Interest | 10 | 10 |
| Compound Interest | 12 | 11 |
| Profit and Loss | 12 | 12 |
| Partnership | 10 | 10 |
| Percentage | 5 | 5 |
| Problems on Ages | 13 | 11 |
| Calendar | 5 | 5 |
| Clock | 5 | 5 |
| Average | 10 | 9 |
| Area | 14 | 14 |
| Volume and Surface Area | 11 | 11 |
| Permutation and Combination | 5 | 5 |
| Numbers | 138 | 55 |
| Problems on Numbers | 10 | 9 |
| Problems on H.C.F and L.C.M | 30 | 14 |
| Decimal Fraction | 30 | 9 |
| Simplification | 5 | 5 |
| Square Root and Cube Root | 5 | 4 |
| Surds and Indices | 5 | 5 |
| Ratio and Proportion | 5 | 5 |
| Chain Rule | 5 | 5 |
| Pipes and Cistern | 8 | 8 |
| Boats and Streams | 9 | 7 |
| Alligation or Mixture | 5 | 5 |
| Logarithm | 5 | 4 |
| Races and Games | 5 | 5 |
| Stocks and Shares | 5 | 5 |
| Probability | 5 | 5 |
| True Discount | 5 | 5 |
| Bankers Discount | 5 | 5 |
| Odd Man Out and Series | 20 | 0 (already clean) |
| **Total** | **504** | **354** |

---

## 📊 Results

- **35/35 sheets** cleaned in an identical, verified-consistent 49-column format
- **504 total questions** processed
- **354 rows (70.2%)** manually reviewed and corrected for image-based explanation loss
- **2 real data-corruption bugs** identified and permanently fixed in the pipeline (ratio-colon stripping, `@` character loss)
- **1 missing option** found and filled in after manual source verification (True Discount sheet)

---

## 📂 Project Structure

```text
Data_Cleaning/
│
├── .vscode/
│
├── data/
│   ├── raw/
│   │   └── Arithmetic_Aptitude.xlsx
│   │
│   └── processed/
│       └── cleaned_output_arithmetic.xlsx
│
├── output/
│   ├── cleaned_manual_output_arithmetic.xlsx
│   └── sample.png
│
├── clean_arithmetic_aptitude.py
├── README.md
└── requirements.txt
```

---

## ▶️ How to Run

```bash
pip install pandas openpyxl
python clean_arithmetic_final.py
```

This generates `cleaned_output_arithmetic.xlsx` with all 35 sheets cleaned in a uniform format. Rows flagged `Extract_Failed_Flag = "Check manually"` still require manual review of the `explanation` column, as documented above.

---

## 🧠 Key Learnings

- Designing a **non-destructive** pipeline (raw + clean columns side by side) makes every transformation auditable and reversible
- Regex-based text cleaning needs careful, domain-aware character whitelisting — an overly aggressive filter silently corrupted meaningful data (ratios) before it was caught
- Automated flagging (`OK` / `Missing` / `Check manually`) turns a 504-row manual QA task into a filterable, trackable checklist instead of a blind re-read of everything
- Not everything can be automated — image-based content loss requires human judgment to safely reconstruct, and knowing *where* to draw that line is part of the data engineering process

---

# 📸 Sample Output

The following image shows a preview of the cleaned Arithmetic Aptitude dataset generated after executing the cleaning pipeline.

<p align="center">
   <img src="output/sample.png" alt="Sample Output" width="900">
</p>

---