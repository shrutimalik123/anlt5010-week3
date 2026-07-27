# ANLT 5010 – Week 3: Data Management Fundamentals

**Author:** Shruti Malik  
**Instructor:** Professor Kyle Camac  
**Course:** ANLT 5010 – Data Management Fundamentals  
**Due Date:** August 2, 2026

---

## Assignment Overview

This repository contains all files for the Week 3 assignment, which focuses on the **Discovery phase** of the data analytics lifecycle. The work involves exploring and quality-checking the Grades CSV data set, performing frequency and univariate analysis in R, and documenting a reusable data-cleansing strategy.

---

## Repository Contents

| File | Description |
|------|-------------|
| `cf_ANLT5010_W3_Grades (1).csv` | Original raw Grades data set |
| `grades_analysis.R` | R script with all data analysis steps (import, head, freq, univariate, cleansing, export) |
| `Malik_ANLT5010_W3_Assignment.docx` | Final APA-7 formatted paper (executive summary + appendix) |
| `build_paper.py` | Python script used to generate the Word document programmatically |

---

## How to Run the R Analysis

1. Open R or RStudio.
2. Set your working directory to this repository folder.
3. Run the script:
   ```r
   source("grades_analysis.R")
   ```
4. The script will produce console output and export a cleaned CSV file (`cf_ANLT5010_W3_Grades_Cleaned.csv`).

---

## Key Findings

- **Data set:** 99 valid student records, 6 variables
- **Quality issues identified:** 4 negative scores, 9 values > 100 (Midterm/Final), 1 missing TakeHome, 3 missing Final, 8 misspelled "Sophmore", 3 non-standard "Senior+" labels
- **Midterm (cleaned, n = 92):** Mean = 66.33, Median = 68.12, SD = 18.34, IQR = 27.66
- **Dominant group:** Senior students (n = 55, 56%)
