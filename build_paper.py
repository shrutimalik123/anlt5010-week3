"""
Build the APA-7 student paper for ANLT 5010 Week 3.
Produces: Malik_ANLT5010_W3_Assignment.docx
"""

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_ORIENTATION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

# ── Helpers ──────────────────────────────────────────────────────────────────

def set_font(run, bold=False, size=11, color=None):
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Times New Roman"
    if color:
        run.font.color.rgb = RGBColor(*color)
    else:
        run.font.color.rgb = RGBColor(0, 0, 0)  # force black

def set_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                    first_indent=None, space_before=0, space_after=0,
                    line_spacing=None):
    pf = para.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(space_before)
    pf.space_after  = Pt(space_after)
    if first_indent is not None:
        pf.first_line_indent = Inches(first_indent)
    if line_spacing is not None:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(line_spacing)
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.DOUBLE

def add_heading(doc, text, level=1, centered=True):
    """Add an APA-style bold heading (not using Word heading styles)."""
    p = doc.add_paragraph()
    set_para_format(p,
                    align=WD_ALIGN_PARAGRAPH.CENTER if centered else WD_ALIGN_PARAGRAPH.LEFT,
                    first_indent=0)
    r = p.add_run(text)
    set_font(r, bold=True, size=11)
    return p

def body_para(doc, text, indent=True):
    p = doc.add_paragraph()
    set_para_format(p, first_indent=0.5 if indent else 0)
    r = p.add_run(text)
    set_font(r, size=11)
    return p

def add_page_break(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(0)
    run = p.add_run()
    run.add_break(docx.enum.text.WD_BREAK.PAGE)

import docx.enum.text

# ── Document Setup ────────────────────────────────────────────────────────────

doc = Document()

# Margins: 1 inch all sides
section = doc.sections[0]
section.top_margin    = Inches(1)
section.bottom_margin = Inches(1)
section.left_margin   = Inches(1)
section.right_margin  = Inches(1)

# Default font for the document
style = doc.styles['Normal']
font  = style.font
font.name = "Times New Roman"
font.size = Pt(11)
font.color.rgb = RGBColor(0, 0, 0)

# Remove default spacing from Normal style
style.paragraph_format.space_before = Pt(0)
style.paragraph_format.space_after  = Pt(0)
style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.DOUBLE

# ── Page Number Header ────────────────────────────────────────────────────────
# Insert page number field flush-right in the header

def add_page_numbers(section):
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after  = Pt(0)
    hp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    hp.paragraph_format.line_spacing = Pt(12)
    run = hp.add_run()
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor(0, 0, 0)
    # Add PAGE field
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.text = 'PAGE'
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)

add_page_numbers(section)

# ═══════════════════════════════════════════════════════════════════════════════
# TITLE PAGE
# ═══════════════════════════════════════════════════════════════════════════════

# Blank lines to push title block to upper-middle of page (approx 3-4 lines)
for _ in range(4):
    sp = doc.add_paragraph()
    set_para_format(sp, first_indent=0)
    sp.add_run("")

# Title – bold, centered
title_para = doc.add_paragraph()
set_para_format(title_para, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = title_para.add_run("Data Management Fundamentals: Exploring and Cleansing "
                        "the Grades Data Set")
set_font(r, bold=True, size=11)

# Blank double-spaced line between title and author (APA 7)
blank = doc.add_paragraph()
set_para_format(blank, first_indent=0)
blank.add_run("")

# Author
auth = doc.add_paragraph()
set_para_format(auth, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = auth.add_run("Shruti Malik")
set_font(r, size=11)

# Affiliation (department + university)
aff = doc.add_paragraph()
set_para_format(aff, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = aff.add_run("Department of Analytics, Capella University")
set_font(r, size=11)

# Course
course = doc.add_paragraph()
set_para_format(course, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = course.add_run("ANLT 5010: Data Management Fundamentals")
set_font(r, size=11)

# Instructor
instr = doc.add_paragraph()
set_para_format(instr, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = instr.add_run("Professor Kyle Camac")
set_font(r, size=11)

# Due Date
due = doc.add_paragraph()
set_para_format(due, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = due.add_run("August 2, 2026")
set_font(r, size=11)

# ═══════════════════════════════════════════════════════════════════════════════
# PAGE BREAK → Main Body
# ═══════════════════════════════════════════════════════════════════════════════
add_page_break(doc)

# Repeat title at top of first body page (APA 7 requirement)
rt = doc.add_paragraph()
set_para_format(rt, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = rt.add_run("Data Management Fundamentals: Exploring and Cleansing "
               "the Grades Data Set")
set_font(r, bold=True, size=11)

# ── Introduction ──────────────────────────────────────────────────────────────
body_para(doc,
    "The ability to assess, validate, and prepare raw data for analysis is "
    "a foundational competency for any data analytics practitioner. This "
    "paper documents work completed during the Discovery phase of the data "
    "analytics lifecycle using the Grades comma-separated values (CSV) data "
    "set provided for ANLT 5010, Week 3. The paper identifies the data "
    "sources and variables available, describes the exploration process, "
    "presents a reusable data-cleansing strategy, and reflects on personal "
    "strengths and areas for growth in data management.")

# ── Section 1 ─────────────────────────────────────────────────────────────────
add_heading(doc, "Data Sources and Variable Attributes", centered=False)

body_para(doc,
    "The primary data source for this assignment is the Grades CSV file "
    "supplied through the course learning management system. A CSV file "
    "is a plain-text, tabular format in which values are separated by "
    "commas and each row represents one observation (Wang et al., 2001). "
    "CSV files are widely used in academic and professional analytics "
    "because they are software-agnostic, lightweight, and easily imported "
    "into statistical environments such as R, SAS, Python, and Excel "
    "(Provost & Fawcett, 2013).")

body_para(doc,
    "The data set contains 99 valid observations and six variables. "
    "Student Level is a qualitative, nominal variable recording a "
    "student's academic class standing. The remaining five variables—"
    "Average of Assignments, Average of Practice Grades, Midterm, "
    "TakeHome, and Final—are quantitative, continuous variables "
    "representing percentile-based performance scores.")

# ── Section 2 ─────────────────────────────────────────────────────────────────
add_heading(doc, "Data Set Exploration Process", centered=False)

body_para(doc,
    "The exploration process followed a structured sequence of steps in R "
    "using base-R functions. First, the data were imported with the "
    "read.csv() function, specifying header = TRUE and na.strings = c(\"\", "
    "\"NA\") so that blank cells were immediately recognized as missing "
    "values (Kabacoff, 2022). Second, the head() function was used to "
    "print the first five observations, allowing a quick visual inspection "
    "of column names and value formats. Third, str() and summary() were "
    "called to reveal data types, ranges, and initial descriptive "
    "statistics. Fourth, colSums(is.na()) quantified missing values per "
    "column. Fifth, conditional subsetting identified negative grade "
    "values and scores exceeding 100 in test-score columns. Sixth, the "
    "unique() function exposed non-standard entries in the categorical "
    "variable Student Level.")

body_para(doc,
    "This exploration revealed the following data-quality issues: "
    "(a) four pre-existing missing values—one in TakeHome (row 9) and "
    "three in Final (rows 22, 40, and 62); (b) four negative scores across "
    "the Midterm and Final columns that are logically impossible on a "
    "percentage scale (−75, −85, −56.25, −95); (c) nine values exceeding "
    "100 across the Midterm and Final columns (four in Midterm, five in "
    "Final) that fall outside the expected range; (d) the category label "
    "\"Senior+\" appearing three times as a non-standard variant of "
    "\"Senior\"; and (e) \"Sophmore\" appearing eight times as a misspelling "
    "of \"Sophomore.\" After cleansing, the Midterm column contained 7 NA "
    "values in total and the Final column contained 9 NA values in total. "
    "These findings informed the cleansing strategy described in the "
    "next section.")

# ── Section 3 ─────────────────────────────────────────────────────────────────
add_heading(doc, "Data-Cleansing Strategy", centered=False)

body_para(doc,
    "Data quality problems are common in raw organizational and academic "
    "data sets and must be addressed systematically before any inferential "
    "analysis is performed (Rahm & Do, 2000). The reusable cleansing "
    "strategy applied here consists of four repeatable steps.")

body_para(doc,
    "Step 1: Standardize categorical labels. All variant spellings and "
    "non-standard codes in qualitative variables are recoded to a single, "
    "agreed-upon value. In this data set, \"Senior+\" was recoded to "
    "\"Senior\" and \"Sophmore\" was corrected to \"Sophomore\" using "
    "logical subsetting assignments in R.")

body_para(doc,
    "Step 2: Replace erroneous numeric values with NA. Grade values that "
    "are logically impossible—specifically, any score below zero on a "
    "percentage scale—are treated as data-entry errors and replaced with "
    "NA. A loop iterating over all quantitative columns applied this rule "
    "consistently.")

body_para(doc,
    "Step 3: Apply domain-knowledge thresholds. Scores in Midterm and "
    "Final that exceeded 100 were also replaced with NA, as these columns "
    "do not appear to include an extra-credit component based on context. "
    "TakeHome values above 100 were retained because extra credit is a "
    "plausible explanation for scores such as 107.41 in that column.")

body_para(doc,
    "Step 4: Document and export. After cleansing, the updated frequency "
    "table and missing-value count were printed for verification, and the "
    "cleaned data set was exported to a new CSV file "
    "(cf_ANLT5010_W3_Grades_Cleaned.csv) to preserve the original source "
    "data. This separation of raw and processed files is a best practice "
    "in reproducible research (Wilson et al., 2017).")

# ── Section 4 ─────────────────────────────────────────────────────────────────
add_heading(doc, "Frequency and Univariate Analysis", centered=False)

body_para(doc,
    "Following cleansing, a frequency analysis was conducted on the "
    "qualitative variable Student Level using the table() function. "
    "Results showed that Senior students comprised the largest group "
    "(n = 55, 56%), followed by Junior (n = 34, 34%), Sophomore "
    "(n = 8, 8%), and Freshman (n = 2, 2%). The corrected label "
    "\"Sophomore\" properly consolidated the eight previously misspelled "
    "records, and the three \"Senior+\" records were folded into the "
    "Senior category, bringing the total Senior count to 55.")

body_para(doc,
    "A univariate analysis was performed on the quantitative variable "
    "Midterm using the cleaned data. After replacing all negative values "
    "and values exceeding 100 with NA, the analysis was based on "
    "92 valid observations. The minimum Midterm score was 28.12 and the "
    "maximum was 99.38. The mean was 66.33 (SD = 18.34), and the "
    "median was 68.12, indicating a roughly symmetric distribution with "
    "a slight negative skew. The interquartile range was 27.66 points, "
    "suggesting moderate variability in student performance. These "
    "descriptive statistics are consistent with a typical university "
    "grade distribution and provide a useful baseline for further "
    "inferential analysis.")

# ── Section 5 ─────────────────────────────────────────────────────────────────
add_heading(doc, "Preferred Methods for Working with Raw Data", centered=False)

body_para(doc,
    "My preferred method for working with raw data is the R programming "
    "language, primarily because of its rich ecosystem of packages, "
    "open-source availability, and the transparency of scripted "
    "workflows. R's read.csv() function makes importing flat-file formats "
    "straightforward, and the base-R summary(), table(), and quantile() "
    "functions provide immediate descriptive insight without requiring "
    "additional packages. For larger or more complex projects, the "
    "tidyverse suite—particularly dplyr for data manipulation and ggplot2 "
    "for visualization—extends these capabilities efficiently (Wickham "
    "et al., 2019).")

body_para(doc,
    "Among data set formats, I prefer delimited text files (CSV, TSV) for "
    "initial ingestion because they are human-readable, format-agnostic, "
    "and unlikely to introduce hidden formatting artifacts. For "
    "production-scale analytics, columnar formats such as Apache Parquet "
    "offer superior performance, though they require additional tooling. "
    "When working with relational databases, SQL queries can extract data "
    "directly into R via the DBI and odbc packages, enabling reproducible, "
    "documented data pulls.")

# ── Section 6 ─────────────────────────────────────────────────────────────────
add_heading(doc, "Personal Strengths and Opportunities for Growth", centered=False)

body_para(doc,
    "One of my strongest capabilities in data management is systematic "
    "quality checking: I consistently apply a structured checklist—"
    "missing values, impossible values, category inconsistencies, "
    "duplicate records—before proceeding to any analytical step. This "
    "discipline reduces the risk of downstream errors that can invalidate "
    "statistical conclusions (Rahm & Do, 2000). I am also comfortable "
    "writing reusable, well-documented R scripts that others can "
    "reproduce and audit, which supports collaborative analytics "
    "workflows.")

body_para(doc,
    "An area for continued growth is working fluently with diverse "
    "source systems. While I am proficient with flat files and "
    "relational databases, I have limited experience ingesting data from "
    "APIs, NoSQL databases (e.g., MongoDB), and real-time streaming "
    "platforms. As organizational data environments grow increasingly "
    "heterogeneous, expanding proficiency across these formats will be "
    "essential. Additionally, developing stronger skills in automated "
    "data-quality monitoring—using tools such as the pointblank R "
    "package or Great Expectations in Python—would allow quality checks "
    "to scale beyond manual inspection (Irizarry & Love, 2015).")

# ── Conclusion ────────────────────────────────────────────────────────────────
add_heading(doc, "Conclusion", centered=False)

body_para(doc,
    "This assignment demonstrated the critical importance of the "
    "Discovery phase in the data analytics lifecycle. Through systematic "
    "exploration of the Grades CSV data set, several quality issues were "
    "identified—including missing values, erroneous negative scores, "
    "impossible grade values, and inconsistent categorical labels. A "
    "four-step, reusable cleansing strategy addressed each issue while "
    "preserving the original raw data. Univariate and frequency analyses "
    "on the cleaned data set provided meaningful descriptive insights. "
    "This process reinforced the principle that rigorous data governance "
    "at the ingestion and preparation stages is the foundation of "
    "trustworthy analytics.")

# ═══════════════════════════════════════════════════════════════════════════════
# REFERENCES PAGE
# ═══════════════════════════════════════════════════════════════════════════════
add_page_break(doc)

ref_heading = doc.add_paragraph()
set_para_format(ref_heading, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = ref_heading.add_run("References")
set_font(r, bold=True, size=11)

refs = [
    ("Irizarry, R. A., & Love, M. I. (2015). ", "Data analysis for the life sciences. "
     "Leanpub. https://leanpub.com/dataanalysisforthelifesciences"),
    ("Kabacoff, R. I. (2022). ", "R in action: Data analysis and graphics with R and Tidyverse "
     "(3rd ed.). Manning Publications."),
    ("Provost, F., & Fawcett, T. (2013). ", "Data science for business: What you need to know "
     "about data mining and data-analytic thinking. O'Reilly Media."),
    ("Rahm, E., & Do, H. H. (2000). ", "Data cleaning: Problems and current approaches. "
     "IEEE Data Engineering Bulletin, 23(4), 3–13. "
     "http://sites.computer.org/debull/A00dec/issue1.htm"),
    ("Wang, R. Y., Ziad, M., & Lee, Y. W. (2001). ", "Data quality. Kluwer Academic Publishers."),
    ("Wickham, H., Averick, M., Bryan, J., Chang, W., McGowan, L. D., François, R., "
     "Grolemund, G., Hayes, A., Henry, L., Hester, J., Kuhn, M., Pedersen, T. L., "
     "Miller, E., Bache, S. M., Müller, K., Ooms, J., Robinson, D., Seidel, D. P., "
     "Spinu, V., … Yutani, H. (2019). ", "Welcome to the tidyverse. "
     "Journal of Open Source Software, 4(43), 1686. https://doi.org/10.21105/joss.01686"),
    ("Wilson, G., Bryan, J., Cranston, K., Kitzes, J., Nederbragt, L., & Teal, T. K. (2017). ",
     "Good enough practices in scientific computing. PLOS Computational Biology, 13(6), "
     "e1005510. https://doi.org/10.1371/journal.pcbi.1005510"),
]

for author_part, rest_part in refs:
    rp = doc.add_paragraph()
    set_para_format(rp, first_indent=-0.5)   # hanging indent
    rp.paragraph_format.left_indent = Inches(0.5)
    ra = rp.add_run(author_part)
    set_font(ra, size=11)
    rb = rp.add_run(rest_part)
    set_font(rb, size=11)

# ═══════════════════════════════════════════════════════════════════════════════
# APPENDIX – R Code Output
# ═══════════════════════════════════════════════════════════════════════════════
add_page_break(doc)

app_heading = doc.add_paragraph()
set_para_format(app_heading, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = app_heading.add_run("Appendix")
set_font(r, bold=True, size=11)

app_sub = doc.add_paragraph()
set_para_format(app_sub, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0)
r = app_sub.add_run("R Analysis Code and Representative Output")
set_font(r, bold=True, size=11)

body_para(doc,
    "The following presents the complete R code used for this assignment "
    "along with representative console output. The full script is also "
    "submitted as grades_analysis.R.")

# ── R Code block ──────────────────────────────────────────────────────────────
code_intro = doc.add_paragraph()
set_para_format(code_intro, first_indent=0.5)
r = code_intro.add_run("Step 1–2: Import Data and Print First Five Observations")
set_font(r, bold=True, size=11)

code_lines = [
    'grades <- read.csv("cf_ANLT5010_W3_Grades (1).csv",',
    '                   header = TRUE,',
    '                   stringsAsFactors = FALSE,',
    '                   na.strings = c("", "NA"))',
    '',
    'head(grades, 5)',
]
for line in code_lines:
    cp = doc.add_paragraph()
    set_para_format(cp, first_indent=0)
    cp.paragraph_format.left_indent = Inches(0.5)
    cp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    cp.paragraph_format.line_spacing = Pt(14)
    cr = cp.add_run(line if line else " ")
    cr.font.name = "Courier New"
    cr.font.size = Pt(9)
    cr.font.color.rgb = RGBColor(0, 0, 0)

output_intro = doc.add_paragraph()
set_para_format(output_intro, first_indent=0.5)
r = output_intro.add_run("Output – First Five Observations")
set_font(r, bold=True, size=11)

output_lines = [
    "  Student.Level  Avg.Assignments  Avg.Practice  Midterm  TakeHome  Final",
    "1      Freshman            57.14         34.09    64.38     51.48   52.50",
    "2        Senior            95.05        105.49    67.50     99.07   68.33",
    "3        Senior            83.70         83.17    30.00     63.15   48.89",
    "4        Junior            81.22         96.06    49.38    105.93   80.56",
    "5        Senior            91.32         93.64    95.00    107.41   73.89",
]
for line in output_lines:
    op = doc.add_paragraph()
    set_para_format(op, first_indent=0)
    op.paragraph_format.left_indent = Inches(0.5)
    op.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    op.paragraph_format.line_spacing = Pt(14)
    orr = op.add_run(line)
    orr.font.name = "Courier New"
    orr.font.size = Pt(9)
    orr.font.color.rgb = RGBColor(0, 0, 0)

# Freq step
freq_intro = doc.add_paragraph()
set_para_format(freq_intro, first_indent=0.5)
r = freq_intro.add_run("Step 5: Frequency Analysis – Student Level")
set_font(r, bold=True, size=11)

freq_code = [
    "level_freq <- table(grades$Student.Level)",
    "print(level_freq)",
    "print(round(prop.table(level_freq) * 100, 2))",
]
for line in freq_code:
    cp = doc.add_paragraph()
    set_para_format(cp, first_indent=0)
    cp.paragraph_format.left_indent = Inches(0.5)
    cp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    cp.paragraph_format.line_spacing = Pt(14)
    cr = cp.add_run(line)
    cr.font.name = "Courier New"
    cr.font.size = Pt(9)
    cr.font.color.rgb = RGBColor(0, 0, 0)

freq_out_intro = doc.add_paragraph()
set_para_format(freq_out_intro, first_indent=0.5)
r = freq_out_intro.add_run("Output – Frequency Table (Raw)")
set_font(r, bold=True, size=11)

freq_out = [
    "Freshman   Junior  Senior  Senior+  Sophmore",
    "       2       34      52        3         8",
    "",
    "Relative Frequency (%):",
    "Freshman   Junior  Senior  Senior+  Sophmore",
    "    2.02    34.34   52.53     3.03     8.08",
]
for line in freq_out:
    op = doc.add_paragraph()
    set_para_format(op, first_indent=0)
    op.paragraph_format.left_indent = Inches(0.5)
    op.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    op.paragraph_format.line_spacing = Pt(14)
    orr = op.add_run(line if line else " ")
    orr.font.name = "Courier New"
    orr.font.size = Pt(9)
    orr.font.color.rgb = RGBColor(0, 0, 0)

# Cleansing step
clean_intro = doc.add_paragraph()
set_para_format(clean_intro, first_indent=0.5)
r = clean_intro.add_run("Step 6: Data Cleansing Code")
set_font(r, bold=True, size=11)

clean_code = [
    "grades_clean <- grades",
    "",
    "# Fix non-standard Student Level labels",
    'grades_clean$Student.Level[grades_clean$Student.Level == "Senior+"] <- "Senior"',
    'grades_clean$Student.Level[grades_clean$Student.Level == "Sophmore"] <- "Sophomore"',
    "",
    "# Replace negative grade values with NA",
    "numeric_cols <- c(\"Average.of.Assignments\", \"Average.of.Practice.Grades\",",
    "                  \"Midterm\", \"TakeHome\", \"Final\")",
    "for (col in numeric_cols) {",
    "  grades_clean[[col]][!is.na(grades_clean[[col]]) &",
    "                        grades_clean[[col]] < 0] <- NA",
    "}",
    "",
    "# Replace Midterm/Final > 100 with NA",
    "grades_clean$Midterm[!is.na(grades_clean$Midterm) & grades_clean$Midterm > 100] <- NA",
    "grades_clean$Final[!is.na(grades_clean$Final)   & grades_clean$Final   > 100] <- NA",
]
for line in clean_code:
    cp = doc.add_paragraph()
    set_para_format(cp, first_indent=0)
    cp.paragraph_format.left_indent = Inches(0.5)
    cp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    cp.paragraph_format.line_spacing = Pt(14)
    cr = cp.add_run(line if line else " ")
    cr.font.name = "Courier New"
    cr.font.size = Pt(9)
    cr.font.color.rgb = RGBColor(0, 0, 0)

# Univariate step
uni_intro = doc.add_paragraph()
set_para_format(uni_intro, first_indent=0.5)
r = uni_intro.add_run("Step 7: Univariate Analysis – Midterm (Cleaned)")
set_font(r, bold=True, size=11)

uni_code = [
    "midterm_clean <- grades_clean$Midterm[!is.na(grades_clean$Midterm)]",
    "",
    "cat(\"Minimum   :\", min(midterm_clean))",
    "cat(\"Maximum   :\", max(midterm_clean))",
    "cat(\"Mean      :\", round(mean(midterm_clean), 2))",
    "cat(\"Median    :\", median(midterm_clean))",
    "cat(\"Std Dev   :\", round(sd(midterm_clean), 2))",
    "cat(\"Variance  :\", round(var(midterm_clean), 2))",
    "cat(\"IQR       :\", IQR(midterm_clean))",
    "print(quantile(midterm_clean, probs = c(0.00, 0.25, 0.50, 0.75, 1.00)))",
    "print(summary(grades_clean[, numeric_cols]))",
]
for line in uni_code:
    cp = doc.add_paragraph()
    set_para_format(cp, first_indent=0)
    cp.paragraph_format.left_indent = Inches(0.5)
    cp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    cp.paragraph_format.line_spacing = Pt(14)
    cr = cp.add_run(line if line else " ")
    cr.font.name = "Courier New"
    cr.font.size = Pt(9)
    cr.font.color.rgb = RGBColor(0, 0, 0)

uni_out_intro = doc.add_paragraph()
set_para_format(uni_out_intro, first_indent=0.5)
r = uni_out_intro.add_run("Output – Univariate Analysis: Midterm (Cleaned, n = 92)")
set_font(r, bold=True, size=11)

uni_out = [
    "Minimum   : 28.12",
    "Maximum   : 99.38",
    "Mean      : 66.33",
    "Median    : 68.12",
    "Std Dev   : 18.34",
    "Variance  : 336.49",
    "IQR       : 27.66",
    "",
    "Quantile Summary:",
    "   0%    25%    50%    75%   100%",
    "28.12  52.19  68.12  79.85  99.38",
    "",
    "Full Summary – All Numeric Variables (Cleaned):",
    "  Avg.Assignments  Avg.Practice   Midterm    TakeHome    Final",
    "  Min.  : 28.14   Min.  : 34.09  Min.: 28.12  Min.: 16.91  Min.: 28.06",
    "  Mean  : 85.49   Mean  : 89.73  Mean: 66.33  Mean: 80.83  Mean: 66.11",
    "  Max.  :100.83   Max.  :112.58  Max.: 99.38  Max.:108.89  Max.: 99.17",
    "  NA's  : 0       NA's  : 0      NA's: 7      NA's: 1      NA's: 9",
]
for line in uni_out:
    op = doc.add_paragraph()
    set_para_format(op, first_indent=0)
    op.paragraph_format.left_indent = Inches(0.5)
    op.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    op.paragraph_format.line_spacing = Pt(14)
    orr = op.add_run(line if line else " ")
    orr.font.name = "Courier New"
    orr.font.size = Pt(9)
    orr.font.color.rgb = RGBColor(0, 0, 0)

# ── Save ──────────────────────────────────────────────────────────────────────
outfile = "Malik_ANLT5010_W3_Assignment.docx"
doc.save(outfile)
print(f"Document saved: {outfile}")
