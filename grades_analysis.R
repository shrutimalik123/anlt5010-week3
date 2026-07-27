# ============================================================
# ANLT 5010 – Week 3 Assignment: Data Management Fundamentals
# Author : Shruti Malik
# Instructor: Kyle Camac
# Date   : August 2, 2026
# ============================================================

# ── Step 1: Load / Import the Data ──────────────────────────
grades <- read.csv("cf_ANLT5010_W3_Grades (1).csv",
                   header = TRUE,
                   stringsAsFactors = FALSE,
                   na.strings = c("", "NA"))

# ── Step 2: Print the First Five Observations ───────────────
cat("=== First 5 Observations ===\n")
print(head(grades, 5))

# ── Step 3: Initial Inspection – Note Anything Out of Place ─
cat("\n=== Structure of the Data ===\n")
str(grades)

cat("\n=== Dimensions (rows x columns) ===\n")
print(dim(grades))

cat("\n=== Column Names ===\n")
print(names(grades))

cat("\n=== Summary Statistics (Raw Data) ===\n")
print(summary(grades))

# ── Step 4: Quality-Control Check ───────────────────────────

# 4a. Missing Values
cat("\n=== Missing Values per Column ===\n")
missing_counts <- colSums(is.na(grades))
print(missing_counts)

# 4b. Identify erroneous values – negative grades
cat("\n=== Rows with Negative Grade Values ===\n")
numeric_cols <- c("Average.of.Assignments",
                  "Average.of.Practice.Grades",
                  "Midterm", "TakeHome", "Final")
neg_rows <- grades[rowSums(grades[, numeric_cols] < 0,
                            na.rm = TRUE) > 0, ]
print(neg_rows)

# 4c. Grades exceeding 100 (excluding possible extra-credit TakeHome)
cat("\n=== Midterm or Final Scores Above 100 ===\n")
over100 <- grades[(!is.na(grades$Midterm)  & grades$Midterm  > 100) |
                  (!is.na(grades$Final)    & grades$Final    > 100), ]
print(over100)

# 4d. Non-standard Student Level categories
cat("\n=== Unique Student Level Values ===\n")
print(unique(grades$Student.Level))

# ── Step 5: Frequency Analysis – Qualitative Variable ───────
cat("\n=== Frequency Table: Student Level ===\n")
level_freq <- table(grades$Student.Level)
print(level_freq)

cat("\n=== Relative Frequency (%) ===\n")
print(round(prop.table(level_freq) * 100, 2))

# ── Step 6: Data Cleansing ───────────────────────────────────

grades_clean <- grades

# 6a. Standardise "Senior+" to "Senior"
grades_clean$Student.Level[grades_clean$Student.Level == "Senior+"] <- "Senior"

# 6b. Fix spelling: "Sophmore" → "Sophomore"
grades_clean$Student.Level[grades_clean$Student.Level == "Sophmore"] <- "Sophomore"

# 6c. Replace negative grade values with NA (data-entry errors)
for (col in numeric_cols) {
  grades_clean[[col]][!is.na(grades_clean[[col]]) &
                        grades_clean[[col]] < 0] <- NA
}

# 6d. Replace Midterm/Final values above 100 with NA
grades_clean$Midterm[!is.na(grades_clean$Midterm) &
                       grades_clean$Midterm > 100] <- NA
grades_clean$Final[!is.na(grades_clean$Final) &
                     grades_clean$Final > 100] <- NA

# 6e. Confirm cleaned categories
cat("\n=== Cleaned Student Level Categories ===\n")
print(table(grades_clean$Student.Level))

cat("\n=== Missing Values After Cleansing ===\n")
print(colSums(is.na(grades_clean)))

# ── Step 7: Univariate Analysis – Quantitative Variable ─────
# Using Midterm as the primary quantitative variable

cat("\n=== Univariate Analysis: Midterm (Cleaned) ===\n")

midterm_clean <- grades_clean$Midterm[!is.na(grades_clean$Midterm)]

cat("  Minimum   :", min(midterm_clean), "\n")
cat("  Maximum   :", max(midterm_clean), "\n")
cat("  Mean      :", round(mean(midterm_clean), 2), "\n")
cat("  Median    :", median(midterm_clean), "\n")
cat("  Std Dev   :", round(sd(midterm_clean), 2), "\n")
cat("  Variance  :", round(var(midterm_clean), 2), "\n")
cat("  IQR       :", IQR(midterm_clean), "\n")
cat("  Skewness  :", round(
  (3 * (mean(midterm_clean) - median(midterm_clean))) / sd(midterm_clean), 4),
  "\n")

cat("\n--- Quantile Summary ---\n")
print(quantile(midterm_clean,
               probs = c(0.00, 0.25, 0.50, 0.75, 1.00)))

cat("\n=== Full Univariate Summary (All Numeric Columns, Cleaned) ===\n")
print(summary(grades_clean[, numeric_cols]))

# ── Step 8: Export Cleaned Data ─────────────────────────────
write.csv(grades_clean,
          "cf_ANLT5010_W3_Grades_Cleaned.csv",
          row.names = FALSE)
cat("\nCleaned data written to: cf_ANLT5010_W3_Grades_Cleaned.csv\n")

cat("\n=== Analysis Complete ===\n")
