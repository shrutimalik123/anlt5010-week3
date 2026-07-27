import pandas as pd
import numpy as np

df = pd.read_csv("cf_ANLT5010_W3_Grades (1).csv", na_values=["", "NA"])
print("=== RAW DATA ===")
print("Total rows (incl blank):", len(df))
df = df.dropna(how="all")
print("Valid rows (non-blank):", len(df))
print("Columns:", list(df.columns))
print("Column count:", len(df.columns))

print("\n=== HEAD 5 ===")
print(df.head(5).to_string())

print("\n=== RAW MISSING ===")
print(df.isna().sum())

print("\n=== RAW UNIQUE Student Level ===")
vc = df["Student Level"].value_counts()
print(vc)
n_cats = df["Student Level"].nunique()
print("Total categories:", n_cats)

num_cols = ["Average of Assignments","Average of Practice Grades","Midterm","TakeHome","Final"]

print("\n=== NEGATIVE VALUES (all columns) ===")
for c in num_cols:
    negs = df[df[c] < 0][[c, "Student Level"]]
    if len(negs) > 0:
        print(c, ":", len(negs), "negative rows")
        for idx, row in negs.iterrows():
            print("  Row", idx+2, "(CSV):", row[c])

print("\n=== VALUES > 100 (Midterm and Final only) ===")
for c in ["Midterm", "Final"]:
    over = df[df[c] > 100][[c, "Student Level"]]
    if len(over) > 0:
        print(c, ":", len(over), "rows > 100")
        for idx, row in over.iterrows():
            print("  Row", idx+2, "(CSV):", row[c])

# Clean
df_clean = df.copy()
df_clean["Student Level"] = df_clean["Student Level"].replace("Senior+","Senior").replace("Sophmore","Sophomore")

for c in num_cols:
    df_clean.loc[df_clean[c] < 0, c] = np.nan
df_clean.loc[df_clean["Midterm"] > 100, "Midterm"] = np.nan
df_clean.loc[df_clean["Final"] > 100, "Final"] = np.nan

print("\n=== CLEANED FREQ ===")
vc2 = df_clean["Student Level"].value_counts()
print(vc2)
total = len(df_clean)
print("Percentages (out of", total, "):")
for cat, cnt in vc2.items():
    pct = round(cnt/total*100)
    print("  ", cat, ": n=", cnt, ",", pct, "%")

print("\n=== CLEANED MISSING ===")
print(df_clean[num_cols].isna().sum())

print("\n=== CLEANED MIDTERM UNIVARIATE ===")
m = df_clean["Midterm"].dropna()
print("N:", len(m))
print("Min:", m.min())
print("Max:", m.max())
print("Mean:", round(m.mean(), 2))
print("Median:", round(m.median(), 2))
print("SD:", round(m.std(ddof=1), 2))
print("Var:", round(m.var(ddof=1), 2))
q = m.quantile([0, 0.25, 0.5, 0.75, 1.0])
print("Q0:", round(q[0], 2))
print("Q25:", round(q[0.25], 2))
print("Q50:", round(q[0.5], 2))
print("Q75:", round(q[0.75], 2))
print("Q100:", round(q[1.0], 2))
print("IQR:", round(q[0.75]-q[0.25], 2))

print("\n=== ALL COLUMNS CLEANED SUMMARY ===")
for c in num_cols:
    s = df_clean[c].dropna()
    nas = df_clean[c].isna().sum()
    print(c, ": count=", len(s), ", min=", round(s.min(),2), ", mean=", round(s.mean(),2), ", max=", round(s.max(),2), ", NAs=", nas)

# Sophmore count
soph_count = len(df[df["Student Level"]=="Sophmore"])
print("\nSophmore count:", soph_count)
seniorplus_count = len(df[df["Student Level"]=="Senior+"])
print("Senior+ count:", seniorplus_count)
senior_count = len(df[df["Student Level"]=="Senior"])
print("Senior count (raw):", senior_count)
junior_count = len(df[df["Student Level"]=="Junior"])
print("Junior count (raw):", junior_count)
freshman_count = len(df[df["Student Level"]=="Freshman"])
print("Freshman count (raw):", freshman_count)
sophomore_raw = len(df[df["Student Level"]=="Sophomore"])
print("Sophomore count (raw, correct spelling):", sophomore_raw)

# Verify the specific rows mentioned for missing values
print("\n=== VERIFY SPECIFIC MISSING-VALUE ROWS ===")
print("Row 9 TakeHome (0-idx 7):", df.iloc[7]["TakeHome"])
print("Row 22 Final (0-idx 20):", df.iloc[20]["Final"])
print("Row 40 Final (0-idx 38):", df.iloc[38]["Final"])
print("Row 62 Final (0-idx 60):", df.iloc[60]["Final"])

# Identify ALL rows with missing TakeHome or Final in raw data
print("\n=== ALL RAW MISSING TakeHome ===")
missing_th = df[df["TakeHome"].isna()]
for idx, row in missing_th.iterrows():
    print("  0-idx", idx, "=> CSV row", idx+2)

print("\n=== ALL RAW MISSING Final ===")
missing_f = df[df["Final"].isna()]
for idx, row in missing_f.iterrows():
    print("  0-idx", idx, "=> CSV row", idx+2)

# Check the negative values listed in paper: -75, -85, -56.25, -95
print("\n=== VERIFY SPECIFIC NEGATIVE VALUES ===")
for c in num_cols:
    negs = df[df[c] < 0][c]
    for idx, val in negs.items():
        print("  Col:", c, "CSV row:", idx+2, "Value:", val)

# Values > 100 for ALL 5 columns (to verify Avg columns too)
print("\n=== VALUES > 100 ALL COLUMNS ===")
for c in num_cols:
    over = df[df[c] > 100][c]
    if len(over) > 0:
        print(c, ":", len(over), "rows > 100")
