"""
Data Cleaning Script (Task 1)
Usage:  python clean_data.py your_dataset.csv
Outputs:
  cleaned_data.csv        - cleaned dataset
  cleaning_log.csv        - every problem, rule applied, rows affected
  cleaning_report.xlsx    - tabs: Raw Data, Clean Data, Cleaning Log (upload to Google Sheets)
Raw data is never modified.
"""
import sys
import pandas as pd

if len(sys.argv) < 2:
    sys.exit("Usage: python clean_data.py your_dataset.csv")

path = sys.argv[1]
try:
    raw = pd.read_csv(path)
except UnicodeDecodeError:
    raw = pd.read_csv(path, encoding="latin-1")

df = raw.copy()
log = []


def add(problem, rule, rows):
    log.append({"Problem": problem, "Rule applied": rule, "Rows affected": int(rows)})


# ---------- 2. PROFILE ----------
print("Rows:", len(raw), "| Columns:", raw.shape[1])
profile = pd.DataFrame({
    "dtype": raw.dtypes.astype(str),
    "missing": raw.isna().sum(),
    "missing_%": (raw.isna().mean() * 100).round(2),
    "unique": raw.nunique(),
})
print(profile)
print("Exact duplicate rows:", raw.duplicated().sum())

# ---------- 4a. Clean text columns (trim, collapse spaces, case) ----------
text_cols = df.select_dtypes(include="object").columns
for c in text_cols:
    before = df[c].copy()
    df[c] = df[c].astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    # blank-like strings become real missing values
    df[c] = df[c].replace({"": pd.NA, "na": pd.NA, "n/a": pd.NA, "null": pd.NA,
                           "none": pd.NA, "-": pd.NA, "NA": pd.NA, "N/A": pd.NA})
    changed = (before.fillna("§") != df[c].astype(object).fillna("§")).sum()
    if changed:
        add(f"Extra spaces / blank placeholders in '{c}'",
            "Trimmed spaces, collapsed repeats, converted blank/NA text to missing", changed)

# Standardise case for low-cardinality text columns (e.g. city, gender, category)
for c in text_cols:
    nun = df[c].nunique()
    if 1 < nun <= 50:
        before = df[c].copy()
        df[c] = df[c].str.title()
        changed = (before.fillna("§") != df[c].fillna("§")).sum()
        if changed:
            add(f"Inconsistent text case in '{c}'", "Converted to Title Case", changed)

# Spelling variants: EDIT this after looking at df[col].value_counts()
# format: {"column": {"wrong value": "correct value"}}   (use Title Case, e.g. "Bangalore")
SPELLING_MAP = {
    # "city": {"Bangalore": "Bengaluru", "Blr": "Bengaluru"},
}
for c, m in SPELLING_MAP.items():
    if c in df.columns:
        hit = df[c].isin(m.keys()).sum()
        df[c] = df[c].replace(m)
        add(f"Spelling variants in '{c}'", f"Mapped {m}", hit)

# ---------- 4b. Detect & convert dates / numbers stored as text ----------
for c in text_cols:
    s = df[c].dropna()
    if s.empty:
        continue
    num = pd.to_numeric(s.str.replace(r"[,$₹£€%\s]", "", regex=True), errors="coerce")
    if num.notna().mean() > 0.9:
        before_na = df[c].isna().sum()
        df[c] = pd.to_numeric(df[c].str.replace(r"[,$₹£€%\s]", "", regex=True), errors="coerce")
        add(f"Numbers stored as text in '{c}'", "Removed symbols/commas, converted to numeric",
            df[c].notna().sum())
        continue
    if any(k in c.lower() for k in ["date", "time", "dob", "day"]):
        parsed = pd.to_datetime(s, errors="coerce", dayfirst=True, format="mixed")
        if parsed.notna().mean() > 0.8:
            df[c] = pd.to_datetime(df[c], errors="coerce", dayfirst=True,
                                   format="mixed").dt.strftime("%Y-%m-%d")
            add(f"Mixed date formats in '{c}'", "Parsed all formats, standardised to YYYY-MM-DD",
                parsed.notna().sum())

# ---------- 3a. Remove exact duplicates ----------
dups = df.duplicated().sum()
df = df.drop_duplicates().reset_index(drop=True)
add("Exact duplicate rows", "Dropped duplicates, kept first occurrence", dups)

# ---------- 3b. Missing values ----------
for c in df.columns:
    miss = df[c].isna().sum()
    if miss == 0:
        continue
    pct = miss / len(df) * 100
    if pct > 50:
        df = df.drop(columns=c)
        add(f"'{c}' has {pct:.1f}% missing", "Dropped column (too sparse to be useful)", miss)
    elif pd.api.types.is_numeric_dtype(df[c]):
        med = df[c].median()
        df[c] = df[c].fillna(med)
        add(f"Missing numbers in '{c}'", f"Filled with median ({med:.2f}); robust to outliers", miss)
    else:
        df[c] = df[c].fillna("Unknown")
        add(f"Missing text in '{c}'", "Filled with 'Unknown' (flagged, not guessed)", miss)

# ---------- 5. VALIDATE ----------
assert df.duplicated().sum() == 0, "Duplicates remain!"
assert df.isna().sum().sum() == 0, "Blanks remain!"
for c in df.select_dtypes(include="number").columns:
    neg = (df[c] < 0).sum()
    if neg:
        print(f"WARNING: '{c}' has {neg} negative values - check if valid.")
print(f"\nValidation OK: {len(raw)} raw rows -> {len(df)} clean rows, no duplicates, no blanks.")

# ---------- 6. SAVE ----------
log_df = pd.DataFrame(log)
df.to_csv("cleaned_data.csv", index=False)
log_df.to_csv("cleaning_log.csv", index=False)
try:
    with pd.ExcelWriter("cleaning_report.xlsx") as xw:
        raw.to_excel(xw, "Raw Data", index=False)
        df.to_excel(xw, "Clean Data", index=False)
        log_df.to_excel(xw, "Cleaning Log", index=False)
    print("Saved cleaning_report.xlsx")
except ImportError:
    print("openpyxl not installed: use the CSV files instead.")
print(log_df.to_string(index=False))
