
import pandas as pd
import numpy as np
import re
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries


# ==========================================
# 1. FILE CONFIGURATION
# ==========================================

INPUT_FILE = Path(
    r"D:\Salma\DEPI round 5\Graduation_Project\final_data\Final_SEER_Cancer_Data.xlsx"
)

OUTPUT_FILE = INPUT_FILE.parent / "SEER_Cleaned_Data.csv"


# ==========================================
# 2. CUSTOM FUNCTIONS
# ==========================================

def fn_num(value):
    """Equivalent to Power Query fnNum."""

    try:
        if pd.isna(value) or str(value).strip() == "":
            return np.nan

        return pd.to_numeric(value, errors="raise")

    except (ValueError, TypeError):
        return np.nan


def fn_blank(value):
    """Equivalent to Power Query fnBlank."""

    if pd.isna(value):
        return "Unknown"

    text = str(value).strip()

    if text == "" or text.lower() == "blank(s)":
        return "Unknown"

    return text


def fn_mets(value):
    """Equivalent to Power Query fnMets."""

    # FIX 1: strip spaces and accept "No", "No; ..." and "None; ..."
    if pd.isna(value):
        text = ""
    else:
        text = str(value).strip().upper()

    if text == "1" or text.startswith("YES"):
        return "Yes"

    elif (
        text in ("0", "NO")
        or text.startswith("NONE")
        or text.startswith("NO;")
        or text.startswith("NO,")
        or text.startswith("NO ")
    ):
        return "No"

    return "Unknown"



def text_value(value):
    """Convert Excel values to text while keeping missing values."""

    if pd.isna(value):
        return pd.NA

    # Avoid converting 2020 into 2020.0
    if isinstance(value, (int, float, np.integer, np.floating)):
        if float(value).is_integer():
            return str(int(value))

    return str(value)

# ==========================================
# 3. IMPORT EXCEL TABLES
# ==========================================

def import_excel_tables(file_path):

    workbook = load_workbook(
        file_path,
        read_only=False,
        data_only=True
    )

    tables_list = []

    for worksheet in workbook.worksheets:

        for table in worksheet.tables.values():

            # Get table boundaries
            min_col, min_row, max_col, max_row = (
                range_boundaries(table.ref)
            )

            # Read table contents
            rows = list(
                worksheet.iter_rows(
                    min_row=min_row,
                    max_row=max_row,
                    min_col=min_col,
                    max_col=max_col,
                    values_only=True
                )
            )

            headers = rows[0]

            df = pd.DataFrame(
                rows[1:],
                columns=headers
            )

            # Add cancer site from table name
            df["Cancer Site"] = table.name

            # Remove trailing numbers and replace underscores
            site_name = re.sub(r"\d+$", "", table.name)
            site_name = site_name.replace("_", " ").strip()

            df["Cancer Site"] = site_name

            tables_list.append(df)
    workbook.close()

    if not tables_list:
        raise ValueError("No Excel tables were found!")

    return pd.concat(
        tables_list,
        ignore_index=True,
        sort=False
    )


# Import and append
df = import_excel_tables(INPUT_FILE)

print("Tables imported successfully!")
print("Dataset shape:", df.shape)
print("Cancer sites:", df["Cancer Site"].unique())

# ==========================================
# 4. RENAME COLUMNS
# ==========================================

rename_columns = {
    "Age recode with <1 year olds and 90+": "Age Group",
    "Year of diagnosis": "Diagnosis Year",
    "Race recode (W, B, AI, API)": "Race",
    "Site recode ICD-O-3/WHO 2008": "Subsite",
    "Behavior code ICD-O-3": "Behavior",
    "Combined Summary Stage with Expanded Regional Codes (2004+)": "Stage",
    "Radiation recode": "Radiation",
    "Chemotherapy recode (yes, no/unk)": "Chemo",
    "COD to site recode": "Cause of Death",
    "Survival months flag": "Survival Flag",
    "SEER cause-specific death classification": "CSS Death",
    "Vital status recode (study cutoff used)": "Vital Status",
    "Rural-Urban Continuum Code": "RUCC",
    "Regional nodes examined (1988+)": "Nodes Examined",
    "Regional nodes positive (1988+)": "Nodes Positive",
    "Tumor Size Summary (2016+)": "Tumor Size Raw",
    "RX Summ--Surg Prim Site (1998-2022)": "Surgery Code",
    "Derived Summary Grade 2018 (2018+)": "Grade",
    "Time from diagnosis to treatment in days recode": "Days to Treatment Raw",
    "Grade Clinical (2018+)": "Grade Clinical",
    "Sequence number": "Sequence No",
    "Record number recode": "Record No",
    "Year of follow-up recode": "Follow-up Year",
    "SEER Combined Mets at DX-bone (2010+)": "Mets Bone",
    "SEER Combined Mets at DX-brain (2010+)": "Mets Brain",
    "SEER Combined Mets at DX-liver (2010+)": "Mets Liver",
    "SEER Combined Mets at DX-lung (2010+)": "Mets Lung",
    "Mets at DX-Distant LN (2016+)": "Mets Distant LN",
    "Mets at DX-Other (2016+)": "Mets Other",
    "Survival months": "Survival Months Raw",
    "Primary Site - labeled": "Primary Site Labeled"
}

df = df.rename(columns=rename_columns)


# ==========================================
# 5. CONVERT ALL COLUMNS TO TEXT
# ==========================================

for col in df.columns:
    df[col] = df[col].map(text_value)


# ==========================================
# 6. STANDARDIZE CATEGORICAL COLUMNS
# ==========================================

cat_cols = [
    "Sex",
    "Race",
    "Subsite",
    "Stage",
    "Grade",
    "Grade Clinical",
    "RUCC",
    "Cause of Death",
    "Primary Site Labeled"
]

for col in cat_cols:
    df[col] = df[col].map(fn_blank)


# ==========================================
# 7. CONVERT YEAR COLUMNS TO NUMERIC
# ==========================================

df["Diagnosis Year"] = pd.to_numeric(
    df["Diagnosis Year"].map(fn_num)
).astype("Int64")

df["Follow-up Year"] = pd.to_numeric(
    df["Follow-up Year"].map(fn_num)
).astype("Int64")


# ==========================================
# 8. FILTER ROWS
# ==========================================

behavior = df["Behavior"].fillna("").str.upper()

df = df[
    df["Diagnosis Year"].between(2020, 2022) &
    (
        (behavior == "3") |
        behavior.str.startswith("MALIGNANT")
    )
].copy()

print("After filtering:", df.shape)

# ==========================================
# 9. AGE SORT
# ==========================================

df["Age Sort"] = (
    pd.to_numeric(
        df["Age Group"].fillna("").str[:2],
        errors="coerce"
    )
    .fillna(0)
    .astype("int64")
)


# ==========================================
# 10. AGE BAND
# ==========================================

# FIX 2: a missing age goes to "Unknown", not to "Under 40"
age_known = pd.to_numeric(
    df["Age Group"].fillna("").str[:2],
    errors="coerce"
).notna()

df["Age Band"] = np.select(
    [
        ~age_known,
        df["Age Sort"] < 40,
        df["Age Sort"] < 60,
        df["Age Sort"] < 75
    ],
    [
        "Unknown",
        "Under 40",
        "40-59",
        "60-74"
    ],
    default="75+"
)


# ==========================================
# 11. STAGE GROUP
# ==========================================

stage = df["Stage"].fillna("")

df["Stage Group"] = np.select(
    [
        stage.str.startswith("Localized"),
        stage.str.startswith("Regional"),
        stage.str.startswith("Distant")
    ],
    [
        "Localized",
        "Regional",
        "Distant"
    ],
    default="Unknown/Unstaged"
)


# ==========================================
# 12. STAGE SORT
# ==========================================

stage_order = {
    "Localized": 1,
    "Regional": 2,
    "Distant": 3,
    "Unknown/Unstaged": 4
}

df["Stage Sort"] = (
    df["Stage Group"]
    .map(stage_order)
    .astype("int64")
)

# ==========================================
# 13. TUMOR SIZE
# ==========================================

tumor_size = pd.to_numeric(
    df["Tumor Size Raw"].map(fn_num)
)

df["Tumor Size mm"] = tumor_size.where(
    (tumor_size >= 1) & (tumor_size <= 988)
)

df["Tumor Size Category"] = np.select(
    [
        tumor_size.isna(),
        tumor_size == 0,
        tumor_size == 990,
        tumor_size.between(1, 20),
        tumor_size.between(21, 50),
        tumor_size.between(51, 988)
    ],
    [
        "Unknown",
        "No tumor found",
        "Microscopic focus",
        "1-20 mm",
        "21-50 mm",
        "Over 50 mm"
    ],
    default="Unknown"
)


# ==========================================
# 14. LYMPH NODES POSITIVE
# ==========================================

n_pos = pd.to_numeric(
    df["Nodes Positive"].map(fn_num)
)

df["Nodes Positive N"] = n_pos.where(n_pos <= 90)

df["Nodes Positive Status"] = np.select(
    [
        n_pos == 0,
        n_pos.between(1, 90),
        n_pos.isin([95, 97]),
        n_pos == 98
    ],
    [
        "Negative",
        "Positive",
        "Positive",
        "No nodes examined"
    ],
    default="Unknown"
)


# ==========================================
# 15. LYMPH NODES EXAMINED
# ==========================================

n_exam = pd.to_numeric(
    df["Nodes Examined"].map(fn_num)
)

df["Nodes Examined N"] = n_exam.where(
    n_exam <= 90
)

df["Nodes Examined Status"] = np.select(
    [
        n_exam == 0,
        n_exam.between(1, 90),
        n_exam.between(95, 98)
    ],
    [
        "None examined",
        "Examined",
        "Examined (count not recorded)"
    ],
    default="Unknown"
)

# ==========================================
# 16. SURGERY GROUP
# ==========================================

surg = pd.to_numeric(
    df["Surgery Code"].map(fn_num)
)

df["Surgery Group"] = np.select(
    [
        surg == 0,
        surg.between(10, 19),
        surg.between(20, 80),
        surg == 90
    ],
    [
        "No surgery",
        "Tumor destruction",
        "Resection",
        "Surgery, NOS"
    ],
    default="Unknown"
)


# ==========================================
# 17. RADIATION GROUP
# ==========================================

radiation = df["Radiation"].fillna("").str.strip().str.upper()

rad_num = pd.to_numeric(radiation, errors="coerce")

df["Radiation Group"] = np.select(
    [
        (rad_num == 0) | radiation.str.startswith("NONE"),

        (
            rad_num.between(1, 5) |
            radiation.str.startswith("BEAM") |
            radiation.str.startswith("RADIOACTIVE") |
            radiation.str.startswith("RADIOISOTOPES") |
            radiation.str.startswith("COMBINATION") |
            radiation.str.startswith("RADIATION, NOS")
        ),

        (rad_num == 7) | radiation.str.contains("REFUSED"),

        (rad_num == 8) | radiation.str.startswith("RECOMMENDED")
    ],
    [
        "None/Unknown",
        "Received",
        "Refused",
        "Recommended, unknown if given"
    ],
    default="Unknown"
)


# ==========================================
# 18. CHEMOTHERAPY GROUP
# ==========================================

chemo = df["Chemo"].fillna("").str.upper()

df["Chemo Group"] = np.where(
    chemo.isin(["1", "YES"]),
    "Yes",
    "No/Unknown"
)


# ==========================================
# 19. DAYS TO TREATMENT
# ==========================================

days = pd.to_numeric(
    df["Days to Treatment Raw"].map(fn_num)
)

df["Days to Treatment"] = days.where(days >= 0)


# ==========================================
# 20. TREATMENT DELAY BAND
# ==========================================

d = df["Days to Treatment"]

df["Treatment Delay Band"] = np.select(
    [
        d.isna(),
        d <= 30,
        d.between(30, 60, inclusive="right"),
        d.between(60, 90, inclusive="right")
    ],
    [
        "No date/Unknown",
        "0-30 days",
        "31-60 days",
        "61-90 days"
    ],
    default="Over 90 days"
)

# ==========================================
# 21. STANDARDIZE METASTASES
# ==========================================

mets_cols = [
    "Mets Bone",
    "Mets Brain",
    "Mets Liver",
    "Mets Lung",
    "Mets Distant LN",
    "Mets Other"
]

# FIX 1 (check): show the original values before they are converted
print("\nOriginal Mets Bone values:")
print(df["Mets Bone"].value_counts(dropna=False).head(10))

for col in mets_cols:
    df[col] = df[col].map(fn_mets)

# FIX 1 (check): after conversion there must be many "No" values
print("\nMets values after cleaning:")
for col in mets_cols:
    print(col, df[col].value_counts().to_dict())


# ==========================================
# 22. METASTASES SITES COUNT
# ==========================================

df["Mets Sites Count"] = (
    df[mets_cols] == "Yes"
).sum(axis=1)


# ==========================================
# 23. ANY DISTANT METASTASES
# ==========================================

any_yes = (df[mets_cols] == "Yes").any(axis=1)

all_no = (df[mets_cols] == "No").all(axis=1)

df["Any Distant Mets"] = np.select(
    [
        any_yes,
        all_no
    ],
    [
        "Yes",
        "No"
    ],
    default="Unknown/Incomplete"
)

# ==========================================
# 24. VITAL STATUS
# ==========================================

vital = df["Vital Status"].fillna("").str.upper()

df["Vital Status"] = np.select(
    [
        vital.isin(["1", "ALIVE"]),
        vital.isin(["0", "4", "DEAD"])  # FIX 3: SEER code 4 = Dead
    ],
    [
        "Alive",
        "Dead"
    ],
    default="Unknown"
)



# ==========================================
# 25. OUTCOME
# ==========================================

vital = df["Vital Status"]

css = df["CSS Death"].fillna("").str.upper()

df["Outcome"] = np.select(
    [
        vital == "Alive",

        css.str.startswith("DEAD (ATTRIBUTABLE"),

        css.str.startswith("DEAD (MISSING"),

        css.str.startswith("ALIVE OR DEAD")
    ],
    [
        "Alive",
        "Died of this cancer",
        "Died, cause unknown",
        "Died of other cause"
    ],
    default="Unknown/N/A"
)


# ==========================================
# 26. SURVIVAL MONTHS
# ==========================================

surv_months = pd.to_numeric(
    df["Survival Months Raw"].map(fn_num)
)

surv_flag = (
    df["Survival Flag"]
    .fillna("")
    .str.strip()
    .str.upper()
)

valid_flag = (
    surv_flag.isin(["0", "1", "2", "3"]) |
    surv_flag.str.startswith("COMPLETE") |
    surv_flag.str.startswith("INCOMPLETE")
)

valid_months = (
    surv_months.notna() &
    (surv_months <= 9998) &
    valid_flag
)

df["Survival Months"] = surv_months.where(
    valid_months
)


# ==========================================
# 27. SURVIVAL VALIDITY
# ==========================================

df["Valid For Survival"] = (
    df["Survival Months"].notna()
)


# ==========================================
# 28. EVENT INDICATORS
# ==========================================

df["Event Cancer Specific"] = (
    df["Outcome"] == "Died of this cancer"
).astype("int64")

# ==========================================
# 29. PRIMARY TYPE
# ==========================================

sequence = (
    df["Sequence No"]
    .fillna("")
    .str.strip()
    .str.upper()
)

seq_num = pd.to_numeric(sequence, errors="coerce")

df["Primary Type"] = np.select(
    [
        (seq_num == 0) |
        sequence.str.startswith("ONE PRIMARY"),

        seq_num.between(1, 59) |
        sequence.str.contains("PRIMARIES")
    ],
    [
        "Single primary",
        "Multiple primaries"
    ],
    default="Unknown"
)


# ==========================================
# 30. PRIMARY SITE CODE AND NAME
# ==========================================

primary_site = df["Primary Site Labeled"].fillna("")

has_dash = primary_site.str.contains("-", regex=False)

df["Primary Site Code"] = (
    primary_site.str.split("-", n=1).str[0].str.strip()
    .where(has_dash, None)
)

df["Primary Site Name"] = (
    primary_site.str.split("-", n=1).str[-1].str.strip()
)


# ==========================================
# 31. TUMOR KEY
# ==========================================

df["Tumor Key"] = (
    df["Patient ID"].fillna("") + "|" +
    df["Cancer Site"].fillna("") + "|" +
    df["Record No"].fillna("")
)


# ==========================================
# 32. REMOVE COMPLETELY IDENTICAL ROWS
# ==========================================

df = df.drop_duplicates().copy()


# ==========================================
# 33. RUCC SHORT
# ==========================================

rucc = df["RUCC"].fillna("")

df["RUCC Short"] = np.select(
    [
        rucc.str.startswith(
            "Nonmetropolitan counties adjacent"
        ),

        rucc.str.startswith(
            "Nonmetropolitan counties not adjacent"
        ),

        rucc.str.contains("ge 1 million", regex=False),

        rucc.str.contains("250,000 to", regex=False),

        rucc.str.contains("lt 250", regex=False)
    ],
    [
        "Non-metro, adjacent",
        "Non-metro, not adjacent",
        "Metro 1M+",
        "Metro 250K-1M",
        "Metro under 250K"
    ],
    default="Unknown"
)


# ==========================================
# 34. URBAN / RURAL GROUP
# ==========================================

df["Urban Rural Group"] = np.select(
    [
        df["RUCC Short"].str.startswith("Metro"),
        df["RUCC Short"].str.startswith("Non-metro")
    ],
    [
        "Metropolitan",
        "Non-metropolitan"
    ],
    default="Unknown"
)

# ==========================================
# CREATE RUCC SORT COLUMN
# ==========================================

rucc_sort_mapping = {
    "Metro 1M+": 1,
    "Metro 250K-1M": 2,
    "Metro under 250K": 3,
    "Non-metro, adjacent": 4,
    "Non-metro, not adjacent": 5,
    "Unknown": 6
}

df["RUCC Sort"] = df["RUCC Short"].map(
    rucc_sort_mapping
)

# Validate mapping
if df["RUCC Sort"].isna().any():
    raise ValueError(
        "Some RUCC categories do not have a sorting value!"
    )

df["RUCC Sort"] = df["RUCC Sort"].astype("int64")

print("\nRUCC Sort created successfully!")
print(
    df[["RUCC Short", "RUCC Sort"]]
    .drop_duplicates()
    .sort_values("RUCC Sort")
    .to_string(index=False)
)
# ==========================================
# 35. SURGERY DONE
# ==========================================

df["Surgery Done"] = np.select(
    [
        df["Surgery Group"] == "No surgery",
        df["Surgery Group"] == "Unknown"
    ],
    [
        "No",
        "Unknown"
    ],
    default="Yes"
)

# ==========================================
# 36. REMOVE RAW COLUMNS
# ==========================================

raw_columns = [
    "Behavior",
    "Tumor Size Raw",
    "Nodes Positive",
    "Nodes Examined",
    "Days to Treatment Raw",
    "Survival Months Raw",
    "Primary Site Labeled"
]

df = df.drop(
    columns=raw_columns,
    errors="ignore"
)


# ==========================================
# 37. FINAL COLUMN ORDER
# ==========================================

col_order = [

    # Identifiers
    "Tumor Key", "Patient ID", "Record No",
    "Sequence No", "Primary Type",

    # Time
    "Diagnosis Year", "Follow-up Year",

    # Demographics
    "Sex", "Age Group", "Age Sort",
    "Age Band", "Race",

    # Geography
    "RUCC", "RUCC Short", "RUCC Sort",
    "Urban Rural Group",

    # Cancer site
    "Cancer Site", "Primary Site Code",
    "Primary Site Name", "Subsite",

    # Stage and severity
    "Stage", "Stage Group", "Stage Sort",
    "Grade", "Grade Clinical",
    "Tumor Size mm", "Tumor Size Category",

    # Lymph nodes
    "Nodes Examined N", "Nodes Examined Status",
    "Nodes Positive N", "Nodes Positive Status",

    # Metastases
    "Mets Bone", "Mets Brain", "Mets Liver",
    "Mets Lung", "Mets Distant LN", "Mets Other",
    "Mets Sites Count", "Any Distant Mets",

    # Treatment
    "Surgery Code", "Surgery Group", "Surgery Done",
    "Radiation", "Radiation Group",
    "Chemo", "Chemo Group",
    "Days to Treatment", "Treatment Delay Band",

    # Outcomes
    "Vital Status", "CSS Death", "Cause of Death",
    "Outcome", "Survival Flag", "Survival Months",
    "Valid For Survival", "Event Overall",
    "Event Cancer Specific"
]


# Reorder existing columns and preserve any additional columns
existing_order = [
    col for col in col_order if col in df.columns
]

remaining_columns = [
    col for col in df.columns if col not in existing_order
]

df = df[existing_order + remaining_columns]


# ==========================================
# 38. REMOVE DUPLICATE TUMOR KEYS
# ==========================================

df = df.drop_duplicates(
    subset=["Tumor Key"],
    keep="first"
)



# ==========================================================
# 39. DATA MODELLING — BUILD STAR SCHEMA
# ==========================================================

from pathlib import Path
import numpy as np
import pandas as pd


# ----------------------------------------------------------
# 39.1 DEFINE OUTPUT DIRECTORY
# ----------------------------------------------------------

OUTPUT_DIR = Path(OUTPUT_FILE).parent
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


# ----------------------------------------------------------
# 39.2 CHECK REQUIRED SOURCE COLUMNS
# ----------------------------------------------------------

# Create Event Overall if it does not already exist

if "Event Overall" not in df.columns:

    df["Event Overall"] = (
        df["Vital Status"] == "Dead"
    ).astype("int64")

    print("Event Overall created successfully.")

required_columns = [

    # Identifiers
    "Tumor Key", "Patient ID", "Record No",
    "Sequence No", "Primary Type",

    # Time
    "Diagnosis Year", "Follow-up Year",

    # Patient
    "Sex", "Race",

    # Geography
    "RUCC", "RUCC Short", "RUCC Sort",
    "Urban Rural Group",

    # Cancer
    "Cancer Site", "Primary Site Code",
    "Primary Site Name", "Subsite",

    # Stage and grade
    "Stage", "Stage Group", "Stage Sort",
    "Grade", "Grade Clinical",

    # Tumor measurements
    "Tumor Size mm", "Tumor Size Category",
    "Nodes Examined N", "Nodes Examined Status",
    "Nodes Positive N", "Nodes Positive Status",

    # Metastasis
    "Mets Bone", "Mets Brain", "Mets Liver",
    "Mets Lung", "Mets Distant LN", "Mets Other",
    "Mets Sites Count", "Any Distant Mets",

    # Treatment
    "Surgery Code", "Surgery Group", "Surgery Done",
    "Radiation", "Radiation Group",
    "Chemo", "Chemo Group",
    "Days to Treatment", "Treatment Delay Band",

    # Outcomes
    "Vital Status", "CSS Death", "Cause of Death",
    "Outcome", "Survival Flag", "Survival Months",
    "Valid For Survival", "Event Overall",
    "Event Cancer Specific"
]

missing_columns = [
    col for col in required_columns
    if col not in df.columns
]

if missing_columns:
    raise ValueError(
        f"Missing required columns: {missing_columns}"
    )

assert df["Tumor Key"].is_unique, (
    "Tumor Key must be unique before modelling."
)

assert df["Patient ID"].notna().all(), (
    "Patient ID contains missing values."
)

print("\nSource data checks passed.")
print("Source rows:", len(df))


# ----------------------------------------------------------
# 39.3 HELPER FUNCTION — CREATE DIMENSION KEYS
# ----------------------------------------------------------

def create_dimension(
    source_df,
    attributes,
    key_name
):
    """
    Create a dimension table from distinct attribute
    combinations and assign a surrogate integer key.

    Missing values are preserved as distinct combinations.
    """

    dimension = (
        source_df[attributes]
        .drop_duplicates()
        .reset_index(drop=True)
    )

    dimension.insert(
        0,
        key_name,
        np.arange(1, len(dimension) + 1)
    )

    return dimension


# ----------------------------------------------------------
# 39.4 DIMENSION — PATIENT
# ----------------------------------------------------------

# Patient ID is the natural primary key.
# No generated PatientKey.

DimPatient = (
    df[
        ["Patient ID", "Sex", "Race"]
    ]
    .drop_duplicates()
    .reset_index(drop=True)
)

# Each Patient ID must have exactly one demographic record.
if DimPatient["Patient ID"].duplicated().any():
    raise ValueError(
        "Inconsistent patient demographics detected."
    )

print("\nDimPatient created:", len(DimPatient), "rows")


# ----------------------------------------------------------
# 39.5 DIMENSION — CANCER
# ----------------------------------------------------------

DimCancer = create_dimension(
    source_df=df,
    attributes=[
        "Primary Site Code",
        "Cancer Site",
        "Primary Site Name",
        "Subsite"
    ],
    key_name="CancerKey"
)

print("DimCancer created:", len(DimCancer), "rows")


# ----------------------------------------------------------
# 39.6 DIMENSION — GEOGRAPHY
# ----------------------------------------------------------

DimGeography = create_dimension(
    source_df=df,
    attributes=[
        "RUCC",
        "RUCC Short",
        "RUCC Sort",
        "Urban Rural Group"
    ],
    key_name="GeographyKey"
)

print("DimGeography created:", len(DimGeography), "rows")


# ----------------------------------------------------------
# 39.7 DIMENSION — STAGE
# ----------------------------------------------------------

DimStage = create_dimension(
    source_df=df,
    attributes=[
        "Stage",
        "Stage Group",
        "Stage Sort"
    ],
    key_name="StageKey"
)

print("DimStage created:", len(DimStage), "rows")


# ----------------------------------------------------------
# 39.8 DIMENSION — GRADE
# ----------------------------------------------------------

DimGrade = create_dimension(
    source_df=df,
    attributes=[
        "Grade"
    ],
    key_name="GradeKey"
)

# Grade Short belongs in DimGrade, not FactTumor.

grade_mapping = {
    "Grade cannot be assessed; Unknown":
        "Unknown / Not Assessed",

    "High grade":
        "High",

    "Low grade":
        "Low",

    "Moderately differentiated":
        "Moderately Diff.",

    "Poorly differentiated":
        "Poorly Diff.",

    "Site-specific grade system category":
        "Site-Specific",

    "Site-specific grade system category (1)":
        "Site-Specific (1)",

    "Site-specific grade system category (2)":
        "Site-Specific (2)",

    "Site-specific grade system category (3)":
        "Site-Specific (3)",

    "Site-specific grade system category (4)":
        "Site-Specific (4)",

    "Site-specific grade system category (5)":
        "Site-Specific (5)",

    "Site-specific grade system category (M)":
        "Site-Specific (M)",

    "Undifferentiated and anaplastic":
        "Undifferentiated",

    "Well differentiated":
        "Well Diff."
}

DimGrade["Grade Short"] = (
    DimGrade["Grade"]
    .map(grade_mapping)
)

# Make sure every grade has a mapping.
unmapped_grades = DimGrade.loc[
    DimGrade["Grade Short"].isna(),
    "Grade"
].tolist()

if unmapped_grades:
    raise ValueError(
        f"Unmapped Grade values: {unmapped_grades}"
    )

print("DimGrade created:", len(DimGrade), "rows")


# ----------------------------------------------------------
# 39.9 DIMENSION — TREATMENT
# ----------------------------------------------------------

treatment_attributes = [
    "Surgery Code",
    "Surgery Group",
    "Surgery Done",
    "Radiation",
    "Radiation Group",
    "Chemo",
    "Chemo Group"
]

DimTreatment = create_dimension(
    source_df=df,
    attributes=treatment_attributes,
    key_name="TreatmentKey"
)

print("DimTreatment created:", len(DimTreatment), "rows")


# ----------------------------------------------------------
# 39.10 DIMENSION — METASTASIS
# ----------------------------------------------------------

metastasis_attributes = [
    "Mets Bone",
    "Mets Brain",
    "Mets Liver",
    "Mets Lung",
    "Mets Distant LN",
    "Mets Other",
    "Mets Sites Count",
    "Any Distant Mets"
]

DimMetastasis = create_dimension(
    source_df=df,
    attributes=metastasis_attributes,
    key_name="MetastasisKey"
)

print("DimMetastasis created:", len(DimMetastasis), "rows")

# ----------------------------------------------------------
# DIMENSION — OUTCOME
# ----------------------------------------------------------

DimOutcome = create_dimension(
    source_df=df,
    attributes=[
        "Vital Status",
        "CSS Death",
        "Cause of Death",
        "Outcome"
    ],
    key_name="OutcomeKey"
)

print(
    "DimOutcome created:",
    len(DimOutcome),
    "rows"
)

# ----------------------------------------------------------
# 39.11 BUILD FACT TABLE
# ----------------------------------------------------------

# Start with the original cleaned dataset.
FactTumor = df.copy()


# ----------------------------------------------------------
# ADD DIMENSION FOREIGN KEYS
# ----------------------------------------------------------

dimension_merges = [

    (
        DimCancer,
        ["Primary Site Code", "Cancer Site",
         "Primary Site Name", "Subsite"],
        ["CancerKey"]
    ),

    (
        DimGeography,
        ["RUCC", "RUCC Short", "RUCC Sort", "Urban Rural Group"],
        ["GeographyKey"]
    ),

    (
        DimStage,
        ["Stage", "Stage Group", "Stage Sort"],
        ["StageKey"]
    ),

    (
        DimGrade,
        ["Grade"],
        ["GradeKey"]
    ),

    (
        DimTreatment,
        treatment_attributes,
        ["TreatmentKey"]
    ),

    (
        DimMetastasis,
        metastasis_attributes,
        ["MetastasisKey"]
    ),

    (
    DimOutcome,
    [
        "Vital Status",
        "CSS Death",
        "Cause of Death",
        "Outcome"
    ],
    ["OutcomeKey"]
    )
]


for dimension, join_columns, key_columns in dimension_merges:

    FactTumor = FactTumor.merge(
        dimension[
            join_columns + key_columns
        ],
        on=join_columns,
        how="left",
        validate="many_to_one"
    )


# ----------------------------------------------------------
# VERIFY FOREIGN KEYS
# ----------------------------------------------------------

foreign_keys = [
    "CancerKey",
    "GeographyKey",
    "StageKey",
    "GradeKey",
    "TreatmentKey",
    "MetastasisKey",
    "OutcomeKey"
]

for key in foreign_keys:

    unmatched = FactTumor[key].isna().sum()

    if unmatched > 0:
        raise ValueError(
            f"{unmatched} unmatched records for {key}"
        )

    # Convert surrogate keys to integer type.
    FactTumor[key] = FactTumor[key].astype("int64")


print("\nAll dimension foreign keys matched successfully.")


# ----------------------------------------------------------
# 39.12 SELECT FINAL FACT TABLE COLUMNS
# ----------------------------------------------------------

fact_columns = [

    # Primary key and natural patient FK
    "Tumor Key",
    "Patient ID",

    # Dimension foreign keys
    "CancerKey",
    "GeographyKey",
    "StageKey",
    "GradeKey",
    "TreatmentKey",
    "MetastasisKey",
    "OutcomeKey",

    # Record identifiers
    "Record No",
    "Sequence No",
    "Primary Type",

    # Time attributes — no DimYear
    "Diagnosis Year",
    "Follow-up Year",

    # Age attributes — no DimAge
    "Age Group",
    "Age Sort",
    "Age Band",

    # Clinical grade
    "Grade Clinical",

    # Tumor measurements
    "Tumor Size mm",
    "Tumor Size Category",
    "Nodes Examined N",
    "Nodes Examined Status",
    "Nodes Positive N",
    "Nodes Positive Status",

    # Treatment timing
    "Days to Treatment",
    "Treatment Delay Band",

    # Outcomes and survival
    "Survival Flag",
    "Survival Months",
    "Valid For Survival",
    "Event Overall",
    "Event Cancer Specific"
]


missing_fact_columns = [
    col for col in fact_columns
    if col not in FactTumor.columns
]

if missing_fact_columns:
    raise ValueError(
        f"Missing FactTumor columns: {missing_fact_columns}"
    )

FactTumor = FactTumor[fact_columns].copy()


# ----------------------------------------------------------
# 39.13 FINAL FACT TABLE INTEGRITY CHECKS
# ----------------------------------------------------------

# Fact grain: one row per tumor record.

assert FactTumor["Tumor Key"].is_unique, (
    "FactTumor contains duplicate Tumor Keys."
)

assert len(FactTumor) == len(df), (
    "FactTumor row count differs from source data."
)

assert FactTumor["Patient ID"].notna().all(), (
    "FactTumor contains missing Patient IDs."
)

for key in foreign_keys:

    assert FactTumor[key].notna().all(), (
        f"Missing foreign keys found in {key}."
    )

print("\nFactTumor integrity checks passed.")


# ----------------------------------------------------------
# 39.14 EXPORT CLEANED DATA AND FINAL TABLES
# ----------------------------------------------------------

# Export the cleaned source dataset to its original path.
df.to_csv(
    OUTPUT_FILE,
    index=False,
    encoding="utf-8-sig"
)

print("\nCleaned dataset exported:", OUTPUT_FILE)


# Final dimension and fact tables.
tables = {

    "DimPatient": DimPatient,
    "DimCancer": DimCancer,
    "DimGeography": DimGeography,
    "DimStage": DimStage,
    "DimGrade": DimGrade,
    "DimTreatment": DimTreatment,
    "DimMetastasis": DimMetastasis,
    "DimOutcome": DimOutcome,

    "FactTumor": FactTumor
}


for table_name, table in tables.items():

    output_path = OUTPUT_DIR / f"{table_name}.csv"

    table.to_csv(
        output_path,
        index=False,
        encoding="utf-8-sig"
    )

    print(
        f"{table_name}: {len(table):,} rows | "
        f"{len(table.columns)} columns"
    )

# ----------------------------------------------------------
# 39.15 FINAL EXECUTION SUMMARY
# ----------------------------------------------------------

print("\n" + "=" * 55)
print("SEER DATA CLEANING AND MODELLING COMPLETED!")
print("=" * 55)

print("\nSource dataset:")
print("Rows:", f"{len(df):,}")
print("Columns:", len(df.columns))

print("\nFinal Star Schema:")

for table_name, table in tables.items():

    print(
        f"{table_name:<22} "
        f"{len(table):>10,} rows"
    )

print("\nFact table primary key:")
print("Tumor Key")

print("\nPatient relationship:")
print("DimPatient[Patient ID] -> FactTumor[Patient ID]")

print("\nOutput directory:")
print(OUTPUT_DIR)

print("\nAll final CSV tables exported successfully!")
print("=" * 55)



# ==========================================
# EXPORT CLEANED DATA TO CSV
# ==========================================

df.to_csv(
    OUTPUT_FILE,
    index=False,
    encoding="utf-8-sig"
)


# ==========================================
# 40. EXECUTION SUMMARY
# ==========================================

print("\n================================")
print("DATA CLEANING COMPLETED!")
print("================================")

print("Final rows:", len(df))
print("Final columns:", len(df.columns))
print("Output file:", OUTPUT_FILE)

print("\nCancer site distribution:")
print(df["Cancer Site"].value_counts())

print("\nMissing values:")
print(df.isna().sum())

print("\nExport completed successfully!")

