#importing necessary libraries
import pandas as pd
import pdfplumber
import re
import os
import warnings
warnings.filterwarnings("ignore")

#Extracting Title 1 schools from the PDF

def extract_title1_schools(pdf_path: str) -> pd.DataFrame:
    """
    Parse the federal Title 1 NJ PDF.
    Each line has the format: <7-digit LEA ID>  <DISTRICT NAME>  <AMOUNT>
    Districts with a non-zero allocation are Title 1.
    """
    print("Extracting Title 1 districts from PDF …")

    records = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                line = line.strip()
                m = re.match(r'^(\d{7})\s+(.+?)\s+([\d,]+)\s*$', line)
                if m:
                    _, district, amount_str = m.groups()
                    if int(amount_str.replace(",", "")) > 0:
                        records.append({
                            "district_name": district.strip().title(),
                            "is_title1": 1
                        })

    df = pd.DataFrame(records).drop_duplicates()
    print(f"Found {len(df)} Title 1 districts.\n")
    return df

#Loading enrollment data from the Excel file

def load_enrollment(xlsx_path: str) -> pd.DataFrame:
    """
    Load the NJ DOE 2024-25 enrollment Excel workbook.
    The 'School Level' sheet has columns for each grade.
    We sum grades 5-8 to get total 5-8 enrollment per school.
    """
    print("Loading enrollment data …")

    xl = pd.ExcelFile(xlsx_path)
    print(f"Sheets found: {xl.sheet_names}")

    # Target the school-level sheet (name may vary slightly)
    target = [s for s in xl.sheet_names if "school" in s.lower()]
    sheet = target[0] if target else xl.sheet_names[0]
    print(f"Using sheet: '{sheet}'")

    df = pd.read_excel(xlsx_path, sheet_name=sheet,header=2)

    # Normalize column names
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
    print(f"Columns: {list(df.columns)[:20]} …\n")

    return df


def filter_grades_5_to_8(enroll_df: pd.DataFrame) -> pd.DataFrame:
    """
    Identify grade 5-8 columns and keep them individually per school.
    The NJ DOE 2024-25 file uses word-based column names (after normalisation):
      fifth_grade, sixth_grade, seventh_grade, eighth_grade
    The % columns (e.g. %fifth_grade) are percentages – we skip those.
    Each grade is kept as its own column AND a total is also added.
    """
    grade_name_map = {
        "grade_5": "fifth_grade",
        "grade_6": "sixth_grade",
        "grade_7": "seventh_grade",
        "grade_8": "eighth_grade",
    }

    grade_cols = {}
    for output_name, expected in grade_name_map.items():
        if expected in enroll_df.columns:
            grade_cols[output_name] = expected
        else:
            matches = [
                c for c in enroll_df.columns
                if expected.replace("_grade", "") in c
                and not c.startswith("%")
                and "grade" in c
            ]
            if matches:
                grade_cols[output_name] = matches[0]

    if not grade_cols:
        raise ValueError(
            "Could not locate Grade 5-8 columns.\n"
            f"Columns available: {list(enroll_df.columns)}\n"
            "Expected names like: fifth_grade, sixth_grade, seventh_grade, eighth_grade"
        )

    print(f"Grade 5-8 columns mapped: {grade_cols}")

    # Coerce to numeric and rename to clean output names (grade_5, grade_6 etc.)
    for output_name, col in grade_cols.items():
        enroll_df[output_name] = pd.to_numeric(enroll_df[col], errors="coerce").fillna(0)

    # Also keep a total column — useful for ranking in MySQL
    enroll_df["total_students_5_to_8"] = enroll_df[list(grade_cols.keys())].sum(axis=1)

    print(f"Individual grade columns kept: {list(grade_cols.keys())}")
    print(f"total_students_5_to_8 also added as sum of all four grades.")
    print(f"Total statewide (grades 5-8): {enroll_df['total_students_5_to_8'].sum():,.0f}\n")

    return enroll_df

#Merging datasets

def merge_datasets(enroll_df: pd.DataFrame,
                   title1_df: pd.DataFrame) -> pd.DataFrame:
    """
    Merge enrollment data with Title 1 flag on school name / district.
    Uses fuzzy column detection to handle NJ DOE column naming variations.
    """
    print("Merging enrollment + Title 1 data …")

    # Identify district / school / county columns in enrollment
    dist_col   = next((c for c in enroll_df.columns if "district" in c and "name" in c),
                      next((c for c in enroll_df.columns if "district" in c), None))
    school_col = next((c for c in enroll_df.columns if "school" in c and "name" in c),
                      next((c for c in enroll_df.columns if "school" in c), None))
    county_col = next((c for c in enroll_df.columns if "county" in c and "name" in c),
                      next((c for c in enroll_df.columns if "county" in c), None))

    print(f"Enrollment key columns → district: {dist_col}, "
          f"school: {school_col}, county: {county_col}")

    # Normalise district names: strip suffixes so "ABSECON CITY" matches
    # "Absecon Public Schools District"
    def normalise_district(s):
        s = str(s).upper().strip()
        for pat in [
            r'\s+PUBLIC\s+SCHOOLS?\s+DISTRICT$',
            r'\s+SCHOOL\s+DISTRICT$',
            r'\s+REGIONAL\s+HIGH\s+SCHOOL\b.*$',
            r'\s+HIGH\s+SCHOOL\b.*$',
            r'\s+VOCATIONAL\b.*$',
            r'\s+SPECIAL\s+SERVICES\b.*$',
        ]:
            s = re.sub(pat, '', s)
        s = re.sub(r'\s+(CITY|TOWNSHIP|BOROUGH|TOWN|VILLAGE|REGIONAL|REG)$', '', s)
        return s.strip()

    enroll_df["_dist_key"] = enroll_df[dist_col].apply(normalise_district)
    title1_df["_dist_key"] = title1_df["district_name"].apply(normalise_district)

    district_t1 = title1_df[["_dist_key", "is_title1"]].drop_duplicates("_dist_key")
    merged = enroll_df.merge(district_t1, on="_dist_key", how="left")

    merged["is_title1"] = merged["is_title1"].fillna(0).astype(int)

    title1_schools = merged[merged["is_title1"] == 1].copy()

    print(f"{len(title1_schools)} Title 1 schools matched in enrollment data.\n")

    # Store the key column names for later use
    title1_schools.attrs["dist_col"]   = dist_col
    title1_schools.attrs["school_col"] = school_col
    title1_schools.attrs["county_col"] = county_col

    return title1_schools

# Save the merged Title 1 schools data (ranking will be done in MySQL)
def save_outputs(merged_df: pd.DataFrame, output_dir: str = "."):
    os.makedirs(output_dir, exist_ok=True)

    # Select only the needed columns
    columns_needed = [
        "county_name", "district_name", "school_name",
        "grade_5", "grade_6", "grade_7", "grade_8",
        "total_students_5_to_8"
    ]
    
    # Filter columns and remove rows where total is 0
    clean_df = merged_df[columns_needed]
    # clean_df = clean_df[clean_df["total_students_5_to_8"] > 0]

    path = os.path.join(output_dir, "title1_schools.csv")
    clean_df.to_csv(path, index=False)

    print(f"Rows saved: {len(clean_df)}")
    print(f"Saved: {path}")
    return path


#Main function to run the pipeline

if __name__ == "__main__":
    from tabulate import tabulate

    PDF_PATH  = "/Users/aafrinshaheen/school_assignment/Title_1_schools/title1_nj.pdf"
    XLSX_PATH = "/Users/aafrinshaheen/school_assignment/Enrollment_data/enrollment_2425.xlsx"

    missing = [f for f in [PDF_PATH, XLSX_PATH] if not os.path.exists(f)]
    if missing:
        print(f"\nMissing file(s): {missing}")
        raise SystemExit(1)

    # Run pipeline
    title1_df = extract_title1_schools(PDF_PATH)
    enroll_df = load_enrollment(XLSX_PATH)
    enroll_df = filter_grades_5_to_8(enroll_df)
    merged_df = merge_datasets(enroll_df, title1_df)

    # Preview
    print("\n═══ Title 1 Schools with Grade 5-8 Enrollment (First 20 Rows) ═══")
    print(tabulate(merged_df[["county_name", "district_name", "school_name",
                               "grade_5", "grade_6", "grade_7", "grade_8",
                               "total_students_5_to_8"]].head(20),
                   headers="keys", tablefmt="rounded_outline", showindex=False))

    # Save
    save_outputs(merged_df, output_dir="output")
    print("\nAll outputs saved to ./output/")
