import pandas as pd

INPUT_FILE = "Arithmetic_Aptitude.xlsx"
OUTPUT_FILE = "cleaned_output_arithmetic.xlsx"
DEPARTMENT_NAME = "Arithmetic Aptitude"

SKIP_SHEETS = ["Cleaning SOP", "Extraction_Log"]

CLEAN_PATTERN = r"[^\w\s?.,()%/:-]"

FINAL_COLUMNS = [
    "ID", "Topic", "Section", "Question No", "Question",
    "Option A", "Option B", "Option C", "Option D", "Option E",
    "Answer", "Explanation", "Discussion", "Page No", "Source URL",
    "Extract Failed", "Scraped Time",
    "Question_Clean", "Option A_Clean", "Option B_Clean", "Option C_Clean",
    "Option D_Clean", "Question_Flag", "Option A_Flag", "Option B_Flag",
    "Option C_Flag", "Option D_Flag", "Department", "Topic_ID", "ID_Clean",
    "Section_Clean", "Option E_Clean", "Option E_Flag", "Answer_Flag",
    "explanation", "Topic_Flag", "Extract_Failed_Flag",
    "difficulty", "bloom_level", "skill_type", "exam_weightage",
    "ideal_time_sec", "marks", "negative_marks",
    "misconception_a", "misconception_b", "misconception_c",
    "misconception_d", "misconception_e",
]

TEXT_COLUMNS = ["Question", "Option A", "Option B", "Option C", "Option D", "Option E"]

def basic_clean(series):
    return (
        series.fillna("")
        .astype(str)
        .str.replace("@", " at ", regex=False)
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
        .str.replace(CLEAN_PATTERN, "", regex=True)
        .str.strip()
    )


def flag_missing(series):
    return series.eq("").map({True: "Missing", False: "OK"})

def clean_sheet(df, topic_fallback):
    df["Topic"] = df["Topic"].fillna(topic_fallback).astype(str).str.strip()
    df["Topic_Flag"] = df["Topic"].eq("").map({True: "Missing", False: "OK"})
    df["Topic_ID"] = df["Topic"].str.replace(" ", "_")

    def _fix_id(row):
        parts = str(row["ID"]).split("-")
        number = parts[-1]
        prefix = "-".join(parts[:-1])
        return f"{prefix}-{row['Topic_ID']}-{number}"

    df["ID_Clean"] = df.apply(_fix_id, axis=1)

    df["Section_Clean"] = df.apply(
        lambda x: str(x["Section"]).replace(str(x["Topic"]) + " - ", "").strip(),
        axis=1,
    )

    for col in TEXT_COLUMNS:
        df[col + "_Clean"] = basic_clean(df[col])
        df[col + "_Flag"] = flag_missing(df[col + "_Clean"])

    df["Answer_Flag"] = df["Answer"].fillna("").astype(str).str.strip().eq("").map(
        {True: "Missing", False: "OK"}
    )

    df["explanation"] = (
        df["Explanation"]
        .fillna("")
        .astype(str)
        .str.replace(
            r"No answer description is available\.\s*Let's discuss\.",
            "",
            regex=True,
        )
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
    )

    df["Extract_Failed_Flag"] = "OK"
    df.loc[df["Extract Failed"].notna(), "Extract_Failed_Flag"] = "Check manually"
    df["Department"] = DEPARTMENT_NAME
    placeholders = {
        "difficulty": "",
        "bloom_level": "",
        "skill_type": "",
        "exam_weightage": "",
        "ideal_time_sec": "",
        "marks": 1,
        "negative_marks": 0,
        "misconception_a": "",
        "misconception_b": "",
        "misconception_c": "",
        "misconception_d": "",
        "misconception_e": "",
    }
    for col, val in placeholders.items():
        df[col] = val
    for col in FINAL_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df = df[FINAL_COLUMNS]

    return df

def main():
    xls = pd.ExcelFile(INPUT_FILE)
    print("Sheets found:", xls.sheet_names)

    output_sheets = {}
    for sheet in xls.sheet_names:
        if sheet in SKIP_SHEETS:
            print(f"  skipping: {sheet}")
            continue
        print(f"  cleaning: {sheet}")
        df = pd.read_excel(xls, sheet_name=sheet)
        output_sheets[sheet] = clean_sheet(df, topic_fallback=sheet)

    with pd.ExcelWriter(OUTPUT_FILE) as writer:
        for name, d in output_sheets.items():
            d.to_excel(writer, sheet_name=name[:31], index=False)

    print(f"\nAll {len(output_sheets)} sheets cleaned in the same format.")
    print(f"Saved -> {OUTPUT_FILE}")


if __name__ == "__main__":
    main()