import pandas as pd
import re

# ==========================================
# LOAD EXCEL FILE
# ==========================================

input_file = "CSE.xlsx"
output_file = "CSE_Cleaned.xlsx"

excel = pd.ExcelFile(input_file)

# ==========================================
# SHEETS TO SKIP
# ==========================================

skip_sheets = [
    "Cleaning SOP",
    "Extraction_Log"
]

# ==========================================
# CLEANING FUNCTION
# ==========================================

def clean_text(series):
    """
    Generic text cleaning function.
    """
    return (
        series.fillna("")
        .astype(str)
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
        .str.replace(r"[^\w\s?.,()%/:;+\-]", "", regex=True)
    )


def clean_sheet(df):

    print("\n====================================")
    print("Processing Sheet")
    print("====================================")

    # -------------------------------
    # DATASET VALIDATION
    # -------------------------------

    print("Rows :", df.shape[0])
    print("Columns :", df.shape[1])
    print("Duplicate Rows :", df.duplicated().sum())

    print("\nMissing Values")
    print(df.isnull().sum())

    print("\nDuplicate IDs")

    if "ID" in df.columns:
        print(df["ID"].duplicated().sum())

    # -------------------------------
    # DEPARTMENT
    # -------------------------------

    df["Department"] = "Computer Science Engineering"

    # -------------------------------
    # TOPIC CLEAN
    # -------------------------------

    df["Topic_Clean"] = clean_text(df["Topic"])

    df["Topic_Flag"] = df["Topic_Clean"].eq("").map({
        True: "Missing",
        False: "OK"
    })

    # -------------------------------
    # ID CLEAN
    # -------------------------------

    df["Topic_ID"] = df["Topic_Clean"].str.replace(" ", "_")

    df["ID_Clean"] = (
        "IB-MCQ-CSE-"
        + df["Topic_ID"]
        + "-"
        + df["ID"].str.split("-").str[-1]
    )

    # -------------------------------
    # SECTION CLEAN
    # -------------------------------

    df["Section_Clean"] = df.apply(
        lambda x: str(x["Section"]).replace(
            x["Topic_Clean"] + " - ",
            ""
        ),
        axis=1
    )

    df["Section_Clean"] = clean_text(df["Section_Clean"])

    df["Section_Flag"] = df["Section_Clean"].eq("").map({
        True: "Missing",
        False: "OK"
    })

    # -------------------------------
    # QUESTION CLEAN
    # -------------------------------

    df["Question_Clean"] = clean_text(df["Question"])

    df["Question_Flag"] = df["Question_Clean"].eq("").map({
        True: "Missing",
        False: "OK"
    })

    # -------------------------------
    # OPTIONS CLEAN
    # -------------------------------

    option_columns = [
        "Option A",
        "Option B",
        "Option C",
        "Option D",
        "Option E"
    ]

    for col in option_columns:

        if col in df.columns:

            df[col + "_Clean"] = clean_text(df[col])

            df[col + "_Flag"] = df[col + "_Clean"].eq("").map({
                True: "Missing",
                False: "OK"
            })

    # -------------------------------
    # ANSWER FLAG
    # -------------------------------

    df["Answer_Flag"] = clean_text(df["Answer"]).eq("").map({
        True: "Missing",
        False: "OK"
    })

    # -------------------------------
    # EXPLANATION CLEAN
    # -------------------------------

    df["Explanation_Clean"] = clean_text(df["Explanation"])

    df["Explanation_Clean"] = (
        df["Explanation_Clean"]
        .str.replace(
            r"No answer description is available\.\s*Let's discuss\.",
            "",
            regex=True
        )
        .str.strip()
    )

    # -------------------------------
    # DISCUSSION CLEAN
    # -------------------------------

    if "Discussion" in df.columns:

        df["Discussion_Clean"] = clean_text(df["Discussion"])

    # -------------------------------
    # SOURCE URL FLAG
    # -------------------------------

    if "Source URL" in df.columns:

        df["SourceURL_Flag"] = df["Source URL"].fillna("").str.startswith("http").map({
            True: "Valid",
            False: "Invalid"
        })

    # -------------------------------
    # EXTRACT FAILED FLAG
    # -------------------------------

    if "Extract Failed" in df.columns:

        df["Extract_Failed_Flag"] = "OK"

        df.loc[
            df["Extract Failed"].notna(),
            "Extract_Failed_Flag"
        ] = "Check Manually"

    # -------------------------------
    # DUPLICATE QUESTION FLAG
    # -------------------------------

    df["Duplicate_Question"] = df["Question_Clean"].duplicated(keep=False).map({
        True: "Duplicate",
        False: "Unique"
    })

    # -------------------------------
    # FUTURE METADATA COLUMNS
    # -------------------------------

    metadata = {
        "Difficulty": "",
        "Bloom_Level": "",
        "Skill_Type": "",
        "Exam_Weightage": "",
        "Ideal_Time_Sec": "",
        "Marks": 1,
        "Negative_Marks": 0,
        "Misconception_A": "",
        "Misconception_B": "",
        "Misconception_C": "",
        "Misconception_D": "",
        "Misconception_E": "",
        "Keywords": "",
        "Question_Type": "",
        "Verified": "",
        "Reviewer": ""
    }

    for column, value in metadata.items():

        df[column] = value

    return df


# ==========================================
# PROCESS ALL SHEETS
# ==========================================

cleaned_sheets = {}

for sheet in excel.sheet_names:

    if sheet in skip_sheets:

        print(f"Skipping : {sheet}")
        continue

    print(f"\nReading Sheet : {sheet}")

    dataframe = pd.read_excel(
        excel,
        sheet_name=sheet
    )

    cleaned_dataframe = clean_sheet(dataframe)

    cleaned_sheets[sheet] = cleaned_dataframe


# ==========================================
# SAVE OUTPUT
# ==========================================

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

    for sheet_name, dataframe in cleaned_sheets.items():

        dataframe.to_excel(
            writer,
            sheet_name=sheet_name,
            index=False
        )

print("\n====================================")
print("All sheets cleaned successfully.")
print(f"Output File : {output_file}")
print("====================================")