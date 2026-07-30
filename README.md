# CSE Excel Data Cleaning Script

This Python script cleans, validates, and standardizes Computer Science Engineering (CSE) multiple-choice question datasets stored in an Excel workbook. It processes all relevant sheets, adds data-quality flags and metadata fields, and generates a cleaned Excel file for further use in question banks, assessment systems, or educational applications.

## Features

* Reads data from `CSE.xlsx`.
* Processes all Excel sheets except:

  * `Cleaning SOP`
  * `Extraction_Log`
* Validates each sheet by reporting:

  * Number of rows and columns
  * Duplicate rows
  * Missing values
  * Duplicate IDs
* Standardizes the department as **Computer Science Engineering**.
* Cleans and normalizes text fields by:

  * Removing leading and trailing spaces
  * Replacing multiple spaces with a single space
  * Removing unwanted special characters
* Cleans and validates:

  * Topics
  * Sections
  * Questions
  * Options A–E
  * Answers
  * Explanations
  * Discussions
* Generates cleaned versions of important text fields with `_Clean` suffixes.
* Adds data-quality flags such as:

  * `Topic_Flag`
  * `Section_Flag`
  * `Question_Flag`
  * `Option_*_Flag`
  * `Answer_Flag`
  * `SourceURL_Flag`
  * `Extract_Failed_Flag`
* Generates standardized question IDs using the format:

```text
IB-MCQ-CSE-<Topic>-<Original_ID>
```

* Detects duplicate questions.
* Removes the default placeholder text:
  `No answer description is available. Let's discuss.`
* Adds future metadata fields for question classification and review, including:

  * Difficulty
  * Bloom Level
  * Skill Type
  * Exam Weightage
  * Ideal Time
  * Marks
  * Negative Marks
  * Misconceptions
  * Keywords
  * Question Type
  * Verification
  * Reviewer

## Requirements

Install the required Python libraries:

```bash
pip install pandas openpyxl
```

## Input

Place the source Excel file in the same directory as the script:

```text
CSE.xlsx
```

The workbook should contain columns such as:

```text
ID
Topic
Section
Question
Option A
Option B
Option C
Option D
Option E
Answer
Explanation
Discussion
Source URL
Extract Failed
```

Columns that are not present are handled conditionally where applicable.

## Usage

Run the Python script from the terminal:

```bash
python clean_cse.py
```

The script will process every eligible sheet and display validation information in the console.

## Output

The cleaned workbook is generated as:

```text
CSE_Cleaned.xlsx
```

The output workbook contains the cleaned and enriched versions of the original sheets, while the `Cleaning SOP` and `Extraction_Log` sheets are excluded from processing and output.

## Processing Flow

```text
CSE.xlsx
    │
    ▼
Read Excel Workbook
    │
    ▼
Skip Non-Dataset Sheets
    │
    ▼
Validate Data
    │
    ├── Missing Values
    ├── Duplicate Rows
    └── Duplicate IDs
    │
    ▼
Clean & Standardize Data
    │
    ├── Topics
    ├── Sections
    ├── Questions
    ├── Options
    ├── Answers
    └── Explanations
    │
    ▼
Generate IDs & Quality Flags
    │
    ▼
Add Metadata Columns
    │
    ▼
Export Cleaned Workbook
    │
    ▼
CSE_Cleaned.xlsx
```

## Notes

* The script does not overwrite the original `CSE.xlsx` file.
* Existing data is preserved, while cleaned and validation-specific columns are added.
* Metadata fields are initialized with default values and can be populated later through manual review or automated processing.
* Duplicate questions are flagged but not automatically deleted.
* Records marked `Check Manually` for extraction failures should be reviewed before being used in production.
