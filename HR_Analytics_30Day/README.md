# 30-Day Hands-On HR Analytics Mastery Program

Welcome to the 30-Day HR Analytics Mastery Program. This curriculum is designed to transform you into an advanced HR Analytics Excel expert through highly practical, real-world scenarios.

You will play the role of an HR Analyst at a mid-sized tech/manufacturing firm, receiving a daily problem statement from the CHRO or HR Director.

## Program Structure
This repository contains 30 folders (`Day01` through `Day30`), each representing a single day of the program. Inside each folder, you will find a `README.md` file outlining:
- **Problem Statement**: The business request for the day.
- **Dataset**: Notes on which dataset or reference table to use.
- **Deliverables**: The exact outputs you must produce in your Excel file.
- **Validation Instructions**: Instructions on how the automated validator script checks your work.

## How to Work
1. **Read the problem** inside the daily folder.
2. **Open the necessary dataset** in Excel. You can build cumulatively in one master file or use separate files per day.
3. **Produce the required deliverables** as requested by leadership.
4. **Validate your work**: Save your output Excel file in the day's folder. Open your terminal, navigate to this main `HR_Analytics_30Day` directory, and run the Python validator script:
   ```bash
   python validator.py <day_number> <path_to_excel_file>
   ```
   *Example for Day 1:*
   ```bash
   python validator.py 1 Day01/Day01_Output.xlsx
   ```

## Datasets Required

### 1. Main Dataset (IBM HR Analytics Employee Attrition & Performance)
This dataset is used for approximately 25 days of the program.
- **Download Link**: [Kaggle - IBM HR Analytics Attrition Dataset](https://www.kaggle.com/datasets/pavansubhasht/ibm-hr-analytics-attrition-dataset)
- **Instructions**: You will need a free Kaggle account to download it. Download the file named `WA_Fn-UseC_-HR-Employee-Attrition.csv` and place it directly in this root folder (`f:\Practice\Excel\HR_Analytics_30Day\`).

### 2. Supplemental Datasets & Reference Tables (As Needed)
Some days require small external reference tables (like Manager mappings, or recruiting funnels). These are either described in the daily `README.md` for you to quickly create/copy, or they will be provided as requirements during those specific scenarios (e.g., Day 26 uses a synthetic recruiting CSV described in its instructions).

### 3. Bonus Datasets for the Capstone/Practice (Post-Day 30)
If you wish to practice further, you can replicate your 30-day dashboard using alternative datasets:
- [SpreadsheetGuru Employee Sample Data](https://www.thespreadsheetguru.com/wp-content/uploads/2022/12/EmployeeSampleData.zip)
- AIHR HR Dashboard Practice Dataset (Publicly available via AIHR)

## Prerequisites
- **Excel Desktop**: Excel 365 or Excel 2021+ is highly recommended (requires Power Query, Power Pivot, Dynamic Arrays, XLOOKUP).
- **Add-ins**: Enable the *Data Analysis ToolPak* and *Power Pivot* add-ins in Excel.
- **Python**: Required to run the `validator.py` script. The script relies on the `pandas` and `openpyxl` libraries (`pip install pandas openpyxl`).

## Next Steps
1. Download the Main IBM Dataset from Kaggle.
2. Place it in this directory.
3. Open `Day01\README.md` and start your first task!
