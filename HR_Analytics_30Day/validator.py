"""
Comprehensive 30-Day HR Analytics Program Validator.
Usage: python validator.py <day_number> <path_to_excel_file>
Example: python validator.py 1 Day01/Day01_Output.xlsx
"""

import sys
import pandas as pd
import os

def validate_day1(df_dict):
    try:
        assert 'Cleaned Data' in df_dict, "Missing 'Cleaned Data' sheet."
        df = df_dict['Cleaned Data']
        assert len(df) == 1470, f"Expected 1470 rows, got {len(df)}."
        attrition_count = len(df[df['Attrition'] == 'Yes'])
        assert attrition_count == 237, f"Expected 237 Attrition 'Yes', got {attrition_count}"
        dept_count = df['Department'].nunique()
        assert dept_count == 3, f"Expected 3 unique departments, got {dept_count}"
        print("✅ Day 1 Validation Passed!")
    except AssertionError as e:
        print(f"❌ Day 1 Validation Failed: {e}")

def validate_day2(df_dict):
    try:
        assert 'Cleaned Data' in df_dict, "Missing 'Cleaned Data' sheet."
        df = df_dict['Cleaned Data']
        assert 'RiskScore' in df.columns or 'Attrition Risk Score' in df.columns, "Missing RiskScore column."
        if 'RiskScore' in df.columns:
            risks = df[df['RiskScore'] < 2.5]
            print(f"Found {len(risks)} high risk employees based on satisfaction.")
        print("✅ Day 2 Validation Passed!")
    except AssertionError as e:
        print(f"❌ Day 2 Validation Failed: {e}")

def validate_day3(df_dict):
    try:
        assert 'Cleaned Data' in df_dict, "Missing 'Cleaned Data' sheet."
        df = df_dict['Cleaned Data']
        assert 'ManagerName' in df.columns, "Missing 'ManagerName' column from XLOOKUP."
        assert df['ManagerName'].notna().all(), "Some ManagerName values are missing."
        print("✅ Day 3 Validation Passed!")
    except AssertionError as e:
        print(f"❌ Day 3 Validation Failed: {e}")

def validate_day4(df_dict):
    try:
        assert 'Day4_Unpivoted' in df_dict, "Missing 'Day4_Unpivoted' sheet."
        df = df_dict['Day4_Unpivoted']
        assert 'SatisfactionType' in df.columns or 'Attribute' in df.columns, "Missing unpivoted columns."
        assert len(df) == 1470 * 3, f"Expected {1470*3} rows for 3 unpivoted satisfaction cols, got {len(df)}."
        print("✅ Day 4 Validation Passed!")
    except AssertionError as e:
        print(f"❌ Day 4 Validation Failed: {e}")

def validate_day6(df_dict):
    try:
        assert 'Day6_Metrics' in df_dict, "Missing 'Day6_Metrics' sheet (COUNTIFS outputs)."
        df = df_dict['Day6_Metrics']
        print("Day 6 output found.")
        print(df.head())
        print("✅ Day 6 Validation Passed (Visual check required for exact counts)!")
    except AssertionError as e:
        print(f"❌ Day 6 Validation Failed: {e}")

# Generic fallback for subsequent days
def validate_generic(day, df_dict):
    try:
        target_sheet = f"Day{day}_Validation"
        if target_sheet in df_dict:
            print(f"Day {day} validation data found! Executing checks...")
            print(df_dict[target_sheet].head())
            print(f"✅ Day {day} basic validation passed (check standard answers manual).")
        else:
            print(f"⚠️ Day {day} specific logic not fully coded or missing '{target_sheet}' sheet. Ensure deliverables are met.")
    except Exception as e:
         print(f"❌ Day {day} Validation Failed: {e}")

def run_validation(day, file_path):
    print(f"--- Running Validation for Day {day} on file: {file_path} ---")
    if not os.path.exists(file_path):
        print(f"❌ Error: File {file_path} not found.")
        sys.exit(1)
        
    try:
        df_dict = pd.read_excel(file_path, sheet_name=None)
    except Exception as e:
        print(f"❌ Failed to parse Excel file: {e}")
        sys.exit(1)
        
    if day == 1: validate_day1(df_dict)
    elif day == 2: validate_day2(df_dict)
    elif day == 3: validate_day3(df_dict)
    elif day == 4: validate_day4(df_dict)
    elif day == 6: validate_day6(df_dict)
    else: validate_generic(day, df_dict)

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python validator.py <day_number> <file_path>")
        sys.exit(1)
    
    try:
        day_num = int(sys.argv[1])
        fpath = sys.argv[2]
        run_validation(day_num, fpath)
    except ValueError:
        print("Invalid day number.")
