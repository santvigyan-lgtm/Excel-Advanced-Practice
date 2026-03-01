import os
import json

base_dir = r"f:\Practice\Excel\HR_Analytics_30Day"
os.makedirs(base_dir, exist_ok=True)

days_data = {
    1: {
        "title": "Initial Data Audit & KPI Dashboard Setup",
        "problem": "The CHRO has received raw employee data from the HRIS system. As the new HR Analyst, perform a full data quality audit and create a one-page executive summary of core workforce KPIs (headcount, attrition rate, demographic breakdown, average tenure proxy). Leadership wants this ready for tomorrow's board meeting.",
        "dataset": "IBM main CSV.",
        "deliverables": "Cleaned table in 'Cleaned Data' sheet.\nSummary sheet with 8 key KPIs.",
        "validation_instructions": "Sheet 'Cleaned Data' must have 1470 rows. Sheet 'Day1_KPIs' must contain values for Headcount and Attrition."
    },
    2: {
        "title": "Advanced Data Cleaning & Calculated Columns",
        "problem": "IT confirms several columns are redundant or constant. Clean the data, create age brackets (18-25, 26-35, 36-45, 46-55, 55+), tenure buckets, and an 'Attrition Risk Score' (average of EnvironmentSatisfaction + JobSatisfaction + RelationshipSatisfaction). Flag high-risk employees (score < 2.5).",
        "dataset": "Output from Day 1.",
        "deliverables": "Power Query steps (keep applied), new columns 'AgeBracket', 'TenureBucket', 'RiskScore'.",
        "validation_instructions": "Sheet 'Cleaned Data' must have 1470 rows and the new columns."
    },
    3: {
        "title": "Data Enrichment with XLOOKUP & External Reference Tables",
        "problem": "Add department manager names from a separate reference file (create a simple lookup mapping Departments to managers: Sales -> Michael Scott, R&D -> Walter White, HR -> Toby Flenderson). Create a dynamic lookup tool for any EmployeeNumber.",
        "dataset": "Main dataset + small reference table.",
        "deliverables": "New column 'ManagerName' in data. A lookup tool sheet 'Day3_Lookup'.",
        "validation_instructions": "Sheet 'Cleaned Data' must have 'ManagerName' mapped correctly."
    },
    4: {
        "title": "Power Query Advanced Transformations",
        "problem": "HR needs monthly snapshots. Unpivot satisfaction columns (Environment, Job, Relationship) into 'SatisfactionType' and 'SatisfactionScore' for deeper analysis.",
        "dataset": "Main dataset.",
        "deliverables": "Unpivoted structure in 'Day4_Unpivoted' sheet.",
        "validation_instructions": "Sheet 'Day4_Unpivoted' should have 1470 * 3 = 4410 rows if done on full dataset, or just applied to a copy."
    },
    5: {
        "title": "Full Data Prep Project - Ready-for-Analysis File",
        "problem": "Deliver a production-ready employee master file for the entire analytics team. Ensure no errors, proper data types, and documented steps.",
        "dataset": "Output from Day 4.",
        "deliverables": "One clean .xlsx named Day05_Master.xlsx with 'MasterData' sheet.",
        "validation_instructions": "Sheet 'MasterData' must be 1470 rows, clean with all derived columns."
    },
    6: {
        "title": "Lookup Mastery + SUMIFS/COUNTIFS",
        "problem": "The VP of HR wants a quick summary of Headcount by Department and Gender without using PivotTables (using COUNTIFS).",
        "dataset": "MasterData.",
        "deliverables": "Table in 'Day6_Metrics' showing Dept (rows) and Gender (columns) with counts.",
        "validation_instructions": "Sheet 'Day6_Metrics' contains accurate crosstab counts."
    },
    7: {
        "title": "Salary Equity Checks",
        "problem": "Calculate the Average MonthlyIncome by JobRole and Gender using AVERAGEIFS to identify potential pay gaps.",
        "dataset": "MasterData.",
        "deliverables": "Table in 'Day7_Equity' highlighting roles where female average < male average.",
        "validation_instructions": "Sheet 'Day7_Equity' has correct average salaries."
    },
    8: {
        "title": "Dynamic Arrays (FILTER, SORT, UNIQUE)",
        "problem": "Create a live roster of Active (Attrition='No') employees sorted by PerformanceRating descending, then MonthlyIncome descending using modern Dynamic Arrays.",
        "dataset": "MasterData.",
        "deliverables": "Spilled array in 'Day8_Roster'.",
        "validation_instructions": "Sheet 'Day8_Roster' must contain filtered rows."
    },
    9: {
        "title": "Compensation Planning Scenarios (Scenario Manager/Goal Seek)",
        "problem": "Leadership wants to model the cost impact of a 5% across-the-board raise vs targeted raises for top performers (Rating=4 get 8%, Rating=3 get 4%, others 0%).",
        "dataset": "MasterData.",
        "deliverables": "Cost modeling table in 'Day9_Modeling'.",
        "validation_instructions": "Sheet 'Day9_Modeling' must calculate the exact cost differences between scenarios."
    },
    10: {
        "title": "Advanced Logic Functions",
        "problem": "Create a 'Flight Risk' flag using nested IFs or IFS. If OverTime='Yes' and MonthlyIncome < 5000 and JobSatisfaction < 3, flag as 'High', else 'Low'.",
        "dataset": "MasterData.",
        "deliverables": "New column 'FlightRiskFlag' in 'Day10_Data'.",
        "validation_instructions": "Check frequency of 'High' flags in 'Day10_Data'."
    },
    11: {
        "title": "PivotTables Fundamentals",
        "problem": "Rebuild the Day 6 and Day 7 summaries using PivotTables. Create a Headcount and Avg Salary PivotTable by Department and JobRole.",
        "dataset": "MasterData.",
        "deliverables": "PivotTables in 'Day11_Pivots' (ensure you paste values next to them for validator).",
        "validation_instructions": "Provide a copy of Pivot values in a standard table format in 'Day11_Validation'."
    },
    12: {
        "title": "PivotTables Advanced: Attrition Heatmaps",
        "problem": "Build an Attrition Rate (%) heatmap by AgeBracket (rows) and JobRole (columns) using a PivotTable, Show Values As % of Row Total, and conditional formatting.",
        "dataset": "MasterData.",
        "deliverables": "Heatmap Pivot.",
        "validation_instructions": "Paste values in 'Day12_Validation'."
    },
    13: {
        "title": "Power Pivot Data Model Setup",
        "problem": "Import MasterData into Power Pivot Data Model. Create a separate Calendar table and link them if date fields existed, or link Department to a standard Org Chart table.",
        "dataset": "MasterData.",
        "deliverables": "Workbook with Data Model enabled.",
        "validation_instructions": "Validator cannot easily check data model directly; relies on correct DAX outputs later."
    },
    14: {
        "title": "DAX Basics - Core Measures",
        "problem": "Write explicit DAX measures: [Total Headcount], [Total Attrition], [Attrition Rate %], [Avg Salary].",
        "dataset": "Data Model.",
        "deliverables": "Measures created and used in a Pivot in 'Day14_DAX'.",
        "validation_instructions": "Paste measure results for whole company in 'Day14_Validation'."
    },
    15: {
        "title": "Interactive Attrition Explorer",
        "problem": "Create an interactive dashboard using slicers (Department, JobRole, Gender) connected to 3 PivotTables (Attrition Rate, Avg Salary, Headcount).",
        "dataset": "Data Model + DAX.",
        "deliverables": "Dashboard sheet 'Day15_Explorer'.",
        "validation_instructions": "Manual interaction check. Provide default grand totals in 'Day15_Validation'."
    },
    16: {
        "title": "Professional Layouts & Themes",
        "problem": "Design a wireframe/layout for the final Q4 Workforce Dashboard. Define a custom color palette (use corporate hex codes: #0F2027, #203A43, #2CA4B8).",
        "dataset": "None.",
        "deliverables": "Mockup sheet 'Day16_Wireframe'.",
        "validation_instructions": "Structural setup only."
    },
    17: {
        "title": "Visualizing Attrition Demographics",
        "problem": "Create Stacked Bar Charts for Attrition by Department & JobRole. Apply the custom theme. Hide all gridlines and headers.",
        "dataset": "Data Model.",
        "deliverables": "Charts on 'Day17_Visuals'.",
        "validation_instructions": "Ensure values driving charts are isolated."
    },
    18: {
        "title": "Visualizing Salary Distributions",
        "problem": "Create a Box & Whisker plot (or histogram via DAX/Pivot) for Salary distribution by Gender & JobLevel.",
        "dataset": "Data Model.",
        "deliverables": "Chart on 'Day18_Visuals'.",
        "validation_instructions": "Chart values setup correctly."
    },
    19: {
        "title": "Pareto Analysis for Risk Factors",
        "problem": "Build a Pareto chart (80/20 rule) of the Top 5 reasons/factors driving attrition based on satisfaction scores and overtime.",
        "dataset": "MasterData.",
        "deliverables": "Pareto chart on 'Day19_Pareto'.",
        "validation_instructions": "Data table for Pareto in 'Day19_Validation'."
    },
    20: {
        "title": "Dynamic Dashboard Interactivity",
        "problem": "Integrate Slicers across all visuals created in Days 17-19. Ensure slicers report connections are properly configured.",
        "dataset": "Workbook.",
        "deliverables": "Integrated interactive sheet 'Day20_Dash'.",
        "validation_instructions": "Check connections manually."
    },
    21: {
        "title": "Q4 Workforce Health Dashboard Assembly",
        "problem": "Assemble 6 KPI cards, 3 central charts, and slicers on a single 'Dashboard' sheet. Make it pixel-perfect.",
        "dataset": "Workbook.",
        "deliverables": "Finalized Q4 Dashboard.",
        "validation_instructions": "Paste KPI defaults to 'Day21_Validation'."
    },
    22: {
        "title": "Advanced Storytelling Text",
        "problem": "Add dynamic text boxes that update based on slicer selection (e.g., 'Currently viewing: Sales department metrics').",
        "dataset": "Workbook.",
        "deliverables": "Dynamic text on Dashboard.",
        "validation_instructions": "String formula output in 'Day22_Validation'."
    },
    23: {
        "title": "Conditional Formatting Heatmaps",
        "problem": "Add a mini-table to the dashboard acting as a heatmap for attrition risk by Dept/Role using conditional formatting color scales.",
        "dataset": "Workbook.",
        "deliverables": "Heatmap added.",
        "validation_instructions": "None (visual check)."
    },
    24: {
        "title": "Dashboard Performance Optimization",
        "problem": "Clean up the Data Model, remove unused tables, convert necessary formulas to DAX to reduce file size and computation time.",
        "dataset": "Workbook.",
        "deliverables": "Optimized .xlsb or .xlsx file.",
        "validation_instructions": "File size check."
    },
    25: {
        "title": "Final Dashboard Polish & Security",
        "problem": "Protect the dashboard sheet, hide pivot calculation sheets ('Very Hidden' if using VBA, or just Hidden), lock structure.",
        "dataset": "Workbook.",
        "deliverables": "Production ready secure file.",
        "validation_instructions": "None."
    },
    26: {
        "title": "Recruitment Funnel Analytics",
        "problem": "Calculate stage conversion rates, time-to-hire, source effectiveness, and cost-per-hire from synthetic applicant data.",
        "dataset": "Synthetic CSV (ApplicantID, Stage, Source, TimeDays, Cost).",
        "deliverables": "Funnel metrics in 'Day26_Recruiting'.",
        "validation_instructions": "Provide overall Offer rate and Avg Cost in 'Day26_Validation'."
    },
    27: {
        "title": "Statistical Pay Equity Analytics",
        "problem": "Run a T-Test (Data Analysis ToolPak) to see if the gender pay gap is statistically significant.",
        "dataset": "MasterData.",
        "deliverables": "T-Test output in 'Day27_TTest'.",
        "validation_instructions": "P-value must be checked."
    },
    28: {
        "title": "Engagement & Performance Correlation",
        "problem": "Calculate the correlation (CORREL) between JobSatisfaction, PerformanceRating, and MonthlyIncome.",
        "dataset": "MasterData.",
        "deliverables": "Correlation Matrix in 'Day28_Correl'.",
        "validation_instructions": "Matrix output checked."
    },
    29: {
        "title": "Predictive Risk Scoring (Regression)",
        "problem": "Run a linear or logistic regression approximation via ToolPak to weight factors driving Attrition (converted to 1/0).",
        "dataset": "MasterData.",
        "deliverables": "Regression output in 'Day29_Regression'.",
        "validation_instructions": "R-squared value checked."
    },
    30: {
        "title": "Capstone - Automated HR Analytics Portal + VBA",
        "problem": "Build 3 macro buttons: Refresh All Data, export Dashboard to PDF, and draft Email Summary. Package everything into a final portfolio deliverable.",
        "dataset": "All.",
        "deliverables": "Macro-enabled workbook (.xlsm) representing 30 days of work.",
        "validation_instructions": "VBA code presence, successful refresh."
    }
}

for i in range(1, 31):
    day_folder = os.path.join(base_dir, f"Day{i:02d}")
    os.makedirs(day_folder, exist_ok=True)
    
    readme_path = os.path.join(day_folder, "README.md")
    data = days_data.get(i, {})
    
    content = f"# Day {i}: {data.get('title', 'Tasks and Validation')}\n\n"
    content += f"## Problem Statement\n{data.get('problem', 'To be provided')}\n\n"
    content += f"## Dataset\n{data.get('dataset', 'To be provided')}\n\n"
    content += f"## Deliverables\n{data.get('deliverables', 'To be provided')}\n\n"
    content += f"## Validation Instructions (for automated script)\n{data.get('validation_instructions', 'To be provided')}\n"
        
    with open(readme_path, "w", encoding="utf-8") as f:
        f.write(content)

# create a comprehensive validation script
validator_path = os.path.join(base_dir, "validator.py")

validator_content = '''"""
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
'''

with open(validator_path, "w", encoding="utf-8") as f:
    f.write(validator_content)

print("Comprehensive setup of all 30 days complete.")
