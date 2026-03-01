# Day 2: Advanced Data Cleaning & Calculated Columns

## Problem Statement
IT confirms several columns are redundant or constant. Clean the data, create age brackets (18-25, 26-35, 36-45, 46-55, 55+), tenure buckets, and an 'Attrition Risk Score' (average of EnvironmentSatisfaction + JobSatisfaction + RelationshipSatisfaction). Flag high-risk employees (score < 2.5).

## Dataset
Output from Day 1.

## Deliverables
Power Query steps (keep applied), new columns 'AgeBracket', 'TenureBucket', 'RiskScore'.

## Validation Instructions (for automated script)
Sheet 'Cleaned Data' must have 1470 rows and the new columns.
