Sales Executive Performance Dashboard (Excel)
Project Overview
This project analyzes sales performance across sales executives using Microsoft Excel. The workbook contains raw daily sales data and a dashboard summarizing sales totals and target-performance percentages.
Objectives
- Track sales made by each sales executive over five days.
- Calculate total sales for each executive.
- Compare sales against a target of 500.
- Review target-hit percentage and the percentage remaining below target.
- Present key summaries on an Excel dashboard.
Workbook Structure
The workbook Project using Excel.xlsm contains two worksheets:
1. RAW DATA
Contains 141 sales records and the following columns:
Column	Description
Emp Code	Unique employee code
Sales Executive	Name of the sales executive
Region	Region associated with the record
Day1–Day5	Daily sales figures for five days
Total Sales	Sum of Day1 through Day5
Target	Sales target (500 per record)
Target Hit %	Total Sales divided by Target
Away From Target %	100% minus Target Hit %
The data includes eight region labels: Mumbai, Delhi, Nagpur, Chennai, Pune, Patna, Ranchi, and Surat.
2. DASHBOARD
Summarizes sales executive performance, including:
- Sales totals by sales executive
- Target-hit percentage comparisons
- Away-from-target percentage comparisons
- Grand totals shown in the dashboard summaries
Tools and Excel Features
- Microsoft Excel
- Formulas: SUM, division, and percentage calculations
- Dashboard summaries / PivotTable-style summaries
- Data presentation for performance comparison
Key Calculations
Total Sales
=SUM(D2:H2)
Target Hit %
=I2/J2
Away From Target %
=100%-K2
Format the percentage columns as percentages in Excel for readability.
How to Use
1. Open Project using Excel.xlsm in Microsoft Excel and enable macros only if you trust the file and its source.
2. Review the RAW DATA worksheet to understand the sales records.
3. Check the formulas in Total Sales, Target Hit %, and Away From Target %.
4. Open the DASHBOARD worksheet to view the summarized performance comparisons.
5. If the raw data is changed, refresh any PivotTables or linked dashboard summaries as needed.
Project Outcome
The workbook provides a simple Excel-based way to review sales performance, compare results with a fixed target, and summarize performance by sales executive.
Notes
- This README describes the workbook structure and formulas found in the provided file.
- The workbook contains 141 data rows in RAW DATA; confirm whether these records represent real, anonymized, or sample data before publishing it publicly.
- Before uploading the workbook to GitHub, remove any confidential employee or business information and consider sharing a sanitized copy.

<img width="554" height="251" alt="Screenshot 2026-12-24 112013" src="https://github.com/user-attachments/assets/b5ec3d60-9a7c-49a7-a8f6-bb2b7f8e0bc7" />


