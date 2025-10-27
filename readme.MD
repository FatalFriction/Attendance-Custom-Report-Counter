# Attendance Reporting System

A Python-based system for processing employee attendance data and generating comprehensive PDF reports with shift analysis and absence tracking.

## Features

- **Automated Shift Detection**: Identifies morning and night shifts based on clock-in/out times
- **Special Employee Rules**: Custom rules for designated employees (WENDY, ARVID)
- **PDF Report Generation**: Creates detailed individual and summary reports
- **Absence Tracking**: Detects and reports missing attendance days
- **Late Arrival Calculation**: Calculates late minutes for each shift
- **Data Cleaning**: Handles duplicates and malformed datetime entries

## Shift Definitions

### Standard Shifts
- **Morning Shift**: Clock-in between 9:00 AM - 11:00 AM, Clock-out after 5:00 PM
- **Night Shift**: Clock-in between 3:00 PM - 6:00 PM, Clock-out after 6:00 PM or overnight until 4:00 AM

### Special Rules
- Employees WENDY and ARVID can clock out until 4:00 AM next day
- Overnight clock-outs (12:00 AM - 4:59 AM) are assigned to previous day's shift

## Installation

### Prerequisites
- Python 3.7+
- Required packages:

```bash
pip install pandas reportlab xlrd openpyxl

Usage
Basic Setup
Place your attendance Excel file in the project directory

Ensure file has columns: name, datetime, pin (skip first row)

Running Reports

# Load data
df = load_data('attendance_file.xls')

# Generate individual reports for all employees
EXPORT(df)

# Generate absent summary report
EXPORT_ABSENT(df)

# Generate report for specific employee
EXPORT(df, 'EMPLOYEE_NAME')

Output Reports
Individual Employee Report
Raw attendance data table

Daily grouped summary

Valid shifts with late calculations

Absent days listing

Absence Summary Report
Consolidated absent days for all employees

Indonesian day names

Date-wise absence tracking

Configuration
Time Windows

MORNING_IN_WINDOW = (time(9, 0), time(11, 0))   # 9:00 AM – 11:00 AM
NIGHT_IN_WINDOW   = (time(15, 0), time(18, 0))  # 3:00 PM – 6:00 PM
SPECIAL_NIGHT_OUT_END = time(4, 0)              # 4:00 AM special end

Special Employees
SPECIAL_EMPLOYEES = {'WENDY', 'ARVID'}  # Case-insensitive

Data Requirements
Input Excel Format
Skip first row (headers)

Columns: name, datetime, pin

Datetime format should be parseable by pandas

Data Cleaning
Removes duplicate entries (same name + datetime)

Filters out early morning clock-outs on 1st day of month

Adjusts dates for overnight entries

Error Handling
Handles malformed datetime entries with warnings

Skips employees with no data

Continues processing even if individual reports fail

Limitations
Assumes month ends on 27th for absence calculation

Requires specific Excel format

Time windows are hardcoded in configuration

Support
For issues or questions, please check the configuration settings and ensure your input file matches the expected format.


This README.md file is ready to copy and paste into your project. It provides comprehensive documentation including features, installation instructions, usage examples, configuration details, and technical requirements.