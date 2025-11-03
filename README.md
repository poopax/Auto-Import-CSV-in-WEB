# Excel to CSV Converter with Split Option

A PowerShell script that converts Excel files to CSV format with the following features:

## Features
- Read data from Excel files (.xlsx, .xls)
- Map Excel columns to CSV template format
- Validate required fields (Passenger Type, First Name, Last Name, Passport No.)
- Option to split output into multiple CSV files with custom row count
- Detailed summary of processed rows and output files

## Requirements
- Windows with PowerShell
- Microsoft Excel installed (used for reading Excel files)

## How to Use
1. Run the script:
   ```powershell
   .\Final.ps1
   ```
2. Select your Excel file when prompted
3. Select your CSV template file when prompted
4. Choose whether to split the output into multiple files
   - If yes, enter the desired number of rows per file
5. Review the summary showing processed rows and output files

## Output
- Single file mode: Creates `Output_<ExcelName>.csv`
- Split mode: Creates `Output_<ExcelName>_part1.csv`, `Output_<ExcelName>_part2.csv`, etc.

## File Descriptions
- `Final.ps1`: Main script file
- `template.csv`: CSV template file with required headers