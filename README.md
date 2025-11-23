# Home Finance Data Extractor

A Google Apps Script tool that automates the extraction, cleaning, and consolidation of financial data from CSV statements into a centralized Google Spreadsheet for personal finance tracking.

## Overview

This tool processes monthly financial statements from multiple institutions (Alaska Airlines Credit Card and BECU Checking Account), cleans the data, and consolidates it into a single spreadsheet for easy tracking and analysis.

## Features

- **Automated Data Processing**: Batch processes all statement files in a designated Google Drive folder
- **Multi-Institution Support**: Handles different statement formats from:
  - Alaska Airlines Credit Card statements
  - BECU Checking Account statements
- **Data Cleaning**: Automatically cleans and standardizes transaction descriptions
- **Smart Column Management**: Adds calculated columns for month extraction, debits, and credits
- **File Organization**: Automatically renames processed files with standardized naming convention
- **Error Handling**: Built-in error logging and exception handling for robust operation

## Setup

### Prerequisites

- Google Account with access to Google Drive and Google Sheets
- Monthly statement CSV files from supported institutions

### Installation

1. Create a new Google Spreadsheet (e.g., "2016 Joint Finances")
2. Open the script editor: **Extensions** > **Apps Script**
3. Copy the contents of `monthly_finances.gs` into the script editor
4. Save the project with a meaningful name

### Configuration

1. **Create a folder structure** in Google Drive:
   ```
   Google Drive/
   └── Monthly_Statements/
       ├── statement1.csv
       ├── statement2.csv
       └── ...
   ```

2. **Prepare your spreadsheet** with sheets named:
   - `becu` - For BECU checking account transactions
   - `alaska` - For Alaska Airlines credit card transactions

3. **Update the active spreadsheet reference** (optional):
   - The script automatically uses the spreadsheet it's attached to
   - No changes needed unless you want to target a different spreadsheet

## Usage

### Processing New Statements

1. **Upload CSV files** to the `Monthly_Statements` folder in Google Drive

2. **Clean the statements**:
   - In the script editor, select the function: `cleanMonthlyStatements`
   - Click the Run button (▶)
   - This will process all files and:
     - Add month columns
     - Split amounts into debit/credit columns
     - Clean transaction descriptions
     - Rename files with standardized names

3. **Ingest cleaned data**:
   - Select the function: `ingestCleanStatements`
   - Click the Run button (▶)
   - This will copy all cleaned data into your main spreadsheet

### Viewing Logs

To monitor the processing:
1. Click **View** > **Logs** in the script editor
2. Review any errors or confirmation messages

## Supported Statement Formats

### Alaska Airlines Credit Card
- **Header**: `Posted Date`
- **Columns processed**:
  - Posted Date → Date
  - Month (auto-generated)
  - Transaction details
  - Merchant information
  - Amount → Split into Debit/Credit columns

### BECU Checking Account
- **Header**: `Date`
- **Columns processed**:
  - Date
  - Month (auto-generated)
  - Reference number
  - Description (cleaned)
  - Withdrawals/Deposits → Combined balance column

## File Naming Convention

After processing, files are automatically renamed:
- Alaska: `alaska_cc_MM-DD-YYYY.csv`
- BECU: `becu_checking_MM-DD-YYYY.csv`

Where the date represents the first transaction date in the statement.

## Functions Reference

### Main Functions

- `cleanMonthlyStatements()` - Processes and cleans all raw statement files
- `ingestCleanStatements()` - Imports cleaned data into the main spreadsheet

### Helper Functions

- `getMonthlyStatementFiles()` - Retrieves files from the Monthly_Statements folder
- `cleanStatements(file)` - Cleans a single statement file
- `ingestStatements(file)` - Ingests data from a cleaned file
- `processAlaskaStatement(sheet, file)` - Processes Alaska credit card format
- `processBECUStatement(sheet, file)` - Processes BECU checking format
- `updateFileName(file, type)` - Renames file with standardized name
- `cleanCellValue(sheet, row, col)` - Removes excess whitespace from cells

## Code Quality Improvements

Recent optimizations include:

- ✅ Fixed iterator reuse bug for reliable batch processing
- ✅ Added comprehensive JSDoc documentation
- ✅ Implemented error handling with try-catch blocks
- ✅ Removed dead code and commented sections
- ✅ Improved variable naming for better readability
- ✅ Added logging for better debugging
- ✅ Separated concerns with dedicated processing functions
- ✅ Added column constants for maintainability

## Troubleshooting

### "Monthly_Statements folder not found"
- Ensure the folder exists in your Google Drive
- Check the folder name matches exactly (case-sensitive)

### No data appearing after ingestion
- Verify sheet names match: "becu" and "alaska"
- Check the script execution logs for errors
- Ensure CSV files have the correct header format

### Authorization Required
- On first run, Google will ask for permissions
- Click "Review Permissions" and authorize the script
- This allows the script to access your Drive files and Sheets

## Limitations

- Currently supports only Alaska Airlines and BECU statement formats
- Requires manual execution (no automated scheduling)
- Duplicate detection is not currently implemented (data is appended)

## Future Enhancements

Potential improvements:
- Add duplicate transaction detection
- Support for additional financial institutions
- Automated monthly execution via time-based triggers
- Category auto-tagging based on merchant patterns
- Summary reports and analytics

## Contributing

To add support for additional statement formats:
1. Identify the header format in the CSV
2. Create a new processing function (e.g., `processNewBankStatement`)
3. Add the logic to `cleanStatements()` function
4. Update the sheet names array in `ingestStatements()`

## License

This is a personal finance automation tool. Feel free to adapt it for your own use.

## Author

Created for personal finance management and tracking.

---

**Last Updated**: November 2025
