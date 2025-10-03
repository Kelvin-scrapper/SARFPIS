# SARFPIS - SARB Retirement Funds Data Extractor

Automated pipeline to download, extract, and map quarterly retirement fund data from the South African Reserve Bank (SARB) bulletins to SAFPIS format.

## Overview

This project automates the extraction of quarterly retirement fund income statement data from SARB's Quarterly Bulletin PDFs and maps it to the SAFPIS (South African Financial Performance Information System) format.

### Key Features

- **Fully Automated**: One-command execution for the entire pipeline
- **Dynamic Table Detection**: Automatically locates tables in PDFs regardless of page numbers
- **Intelligent Column Mapping**: Identifies and maps columns based on headers, handles column reordering
- **Robust Period Extraction**: Correctly identifies and validates quarterly periods (YYYY-QX format)
- **Handles Variations**: Works with different PDF layouts and formatting changes
- **Universal Operation**: No hardcoded values - adapts to any quarterly bulletin structure

## Project Structure

```
SARFPIS/
├── orchestrator.py          # Main pipeline orchestrator
├── main.py                  # PDF download module
├── map.py                   # Data extraction and mapping module
├── requirements.txt         # Python dependencies
├── README.md               # This file
├── downloads/              # Downloaded PDF files (auto-created)
└── output/                 # Generated SAFPIS Excel files (auto-created)
```

## Installation

### Prerequisites

- Python 3.8 or higher
- Internet connection (for downloading PDFs)

### Setup

1. Clone or download this project

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Usage

### Quick Start

Run the entire pipeline with one command:

```bash
python orchestrator.py
```

This will:
1. Download the latest SARB quarterly bulletin PDF
2. Extract retirement fund data from the PDF
3. Map data to SAFPIS format
4. Generate Excel output file

### Individual Modules

You can also run modules separately:

**Download PDF only:**
```bash
python main.py
```

**Extract and map data (requires existing PDF):**
```bash
python map.py
```

## Output

### Generated Files

**Excel Output** (`output/SAFPIS_MAPPED_YYYYMMDD_HHMMSS.xlsx`):
- 25 columns: 1 period + 12 Official + 12 Private retirement fund columns
- Quarterly data from earliest available period to latest
- Headers match SAFPIS format with SAF. prefix codes

**Column Structure:**
1. Period (YYYY-QX format)
2. Official retirement funds (12 columns):
   - Investment income: Interest, Dividends, Other
   - Contributions: Members, Employers
   - Expenditure: Benefits paid, Operating expenses, Other
   - Net income
   - Net capital profit/loss
3. Private retirement funds (12 columns):
   - Same structure as Official funds

## Data Sources

### Input
- **Source**: South African Reserve Bank (SARB)
- **URL Pattern**: `https://www.resbank.co.za/en/home/publications/{quarter}-quarterly-bulletin`
- **Tables Extracted**:
  - Official retirement funds - Income statement
  - Private retirement funds - Income statement

### Quarterly Bulletin Schedule
SARB typically publishes quarterly bulletins in:
- March (Q1 data)
- June (Q2 data)
- September (Q3 data)
- December (Q4 data)

## Technical Details

### Data Extraction Process

1. **PDF Download** (`main.py`):
   - Searches SARB website for latest quarterly bulletin
   - Tries recent quarters (December → September → June → March)
   - Downloads "Statistical tables Capital Market" PDF
   - Implements retry logic and error handling

2. **Table Detection** (`map.py`):
   - Scans all PDF pages for retirement fund tables
   - Uses regex patterns to identify table titles
   - Validates tables contain quarterly income statement data
   - No hardcoded page numbers

3. **Header Identification**:
   - Extracts column headers from PDF table structure
   - Normalizes headers (removes codes, superscripts, extra spaces)
   - Maps headers to standardized column types
   - Creates dynamic column mapping

4. **Period Extraction**:
   - Identifies quarterly periods using regex patterns:
     - Full format: `YYYY: QQ` (e.g., "2017: 03")
     - Standalone: `QQ` (e.g., "04 ...........")
   - Validates quarters are between 1-4
   - Removes leading zeros (Q3, not Q03)
   - Sorts chronologically

5. **Data Alignment**:
   - Matches each period to its corresponding row in PDF
   - Extracts values from table cells (handles space-separated numbers)
   - Skips annual data, extracts only quarterly data
   - Handles Net Capital column separately (right of dividing line)

6. **Output Generation**:
   - Combines Official and Private data
   - Creates complete period range from both datasets
   - Fills empty values for missing periods
   - Exports to Excel with SAFPIS headers

### Column Mapping Logic

The script intelligently identifies columns based on header keywords:

| Column Type | Keywords Matched |
|------------|------------------|
| Investment Interest | "interest" |
| Investment Dividends | "dividend" |
| Investment Insurance | "insurance", "policies" |
| Contributions Members | "member" |
| Contributions Employers | "employer" |
| Benefits Annuities | "annuities", "monthly pension" |
| Benefits Lump Sum | "lump", "retirement death" |
| Benefits Pension Withdrawals | "pension", "withdrawal" |
| Operating Admin | "operating", "administration" |
| Net Income | "net", "income" |
| Net Capital | "net", "capital" (from text) |

### Period Validation

The script validates:
- ✓ Quarter numbers are 1-4
- ✓ Line contains actual numeric data
- ✓ Chronological sorting (year, quarter tuples)
- ✓ Duplicate handling (quarterly overwrites annual)

## Troubleshooting

### Common Issues

**"Could not find both required tables"**
- Ensure PDF contains quarterly income statement tables
- Check table names include "Official/Private retirement funds"
- Verify "Income statement" subtitle is present

**"No periods found"**
- PDF may not have quarterly data in expected format
- Check for pattern `YYYY: QQ` in the PDF

**"Period mismatch between Official and Private data"**
- This is normal - tables may have different date ranges
- Script automatically handles this by creating combined period range

**Missing values (NaN) in output**
- Period exists in one table but not the other
- Script leaves values blank where data doesn't exist

## Configuration

### Modifying Search Behavior

Edit `main.py` to customize:
- `SEARCH_KEYWORDS`: Keywords to find the correct PDF
- `QUARTERLY_MONTHS`: Order of quarters to search
- `MAX_RETRIES`: Download retry attempts

### Output Format

Edit `map.py` to customize:
- `HEADER_ROW_1`: Column codes (SAF.* format)
- `HEADER_ROW_2`: Column descriptions
- `OUTPUT_FOLDER`: Where to save Excel files
- `OUTPUT_FILENAME`: File naming pattern

## Dependencies

- **requests**: HTTP requests for downloading PDFs
- **beautifulsoup4**: HTML parsing to find download links
- **pdfplumber**: PDF text and table extraction
- **pandas**: Data manipulation and Excel output
- **openpyxl**: Excel file writing

## Limitations

- Requires quarterly bulletins to follow SARB's standard format
- Assumes table structure remains consistent (headers may vary in wording)
- Net Capital column must be separated by vertical line in PDF
- Quarterly data must use format `YYYY: QQ` or standalone `QQ`

## Version History

### Version 1.0.0 (Current)
- Initial release
- Dynamic table detection
- Intelligent column mapping
- Robust period extraction
- Full automation via orchestrator

## License

This project is for internal use. All data belongs to the South African Reserve Bank.

## Author

Created for automated SAFPIS data collection and mapping.

## Support

For issues or questions, refer to the source code comments or contact the development team.
