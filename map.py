"""
SAFPIS Data Mapper
Extracts retirement fund income statement data from SARB Quarterly Bulletin PDFs
Maps it to SAFPIS format with hardcoded headers.
"""

import pdfplumber
import pandas as pd
import re
import os
from datetime import datetime

# ===== CONFIGURATION =====
PDF_FOLDER = "downloads"
OUTPUT_FOLDER = "output"
OUTPUT_FILENAME = f"SAFPIS_MAPPED_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

# Hardcoded headers - Row 1: Column codes (matching reference file exactly)
HEADER_ROW_1 = [
    None,  # First column for quarter/date
    'SAF.OFFRTRMNTFNDS.INCOME.INVSTMNTIINCOME.INTEREST.Q',
    'SAF.OFFRTRMNTFNDS.INCOME.INVSTMNTIINCOME.DIVIDENDS.Q',
    # NOTE: Skipping SAF.OFFRTRMNTFNDS.INCOME.INVSTMNTIINCOME.OTHER.Q (not in reference file)
    'SAF.OFFRTRMNTFNDS.INCOME.CONTRIBUTIONS.MEMBERS.Q',
    'SAF.OFFRTRMNTFNDS.INCOME.CONTRIBUTIONS.EMPLOYERS.Q',
    'SAF.OFFRTRMNTFNDS.INCOME.OTHER.Q',
    'SAF.OFFRTRMNTFNDS.EXPENDITURE.BENEFITSPAID.ANNUITIESMTHLYPENSIONS.Q',
    'SAF.OFFRTRMNTFNDS.EXPENDITURE.BENEFITSPAID.LUMPSUMRETIREMENTDEATHDISABILITY.Q',
    'SAF.OFFRTRMNTFNDS.EXPENDITURE.BENEFITSPAID.PENSIONWITHDRAWALSOTHER.Q',
    'SAF.OFFRTRMNTFNDS.EXPENDITURE.OPERATINGADMINEXPENDITURE.Q',
    'SAF.OFFRTRMNTFNDS.EXPENDITURE.OTHER.Q',
    'SAF.OFFRTRMNTFNDS.NETINCOME.Q',
    'SAF.OFFRTRMNTFNDS.NETCAPITALPROFITLOSS.INVESTMENTSASSETS.Q',
    'SAF.PRVTRTRMNTFNDS.INCOME.INVSTMNTIINCOME.INCURPOLICIES.Q',
    'SAF.PRVTRTRMNTFNDS.INCOME.INVSTMNTIINCOME.OTHER.Q',
    'SAF.PRVTRTRMNTFNDS.INCOME.CONTRIBUTIONS.MEMBERS.Q',
    'SAF.PRVTRTRMNTFNDS.INCOME.CONTRIBUTIONS.EMPLOYERS.Q',
    'SAF.PRVTRTRMNTFNDS.INCOME.OTHER.Q',
    'SAF.PRVTRTRMNTFNDS.EXPENDITURE.BENEFITSPAID.ANNUITIESMTHLYPENSIONS.Q',
    'SAF.PRVTRTRMNTFNDS.EXPENDITURE.BENEFITSPAID.LUMPSUMRETIREMENTDEATHDISABILITY.Q',
    'SAF.PRVTRTRMNTFNDS.EXPENDITURE.BENEFITSPAID.PENSIONWITHDRAWALSOTHER.Q',
    'SAF.PRVTRTRMNTFNDS.EXPENDITURE.OPERATINGADMINEXPENDITURE.Q',
    'SAF.PRVTRTRMNTFNDS.EXPENDITURE.OTHER.Q',
    'SAF.PRVTRTRMNTFNDS.NETINCOME.Q',
    'SAF.PRVTRTRMNTFNDS.NETCAPITALPROFITLOSS.INVESTMENTSASSETS.Q'
]

# Hardcoded headers - Row 2: Descriptions (matching reference file - NO "Other" under Investment income for Official)
HEADER_ROW_2 = [
    None,  # First column for quarter/date
    'Official retirement funds: Income: Investment income - Interest',
    'Official retirement funds: Income: Investment income - Dividents',
    # NOTE: Skipping "Investment income - Other" (not in reference file)
    'Official retirement funds: Income: Contributions - Members',
    'Official retirement funds: Income: Contributions - Employers',
    'Official retirement funds: Income: Other',
    'Official retirement funds: Expenditure: Benefits paid - Annuities and monthly pensions',
    'Official retirement funds: Expenditure: Benefits paid - Lump sum on retirement, death and disability',
    'Official retirement funds: Expenditure: Benefits paid - Pension withdrawals and other benefits',
    'Official retirement funds: Expenditure: Operating and administration expenditure',
    'Official retirement funds: Expenditure: Other',
    'Official retirement funds: Net income',
    'Official retirement funds: Net capital profit or loss on investments and assets',
    'Private retirement funds: Income: Investment income - Insurance policies',
    'Private retirement funds: Income: Investment income - Other',
    'Private retirement funds: Income: Contributions - Members',
    'Private retirement funds: Income: Contributions - Employers',
    'Private retirement funds: Income: Other',
    'Private retirement funds: Expenditure: Benefits paid - Annuities and monthly pensions',
    'Private retirement funds: Expenditure: Benefits paid - Lump sum on retirement, death and disability',
    'Private retirement funds: Expenditure: Benefits paid - Pension withdrawals and other benefits',
    'Private retirement funds: Expenditure: Operating and administration expenditure',
    'Private retirement funds: Expenditure: Other',
    'Private retirement funds: Net income',
    'Private retirement funds: Net capital profit or loss on investments and assets'
]
# =========================


def find_latest_pdf():
    """Find the most recent PDF in the downloads folder"""
    if not os.path.exists(PDF_FOLDER):
        raise Exception(f"Folder {PDF_FOLDER} does not exist")

    pdf_files = [f for f in os.listdir(PDF_FOLDER) if f.endswith('.pdf')]
    if not pdf_files:
        raise Exception(f"No PDF files found in {PDF_FOLDER}")

    # Get the most recent file
    pdf_files.sort(key=lambda x: os.path.getctime(os.path.join(PDF_FOLDER, x)), reverse=True)
    pdf_path = os.path.join(PDF_FOLDER, pdf_files[0])

    return pdf_path


def extract_periods_from_text(text):
    """Extract periods (quarters) from text in format YYYY-QX (without leading zero)"""
    periods = []
    lines = text.split('\n')
    current_year = None

    for line in lines:
        # Look for year:quarter pattern (e.g., "2017: 03")
        year_match = re.match(r'(\d{4}):\s*(\d{2})', line.strip())
        if year_match:
            year = year_match.group(1)
            quarter = year_match.group(2)
            current_year = year
            # Remove leading zero from quarter (03 -> 3)
            quarter_num = str(int(quarter))
            periods.append(f"{year}-Q{quarter_num}")

        # Look for standalone quarter (e.g., "04 ..........")
        elif re.match(r'^\s*0[1-4]\s+\.+', line.strip()) and current_year:
            quarter_match = re.match(r'\s*(0[1-4])\s+\.+', line.strip())
            if quarter_match:
                quarter = quarter_match.group(1)
                # Remove leading zero from quarter (04 -> 4)
                quarter_num = str(int(quarter))
                periods.append(f"{current_year}-Q{quarter_num}")

    return periods


def split_values_string(value_string):
    """
    Split a string of newline-separated numbers into a list.
    Handles numbers like "11 893" (which represents 11,893) - remove the space.
    """
    if not value_string or pd.isna(value_string):
        return []

    # Values are separated by newlines in the PDF table
    # Each line may have a space within the number (e.g., "11 893")
    lines = str(value_string).strip().split('\n')
    values = []

    for line in lines:
        # Remove all spaces from the line to combine multi-part numbers
        # "11 893" becomes "11893", "348" stays "348"
        cleaned = line.strip().replace(' ', '')
        if cleaned:
            # Handle negative numbers
            if cleaned.startswith('-') or cleaned.isdigit():
                values.append(cleaned)

    return values


def extract_net_capital_column(text, periods):
    """
    Extract Net Capital values from page text.
    The Net Capital column appears on the right side of a dividing line,
    so it's not captured by the main table extraction.

    Values are space-separated (e.g., "68 954" or "-277 765")
    Pattern in each line: ... Net_income Net_capital
    where Net_capital is the last space-separated number pair
    """
    lines = text.split('\n')
    net_capital_values = []

    for line in lines:
        # Look for data rows (year or quarter patterns followed by numbers)
        if re.match(r'(^\d{4}\s+\.|^\d{4}:\s+\d{2}\s+\.)', line.strip()):
            # Use regex to find the last space-separated number (including negative)
            # Pattern: optional minus sign, followed by digits, space, more digits at end of line
            match = re.search(r'(-?\d+)\s+(\d+)\s*$', line)
            if match:
                # Combine the two parts to form the full number
                net_capital = match.group(1) + match.group(2)
                net_capital_values.append(net_capital)

    # Apply the same offset logic to skip annual data
    num_periods = len(periods)
    total_values = len(net_capital_values)
    offset = total_values - num_periods
    quarterly_values = net_capital_values[offset:] if offset > 0 else net_capital_values

    return quarterly_values


def identify_column_headers(table):
    """
    Extract and identify column headers from PDF table.
    Returns a list of normalized header names mapped to standard column identifiers.
    """
    if not table or len(table) < 3:
        return []

    # Headers are typically in rows 0-2 (may be merged cells)
    # Combine all header row text to build complete column names
    header_row_1 = table[0]  # Main categories (Income, Contributions, Expenditure, etc.)
    header_row_2 = table[1]  # Sub-categories (Investment income, Benefits paid, etc.)
    header_row_3 = table[2]  # Specific fields (Interest, Dividends, Members, etc.)

    headers = []
    for i in range(len(header_row_3)):
        # Build full header name from all rows
        parts = []
        if header_row_1[i]:
            parts.append(header_row_1[i].strip())
        if header_row_2[i]:
            parts.append(header_row_2[i].strip())
        if header_row_3[i]:
            parts.append(header_row_3[i].strip())

        # Combine and normalize
        full_header = ' '.join(parts).lower()

        # Remove codes like (2886K), newlines, extra spaces
        full_header = re.sub(r'\(\d+[KMB]\)', '', full_header)
        full_header = re.sub(r'\s+', ' ', full_header.replace('\n', ' '))
        full_header = re.sub(r'[¹²³⁴⁵⁶⁷]', '', full_header)  # Remove superscripts

        headers.append(full_header.strip())

    return headers


def match_header_to_column_type(header):
    """
    Match a PDF header to its column type/purpose.
    Returns a standardized identifier for the column.
    Uses priority-based matching to handle overlapping keywords.
    """
    header_lower = header.lower()

    # Investment income columns (check these first as they're more specific)
    if 'interest' in header_lower:
        return 'INVESTMENT_INTEREST'
    if 'dividend' in header_lower:
        return 'INVESTMENT_DIVIDENDS'
    if 'insurance' in header_lower and 'polic' in header_lower:
        return 'INVESTMENT_INSURANCE'

    # Contributions (specific match)
    if 'member' in header_lower:
        return 'CONTRIBUTIONS_MEMBERS'
    if 'employer' in header_lower:
        return 'CONTRIBUTIONS_EMPLOYERS'

    # Benefits paid (check before generic "other")
    if 'annuit' in header_lower or ('month' in header_lower and 'pension' in header_lower):
        return 'BENEFITS_ANNUITIES'
    if 'lump' in header_lower or ('retirement' in header_lower and 'death' in header_lower):
        return 'BENEFITS_LUMPSUM'
    if 'pension' in header_lower and 'withdraw' in header_lower:
        return 'BENEFITS_PENSION_WITHDRAWALS'

    # Operating (before "other")
    if 'operat' in header_lower or 'admin' in header_lower:
        return 'OPERATING_ADMIN'

    # Net income and capital
    if 'net' in header_lower and 'income' in header_lower:
        return 'NET_INCOME'
    if 'net' in header_lower and 'capital' in header_lower:
        return 'NET_CAPITAL'

    # "Other" columns - need careful distinction
    # Investment income - Other (has "investment" keyword)
    if 'other' in header_lower and 'investment' in header_lower:
        return 'INVESTMENT_OTHER'

    # Expenditure - Other (has "expenditure" or "benefit" context)
    if 'other' in header_lower and ('expenditure' in header_lower or 'benefit' in header_lower):
        return 'EXPENDITURE_OTHER'

    # Income - Other (has "income" but not "investment")
    if 'other' in header_lower and 'income' in header_lower:
        return 'INCOME_OTHER'

    # Generic "Other" - try to infer from position/context
    if 'other' in header_lower:
        # This will be context-dependent, return generic for now
        return 'OTHER_GENERIC'

    return 'UNKNOWN'


def extract_table_data(pdf_path, page_num, fund_type='official'):
    """
    Extract table data by matching each period to its corresponding table row.
    Uses header identification to dynamically map columns regardless of order.
    """
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[page_num]
        text = page.extract_text()
        tables = page.extract_tables()

        if not tables or len(tables[0]) < 4:
            return [], [], {}

        table = tables[0]
        data_row = table[3]  # Row 3 contains all the data values

        # Identify column headers and create mapping
        headers = identify_column_headers(table)
        column_mapping = {}  # Maps column type to PDF column index

        print(f"\n[DEBUG] Identifying columns for {fund_type} table:")
        for i, header in enumerate(headers):
            col_type = match_header_to_column_type(header)
            column_mapping[col_type] = i
            if col_type != 'UNKNOWN':
                print(f"  Col {i}: {col_type} <- '{header[:50]}'")

        # Store the mapping for later use
        table_metadata = {
            'column_mapping': column_mapping,
            'headers': headers
        }

        # Extract periods with their text line positions
        # More robust period extraction with validation
        lines = text.split('\n')
        period_to_line_values = {}  # period -> full text line
        current_year = None

        print(f"[DEBUG] Extracting periods from {fund_type} table...")

        for line_num, line in enumerate(lines):
            period = None

            # Pattern 1: Full year:quarter format (e.g., "2017: 03" or "2024: 01")
            year_quarter_match = re.search(r'(\d{4}):\s*(\d{2})', line)
            if year_quarter_match:
                year = year_quarter_match.group(1)
                quarter_str = year_quarter_match.group(2)

                # Validate quarter is between 01-04
                quarter_num = int(quarter_str)
                if 1 <= quarter_num <= 4:
                    quarter = str(quarter_num)  # Remove leading zero
                    period = f"{year}-Q{quarter}"
                    current_year = year

            # Pattern 2: Standalone quarter (e.g., "03 ........" or "04        ")
            # Must have a current_year context and be a valid quarter
            elif current_year:
                # More flexible pattern - just needs to start with 01-04
                standalone_match = re.match(r'^\s*(0[1-4])\s', line)
                if standalone_match:
                    quarter_str = standalone_match.group(1)
                    quarter_num = int(quarter_str)
                    if 1 <= quarter_num <= 4:
                        quarter = str(quarter_num)
                        period = f"{current_year}-Q{quarter}"

            # Store the period-line mapping
            # Only store if we found a valid period AND line has numeric data
            if period:
                # Verify line contains actual data (has numbers beyond the period marker)
                # This avoids capturing header rows or empty rows
                if re.search(r'\d{2,}', line):  # At least one 2+ digit number
                    # Avoid duplicates - quarterly data typically comes after annual
                    # So later occurrence (quarterly) overwrites earlier (annual)
                    period_to_line_values[period] = line

        # Sort periods chronologically
        # Convert to sortable format: (year, quarter) tuples
        def parse_period(p):
            match = re.match(r'(\d{4})-Q(\d)', p)
            if match:
                return (int(match.group(1)), int(match.group(2)))
            return (0, 0)

        periods = sorted(period_to_line_values.keys(), key=parse_period)

        print(f"  Found {len(periods)} periods: {periods[0]} to {periods[-1]}" if periods else "  No periods found!")

        # Extract each column's values from the table
        # The table correctly separates columns (handles space-separated numbers)
        column_values = []
        for cell in data_row:
            all_values_in_cell = split_values_string(cell)

            # Match each value to its period by using Net Capital as anchor
            # Extract Net Capital values from text to align with table values
            net_capital_from_text = {}
            for period, line in period_to_line_values.items():
                # Extract last space-separated number from line (Net Capital)
                match = re.search(r'(-?\d+)\s+(\d+)\s*$', line)
                if match:
                    net_cap = match.group(1) + match.group(2)
                    net_capital_from_text[period] = net_cap

            # Now align table values with periods
            # Count how many annual vs quarterly values
            num_periods = len(periods)
            total_values = len(all_values_in_cell)
            offset = total_values - num_periods

            # Extract quarterly values
            quarterly_values = all_values_in_cell[offset:] if offset > 0 else all_values_in_cell
            column_values.append(quarterly_values)

        # Extract Net Capital column from text (separated by dividing line)
        # Both Official and Private tables have this column
        net_capital_data = []
        for period in periods:
            line = period_to_line_values[period]
            # Pattern: last number at end of line (can be space-separated or single number)
            # Try space-separated first (e.g., "68 954" or "-277 765")
            match = re.search(r'(-?\d+)\s+(\d+)\s*$', line)
            if match:
                net_cap = match.group(1) + match.group(2)
                net_capital_data.append(net_cap)
            else:
                # Try single number (e.g., "-815" or "100")
                match_single = re.search(r'(-?\d+)\s*$', line)
                if match_single:
                    net_capital_data.append(match_single.group(1))
                else:
                    net_capital_data.append(None)
        column_values.append(net_capital_data)

        return periods, column_values, table_metadata


def create_output_dataframe(official_data, private_data):
    """
    Create final DataFrame with hardcoded headers and extracted data.
    Combines official and private retirement fund data.
    """
    # Create DataFrame with headers
    df = pd.DataFrame(columns=HEADER_ROW_1)

    # Add description row
    df.loc[0] = HEADER_ROW_2

    if not official_data or not private_data:
        print("\n[WARNING] Missing data - returning template only")
        return df

    # Extract data
    official_periods, official_cols = official_data
    private_periods, private_cols = private_data

    print(f"\n[INFO] Official data: {len(official_periods)} periods, {len(official_cols)} columns")
    print(f"  Period range: {official_periods[0]} to {official_periods[-1]}")
    print(f"[INFO] Private data: {len(private_periods)} periods, {len(private_cols)} columns")
    print(f"  Period range: {private_periods[0]} to {private_periods[-1]}")

    # Create complete period range covering both datasets
    # Combine all unique periods from both tables and sort chronologically
    all_periods = sorted(set(official_periods + private_periods))

    # Create dictionaries for quick lookup of period index in each dataset
    official_data_dict = {period: idx for idx, period in enumerate(official_periods)}
    private_data_dict = {period: idx for idx, period in enumerate(private_periods)}

    print(f"\n[INFO] Creating output with {len(all_periods)} rows")
    print(f"  Combined period range: {all_periods[0]} to {all_periods[-1]}")
    print(f"  Note: Periods without data in either table will have empty values")

    # Build data rows
    # IMPORTANT: PDF extraction gives us 13 Official columns total
    # - Columns 0-11 from the main table
    # - Column 12 (Net Capital) extracted separately from text (right side of dividing line)
    # Reference file has 12 columns, so we SKIP PDF column index 5 (Income - Other³)
    #
    # Official PDF columns (13):
    # 0: Interest, 1: Dividends, 2: InvIncome-Other², 3: Members, 4: Employers,
    # 5: Income-Other³ (SKIP THIS), 6: Annuities, 7: Lump sum, 8: Pension, 9: Operating,
    # 10: Expenditure-Other⁵, 11: Net income, 12: Net capital
    #
    # Official SAFPIS columns (12):
    # Interest, Dividends, Members, Employers, InvIncome-Other, Annuities, Lump sum,
    # Pension, Operating, Expenditure-Other, Net income, Net capital

    official_pdf_to_safpis_mapping = [0, 1, 3, 4, 2, 6, 7, 8, 9, 10, 11, 12]  # Skip column 5

    for period in all_periods:
        row_data = [period]  # First column is the period

        # Add Official retirement funds values (12 columns, mapping from 13 PDF columns)
        num_official_cols = len(official_cols)
        if period in official_data_dict:
            i = official_data_dict[period]
            for pdf_col_idx in official_pdf_to_safpis_mapping:
                if pdf_col_idx < num_official_cols and i < len(official_cols[pdf_col_idx]):
                    row_data.append(official_cols[pdf_col_idx][i])
                else:
                    row_data.append(None)
        else:
            # Period not in official data - add empty columns
            for _ in range(12):
                row_data.append(None)

        # Add Private retirement funds values (12 columns, direct mapping)
        num_private_cols = len(private_cols)
        if period in private_data_dict:
            i = private_data_dict[period]
            for col_idx in range(12):
                if col_idx < num_private_cols and i < len(private_cols[col_idx]):
                    row_data.append(private_cols[col_idx][i])
                else:
                    row_data.append(None)
        else:
            # Period not in private data - add empty columns
            for _ in range(12):
                row_data.append(None)

        # Ensure row_data matches the number of columns in HEADER_ROW_1
        while len(row_data) < len(HEADER_ROW_1):
            row_data.append(None)

        # Trim if too long
        row_data = row_data[:len(HEADER_ROW_1)]

        # Add row to dataframe
        df.loc[len(df)] = row_data

    return df


def main():
    print("="*80)
    print("SAFPIS DATA MAPPER")
    print("="*80)

    # Create output folder if it doesn't exist
    if not os.path.exists(OUTPUT_FOLDER):
        os.makedirs(OUTPUT_FOLDER)
        print(f"\nCreated output folder: {OUTPUT_FOLDER}")

    # Find latest PDF
    try:
        pdf_path = find_latest_pdf()
        print(f"\nUsing PDF: {os.path.basename(pdf_path)}")
    except Exception as e:
        print(f"\nERROR: {e}")
        return

    # Extract data from PDF
    print("\n" + "-"*80)
    print("EXTRACTING DATA FROM PDF")
    print("-"*80)

    # Dynamically find tables in PDF
    # Table names may have superscripts: "Official retirement funds¹"
    official_page = None
    private_page = None

    print("\n[INFO] Scanning PDF for retirement fund income statement tables...")

    with pdfplumber.open(pdf_path) as pdf:
        for page_num in range(len(pdf.pages)):
            page = pdf.pages[page_num]
            text = page.extract_text()

            if not text:
                continue

            # Use regex to match table names (handles superscripts like ¹, ², etc.)
            # Pattern: "Official retirement funds" followed by optional superscript/number
            has_official = re.search(r'Official\s+retirement\s+funds', text)
            has_private = re.search(r'Private\s+retirement\s+funds', text)
            has_income_stmt = re.search(r'Income\s+statement', text)
            has_quarterly_data = re.search(r'\d{4}:\s*0[1-4]', text)  # e.g., "2017: 03"

            # Check for Official retirement funds table
            if has_official and has_income_stmt and has_quarterly_data:
                if official_page is None:
                    official_page = page_num
                    print(f"  [OK] Official retirement funds (Income statement) -> Page {page_num + 1}")

            # Check for Private retirement funds table
            if has_private and has_income_stmt and has_quarterly_data:
                if private_page is None:
                    private_page = page_num
                    print(f"  [OK] Private retirement funds (Income statement) -> Page {page_num + 1}")

            # Stop once both tables are found
            if official_page is not None and private_page is not None:
                break

    # Validate that both tables were located
    if official_page is None or private_page is None:
        print("\n[ERROR] Could not locate required tables")
        if official_page is None:
            print("  [X] Official retirement funds - Income statement (quarterly) not found")
        if private_page is None:
            print("  [X] Private retirement funds - Income statement (quarterly) not found")
        print("\n[HINT] Ensure PDF contains quarterly income statement tables")
        return

    # Extract data from both tables with header mapping
    official_periods, official_cols, official_metadata = extract_table_data(pdf_path, official_page, 'official')
    private_periods, private_cols, private_metadata = extract_table_data(pdf_path, private_page, 'private')

    # Package data for output creation
    official_data = (official_periods, official_cols)
    private_data = (private_periods, private_cols)

    # Create output DataFrame
    print("\n" + "-"*80)
    print("CREATING OUTPUT FILE")
    print("-"*80)

    output_df = create_output_dataframe(official_data, private_data)

    # Save to Excel
    output_path = os.path.join(OUTPUT_FOLDER, OUTPUT_FILENAME)
    output_df.to_excel(output_path, index=False, sheet_name='DATA')

    print(f"\n[OK] Output saved to: {output_path}")
    print(f"  Columns: {len(output_df.columns)}")
    print(f"  Rows: {len(output_df)}")

    print("\n" + "="*80)
    print("MAPPING COMPLETE")
    print("="*80)


if __name__ == "__main__":
    main()
