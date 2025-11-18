"""
Data Extractor - Extracts data from source files using title-based table identification
Reads table titles, maps data, and outputs to structured format
"""

import pandas as pd
from pathlib import Path
from datetime import datetime
from table_mapper import TableMapper
from config import (
    SOURCE_FILE_NEW_SAVINGS,
    SOURCE_FILE_EQUITY_FUNDS,
    TARGET_HEADERS,
    BASE_DIR
)


class DataExtractor:
    """Extracts and consolidates data from source Excel files"""

    def __init__(self, output_dir="output"):
        self.mapper = TableMapper()
        self.output_dir = BASE_DIR / output_dir
        self.output_dir.mkdir(exist_ok=True)

    def identify_target_tables(self, table_mappings, source_type):
        """
        Identify which tables to extract based on their titles
        Returns list of table indices to use
        """
        target_tables = []

        if source_type == 'new_savings':
            # We want tables with these characteristics:
            # - Main table (not "EXKLUDING PPM")
            # - Not specification tables
            # Year-agnostic pattern matching (works for any year: 2024, 2025, 2026, etc.)
            target_keywords = [
                "NEW SAVINGS AND NET ASSETS",
                "(MSEK)"
            ]

            for table in table_mappings:
                title = table.get('title') or ''
                title = title.strip()

                # Include main table (first occurrence, not excluding PPM)
                # Check if title contains both required keywords (year-agnostic)
                if all(keyword in title for keyword in target_keywords):
                    if "EXKLUDING" not in title and "EXCLUDING" not in title:
                        target_tables.append(table)
                        print(f"  [OK] Selected table: {title}")

                # Also need to check for tables without title but with important data
                elif not title and table['table_index'] in [1]:  # Table 2 has TOTAL data
                    # Check if this table has TOTAL columns
                    if any('TOTAL' in str(header.get('category', ''))
                           for header in table['column_mapping'].values()):
                        target_tables.append(table)
                        print(f"  [OK] Selected table (index {table['table_index']}): Contains TOTAL data")

        elif source_type == 'equity_funds':
            # We want first occurrence of each category (not "EXKLUDING PPM")
            # Track which titles we've seen
            seen_titles = set()
            target_keywords = [
                "Funds investing in Europe",
                "Funds investing globally",
                "Funds investing in Asia",
                "Funds investing in other markets"
            ]

            for table in table_mappings:
                title = table.get('title') or ''
                title = title.strip()

                # Check if this is one of our target tables
                for keyword in target_keywords:
                    if keyword in title and keyword not in seen_titles:
                        target_tables.append(table)
                        seen_titles.add(keyword)
                        print(f"  [OK] Selected table: {title}")
                        break

        return target_tables

    def extract_table_data(self, df_raw, table_info):
        """
        Extract data from a specific table
        Returns DataFrame with proper column mapping
        """
        month_col = table_info['month_col']
        data_start, data_end = table_info['data_range']
        target_mapping = table_info['target_mapping']

        # Extract data rows
        data_rows = []
        for row_idx in range(data_start, data_end):
            row = df_raw.iloc[row_idx]
            row_data = {}

            for col_idx, target_header in target_mapping.items():
                value = row.iloc[col_idx]
                row_data[target_header] = value

            # Only add rows that have a month value and actual data
            if 'Unnamed: 0' in row_data and pd.notna(row_data['Unnamed: 0']):
                month_val = str(row_data['Unnamed: 0']).strip()
                if month_val and month_val.lower() not in ['total', 'sum', '']:
                    # Check if row has any non-zero numeric values (skip rows with all zeros)
                    has_data = False
                    for key, value in row_data.items():
                        if key != 'Unnamed: 0' and pd.notna(value):
                            try:
                                if float(value) != 0:
                                    has_data = True
                                    break
                            except (ValueError, TypeError):
                                pass

                    # Only include rows with actual data (not all zeros)
                    if has_data:
                        data_rows.append(row_data)

        return pd.DataFrame(data_rows)

    def merge_tables(self, dataframes_list):
        """
        Merge multiple DataFrames on the date column
        Handles overlapping columns by keeping first occurrence
        """
        if not dataframes_list:
            return pd.DataFrame()

        # Start with first DataFrame
        merged_df = dataframes_list[0].copy()

        # Merge subsequent DataFrames
        for df in dataframes_list[1:]:
            # Merge on date column
            merged_df = pd.merge(
                merged_df,
                df,
                on='Unnamed: 0',
                how='outer',
                suffixes=('', '_dup')
            )

            # Remove duplicate columns (keep first)
            dup_cols = [col for col in merged_df.columns if col.endswith('_dup')]
            for dup_col in dup_cols:
                orig_col = dup_col.replace('_dup', '')
                # Fill NaN in original with values from duplicate
                if orig_col in merged_df.columns:
                    merged_df[orig_col] = merged_df[orig_col].fillna(merged_df[dup_col])
                merged_df = merged_df.drop(columns=[dup_col])

        return merged_df

    def format_date_column(self, df):
        """
        Convert month names to YYYY-MM format
        """
        if 'Unnamed: 0' not in df.columns:
            return df

        # Get current year from data
        current_year = datetime.now().year

        # Month name to number mapping
        month_map = {
            'jan': '01', 'feb': '02', 'mar': '03', 'apr': '04',
            'may': '05', 'jun': '06', 'jul': '07', 'aug': '08',
            'sep': '09', 'oct': '10', 'nov': '11', 'dec': '12',
            'january': '01', 'february': '02', 'march': '03', 'april': '04',
            'june': '06', 'july': '07', 'august': '08', 'september': '09',
            'october': '10', 'november': '11', 'december': '12'
        }

        def convert_month(val):
            if pd.isna(val):
                return val

            val_str = str(val).strip().lower()

            # Check if already in YYYY-MM format
            if '-' in val_str and len(val_str) >= 7:
                return val_str

            # Convert month name to number
            for month_name, month_num in month_map.items():
                if val_str.startswith(month_name):
                    return f"{current_year}-{month_num}"

            return val

        df['Unnamed: 0'] = df['Unnamed: 0'].apply(convert_month)
        return df

    def ensure_all_target_columns(self, df):
        """
        Ensure DataFrame has all target columns
        Add missing columns with NaN values
        """
        for target_header in TARGET_HEADERS:
            if target_header not in df.columns:
                df[target_header] = None

        # Reorder columns to match TARGET_HEADERS order (critical - order must never change)
        df = df[TARGET_HEADERS]
        return df

    def create_multi_level_headers(self, df):
        """
        Create multi-level headers for output Excel
        Level 0: Header codes (SFA.NEWSAVE.EQUITY.SALES.M, etc.)
        Level 1: Descriptions (New savings and net assets: Equity funds: Sales, etc.)
        """
        from config import SOURCE_DATA_MAPPING

        # Build mapping from header code to description
        header_to_desc = {}
        for source_type in SOURCE_DATA_MAPPING:
            for header_code, description in SOURCE_DATA_MAPPING[source_type].items():
                header_to_desc[header_code] = description

        # Create multi-level columns
        new_columns = []
        for col in df.columns:
            if col == 'Unnamed: 0':
                # Date column
                new_columns.append((col, col))
            else:
                # Get description from mapping
                desc = header_to_desc.get(col, col)
                new_columns.append((col, desc))

        # Set multi-level columns
        df.columns = pd.MultiIndex.from_tuples(new_columns)
        return df

    def extract_and_save(self):
        """
        Main extraction process
        Extracts data from both source files and saves to output
        """
        print("="*80)
        print("DATA EXTRACTOR - Extracting from Source Files")
        print("="*80)

        # Run mapper to get table structures
        mappings = self.mapper.run_analysis()

        all_dataframes = []

        # Extract from new_savings file
        if 'new_savings' in mappings:
            print(f"\n{'='*80}")
            print("EXTRACTING: new-savings-and-net-assets-2025.xlsx")
            print(f"{'='*80}")

            # Identify target tables
            target_tables = self.identify_target_tables(mappings['new_savings'], 'new_savings')

            # Read raw data
            df_raw = pd.read_excel(SOURCE_FILE_NEW_SAVINGS, header=None)

            # Extract data from each target table
            for table_info in target_tables:
                print(f"\n  Extracting table: {table_info.get('title', f'Index {table_info['table_index']}')}")
                table_df = self.extract_table_data(df_raw, table_info)
                print(f"  Extracted {len(table_df)} rows, {len(table_df.columns)} columns")
                all_dataframes.append(table_df)

        # Extract from equity_funds file
        if 'equity_funds' in mappings:
            print(f"\n{'='*80}")
            print("EXTRACTING: equity-funds-2025.xlsx")
            print(f"{'='*80}")

            # Identify target tables
            target_tables = self.identify_target_tables(mappings['equity_funds'], 'equity_funds')

            # Read raw data
            df_raw = pd.read_excel(SOURCE_FILE_EQUITY_FUNDS, header=None)

            # Extract data from each target table
            for table_info in target_tables:
                print(f"\n  Extracting table: {table_info.get('title', f'Index {table_info['table_index']}')}")
                table_df = self.extract_table_data(df_raw, table_info)
                print(f"  Extracted {len(table_df)} rows, {len(table_df.columns)} columns")
                all_dataframes.append(table_df)

        # Merge all DataFrames
        print(f"\n{'='*80}")
        print("MERGING DATA")
        print(f"{'='*80}")
        print(f"Merging {len(all_dataframes)} tables...")

        merged_df = self.merge_tables(all_dataframes)
        print(f"Merged data shape: {merged_df.shape}")

        # Format date column
        merged_df = self.format_date_column(merged_df)

        # Ensure all target columns exist and in correct order
        merged_df = self.ensure_all_target_columns(merged_df)

        # Sort by date
        merged_df = merged_df.sort_values('Unnamed: 0')

        # Create multi-level headers
        print(f"\n{'='*80}")
        print("CREATING MULTI-LEVEL HEADERS")
        print(f"{'='*80}")
        merged_df = self.create_multi_level_headers(merged_df)
        print("[OK] Multi-level headers created")

        # Save to output
        print(f"\n{'='*80}")
        print("SAVING OUTPUT")
        print(f"{'='*80}")

        # Generate output filename with timestamp
        timestamp = datetime.now().strftime("%Y%m%d")
        output_file = self.output_dir / f"SFA_DATA_{timestamp}.xlsx"

        # Save to Excel with multi-level headers
        # pandas doesn't support index=False with MultiIndex columns
        # Manually write headers using openpyxl
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = 'Sheet1'

        # Write header row 1 (codes)
        header_row1 = [col[0] for col in merged_df.columns]
        ws.append(header_row1)

        # Write header row 2 (descriptions)
        header_row2 = [col[1] for col in merged_df.columns]
        ws.append(header_row2)

        # Write data rows
        for _, row in merged_df.iterrows():
            ws.append(row.tolist())

        # Save workbook
        wb.save(output_file)
        print(f"[OK] Saved to: {output_file}")
        print(f"     Rows: {len(merged_df)}")
        print(f"     Columns: {len(merged_df.columns)}")

        # Print summary
        print(f"\n{'='*80}")
        print("EXTRACTION SUMMARY")
        print(f"{'='*80}")
        print(f"Total rows extracted: {len(merged_df)}")
        print(f"Total columns: {len(merged_df.columns)}")

        # Access multi-level column for date range
        date_col = ('Unnamed: 0', 'Unnamed: 0')
        print(f"Date range: {merged_df[date_col].min()} to {merged_df[date_col].max()}")
        print(f"Output file: {output_file}")

        # Show column coverage
        filled_columns = sum(merged_df[col].notna().any() for col in merged_df.columns if col[0] != 'Unnamed: 0')
        total_columns = len(merged_df.columns) - 1  # Exclude date column
        print(f"Columns with data: {filled_columns}/{total_columns}")

        return merged_df


def main():
    """Main function"""
    extractor = DataExtractor(output_dir="output")
    df = extractor.extract_and_save()


if __name__ == "__main__":
    main()
