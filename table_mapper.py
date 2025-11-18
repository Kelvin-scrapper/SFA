"""
Table Mapper - Identifies table titles and maps columns to target headers
Reads source Excel files, understands table structure, and creates extraction mapping
"""

import pandas as pd
from pathlib import Path
from config import (
    SOURCE_FILE_NEW_SAVINGS,
    SOURCE_FILE_EQUITY_FUNDS,
    TARGET_HEADERS
)


class TableMapper:
    """Maps source table columns to target headers"""

    def __init__(self):
        self.new_savings_file = SOURCE_FILE_NEW_SAVINGS
        self.equity_funds_file = SOURCE_FILE_EQUITY_FUNDS

    def identify_table_titles(self, df_raw):
        """
        Identify all table titles in the Excel file
        Returns list of table metadata (title, row, column positions)
        """
        tables = []

        for idx, row in df_raw.iterrows():
            # Check each column for potential table titles
            for col_idx, cell in enumerate(row):
                if pd.notna(cell):
                    cell_str = str(cell).strip()

                    # Look for "Month" which indicates start of data table
                    if cell_str.lower() == "month":
                        tables.append({
                            'type': 'data_table',
                            'month_row': idx,
                            'month_col': col_idx,
                            'title_row': None,
                            'title': None
                        })

        # Now find titles for each table (look backward from "Month" row)
        for table in tables:
            month_row = table['month_row']
            # Look up to 5 rows back for table title
            for back_idx in range(1, 6):
                check_row = month_row - back_idx
                if check_row >= 0:
                    row = df_raw.iloc[check_row]
                    for col_idx, cell in enumerate(row):
                        if pd.notna(cell):
                            cell_str = str(cell).strip()
                            # Title usually contains "fund" or specific keywords
                            if any(keyword in cell_str.lower() for keyword in
                                   ['fund', 'savings', 'assets', 'investing']):
                                table['title_row'] = check_row
                                table['title'] = cell_str
                                break
                    if table['title']:
                        break

        return tables

    def extract_column_headers(self, df_raw, table_info):
        """
        Extract column headers from a table
        Returns dictionary mapping column indices to header names
        """
        month_row = table_info['month_row']
        month_col = table_info['month_col']

        # Headers are typically in the row with "Month" and the row below
        header_row1 = df_raw.iloc[month_row]  # Category headers (e.g., "Equity funds")
        header_row2 = df_raw.iloc[month_row + 1]  # Metric headers (e.g., "sales", "redemp.")

        column_mapping = {}
        current_category = None

        # Parse column structure
        for col_idx in range(len(header_row1)):
            if col_idx == month_col:
                column_mapping[col_idx] = {'category': None, 'metric': 'Month'}
                continue

            # Get category from row 1
            category_val = header_row1.iloc[col_idx]
            if pd.notna(category_val):
                category_str = str(category_val).strip()
                # Skip junk column names (duplicate Swedish translations)
                if category_str.lower() not in ['blandfonder', 'norden', 'europa', 'indien',
                                                  'kina', 'asien', 'östeuropa']:
                    current_category = category_str

            # Get metric from row 2
            metric_val = header_row2.iloc[col_idx]
            if pd.notna(metric_val):
                metric_str = str(metric_val).strip()

                # Normalize metric names
                if metric_str.lower() in ['sales', 'sales']:
                    metric = 'Sales'
                elif metric_str.lower() in ['redemp.', 'redemption']:
                    metric = 'Redemption'
                elif metric_str.lower() in ['net sales', 'netsales']:
                    metric = 'Net sales'
                elif metric_str.lower() in ['net assets', 'netassets', 'net assets*']:
                    metric = 'Net assets'
                else:
                    metric = metric_str

                column_mapping[col_idx] = {
                    'category': current_category,
                    'metric': metric
                }

        return column_mapping

    def map_to_target_headers(self, column_mapping, table_title, source_type):
        """
        Map source columns to target header names
        Returns dictionary: source_col_idx -> target_header_name
        """
        mapping = {}

        for col_idx, col_info in column_mapping.items():
            if col_info['metric'] == 'Month':
                mapping[col_idx] = 'Unnamed: 0'  # Date column
                continue

            category = col_info['category']
            metric = col_info['metric']

            if not category:
                continue

            # Build the full description to match against config
            if source_type == 'new_savings':
                full_desc = f"New savings and net assets: {category}: {metric}"
            else:  # equity_funds
                full_desc = f"Net sales and net assets of equity funds: {category}: {metric}"

            # Find matching target header
            from config import SOURCE_DATA_MAPPING
            for target_header, source_desc in SOURCE_DATA_MAPPING[source_type].items():
                if source_desc == full_desc:
                    mapping[col_idx] = target_header
                    break

        return mapping

    def extract_data_rows(self, df_raw, table_info):
        """
        Extract data rows from a table
        Returns row range (start, end)
        """
        month_row = table_info['month_row']
        data_start_row = month_row + 2  # Skip "Month" row and metric row

        # Find end of data (look for "Total" or empty rows)
        data_end_row = None
        for idx in range(data_start_row, len(df_raw)):
            row = df_raw.iloc[idx]
            first_cell = row.iloc[table_info['month_col']]

            if pd.notna(first_cell):
                cell_str = str(first_cell).strip().lower()
                if cell_str in ['total', 'sum']:
                    data_end_row = idx
                    break

            # Check if we hit empty section
            row_values = [x for x in row]
            if all(pd.isna(x) or str(x).strip() == '' for x in row_values):
                # Look ahead to confirm it's really the end
                is_end = True
                for look_ahead in range(1, 3):
                    if idx + look_ahead < len(df_raw):
                        next_row = df_raw.iloc[idx + look_ahead]
                        next_values = [x for x in next_row]
                        if any(pd.notna(x) and str(x).strip() != '' for x in next_values):
                            is_end = False
                            break
                if is_end:
                    data_end_row = idx
                    break

        if not data_end_row:
            data_end_row = len(df_raw)

        return (data_start_row, data_end_row)

    def analyze_file(self, file_path, file_name, source_type):
        """
        Complete analysis of a source file
        Returns comprehensive mapping structure
        """
        print(f"\n{'='*80}")
        print(f"ANALYZING: {file_name}")
        print(f"Source type: {source_type}")
        print(f"{'='*80}")

        # Read raw data
        df_raw = pd.read_excel(file_path, header=None)

        # Identify all tables
        tables = self.identify_table_titles(df_raw)
        print(f"\n[OK] Found {len(tables)} data tables")

        all_mappings = []

        for table_idx, table_info in enumerate(tables):
            print(f"\n{'-'*80}")
            print(f"Table {table_idx + 1}")
            print(f"{'-'*80}")
            print(f"Title: {table_info.get('title', 'Unnamed')}")
            print(f"Month row: {table_info['month_row']}, Column: {table_info['month_col']}")

            # Extract column headers
            column_mapping = self.extract_column_headers(df_raw, table_info)
            print(f"Columns: {len(column_mapping)}")

            # Map to target headers
            target_mapping = self.map_to_target_headers(
                column_mapping,
                table_info.get('title'),
                source_type
            )

            # Extract data row range
            data_rows = self.extract_data_rows(df_raw, table_info)

            print(f"Data rows: {data_rows[0]} to {data_rows[1]} (Total: {data_rows[1] - data_rows[0]} rows)")

            # Print column mappings
            print(f"\nColumn Mappings:")
            for col_idx, target_header in sorted(target_mapping.items()):
                col_info = column_mapping[col_idx]
                print(f"  Col {col_idx:2d} -> {target_header}")
                print(f"           Category: {col_info.get('category', 'N/A')}, Metric: {col_info.get('metric', 'N/A')}")

            # Store complete mapping
            table_mapping = {
                'table_index': table_idx,
                'title': table_info.get('title'),
                'month_row': table_info['month_row'],
                'month_col': table_info['month_col'],
                'data_range': data_rows,
                'column_mapping': column_mapping,
                'target_mapping': target_mapping
            }
            all_mappings.append(table_mapping)

        return all_mappings

    def run_analysis(self):
        """Run complete analysis on both source files"""
        print("="*80)
        print("TABLE MAPPER - Source File Analysis")
        print("="*80)

        mappings = {}

        # Analyze new savings file
        if self.new_savings_file.exists():
            mappings['new_savings'] = self.analyze_file(
                self.new_savings_file,
                "new-savings-and-net-assets-2025.xlsx",
                "new_savings"
            )
        else:
            print(f"[FAIL] File not found: {self.new_savings_file}")

        # Analyze equity funds file
        if self.equity_funds_file.exists():
            mappings['equity_funds'] = self.analyze_file(
                self.equity_funds_file,
                "equity-funds-2025.xlsx",
                "equity_funds"
            )
        else:
            print(f"[FAIL] File not found: {self.equity_funds_file}")

        # Summary
        print("\n" + "="*80)
        print("MAPPING SUMMARY")
        print("="*80)

        total_columns_mapped = 0
        for source_type, table_list in mappings.items():
            print(f"\n{source_type.upper()}:")
            for table in table_list:
                mapped_count = len(table['target_mapping'])
                total_columns_mapped += mapped_count
                print(f"  Table: {table['title']}")
                print(f"    Columns mapped: {mapped_count}")
                print(f"    Data rows: {table['data_range'][1] - table['data_range'][0]}")

        print(f"\nTotal columns mapped to target headers: {total_columns_mapped}")
        print(f"Target headers expected: {len(TARGET_HEADERS)}")

        return mappings


def main():
    """Main function"""
    mapper = TableMapper()
    mappings = mapper.run_analysis()


if __name__ == "__main__":
    main()
