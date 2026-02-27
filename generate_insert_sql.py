"""
Generate SQL INSERT scripts from CSV files for Microsoft Fabric Warehouse.
Reads all 24 CSV files and produces batched INSERT statements.
Output: sql_scripts/insert_data/ folder with one SQL file per table.
"""

import pandas as pd
import os
import math

# ============================================================
# CONFIGURATION
# ============================================================
CSV_DIR = os.path.join(os.path.dirname(__file__), 'csv_data')
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), 'sql_scripts', 'insert_data')
BATCH_SIZE = 500  # rows per INSERT statement (Fabric supports up to 1000)

# Table names in load order (respects logical FK dependencies)
TABLES_IN_ORDER = [
    'Branch_Data',
    'Employee_Data',
    'Customer_Master',
    'Account_Data',
    'Transaction_Data',
    'Loan_Data',
    'Loan_Transactions',
    'Fixed_Deposits',
    'Credit_Card_Data',
    'Debit_Card_Data',
    'Cheque_Data',
    'Remittance_Data',
    'Standing_Instructions',
    'Beneficiary_Master',
    'Nominee_Data',
    'Guarantor_Data',
    'Interest_Charges',
    'Document_Master',
    'Locker_Data',
    'Account_Closures',
    'Risk_Fraud_Data',
    'Digital_Banking',
    'Compliance_Audit',
    'Service_Operations',
]


def escape_sql_value(val):
    """Convert a Python value to a SQL-safe literal."""
    if pd.isna(val) or val == '' or val is None:
        return 'NULL'
    if isinstance(val, (int, float)):
        # Handle NaN that slipped through
        if math.isnan(val) if isinstance(val, float) else False:
            return 'NULL'
        # If float is a whole number, render as int
        if isinstance(val, float) and val == int(val):
            return str(int(val))
        return str(val)
    # String value — escape single quotes
    s = str(val).replace("'", "''")
    return f"'{s}'"


def generate_insert_sql(table_name, df):
    """Generate batched INSERT INTO statements for a DataFrame."""
    columns = df.columns.tolist()
    col_list = ', '.join(columns)
    
    lines = []
    lines.append(f'-- ============================================================')
    lines.append(f'-- {table_name} ({len(df)} rows)')
    lines.append(f'-- ============================================================')
    lines.append('')

    total_rows = len(df)
    if total_rows == 0:
        lines.append(f'-- No data for {table_name}')
        lines.append('')
        return '\n'.join(lines)

    num_batches = math.ceil(total_rows / BATCH_SIZE)

    for batch_idx in range(num_batches):
        start = batch_idx * BATCH_SIZE
        end = min(start + BATCH_SIZE, total_rows)
        batch_df = df.iloc[start:end]

        lines.append(f'INSERT INTO dbo.{table_name} ({col_list})')
        lines.append('VALUES')

        row_strings = []
        for _, row in batch_df.iterrows():
            vals = ', '.join(escape_sql_value(row[col]) for col in columns)
            row_strings.append(f'  ({vals})')

        lines.append(',\n'.join(row_strings))
        lines.append(';')
        lines.append('')

    return '\n'.join(lines)


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # Also create a master file that includes all tables
    master_lines = []
    master_lines.append('-- ============================================================')
    master_lines.append('-- ABC BANK - ALL INSERT STATEMENTS (Microsoft Fabric)')
    master_lines.append('-- Auto-generated from CSV data')
    master_lines.append('-- ============================================================')
    master_lines.append('-- Run this AFTER creating tables (01_create_tables.sql)')
    master_lines.append('-- ============================================================')
    master_lines.append('')

    total_records = 0

    for i, table_name in enumerate(TABLES_IN_ORDER, 1):
        csv_path = os.path.join(CSV_DIR, f'{table_name}.csv')

        if not os.path.exists(csv_path):
            print(f'  [{i:2d}/24] SKIP  {table_name} - CSV not found')
            continue

        # Read CSV - keep everything as string to avoid type issues
        try:
            df = pd.read_csv(csv_path, dtype=str, keep_default_na=True)
        except pd.errors.EmptyDataError:
            print(f'  [{i:2d}/24] SKIP  {table_name} - CSV is empty (0 rows)')
            continue
        row_count = len(df)
        total_records += row_count

        print(f'  [{i:2d}/24] {table_name}: {row_count} rows ...', end=' ')

        # Generate SQL
        sql_content = generate_insert_sql(table_name, df)

        # Write individual table file
        output_path = os.path.join(OUTPUT_DIR, f'{i:02d}_{table_name}.sql')
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(sql_content)

        # Append to master file
        master_lines.append(sql_content)

        print(f'OK -> {output_path}')

    # Write master file
    master_path = os.path.join(OUTPUT_DIR, '00_ALL_INSERTS.sql')
    with open(master_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(master_lines))

    print(f'\n{"="*60}')
    print(f'  DONE! Total: {total_records:,} records across {len(TABLES_IN_ORDER)} tables')
    print(f'  Individual files: {OUTPUT_DIR}/')
    print(f'  Master file:      {master_path}')
    print(f'{"="*60}')
    print(f'\nYou can now copy-paste these SQL files into Fabric Warehouse.')
    print(f'For large tables, use the individual files one at a time.')


if __name__ == '__main__':
    main()
