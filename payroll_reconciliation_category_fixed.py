#!/usr/bin/env python3
"""
Payroll Reconciliation Tool (Category-Aware Version)
=====================================================
Reconciles PAY balance reports with TCS balance reports using a mapping file.
Processes files in memory without database requirements.

CRITICAL FIX: Aggregates PAY balances BY CATEGORY (from mapping file) before matching to TCS.
This prevents mixing Employer Liabilities, Pretax Deductions, and After Tax Deductions.

Input Files:
1. TCS-PAY-MAPPING.xlsx - Mapping between PAY and TCS balance names (includes Balance Category)
2. TCS-BALANCE-REPORT-1-1.xlsx - TCS system balance report
3. PAY-BALANCE-REPORT-2.xlsx - Payroll system balance report (also has Balance Category)

Output:
- payroll_reconciliation_output.csv - Reconciliation results with variance analysis
"""

import pandas as pd
import sys
from pathlib import Path

def load_files(mapping_file, tcs_report_file, pay_report_file):
    """Load the three input Excel files."""
    try:
        print("Loading input files...")
        mapping_df = pd.read_excel(mapping_file)
        tcs_df = pd.read_excel(tcs_report_file)
        pay_df = pd.read_excel(pay_report_file)

        print(f"✓ Loaded mapping file: {len(mapping_df)} records")
        print(f"✓ Loaded TCS report: {len(tcs_df)} records")
        print(f"✓ Loaded PAY report: {len(pay_df)} records")

        return mapping_df, tcs_df, pay_df
    except FileNotFoundError as e:
        print(f"❌ Error: File not found - {e}")
        sys.exit(1)
    except Exception as e:
        print(f"❌ Error loading files: {e}")
        sys.exit(1)

def reconcile_balances(mapping_df, tcs_df, pay_df):
    """
    Perform reconciliation between PAY and TCS balance reports.

    CRITICAL CHANGE: Now filters by Balance Category (from mapping) BEFORE aggregation.

    Process:
    1. Filter mapping to only MAPPED TO TCS records
    2. Join PAY report with mapping (includes Mapping Balance Category)
    3. **FIXED**: Aggregate by Person, TCS Balance, AND Mapping Balance Category
    4. Join with TCS report
    5. Calculate variances and status
    """

    # Step 1: Filter to mapped records only
    mapped_only = mapping_df[mapping_df['Mapping Status'] == 'MAPPED TO TCS'].copy()
    print(f"\n✓ Found {len(mapped_only)} mapped balance relationships")

    # Step 2: Join PAY report with mapping
    # NOTE: Both tables have 'Balance Category', so merge creates _x (PAY) and _y (Mapping)
    # We need the MAPPING's category (_y) for reconciliation logic
    pay_with_mapping = pay_df.merge(
        mapped_only[['PAY Balance Name REPORT 2', 'TCS BALANCE NAME REPORT 1', 'Balance Category']],
        left_on=['PAY BALANCE NAME', 'Balance Category'],  # ← CRITICAL: Match BOTH columns
        right_on=['PAY Balance Name REPORT 2', 'Balance Category'],
        how='left',
        suffixes=('_PAY', '_MAPPING')
    )

    print(f"✓ Joined PAY data with mapping: {len(pay_with_mapping)} records")

    # Rename for clarity
    if 'Balance Category_MAPPING' in pay_with_mapping.columns:
        mapping_category_col = 'Balance Category_MAPPING'
    elif 'Balance Category_y' in pay_with_mapping.columns:
        mapping_category_col = 'Balance Category_y'
        pay_with_mapping = pay_with_mapping.rename(columns={'Balance Category_y': 'Mapping Category'})
        mapping_category_col = 'Mapping Category'
    else:
        # Fallback if suffixes didn't apply
        mapping_category_col = 'Balance Category'

    # DEBUG: Show sample of merged data
    print(f"\nSample merged data (showing category from mapping):")
    sample_cols = ['PAY BALANCE NAME', 'TCS BALANCE NAME REPORT 1', mapping_category_col, 'Year-to-Date']
    print(pay_with_mapping[sample_cols].head(10))

    # Step 3: **CRITICAL FIX**: Aggregate by Person, TCS Balance, AND Mapping Balance Category
    # This prevents mixing Employer Liabilities with Pretax Deductions
    aggregated_pay = pay_with_mapping.groupby(
        ['PERSON NUMBER', 'TCS BALANCE NAME REPORT 1', mapping_category_col],  # ← Use mapping category
        dropna=False
    ).agg({
        'Year-to-Date': 'sum',
        'PAY BALANCE NAME': lambda x: ', '.join(x)  # Combine all source PAY balances
    }).reset_index()

    aggregated_pay.columns = ['Person Number', 'TCS Balance Name', 'Mapping Category', 'PAY Total', 'PAY Balances']

    print(f"\n✓ Aggregated PAY balances (category-aware): {len(aggregated_pay)} unique combinations")

    # Show multi-category example
    medical_example = aggregated_pay[aggregated_pay['TCS Balance Name'].str.contains('Medical', na=False)]
    if len(medical_example) > 0:
        print(f"\nExample - Medical balances separated by category:")
        print(medical_example[['TCS Balance Name', 'Mapping Category', 'PAY Total']])

    # **FIX: Convert Person Number to string in both dataframes to avoid merge type mismatch**
    aggregated_pay['Person Number'] = aggregated_pay['Person Number'].astype(str)
    tcs_df['Person Number'] = tcs_df['Person Number'].astype(str)

    # Step 4: Outer join with TCS report to capture all balances from both sides
    reconciliation = aggregated_pay.merge(
        tcs_df,
        left_on=['Person Number', 'TCS Balance Name'],
        right_on=['Person Number', 'TCS BALANCE NAME'],
        how='outer'
    )

    # Step 5: Clean up and select final columns
    reconciliation = reconciliation[[
        'Person Number',
        'TCS BALANCE NAME',
        'Mapping Category',
        'TCS BALANCE VALUE',
        'PAY Total',
        'PAY Balances'
    ]]

    reconciliation.columns = [
        'Person Number',
        'TCS Balance Name',
        'Category',
        'TCS Value',
        'PAY Total',
        'PAY Balances'
    ]

    # Step 6: Calculate variance
    reconciliation['Variance'] = reconciliation['TCS Value'] - reconciliation['PAY Total']

    # Step 7: Determine reconciliation status
    def get_status(row):
        if pd.isna(row['TCS Value']) and pd.isna(row['PAY Total']):
            return 'NO DATA'
        elif pd.isna(row['TCS Value']):
            return 'MISSING IN TCS'
        elif pd.isna(row['PAY Total']):
            return 'MISSING IN PAY'
        elif abs(row['Variance']) < 0.01:  # Account for rounding differences
            return 'MATCHED'
        else:
            return 'VARIANCE'

    reconciliation['Status'] = reconciliation.apply(get_status, axis=1)

    # Sort results
    reconciliation = reconciliation.sort_values(['Person Number', 'TCS Balance Name', 'Category'])

    return reconciliation

def print_summary(reconciliation_df):
    """Print summary statistics of reconciliation results."""
    print("\n" + "=" * 80)
    print("RECONCILIATION SUMMARY (CATEGORY-AWARE)")
    print("=" * 80)
    print(f"Total Records: {len(reconciliation_df)}")
    print(f"Matched: {len(reconciliation_df[reconciliation_df['Status'] == 'MATCHED'])}")
    print(f"Variance: {len(reconciliation_df[reconciliation_df['Status'] == 'VARIANCE'])}")
    print(f"Missing in TCS: {len(reconciliation_df[reconciliation_df['Status'] == 'MISSING IN TCS'])}")
    print(f"Missing in PAY: {len(reconciliation_df[reconciliation_df['Status'] == 'MISSING IN PAY'])}")

    # Show variance details if any
    variance_records = reconciliation_df[reconciliation_df['Status'] == 'VARIANCE']
    if len(variance_records) > 0:
        print("\n" + "=" * 80)
        print("VARIANCE DETAILS")
        print("=" * 80)
        for _, row in variance_records.iterrows():
            print(f"\nPerson: {row['Person Number']}")
            print(f"Balance: {row['TCS Balance Name']}")
            print(f"Category: {row['Category']}")
            print(f"  TCS Value: ${row['TCS Value']:,.2f}")
            print(f"  PAY Total: ${row['PAY Total']:,.2f}")
            print(f"  Variance: ${row['Variance']:,.2f}")
            if pd.notna(row['PAY Balances']):
                print(f"  PAY Balances: {row['PAY Balances']}")

    # Show missing in TCS
    missing_tcs = reconciliation_df[reconciliation_df['Status'] == 'MISSING IN TCS']
    if len(missing_tcs) > 0:
        print("\n" + "=" * 80)
        print("MISSING IN TCS (Present in PAY only)")
        print("=" * 80)
        for _, row in missing_tcs.iterrows():
            category = row['Category'] if pd.notna(row['Category']) else 'Unknown'
            print(f"  Person {row['Person Number']} [{category}]: {row['PAY Balances']} = ${row['PAY Total']:,.2f}")

    # Show matched by category breakdown
    matched = reconciliation_df[reconciliation_df['Status'] == 'MATCHED']
    if len(matched) > 0:
        print("\n" + "=" * 80)
        print("MATCHED BALANCES BY CATEGORY")
        print("=" * 80)
        category_counts = matched.groupby('Category').size()
        for category, count in category_counts.items():
            print(f"  {category}: {count} balances matched")

def save_output(reconciliation_df, output_file):
    """Save reconciliation results to CSV."""
    try:
        reconciliation_df.to_csv(output_file, index=False)
        print(f"\n✅ Reconciliation output saved to: {output_file}")
    except Exception as e:
        print(f"❌ Error saving output: {e}")
        sys.exit(1)

def main():
    """Main execution function."""
    # Define input file paths (can be modified as needed)
    mapping_file = "TCS-PAY-MAPPING.xlsx"
    tcs_report_file = "TCS-BALANCE-REPORT-1-1.xlsx"
    pay_report_file = "PAY-BALANCE-REPORT-2.xlsx"
    output_file = "payroll_reconciliation_output.csv"

    print("=" * 80)
    print("PAYROLL RECONCILIATION TOOL (CATEGORY-AWARE VERSION)")
    print("=" * 80)

    # Load files
    mapping_df, tcs_df, pay_df = load_files(mapping_file, tcs_report_file, pay_report_file)

    # Perform reconciliation
    print("\nProcessing reconciliation...")
    reconciliation_df = reconcile_balances(mapping_df, tcs_df, pay_df)

    # Print summary
    print_summary(reconciliation_df)

    # Save output
    save_output(reconciliation_df, output_file)

    print("\n✅ Reconciliation complete!")
    print("=" * 80)

if __name__ == "__main__":
    main()
