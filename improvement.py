import pandas as pd

# === CONFIGURATION ===
INPUT_FILE = 'Payroll File.xlsx'
OUTPUT_FILE = 'Payroll-Final.xlsx'
CHECK_DATE_FILTER = '2020-02-14'

# === 1. Load and Prepare Data ===
def load_and_prepare(file_path):
    df = pd.read_excel(file_path)

    # Parse datetime columns
    df['Period End'] = pd.to_datetime(df['Period End'], errors='coerce')
    df['CK Date'] = pd.to_datetime(df['CK Date'], errors='coerce')

    # Clean and sort for consistent ordering
    df = df.sort_values(['EE Number', 'Period End'])
    return df

# === 2. Summary by Year ===
def summary_by_year(df):
    df['Year'] = df['CK Date'].dt.year
    summary_cols = [
        'Hours', 'Earnings', 'Gross', 'Federal W/H', 'State W/H', 'SS Tax', 
        'Medicare Tax', 'Disability', 'Net Check', 'ER Med Shared'
    ]
    return df.groupby('Year')[summary_cols].sum().reset_index()

# === 3. Filter for hourly employees ===
def filter_hourly(df):
    return df[df['Hours'].notna()].copy()

# === 4. Snapshot for Specific Check Date ===
def latest_info_for_date(df, date_str):
    df_filtered = df[df['CK Date'] == date_str].copy()
    
    if df_filtered.empty:
        print(f"⚠️ No records found for check date: {date_str}")
        return pd.DataFrame()

    grouped = df_filtered.sort_values('Period End').groupby('EE Number', as_index=False).last()

    grouped['Total Pay Periods'] = df_filtered.groupby('EE Number')['Period End'].transform('nunique')
    grouped['Most Recent Period End Date'] = df_filtered.groupby('EE Number')['Period End'].transform('max')

    final_columns = [
        'Company ID', 'Company Name', 'EE Number', 'Social Security', 'Full Name', 
        'Address', 'Address #2', 'City', 'ST', 'Zip Code', 'Cell Phone', 'Home Phone', 
        'DOH', 'DOB', 'Pay Freq', 'Status', 'Rehire', 'Term Date', 
        'Total Pay Periods', 'Most Recent Period End Date'
    ]

    return grouped[final_columns] if not grouped.empty else pd.DataFrame()

# === 5. Snapshot for All Periods ===
def latest_info_all_periods(df):
    grouped = df.sort_values('Period End').groupby('EE Number', as_index=False).last()

    grouped['Total Pay Periods'] = df.groupby('EE Number')['Period End'].transform('nunique')
    grouped['Most Recent Period End Date'] = df.groupby('EE Number')['Period End'].transform('max')

    final_columns = [
        'Company ID', 'Company Name', 'EE Number', 'Social Security', 'Full Name', 
        'Address', 'Address #2', 'City', 'ST', 'Zip Code', 'Cell Phone', 'Home Phone', 
        'DOH', 'DOB', 'Pay Freq', 'Status', 'Rehire', 'Term Date', 
        'Total Pay Periods', 'Most Recent Period End Date'
    ]
    return grouped[final_columns]

# === 6. Export to Excel === 
def export_to_excel(summary, hours_only, snapshot_2020, snapshot_all, full_data, output_path):
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        full_data.to_excel(writer, sheet_name='Data', index=False)
        summary.to_excel(writer, sheet_name='Summary', index=False)
        hours_only.to_excel(writer, sheet_name='Hourly EEs', index=False)
        if not snapshot_2020.empty:
            snapshot_2020.to_excel(writer, sheet_name='Feb 9 2020', index=False)
        snapshot_all.to_excel(writer, sheet_name='All Periods', index=False)

    print(f'✅ Done. File saved to: {output_path}')

# === MAIN EXECUTION ===
def main():
    df = load_and_prepare(INPUT_FILE)
    summary = summary_by_year(df)
    hours_only = filter_hourly(df)
    snapshot_2020 = latest_info_for_date(df, CHECK_DATE_FILTER)
    snapshot_all = latest_info_all_periods(hours_only)

    export_to_excel(summary, hours_only, snapshot_2020, snapshot_all, df, OUTPUT_FILE)

# === Run the Script ===
if __name__ == '__main__':
    main()
