import pandas as pd

# Load Excel file
file_path = "Payroll File.xlsx"
df = pd.read_excel(file_path)


# Ensure datetime parsing
# date_cols = ['Period End', 'CK Date']
# for col in date_cols :
#     df[col] = pd.to_datetime(df[col], errors='coerce')
df['Period End'] = pd.to_datetime(df['Period End'], errors='coerce')
df['CK Date'] = pd.to_datetime(df['CK Date'], errors='coerce')

# 1. Summary by Year
df['Year'] = df['CK Date'].dt.year
summary_cols = [
    'Hours', 'Earnings', 'Gross', 'Federal W/H', 'State W/H', 'SS Tax', 
    'Medicare Tax', 'Disability', 'Net Check', 'ER Med Shared'
]
summary = df.groupby('Year')[summary_cols].sum().reset_index()

# 2. Hours Only: record with non-null Hours
hours_only = df[df['Hours'].notna()].copy()

# 3. Info for employees period Feb 9, 2020 (check date 02/14/2020)
df_2020 = df[df['CK Date'] == '2020-02-14']
latest_2020 = df_2020.sort_values('Period End').groupby('EE Number', as_index=False).last()
# Count # of pay period that employees worked
latest_2020['Total Pay Periods'] = df_2020.groupby('EE Number')['Period End'].transform('nunique')
# Add the most recent period end date for employees
latest_2020['Most Recent Period End Date'] = df_2020.groupby('EE Number')['Period End'].transform('max')
# Final column selection for period Feb 9, 2020 data
latest_2020 = latest_2020[['Company ID', 'Company Name', 'EE Number', 'Social Security', 'Full Name', 
    'Address', 'Address #2', 'City', 'ST', 'Zip Code', 'Cell Phone', 'Home Phone', 
    'DOH', 'DOB', 'Pay Freq', 'Status', 'Rehire', 'Term Date', 
    'Total Pay Periods', 'Most Recent Period End Date']]

# 4. Infor for employees since period starts Feb 16, 2017 to Aug 29, 2025
latest_all = hours_only.sort_values('Period End').groupby('EE Number', as_index=False).last()
# Count # of pay period that employees worked
latest_all['Total Pay Periods'] = hours_only.groupby('EE Number')['Period End'].transform('nunique')
# Add the most recent period end date for employees
latest_all['Most Recent Period End Date'] = hours_only.groupby('EE Number')['Period End'].transform('max')
# Final column selection for all periods
latest_all = latest_all[['Company ID', 'Company Name', 'EE Number', 'Social Security', 'Full Name', 
    'Address', 'Address #2', 'City', 'ST', 'Zip Code', 'Cell Phone', 'Home Phone', 
    'DOH', 'DOB', 'Pay Freq', 'Status', 'Rehire', 'Term Date', 
    'Total Pay Periods', 'Most Recent Period End Date']]

# 5. Write to excel
output_path = 'Payroll-Final.xlsx'
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    df.to_excel(writer, sheet_name='Data', index=False)
    summary.to_excel(writer, sheet_name='Summary', index=False)
    hours_only.to_excel(writer, sheet_name='Hourly EEs', index=False)
    latest_2020.to_excel(writer, sheet_name='Feb 9 2020', index=False)
    latest_all.to_excel(writer, sheet_name='All Periods', index=False)

print(f'✅ Done. File saved to: {output_path}')
