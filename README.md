# 🧾 Payroll Data Processing Script

This script processes payroll data from an Excel file and generates a cleaned, structured Excel report with multiple sheets for summary, filtering, and employee-specific analysis.

---

## 📂 Input

The script reads from:

- **`Payroll File.xlsx`** — Original payroll dataset containing fields like `Hours`, `Earnings`, `Gross`, `Federal W/H`, `CK Date`, `Period End`, `Employee Info`, etc.

Make sure this file is in the same directory as the script or update the `file_path` variable accordingly.

---

## 📊 Output

The script writes to:

- **`Payroll-Final.xlsx`** — An Excel file with the following sheets:

| Sheet Name         | Description                                                                 |
|--------------------|-----------------------------------------------------------------------------|
| `Data`             | Original raw payroll dataset                                                |
| `Summary`          | Yearly aggregated totals (Hours, Earnings, Taxes, etc.)                     |
| `Hourly EEs`       | Subset of records where `Hours` is not null                                 |
| `Feb 9 2020`       | Employee details for Pay Period ending Feb 9, 2020 (check date 2020-02-14)  |
| `All Periods`      | Most recent info for each employee across all pay periods (based on `Hours`) |

---

## ⚙️ Features & Logic

- ✅ **Datetime parsing** for `Period End` and `CK Date`
- ✅ **Summary by year** using groupby and sum
- ✅ **Filtering** to include only hourly employees
- ✅ **Snapshots**:
  - **`Feb 9 2020`**: Employee info and latest check info for that date
  - **`All Periods`**: Most recent address, phone, and period end date per employee
- ✅ **Export to Excel** using `openpyxl`

---

## 📌 Requirements

- Python 3.x
- pandas
- openpyxl

Install dependencies:
```bash
pip install pandas openpyxl

