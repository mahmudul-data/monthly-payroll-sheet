# Monthly payroll sheet

**Sample project - fictional data**

![Cover](images/cover.png)

Attendance, overtime, deductions and payslips for 24 fictional employees in one workbook. Works in Excel and Google Sheets.

Download [Monthly_Payroll_Sheet.xlsx](Monthly_Payroll_Sheet.xlsx).

## What is inside
| Sheet | Purpose |
|---|---|
| Summary | Net pay, overtime, deductions and totals by department |
| Payroll | One calculated row per employee |
| Payslip | Choose an employee ID, then print |
| Attendance | One mark per day: present, late, absent, leave, holiday |
| Overtime | Extra hours per day |
| Settings | Month, overtime rate, provident fund, tax rule |

The tax and provident fund rules are examples. They are kept in one place so they can be replaced with local rules.

## Screenshots
![Summary](images/1_summary.png)

![Payslip](images/3_payslip.png)

![Payroll](images/2_payroll.png)

![Attendance](images/4_attendance.png)

## Run it yourself
Requires Python 3.10 or newer.

```
pip install -r requirements.txt
python generate_data.py
python build_workbook.py
```

Open the new workbook once in Excel and save it, so the formulas are calculated. Then run `python verify.py`: it recomputes the results from the CSV files without using the workbook formulas and compares them.

`sheet_kit.py` holds the shared layout, `generate_data.py` makes the fictional data, `build_workbook.py` writes the workbook, `verify.py` checks it.

---
Made by Mahmudul Alam, Data, Excel & Automation Specialist | Web Developer. More samples: [portfolio](https://github.com/Chand-01/portfolio)
