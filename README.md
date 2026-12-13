# Loan Portfolio Risk: MIS Report in Excel

An MIS (Management Information System) report built in Excel on 50,000 real loan records. It answers one question a lender's manager would ask: **which loans and borrowers carry the most default risk?**

The workbook has pivot tables, risk rules, a self-checking accuracy sheet and a one-page dashboard with slicers and a dropdown.

> **Personal project on public data.** It uses an open Kaggle dataset and contains no bank data.

![Dashboard](screenshots/01_dashboard.png)

---

## Business problem

A lender loses money when borrowers stop repaying. A manager needs a regular, accurate report that shows:

- how many loans were issued and how much money is lent,
- what share of loans default,
- which grades, purposes and borrower groups are riskiest.

This workbook is that report. Every number on the dashboard comes from a formula or a pivot table, and a Checks sheet proves the totals match the source data.

---

## Key findings

Based on the first 50,000 loans of the dataset. "Default" means the loan status is **Charged Off**.

| Metric | Result |
|---|---|
| Loans analysed | 50,000 |
| Total loan amount | US$705,298,250 |
| Loans charged off | 9,758 |
| **Overall default rate** | **19.52%** |

### Default rate by grade

| Grade | Loans | Total amount (US$) | Default rate |
|---|---|---|---|
| A | 7,932 | 104,592,025 | 6.00% |
| B | 14,738 | 189,563,800 | 12.40% |
| C | 13,433 | 185,771,500 | 21.25% |
| D | 8,001 | 117,141,275 | 29.16% |
| E | 4,021 | 70,762,950 | 36.81% |
| F | 1,508 | 29,850,500 | 41.31% |
| G | 367 | 7,616,200 | 44.41% |

1. **The lender's own grading works.** Default rates rise at every step from 6.00% (grade A) to 44.41% (grade G). A grade G loan is about 7 times as likely to default as a grade A loan.
2. **A small group causes a large share of the losses.** Grades E, F and G are 5,896 loans, about 11.8% of all loans, but about 2,266 defaults, roughly 23% of all defaults. This is calculated from the grade table above.
3. **Purpose matters.** The highest default rates are small business (30%), medical (26%) and moving (26%). The lowest is educational (8%).
4. **Renters default more than mortgage holders.** Renters default at 22.48% and mortgage holders at 17.11%. Own is 19.60%. Categories with very few loans (ANY, NONE, OTHER) are too small to compare.
5. **Loan volume grew quickly.** Loans issued rose from 24 in 2007 to a peak of 12,985 in 2014. The 2016 count (3,559) is lower, which may be because the data covers only part of that year.

### Default rate by purpose

| Purpose | Default rate |
|---|---|
| small_business | 30% |
| medical | 26% |
| moving | 26% |
| other | 22% |
| vacation | 21% |
| debt_consolidation | 20% |
| house | 19% |
| credit_card | 17% |
| home_improvement | 17% |
| major_purchase | 17% |
| renewable_energy | 16% |
| wedding | 15% |
| car | 14% |
| educational | 8% |

---

## Data

- **Source:** Kaggle, *Lending Club Loan - Pre-Processed Dataset* (author: Gabriel Santello), file `lending_club_loan_two.csv`.
- **Size used:** the first 50,000 of 396,030 loans, loaded with Power Query so the file stays fast.
- **Period:** loans issued 2007 to 2016.
- **Not included in this repository:** the raw CSV, which is large. Download it from Kaggle if you want to repeat the project.

---

## Workbook structure

| Sheet | Purpose |
|---|---|
| **Dashboard** | One-page report: KPI boxes, grade dropdown, three charts, three slicers |
| **About** | What the file is, data source, notes and how to refresh |
| **Data** | The 50,000 loans as an Excel Table (`tblLoans`) plus calculated columns |
| **Lookups** | Business rule table (`tblGrade`) mapping grade to risk level |
| **Pivots** | Five pivot tables that feed the dashboard |
| **Checks** | Accuracy tests with an overall pass or fail cell |

---

## How it was built

### 1. Data import (Power Query)

The CSV was loaded with **Data > Get Data > From Text/CSV**, using **Keep Top Rows** to keep 50,000 rows. The `issue_d` column was kept as text to avoid wrong automatic date conversion. The result was loaded as an Excel Table named `tblLoans`.

### 2. Business logic

**Risk rule (Lookups sheet, table `tblGrade`)**

| Grade | Risk level |
|---|---|
| A, B | Low |
| C, D | Medium |
| E, F, G | High |

A manager can change this rule in one place and every report updates.

**Calculated columns in `tblLoans`**

| Column | Formula | Purpose |
|---|---|---|
| `loan_id` | `=ROW()-ROW(tblLoans[#Headers])` | Unique number for each loan |
| `issue_date` | `=DATEVALUE("1-"&[@issue_d])` | Turns text such as Jan-15 into a real date |
| `Default_Flag` | `=IF([@loan_status]="Charged Off",1,0)` | 1 for a defaulted loan, 0 for a repaid loan. Its average is the default rate |
| `Risk_Level` | `=XLOOKUP([@grade],tblGrade[Grade],tblGrade[RiskLevel])` | Brings in Low, Medium or High from the Lookups sheet |
| `Loan_Size_Band` | `=IF([@loan_amnt]<10000,"Small (under 10K)",IF([@loan_amnt]<20000,"Medium (10K to 20K)","Large (20K+)"))` | Groups loans by size |
| `Income_Band` | `=IF([@annual_inc]<40000,"Under 40K",IF([@annual_inc]<80000,"40K to 80K",IF([@annual_inc]<120000,"80K to 120K","120K+")))` | Groups borrowers by income |
| `Issue_Year` | `=YEAR([@issue_date])` | Year the loan was issued |
| `Issue_Month` | `=TEXT([@issue_date],"yyyy-mm")` | Year and month, for trends |

`Risk_Level` is colour coded with conditional formatting: green for Low, yellow for Medium, red for High.

![Data sheet](screenshots/04_data.png)

### 3. Pivot tables

| Pivot | Rows | Values |
|---|---|---|
| 1 | `grade` | Average of `Default_Flag`, shown as Default Rate |
| 2 | `purpose` | Average of `Default_Flag`, shown as Default Rate |
| 3 | `Issue_Year` | Count of `loan_id`, shown as Loans |
| 4 | `home_ownership` | Loans (count) and Default Rate |
| 5 | `grade` | Loans (count), Total Amount (sum of `loan_amnt`) and Default Rate |

![Pivot tables](screenshots/02_pivots.png)

### 4. Accuracy checks

The Checks sheet compares each report total with the source data. Every row must show OK, and cell G1 shows **ALL CHECKS PASSED**.

| Check | Source value | Report value | Pass condition |
|---|---|---|---|
| Total loans | `=COUNTA(tblLoans[loan_id])` | Grand total of Pivot 5 | Difference is 0 |
| Total loan amount | `=SUM(tblLoans[loan_amnt])` | Grand total of Pivot 5 | Difference is 0 |
| Number of defaults | `=SUM(tblLoans[Default_Flag])` | `=COUNTIF(tblLoans[loan_status],"Charged Off")` | Difference is 0 |
| Loans issued by year | `=COUNTA(tblLoans[loan_id])` | Grand total of Pivot 3 | Difference is 0 |
| Loan amount zero or negative | `=COUNTIF(tblLoans[loan_amnt],"<=0")` | Expected 0 | Difference is 0 |
| Blank income | `=COUNTBLANK(tblLoans[annual_inc])` | Expected 0 | Difference is 0 |
| Blank grade | `=COUNTBLANK(tblLoans[grade])` | Expected 0 | Difference is 0 |
| Interest rate outside 5 to 31 | `=COUNTIF(tblLoans[int_rate],"<5")+COUNTIF(tblLoans[int_rate],">31")` | Expected 0 | Difference is 0 |

Status formula, used on every row:

```
=IF(D2=0,"OK","ERROR")
```

Overall status formula, in cell G1:

```
=IF(COUNTIF(E2:E10,"ERROR")=0,"ALL CHECKS PASSED","CHECK FAILED")
```

![Checks sheet](screenshots/03_checks.png)

### 5. Dashboard

**KPI boxes** read the grand totals of Pivot 5, so they change when a slicer is clicked:

```
=IFERROR(GETPIVOTDATA("Loans",Pivots!$N$3),0)
=IFERROR(GETPIVOTDATA("Total Amount",Pivots!$N$3),0)
=IFERROR(GETPIVOTDATA("Default Rate",Pivots!$N$3),0)
```

**Grade dropdown** (Data Validation list `A,B,C,D,E,F,G` in cell C9) drives these formulas:

| Output | Formula |
|---|---|
| Loans | `=COUNTIFS(tblLoans[grade],$C$9)` |
| Total amount | `=SUMIFS(tblLoans[loan_amnt],tblLoans[grade],$C$9)` |
| Default rate | `=COUNTIFS(tblLoans[grade],$C$9,tblLoans[Default_Flag],1)/COUNTIFS(tblLoans[grade],$C$9)` |
| Average interest rate | `=AVERAGEIFS(tblLoans[int_rate],tblLoans[grade],$C$9)/100` |

**Charts** (PivotCharts): Default Rate by Grade (column), Default Rate by Purpose (bar), Loans Issued per Year (line).

**Slicers:** grade, Issue_Year and purpose. Each one is connected to all five pivot tables, so one click filters the KPI boxes and all three charts.

---

## Recommendations

These are suggestions based on this sample, not proof of cause.

1. **Review lending to grades E, F and G.** They are about 12% of loans but about 23% of defaults. Options include a lower credit limit, a higher interest rate or extra checks before approval.
2. **Add extra review for high-default purposes**, such as small business, medical and moving loans.
3. **Report default rate by grade every month** and watch for the pattern weakening, because it shows the grading is still working.
4. **Keep the Checks sheet in every report** so the totals can be trusted before the report is shared.

---

## Limitations

- The data is the **first 50,000 rows** of the file, not a random sample, so figures may differ from the full dataset.
- "Charged Off" is used as a **proxy for NPA (Non-Performing Asset)**. They are close in meaning but not identical.
- The data is US consumer lending from 2007 to 2016, so it does not describe Indian banking.
- The analysis shows patterns, not causes.
- Some home ownership categories (ANY, NONE, OTHER) have too few loans to compare.
- The `address` column was not used, so there is no state-level analysis.

---

## Skills demonstrated

- **Data import:** Power Query (Get Data, Keep Top Rows), Excel Tables
- **Formulas:** XLOOKUP, IF, nested IF, YEAR, TEXT, DATEVALUE, COUNTA, COUNTIF, COUNTIFS, SUMIFS, AVERAGEIFS, COUNTBLANK, IFERROR, GETPIVOTDATA
- **Analysis:** pivot tables, calculated fields, bands and segments, default rate analysis
- **Reporting:** PivotCharts, slicers with report connections, data validation dropdown, conditional formatting
- **Quality control:** reconciliation checks and data quality tests

---

## How to use the workbook

1. Download `Loan_Portfolio_MIS_Report.xlsx` from this repository and open it in Excel (2021 or Microsoft 365 for XLOOKUP).
2. Start on the **Dashboard** sheet. Click the slicers or change the grade in cell C9.
3. After changing any data, click **Data > Refresh All**, then check that the **Checks** sheet says ALL CHECKS PASSED.

---

## Repository contents

```
loan-mis-excel-dashboard/
├── 01_dashboard.png
├── 03.checks.png
├── 04_data.png
├── Loan_Portfolio_MIS_Report.xlsx
├── Pivot 1.png
├── Pivot 2.png
├── Pivot 3.png
├── Pivot 4.png
├── Pivot 5.png
├──  README.md
```

---

## Author

**Nitin**: [github.com/nitinsahu18](https://github.com/nitinsahu18)

Built to practise MIS reporting and data analysis skills for banking and finance roles.
