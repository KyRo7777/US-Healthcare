# Note: what this synthetic data can and cannot tell us

The Healthcare Dataset (55,500 admissions, May 2019 to May 2024) was generated at random. It was not recorded in a hospital. The analysis in [Healthcare_Analysis.xlsx](Healthcare_Analysis.xlsx) shows the signs clearly:

- **Flat spreads.** Age (13 to 89), bill ($0 to about $52,800) and length of stay (1 to 30 days) are spread evenly. Real admissions bunch up, for example many short stays and few long ones.
- **Groups that split almost exactly.** Each of the 6 conditions is 16.5% to 16.8% of admissions, each of the 5 insurers 19.7% to 20.3%, each admission type 32.9% to 33.6%, and each test result about one third in every condition.
- **No real differences.** Average bill by condition runs only from $25,206 (Cancer) to $25,859 (Obesity), a gap of 2.6%. Insurers differ by 0.9% and admission types by 0.4%.
- **Unrealistic patients.** The average age is about 51.5 in every condition, asthma included, and age is not related to the bill (r = −0.003).
- **Generated names.** Names come in random case (`DAvId muNoZ`), and Doctor and Hospital have about 40,000 values each, with hospital names such as "LLC Smith".
- **No trend or season.** Every full year (2020 to 2023) has about 11,000 admissions, and no month stands out.

## What this means for the conclusions

1. **The right finding is "no meaningful difference".** The ANOVA on bill by condition gives p = 0.047, but condition explains only 0.02% of the variation in bills. With 55,000 rows even a tiny gap passes a test, so the size of a gap matters more than its p-value.
2. **Do not base pricing, insurer or staffing decisions on this data.** It only shows that the cleaning steps, checks, tests and dashboard work.
3. **Data quality still matters.** The file had 534 exact repeats (1.0%) and 108 negative bills (106 after removing repeats). In real data these would need fixing at the source.
4. **To make the analysis useful,** connect the workbook to real admissions with diagnosis and procedure codes, a readmission flag, real cost, the amount the payer paid and real hospital IDs. Point the query at the new file and choose Data > Refresh All.
