# US Healthcare Analysis · Excel

An Excel analysis of 55,500 US hospital admissions from May 2019 to May 2024. Power Query cleans the data, pivot tables and formulas test it, and a dashboard with slicers shows the results.

**Tools:** Excel, Power Query, pivot tables, slicers, live formulas in the layout of the Analysis ToolPak tests  
**Data:** [Healthcare Dataset (Kaggle, prasad22)](https://www.kaggle.com/datasets/prasad22/healthcare-dataset), synthetic, in [`data/healthcare_dataset.csv`](data/healthcare_dataset.csv)  
**Workbook:** [`Healthcare_Analysis.xlsx`](Healthcare_Analysis.xlsx)

![Dashboard of the Healthcare_Analysis workbook: six KPI cards, five slicers, the monthly admissions trend, revenue by insurer, admissions by condition and by test result, and a table of the gaps between groups](images/dashboard.png)

---

## Results at a glance

| Admissions | Revenue | Average bill | Average stay | Emergency admissions | Abnormal test results |
|:---:|:---:|:---:|:---:|:---:|:---:|
| **54,966** | **$1.40 bn** | **$25,595** | **15.5 days** | **32.9%** | **33.5%** |
| after removing 534 repeats | refunds included | refunds left out | admission to discharge | of admissions | of admissions |

**Quality checks:** all 16 data checks pass, and all 22 numbers in the project guide match the workbook (Tests sheet).

## Key findings

1. **Every group is almost the same.** Average bill by condition runs only from $25,206 (Cancer) to $25,859 (Obesity), a 2.6% gap. Insurers differ by 0.9%, admission types by 0.4% and medications by 1.6%.
2. **"Significant" is not the same as "large".** The one-way ANOVA on bill by condition gives p = 0.047, but condition explains only 0.02% of the variation in bills. With 55,000 rows even a tiny gap passes a test.
3. **Test results do not depend on the condition.** Normal, Abnormal and Inconclusive are each about a third in every condition (chi-square p = 0.21).
4. **Length of stay is the same for every admission type.** It is 15.58 days after an emergency and 15.51 days after an elective admission (Welch t-test p = 0.42). Age and bill are not related (r = −0.003).
5. **There is no growth and no season.** Each full year (2020 to 2023) has about 10,960 admissions, and every month of those years has between 772 and 1,003.
6. **Data quality:** the file had 534 exact repeats (1.0%) and 108 negative bills. 2 of those were repeats, so 106 refunds remain. They count in revenue and are left out of averages.
7. **The data is synthetic.** Age, bill and stay are spread evenly and every group splits almost equally. The right conclusion is "no meaningful difference", as explained in [SYNTHETIC_DATA_NOTE.md](SYNTHETIC_DATA_NOTE.md).

## How the workbook works

```mermaid
flowchart TB
    A["data/healthcare_dataset.csv<br/>55,500 rows × 15 columns"] --> B["Power Query: Raw<br/>typed columns"]
    B --> C["Power Query: Clean<br/>fix names, remove repeats,<br/>round bills, add 13 columns"]
    C --> D["Clean table<br/>54,966 rows × 28 columns"]
    D --> E["Pivots sheet<br/>pivot tables and charts"]
    D --> F["Tests sheet<br/>16 data checks, ANOVA,<br/>chi-square, t-test, correlation"]
    E --> G["Dashboard sheet<br/>6 cards, 4 charts, 5 slicers"]
    F --> H["Insights sheet<br/>findings written by formula"]
    E --> H
```

| Sheet | What it holds |
|---|---|
| **Raw** | The CSV as loaded by Power Query, with types set (55,500 rows). |
| **Clean** | The cleaned table (54,966 rows). Names are in normal case, exact repeats are removed and bills are rounded to cents. It adds `Is_Refund`, `Bill_for_average`, `LOS`, `Age_Group`, `Year`, `Month`, `Quarter`, `YearMonth`, `Bill_Band`, `Is_Emergency`, `Is_Abnormal`, `Age_Bin` and `Bill_Bin`. |
| **Pivots** | All the analysis tables in one pivot cache: average bill, stay and age by condition, insurer, admission type and medication. Also test results by condition, revenue by year and insurer, condition × age group and condition × insurer heat maps, the three histograms and the month-by-year table. |
| **Tests** | Data checks with Pass or Check results, the size of each gap, a one-way ANOVA laid out like the ToolPak's, a chi-square test, a Welch t-test, the age–bill correlation, volume and bed numbers, and a comparison with every number in the guide. Each value is a live formula. |
| **Dashboard** | Six KPI cards, a monthly trend, revenue by insurer, condition mix and test-result mix. All of them follow the slicers. A fixed table shows how much the groups differ. |
| **Insights** | Findings, recommendations and the limits of the data, written as sentences that take their numbers from the other sheets by formula. |

<details>
<summary><b>Power Query code for the Clean step</b></summary>

```powerquery
let
    Source = Raw,
    FixNames = Table.TransformColumns(Source, {{"Name", Text.Proper, type text}}),
    NoRepeats = Table.Distinct(FixNames),
    RoundBills = Table.TransformColumns(NoRepeats, {{"Billing Amount", each Number.Round(_, 2, RoundingMode.AwayFromZero), type number}}),
    AddRefund = Table.AddColumn(RoundBills, "Is_Refund", each if [Billing Amount] < 0 then 1 else 0, Int64.Type),
    AddBillAvg = Table.AddColumn(AddRefund, "Bill_for_average", each if [Billing Amount] < 0 then null else [Billing Amount], type number),
    AddLOS = Table.AddColumn(AddBillAvg, "LOS", each Duration.Days([Discharge Date] - [Date of Admission]), Int64.Type),
    AddAgeGroup = Table.AddColumn(AddLOS, "Age_Group", each
        if [Age] < 18 then "<18" else if [Age] <= 30 then "18-30" else if [Age] <= 45 then "31-45"
        else if [Age] <= 60 then "46-60" else if [Age] <= 75 then "61-75" else "75+", type text),
    AddYear = Table.AddColumn(AddAgeGroup, "Year", each Date.Year([Date of Admission]), Int64.Type),
    AddMonth = Table.AddColumn(AddYear, "Month", each Date.Month([Date of Admission]), Int64.Type),
    AddQuarter = Table.AddColumn(AddMonth, "Quarter", each "Q" & Text.From(Date.QuarterOfYear([Date of Admission])), type text),
    AddYearMonth = Table.AddColumn(AddQuarter, "YearMonth", each Date.ToText([Date of Admission], "yyyy-MM", "en-US"), type text),
    AddBand = Table.AddColumn(AddYearMonth, "Bill_Band", each
        if [Billing Amount] < 0 then "Refund" else if [Billing Amount] < 10000 then "<10k" else if [Billing Amount] < 25000 then "10-25k"
        else if [Billing Amount] < 40000 then "25-40k" else "40k+", type text),
    AddEmergency = Table.AddColumn(AddBand, "Is_Emergency", each if [Admission Type] = "Emergency" then 1 else 0, Int64.Type),
    AddAbnormal = Table.AddColumn(AddEmergency, "Is_Abnormal", each if [Test Results] = "Abnormal" then 1 else 0, Int64.Type),
    AddAgeBin = Table.AddColumn(AddAbnormal, "Age_Bin", each Number.IntegerDivide([Age], 5) * 5, Int64.Type),
    AddBillBin = Table.AddColumn(AddAgeBin, "Bill_Bin", each if [Billing Amount] < 0 then null else Number.IntegerDivide(Number.RoundDown([Billing Amount]), 2500) * 2.5, type number)
in
    AddBillBin
```

The Raw query reads `healthcare_dataset.csv` from the `data` folder next to the workbook and sets each column's type with US formats, so it loads the same way on any PC.

</details>

## Inside the workbook

### Dashboard with slicers in use

With **Cancer** and **2021** selected, the cards show 1,728 admissions, $43.9 m revenue, a $25,425 average bill and a 15.3-day average stay, and all four charts follow. The table of gaps at the bottom always uses all the data.

![The dashboard filtered to Cancer admissions in 2021](images/dashboard_cancer_2021.png)

### Pivots: is any group different?

The bar charts start at $24,500 so the small gaps can be seen. Even then, the six conditions are within $653 of each other.

![Pivot table of admissions, average bill, stay and age by condition, next to a bar chart of average bill by condition](images/pivots_condition.png)

![Pivot table and 100% stacked bar chart of test results by condition](images/pivots_tests.png)

### Pivots: the shape of the data

Flat histograms of age, bill and length of stay, a scatter of age against bill with no pattern, and months with no season. These are the signs of generated data.

![Histograms of admissions by age, by bill and by length of stay](images/pivots_histograms.png)

![Scatter of age against bill for every admission, and admissions by month for 2020 to 2023](images/pivots_scatter_months.png)

### Tests: data checks and statistics

![Tests sheet: 16 data checks, all marked Pass](images/tests_checks.png)

![Tests sheet: one-way ANOVA of average bill by condition, laid out like the Analysis ToolPak output](images/tests_anova.png)

<details>
<summary><b>Insights sheet</b></summary>

![Insights sheet: findings, recommendations and limits of the data](images/insights.png)

</details>

## How to open and use it

1. Download or clone this repository, keeping `Healthcare_Analysis.xlsx` and the `data` folder side by side.
2. Open the workbook in Excel 2016 or later on Windows, or Microsoft 365. If Excel shows a security bar, choose **Enable Content** so the queries can run.
3. Choose **Data > Refresh All**. Power Query reloads the CSV, and the Clean table, pivots, tests, dashboard and insights all update.
4. On the **Dashboard**, click the slicer buttons for Year, Condition, Insurer, Gender or Admission type. Hold **Ctrl** to pick more than one, and use the clear-filter icon at the top right of a slicer to reset it.
5. To use other admissions data with the same columns, replace the CSV (or type another folder in the Data folder cell on the Tests sheet) and refresh.

## Repository contents

| File | What it holds |
|---|---|
| [`Healthcare_Analysis.xlsx`](Healthcare_Analysis.xlsx) | The workbook: Raw → Clean → Pivots → Tests → Dashboard → Insights. |
| [`data/healthcare_dataset.csv`](data/healthcare_dataset.csv) | The source data, 55,500 rows × 15 columns. |
| [`SYNTHETIC_DATA_NOTE.md`](SYNTHETIC_DATA_NOTE.md) | What synthetic data can and cannot tell us. |
| [`DATA_PROFILE.md`](DATA_PROFILE.md) | A profile of every column. |
| [`images/`](images) | Screenshots of the workbook used in this README. |

---

# Project guide

> ⚠️ **This dataset is synthetic.** Values are randomly generated, so almost every group looks the same. That is itself the lesson: an analyst must say "no meaningful difference" when the data shows none, instead of inventing a story.

## 1. Project description

**Business context.** A US hospital network wants a single view of its admissions: who is admitted, for what, for how long, how much is billed, and to which insurers. Management wants to know where revenue comes from and whether any condition, insurer or admission type costs more.

**Objective.** Clean 55,500 admission records, build KPIs and an interactive Excel dashboard, and test whether the apparent differences between groups are real.

**Stakeholders.** Hospital operations, finance (billing), insurance-relations team.

**Key questions**
1. What are admission volume, total billing, average bill and average length of stay (LOS)?
2. How do bill and LOS vary by medical condition, admission type, insurer and age group?
3. Which insurers bring the most revenue?
4. Are test results related to condition or medication?
5. Are there trends or seasonality in admissions?

## 2. Dataset

`healthcare_dataset.csv`: 55,500 rows × 15 columns, 1 row = 1 admission, May 2019 – May 2024.

| Column | Notes |
|---|---|
| `Name` | Random casing (`DAvId muNoZ`) |
| `Age` | 13–89 |
| `Gender`, `Blood Type` | 2 and 8 categories |
| `Medical Condition` | Arthritis, Asthma, Cancer, Diabetes, Hypertension, Obesity |
| `Date of Admission`, `Discharge Date` | ISO text dates |
| `Doctor`, `Hospital` | ~40k unique values each, so useless for grouping |
| `Insurance Provider` | Aetna, Blue Cross, Cigna, Medicare, UnitedHealthcare |
| `Billing Amount` | −2,008 to 52,764 |
| `Room Number` | 101–500 |
| `Admission Type` | Elective / Urgent / Emergency |
| `Medication` | Aspirin, Ibuprofen, Lipitor, Paracetamol, Penicillin |
| `Test Results` | Normal / Abnormal / Inconclusive |

## 3. Data cleaning

| # | Step | How (Excel) | Result |
|---|---|---|---|
| 1 | Import | Power Query; set the two date columns to Date and `Billing Amount` to Decimal | |
| 2 | Fix name casing | Power Query → Transform → Format → **Capitalize Each Word** (or `=PROPER()`) | `David Munoz` |
| 3 | Remove exact duplicates | Home → Remove Rows → Remove Duplicates (all columns) | **534 removed → 54,966 rows** |
| 4 | Negative bills | Filter `Billing Amount < 0` → add a flag column `Is_Refund` | **108 rows** in the raw file (106 after removing duplicates). Exclude them from averages; keep them in a "Refunds" note |
| 5 | Round money | `=ROUND(Billing,2)` | |
| 6 | Length of stay | `LOS = Discharge Date − Date of Admission` | 1–30 days, mean 15.5 |
| 7 | Validate dates | Check that `Discharge ≥ Admission` | 0 violations |
| 8 | Age groups | `=IFS(Age<18,"<18",Age<=30,"18-30",Age<=45,"31-45",Age<=60,"46-60",Age<=75,"61-75",TRUE,"75+")` | |
| 9 | Date parts | `Year`, `Month`, `Quarter`, `YearMonth` | 2019 and 2024 are partial years |
| 10 | Bill band | <10k / 10–25k / 25–40k / 40k+ | |
| 11 | Drop analysis-useless columns from pivots | Doctor, Hospital, Room Number (keep them in the data) | |

## 4. Exploratory data analysis (EDA)

**Univariate**
- Histograms of Age, Billing Amount and LOS. All three are **flat (uniform)**, the fingerprint of synthetic data.
- Count of admissions by Condition, Admission Type, Insurer, Medication and Test Result. Each splits almost evenly.

**Bivariate**
- Average bill by Condition / Insurer / Admission Type / Medication (bar charts; zoom the axis to see how tiny the gaps are)
- Average LOS by Admission Type
- Test Results by Condition (100% stacked bar)
- Age vs Billing scatter (r ≈ 0)

**Time**
- Monthly admissions trend (line). Mark 2019 and 2024 as partial years.
- Revenue by Year × Insurer (clustered column)

**Multivariate**
- Condition × Age-group heat map of admission counts
- Condition × Insurer pivot of average bill

**Dashboard**
- Slicers: Year, Condition, Insurer, Gender, Admission Type
- KPI cards: Admissions, Revenue, Average bill, Average LOS, % Emergency, % Abnormal
- Charts: monthly trend, revenue by insurer, condition mix, test-result mix

## 5. Testing

**A. Data-validation tests**

| Test | Pass condition |
|---|---|
| Row count after dedup | 54,966 |
| `COUNTIFS` of duplicates on all columns | 0 |
| No Discharge before Admission | 0 rows |
| Pivot revenue = `SUMIFS` on the clean table | Equal |
| Every category value is valid (pivot of distinct values) | 6 conditions, 5 insurers, 3 admission types |

**B. Statistical tests** (ToolPak: ANOVA Single Factor, t-Test; Chi-square with `CHISQ.TEST`)

| Hypothesis | Test | Result |
|---|---|---|
| H₀: average bill is the same across the 6 conditions | One-way ANOVA | p ≈ 0.047, but the gap is only $25,206 (Cancer) to $25,859 (Obesity), about 2.5%. Statistically borderline, **practically irrelevant** |
| H₀: test result is independent of condition | Chi-square (`CHISQ.TEST`) | p = 0.21. **Fail to reject:** no relationship |
| H₀: LOS is the same for Emergency vs Elective | t-test | 15.58 vs 15.51 days. No difference |
| H₀: Age and bill are uncorrelated | `CORREL` | r = −0.003. No relationship |

**Teaching point:** with 55k rows even tiny gaps can become "significant". Always report the size of the difference, not only the p-value.

## 6. Observations (from this data)

1. **Volume and revenue:** 54,966 admissions after cleaning; **$1.40 billion billed**; average bill **$25,595**; average stay **15.5 days**.
2. **Every group is almost identical:** average bill by condition ranges only $25.2k–$25.9k; by insurer $25.5k–$25.7k; by admission type $25.6k–$25.7k.
3. **Balanced mix:** each condition is about 16.6% of admissions, each insurer about 20%, each admission type about 33%.
4. **Test results** are about one-third Normal / Abnormal / Inconclusive for every condition (chi-square p = 0.21).
5. **Volume trend:** about 11k admissions in each full year (2020–2023), with no growth and no seasonality.
6. **Data quality:** 534 duplicate rows (1%) and 108 negative bills. Name casing and hospital names ("LLC Smith") show the data is generated.
7. Average patient age is about 51.5 in every condition, which is medically unrealistic (asthma usually skews younger). This is more evidence that the data is synthetic.

## 7. Recommendations

1. **Fix data capture first:** dedupe at source, block negative bills unless they are coded as refunds, and standardise names.
2. **Don't make pricing or insurer decisions from this data.** No group differs by more than ~2.5%.
3. **Add the fields that would make the analysis actionable:** diagnosis codes (ICD), procedure codes, readmission flag, cost (not only billing), payer-paid amount and real hospital IDs.
4. **Monitor capacity:** about 11k admissions a year with a stable 15.5-day stay gives a predictable bed-day demand (~470 beds occupied on average) for planning. The workbook computes about 465.
5. **Reuse the dashboard** as a template. It will become insightful once it's connected to real data.

## License

[MIT](LICENSE)
