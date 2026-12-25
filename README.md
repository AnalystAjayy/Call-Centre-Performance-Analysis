# Call Centre Performance Analysis

An interactive **Microsoft Excel** dashboard and data analysis project examining **1,000 call records** across **5 representatives (R01–R05)** and **3 cities** (Cincinnati, Cleveland, and Columbus).

## Key Performance Indicators (KPIs)
| Metric | Value |
| :--- | :--- |
| **Total Call Count** | 1,000 |
| **Total Purchase Amount** | $96,623 |
| **Total Call Duration** | 89,850 min |
| **Average Satisfaction** | 3.96 / 5.0 |

## Repository Contents
- `Call Centre Project.xlsx` – Full Excel workbook containing raw data, merged/cleaned dataset, Pivot Tables, helper tables, and the interactive dashboard.
- `Call centre project.pdf` – Project report documenting the data model, Excel formulas, KPIs, and dashboard visuals.
- `Call-Centre-Performance-Analysis.pptx` – Slide deck summarizing key insights and findings.

## Workbook Architecture
- **`Data`** (`1,003 × 20`) – Raw call records (1,000 rows) and customer reference table (Customer ID, Gender, Age, City).
- **`Merged Table`** (`1,001 × 14`) – Consolidated dataset combining call records with customer attributes and calculated columns (Fiscal Year, Day of Week, Duration Bucket, Rounded Rating).
- **`rep pivot`** (`68 × 27`) – Pivot Tables, KPI summary blocks, ranking calculations, and dynamic helper tables driving the charts.
- **`Customer Report`** (`211 × 148`) – Final interactive dashboard featuring 6 embedded charts and 3 visual assets.
- **`Assets`** (`7 × 6`) – Image lookup table storing 7 embedded representative profile images for dynamic display.

## Excel Functions & Techniques Used
- **`YEAR`, `MONTH`, `IF`** – Assigns Fiscal Year (Jul–Jun cycle) from call dates and handles dynamic chart highlighting/image gating.
- **`TEXT`** – Extracts weekday names and formats percentage labels.
- **`ROUND`** – Rounds customer satisfaction ratings to whole numbers (0–5).
- **`XLOOKUP` & `COUNTA`** – Dynamically retrieves selected representative call counts, sales, and profile photos while preventing errors when multiple reps are selected.
- **`NA()`** – Isolates and highlights the selected representative in charts.
- **`RANK.AVG`** – Ranks representatives by call volume and purchase amount.

## Representative Performance (R01–R05)
| Representative | Call Count | % of Calls | Total Purchase Amount | Rank Notes |
| :--- | :---: | :---: | :---: | :--- |
| **R01** | 189 | 18.9% | $18,415 | #4 Calls & Amount |
| **R02** | 218 | 21.8% | $20,581 | #1 Call Volume |
| **R03** | 207 | 20.7% | $20,872 | #1 Purchase Amount / #2 Calls |
| **R04** | 186 | 18.6% | $16,651 | #5 Calls & Amount |
| **R05** | 200 | 20.0% | $20,104 | #3 Calls & Amount |
| **Grand Total** | **1,000** | **100.0%** | **$96,623** | — |

## Key Insights
- **Spotlight — Representative R03:** Generated the highest revenue ($20,872) across 207 calls (17,700 total minutes; 3.93 avg. satisfaction). Peak months were **October (30 calls)** and **March (28 calls)**; lowest was **December (9 calls)**. Busiest day was **Wednesday (38 calls)** and quietest was **Saturday (25 calls)**.
- **City & Gender Distribution:** **Cleveland** led in call volume (389 calls: 326 Female, 63 Male), followed by **Columbus** (335 calls: 129 Female, 206 Male) and **Cincinnati** (276 calls: 144 Female, 132 Male). Overall: **599 Female / 401 Male**.
- **Customer Satisfaction:** **73.5%** of all calls received a rating of **4 (428 calls, 42.8%)** or **5 (307 calls, 30.7%)**, while only 0.9% scored 0 or 1.

## Dashboard Preview
![Call Centre Dashboard](Call_Centre_Dashboard.png)

## Note on Viewing the Workbook
- Open `Call Centre Project.xlsx` in **Microsoft Excel (Microsoft 365)** for full interactive slicer and `XLOOKUP` image support.
- If cell `rep pivot!F21` displays `#VALUE!`, refresh the slicer selection to a single representative to restore the linked profile image.
