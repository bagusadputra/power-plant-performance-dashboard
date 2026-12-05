# Power Plant Performance Dashboard (Power BI)

A five-page Power BI report for a **fictional 2 × 100 MW mine-mouth coal-fired power plant**, built from messy raw Excel files. It covers generation efficiency, coal quality, water production, coal receiving and heavy equipment, emissions, and an executive summary.

> All data in this repository is **synthetic**. The plant, numbers and issues are made up so the full analyst workflow can be shown without using any real operating data.

Built by Bagus Adi Putra, an operations engineer with a power plant background, as a portfolio project for Power Generation / Energy Analyst roles.

![Executive Summary page](powerbi/screenshots/05_executive_summary.png)

## What this project shows

| Step | What was done |
|---|---|
| **Clean** | Raw Excel reports (merged headers, text numbers with comma decimals, swapped columns, placeholder dashes) cleaned in Power Query, step by step, and checked against answer-key totals |
| **Model** | Star schema: fact tables for generation, coal quality, water, coal receiving, heavy equipment, unburned carbon and emissions, with shared date and unit dimensions |
| **Measure** | DAX for efficiency, month-over-month comparison with good/bad colouring, exceedance and compliance, and CO₂ by carbon balance |
| **Design** | Consistent theme, card layout and navigation across five pages |

## Report pages

| # | Page | Questions it answers |
|---|---|---|
| 1 | **Efficiency & Coal Analysis** | How efficiently are the units running? How do heat rate, specific fuel consumption, auxiliary power and capacity factor move month to month, and how does coal quality (GCV, ash, sulfur, moisture) drive them? |
| 2 | **Water Production** | How much raw, clean and demineralized water is produced and reused? What does each product cost per m³ (USD) and what drives that cost? |
| 3 | **Coal Receiving & Heavy Equipment** | How much coal arrives by hauling, how much is consumed, and how much electricity does coal handling use per ton? How many hours do the five heavy equipment units run or break down, and how much fuel do they burn per ton of coal received? |
| 4 | **Emissions** | Are SO₂, NOx and particulate within limits? How many exceedances occurred, what is compliance for the selected month, and what is CO₂ by the carbon-balance method? |
| 5 | **Executive Summary** | One headline measure per area, each compared with the previous month, plus total water cost and a scorecard |

Every KPI card shows the change versus the previous month, coloured green when better, red when worse and grey when neither is clearly better (for example coal volume, which follows plant load).

## Data

Fictional plant: two 100 MW units, mine-mouth (coal arrives by hauling, no barges), calendar year 2025. Reference limits: SO₂ 550, NOx 550, particulate 100 mg/Nm³.

| Raw source (`raw/`) | Clean table (`clean/`) | Grain | Rows |
|---|---|---|---|
| `generation_log/` (12 monthly files) | `fact_generation.csv` | unit × day | 730 |
| `coal_lab/` | `fact_coal_quality.csv` | lab sample | 535 |
| `water/water_volume_2025.xlsx` | `fact_water_volume.csv` | day | 365 |
| `water/water_cost_2025.xlsx` | `fact_water_cost.csv`, `water_cost_per_m3.csv` | month × product × cost component | 168 |
| `coal_receiving/` | `fact_coal_receiving.csv` | day | 365 |
| `he_operation/` | `fact_he_operation.csv` | equipment × day | 1,825 |
| `unburned_carbon/` | `fact_unburned_carbon.csv` | sample | 314 |
| `emissions/` | `fact_emissions_cems.csv` | unit × day | 730 |

The files in `clean/` are the **answer keys**: the totals the cleaned Power BI tables must reproduce. They are not what the report loads. The report loads the raw Excel files and cleans them in Power Query.

### Data model

![Model view in Power BI Desktop](powerbi/screenshots/06_data_model.png)

- **Dimensions:** `Dim_Date` and `Dim_Unit`, shared by every page.
- **Facts:** `Fact_Generation`, `Fact_CoalQuality`, `Fact_WaterVolume`, `Fact_WaterCost`, `Fact_ExchangeRate`, `Fact_CoalReceiving`, `Fact_HE`, `UBC Analysis 2025` (unburned carbon) and `Fact_Emission`.
- **Helper tables:** `MonthAxis`, `Scorecard Items`, `Water Balance Items` and `Emission Parameters` are small disconnected tables. Each feeds a `SWITCH ( SELECTEDVALUE () )` measure, so one visual can show rows built from different measures.
- **Measure tables:** `_Measures`, `HE Measures` and `Water_Measure`.

## Data cleaning

Every raw file has deliberate, realistic problems. They are documented in `docs/` (an issue log and an issue register with cell locations for each file):

- Titles, metadata rows and two-level headers with merged `Unit 1` / `Unit 2` cells
- Total and average rows (with formulas) under the table, and signature blocks
- Numbers stored as text with comma decimals, for example `2145,6`
- Dates stored as text (`dd-mm-yyyy`)
- Placeholders in numeric columns: `-` on shutdown days and days without deliveries, `N/A` on CEMS calibration days
- Inconsistent labels: unit written as `U1`, `unit 1 ` or `Unit-2`, and several spellings of the coal sample type
- Exact duplicate rows in the coal lab file
- One month where two columns are swapped (coal and steam in July)

716 problem cells are logged across the seven datasets, each with its file, cell, issue and the clean value.

After cleaning, row counts and column totals are compared with the answer keys. For example, 730 generation rows, 1,530,806 MWh gross and 1,399,206 MWh net for 2025.

## Key measures

**Month-over-month comparison and polarity**

```DAX
Net Heat Rate vs Prev (%) =
VAR Cur  = [Net Heat Rate]
VAR Prev = CALCULATE ( [Net Heat Rate], DATEADD ( Dim_Date[Date], -1, MONTH ) )
RETURN DIVIDE ( Cur - Prev, Prev )
```

A colour measure returns a hex string and is bound to the label with conditional formatting. For heat rate, fuel use, cost and breakdowns, a rise is bad. For generation, a rise is good.

**Heat rate and fuel**

- Net heat rate in kcal/kWh
- Gross heat rate = net heat rate × net generation ÷ gross generation
- Specific fuel consumption (SFC) = coal consumption ÷ gross generation (t/MWh)

**Exceedance and compliance**

```DAX
SO2 Exceedance (unit-days) =
CALCULATE ( COUNTROWS ( Fact_Emission ), Fact_Emission[SO2] > 550 ) + 0

SO2 Compliance =
1 - DIVIDE ( [SO2 Exceedance (unit-days)], COUNT ( Fact_Emission[SO2] ) )
```

Shutdown and calibration days have no reading, so they do not count as valid readings.

**CO₂ by carbon balance (Method 3)**

Following the Indonesian Ministry of Energy's power plant GHG inventory guideline (ESDM, Method 3), using unburned carbon in fly ash:

```
CO₂ (t) = coal burned × ( carbon in as-fired coal − ash in as-fired coal × unburned carbon in fly ash ) × 44/12
```

**Total water cost** adds the three product costs and removes the clean water consumed by demin water, so the same cost is not counted twice.

## Repository structure

```
power-plant-portfolio/
├── raw/                 Messy Excel files (the report's source)
├── clean/               Answer-key CSVs to verify the cleaning
├── docs/                Data issue logs and registers per dataset
├── scripts/             Python generators (seed 2025) and verification scripts
└── powerbi/
    ├── power_plant_theme.json     Report theme
    ├── backgrounds/               Page backgrounds (16:9)
    └── screenshots/               Report screenshots used in this README
```

## Rebuild the data

```bash
python scripts/generate_generation_log.py     # one generator per dataset
python scripts/verify_generation_log.py       # checks the output against the issue register
```

The generators are seeded (2025), so the same files are produced every time.

## Tools

Power BI Desktop, Power Query, DAX, Excel, Python (pandas, numpy).

## Screenshots

The Executive Summary page is at the top. The other four pages:

| | |
|---|---|
| ![Efficiency & Coal](powerbi/screenshots/01_efficiency_coal.png) | ![Water Production](powerbi/screenshots/02_water_production.png) |
| ![Coal Receiving & HE](powerbi/screenshots/03_coal_receiving_he.png) | ![Emissions](powerbi/screenshots/04_emissions.png) |
