# Sales Performance Dashboard — Excel & VBA

An interactive business intelligence dashboard built entirely in Microsoft Excel with advanced VBA automation, designed to track and visualize sales performance across regions, categories, and time periods using the Sample Superstore dataset.

---

## Overview

This project addresses a common business problem: sales teams and managers need a fast, reliable way to monitor key performance indicators without depending on dedicated BI tools. The solution is a fully self-contained Excel workbook that combines clean data modeling, dynamic formulas, interactive pivot analysis, and a custom VBA automation layer.

The dataset contains 9,994 order records spanning four years (2014–2017) across the United States, covering three product categories and four sales regions.

---

## Project Structure

```
dashboard_ventes_final.xlsm
│
├── Dashboard                  # Main KPI overview with charts
├── Synthese_KPI               # Dynamic KPI summary table (formula-driven)
├── Performance by Region      # Regional breakdown with SUMIF formulas
├── Performance by Category    # Category-level P&L analysis
├── Performance by Subcategory # 17 sub-categories with margin flags
├── Monthly sales trends       # Year-over-year growth analysis
├── Top10_Produits             # Top 10 products by Sales and by Profit
├── Waterfall_Profit           # Profit decomposition by category/sub-category
├── Sample_Superstore          # Raw data source (9,994 rows, 28 columns)
├── KPI_Data                   # Hidden sheet feeding dashboard charts
└── Guide_VBA                  # Step-by-step VBA installation instructions
```

---

## Key Features

### Data Modeling
- Structured as an Excel Table (`Sample_Superstore`) enabling dynamic range references across all formulas
- Four calculated columns added to the raw data: `Margin`, `Net Sales After Discount`, `Average Profit per Product`, `Year`
- All analysis sheets reference the source table directly — updating the data automatically refreshes every metric

### Formula Layer
Every KPI is formula-driven, not hardcoded:

| Formula | Used for |
|---|---|
| `SUMIF` | Sales and Profit aggregation by Region, Category, Year |
| `COUNTIF` | Order count by dimension |
| `AVERAGEIF` | Average margin rate by segment |
| `IFERROR` | Division-by-zero protection on all ratio calculations |
| `RANK` | Category ranking by revenue |
| `INDEX / MATCH` | Best-performing region and category lookup |

### Conditional Formatting
Applied across all analysis sheets:
- DataBars on Sales columns for instant visual comparison
- Color scales (red to green) on Margin % — red below 10%, amber 10-15%, green above 15%
- Profit highlighting: green background for positive values, red for losses
- Top 3 products highlighted with gold, silver, bronze fills

### Dashboard
- Header KPI cards: Total Revenue, Total Profit, Units Sold, Average Margin
- Bar chart: Sales by Region
- Pie chart: Sales distribution by Category
- Line chart: Revenue and Profit trend 2014-2017
- All charts feed from a hidden `KPI_Data` sheet for clean separation between data and presentation

### Top 10 Analysis
- Top 10 products ranked by total revenue
- Top 10 products ranked by net profit
- Each table includes: product name, category, sales, profit, margin rate, quantity sold
- Medal icons for top 3 (gold, silver, bronze)

### Waterfall Profit Decomposition
- Total profit broken down by category, then sub-category
- Each sub-category labeled as Gain or Loss with color coding
- Bar chart with individual bar colors per sub-category (green = profitable, red = loss-making)
- Highlights the Tables sub-category as the main profit drag (-$17,725)

---

## VBA Automation Module

The workbook includes a professional VBA module (`Module_Form_Pro`) providing:

### Core Functions

**`OuvrirPanneauControle`** — Launches the control panel UserForm. The form provides:
- Dynamic dropdowns populated from live data (Region, Category, Year)
- Real-time KPI recalculation on filter change — reads the full dataset in a single array pass for performance
- Multi-criteria filtering applied to the source data sheet
- Navigation buttons to each analysis sheet

**`MettreAJourKPI`** — Recalculates all KPIs by loading the entire dataset into a Variant array and iterating once. This approach is significantly faster than cell-by-cell reading on a 10,000-row dataset.

**`AppliquerFiltreData`** — Applies AutoFilter on the source table based on selected Region, Category, and Year. Triggers `Application.Calculate` to refresh all dependent formulas.

**`AnalyseParSegment`** — Generates a new formatted sheet breaking down Sales, Profit, order count, and margin by customer segment (Consumer, Corporate, Home Office). Uses a Scripting.Dictionary for aggregation.

**`GenererRapportSynthese`** — Produces a formatted text report with global KPIs, regional breakdown, and strategic recommendations. Includes color-coded priority flags.

**`ExporterPDF`** — Exports the Dashboard sheet as a timestamped PDF to the workbook directory.

### Performance Design
The VBA module deliberately avoids looping through individual cells. All data reads use a single `Variant` array load:
```vb
dataArr = ws.Range("A1").CurrentRegion.Value
For i = 2 To UBound(dataArr, 1)
    ' Process in memory — no worksheet reads in the loop
Next i
```
This pattern reduces execution time by roughly 100x compared to `ws.Cells(i, j).Value` inside a loop.

---

## Business Insights

| Finding | Detail |
|---|---|
| Best region | West: $725,458 revenue, 14.9% margin |
| Weakest region | Central: 7.9% margin — below breakeven threshold for some sub-categories |
| Best category | Technology: $836,154 revenue, 17.4% margin |
| Loss-making sub-category | Tables: -$17,725 net profit despite $206,965 revenue |
| Year-over-year growth | +20.3% from 2016 to 2017 |
| Discount impact | Heavy discounting in Furniture drives margin below 3% |

---

## Setup

1. Download `dashboard_ventes_final.xlsm` and open in Microsoft Excel (2016 or later recommended)
2. Enable macros when prompted
3. To use the VBA control panel: press `Alt + F8`, select `OuvrirPanneauControle`, click Run
4. To install the VBA module from source: press `Alt + F11`, then File > Import > `Module_Form_Pro_v2.bas`
5. Full installation instructions are available on the `Guide_VBA` sheet inside the workbook

---

## Dataset

**Source:** [Sample Superstore — Kaggle](https://www.kaggle.com/datasets/vivek468/superstore-dataset-final)

| Field | Description |
|---|---|
| Order Date | Transaction date (2014–2017) |
| Region | West, East, Central, South |
| Category | Furniture, Office Supplies, Technology |
| Sub-Category | 17 product sub-categories |
| Sales | Gross revenue per line item |
| Profit | Net profit per line item |
| Quantity | Units ordered |
| Discount | Discount rate applied (0–0.8) |

---

## Skills Demonstrated

- Data cleaning and table structuring in Excel
- Advanced formula design: SUMIF, COUNTIF, AVERAGEIF, RANK, INDEX/MATCH, IFERROR
- Pivot table design with calculated fields
- Conditional formatting: DataBars, Color Scales, Cell Value rules
- Chart design: Bar, Pie, Line, simulated Waterfall
- VBA: UserForm creation, array-based data processing, Scripting.Dictionary aggregation, PDF export, dynamic sheet generation
- Dashboard layout and corporate design principles

---

## File List

| File | Description |
|---|---|
| `Dashboard_Sales_Pro_Final.xlsm` | Main workbook — open this |
| `Module_Form_Pro_v2.bas` | VBA module source — import into VBE |
| `UserForm1_Code.bas` | UserForm event code — paste into UserForm1 |
| `ThisWorkbook_VBA.cls` | Workbook open/close events |

---

## Author
### Proposé par Saer Ndao data Analyste dans le cadre de mes projets de protfolio
### emai: saerndao469@gmail.com
### Linkedin: https://www.linkedin.com/in/saer-ndao/
Built as a data analytics portfolio project. Dataset credit: Vivek468 on Kaggle.
