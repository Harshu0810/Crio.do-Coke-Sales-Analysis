# Coca-Cola U.S. Retail Sales & Profitability Analysis

## Project Overview
This project analyzes 2021 transactional and operational sales data for **Coca-Cola** across major U.S. retail partners using **Microsoft Excel**. The objective is to evaluate how revenue, unit volume, pricing, and operating margins vary across **retailers, geographic regions, beverage brands, and months**, translating those patterns into actionable commercial recommendations.

### Core Business Question
> **How can Coca-Cola optimize both sales volume and operating profitability across its key U.S. retail partners?**

---

## Executive KPI Summary (FY 2021)

| Metric | Value |
| :--- | :--- |
| **Total Sales Revenue** | **$8,684,027.50** |
| **Total Units Sold** | **17,148,250** |
| **Total Operating Profit** | **$3,173,631.88** |
| **Weighted Operating Margin** | **36.55%** *(Simple Avg: 36.31%)* |
| **Average Price per Unit** | **$0.49** *(Range: $0.10 – $1.10)* |
| **Dataset Scope** | **3,888 transactions** · 4 Retailers · 5 Regions · 50 States · 6 Brands |

---

## Workbook Structure

The Excel workbook (`Coke-sales-analysis-solution.xlsx`) is organized into four structured tabs:

1. **`Data`** — Cleaned and standardized master dataset (`3,888` invoice records across 2021) formatted as an Excel Table with dynamic formulas for revenue, operating profit, and month extraction.
2. **`Beginner`** — Single-dimension aggregations and charts covering **Monthly Sales**, **Sales by Region**, **Sales by Retailer**, **Sales by Brand**, and **Units Sold per Brand**.
3. **`Intermediate`** — Multi-dimensional cross-tabulations analyzing **Monthly Sales by Brand**, a color-scaled **Region × Beverage Brand Heatmap**, and **Monthly Unit Volume Trends by Brand**.
4. **`Advanced`** — Granular time-series and channel analysis comparing **Monthly Regional Unit Trends** and **Units Sold by Retailer and Beverage Brand**.

---

## Data Preparation & Excel Methodology

* **Data Standardization:** Verified consistent date formatting (`Invoice Date`), standardized categorical labels (`Retailer`, `Region`, `State`, `City`, `Beverage Brand`), and confirmed zero missing values across all core transactional fields.
* **Dynamic Calculated Columns:**
  * **Total Sales:** `=I6*J6` (`Price per Unit × Units Sold`)
  * **Operating Profit:** `=K6*M6` (`Total Sales × Operating Margin`)
  * **Month:** `=MONTH(D6)` (extracted from `Invoice Date` for seasonality tracking)
* **Visual & Analytical Techniques:** Multi-variable summary matrices, red-to-green conditional formatting heatmaps, bar/column comparisons, pie share breakdowns, and multi-series trend line charts.

---

## Key Analytical Findings

### 1. Regional Performance (Revenue vs. Margin Trade-Off)
* **Highest Revenue vs. Lowest Margin:** The **West** leads all regions with **$2.84M (32.6% of sales)** and commands the highest average unit price (**$0.60**), yet posts the **lowest operating margin at 32.56%**—weighed down by states such as Alaska (25.55%) and Washington (25.75%).
* **Highest Profitability:** The **South** carries the lowest average unit price (**$0.41**) but achieves the **highest operating margin at 41.97%**, led by Alabama (51.48%) and Tennessee (46.41%).

| Region | Total Sales | Sales Share | Units Sold | Operating Profit | Weighted Margin | Avg Price/Unit |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| **West** | $2,835,100.00 | 32.6% | 4,601,500 | $923,014.38 | 32.56% | $0.60 |
| **Northeast** | $1,788,347.50 | 20.6% | 3,394,550 | $629,546.00 | 35.20% | $0.51 |
| **Southeast** | $1,618,935.00 | 18.6% | 3,304,450 | $641,553.88 | 39.63% | $0.47 |
| **South** | $1,291,535.00 | 14.9% | 3,064,800 | $542,046.13 | 41.97% | $0.41 |
| **Midwest** | $1,150,110.00 | 13.2% | 2,782,950 | $437,471.50 | 38.04% | $0.41 |

---

### 2. Retailer Concentration & Channel Footprint
* **High Partner Concentration:** **Sodapop ($4.40M / 50.7%)** and **FizzySip ($2.58M / 29.8%)** together generate **80.5% of total revenue**.
* **Geographic Specialization:** Sodapop operates across the Northeast, Southeast, and Midwest (`9.15M` units), FizzySip operates exclusively in the West (`4.11M` units), and BevCo operates exclusively in the South (`3.06M` units) at a **41.97%** margin.

| Retailer | Total Sales | Sales Share | Units Sold | Operating Profit | Weighted Margin |
| :--- | :---: | :---: | :---: | :---: | :---: |
| **Sodapop** | $4,403,630.00 | 50.7% | 9,153,950 | $1,647,936.38 | 37.42% |
| **FizzySip** | $2,584,450.00 | 29.8% | 4,109,000 | $835,759.38 | 32.34% |
| **BevCo** | $1,291,535.00 | 14.9% | 3,064,800 | $542,046.13 | 41.97% |
| **DreamCo** | $404,412.50 | 4.7% | 820,500 | $147,890.00 | 36.57% |

---

### 3. Brand Performance & Pricing Dynamics
* **Flagship Leader:** **Coca-Cola** leads in both total revenue (**$2.02M / 23.2%**) and unit volume (**4.13M units**), while maintaining the highest operating margin (**39.35%**).
* **Price-Driven Revenue Lift:** **Dasani Water** ranks #2 in revenue (**$1.73M**) despite selling virtually the same unit volume as **Diet Coke** (`3.00M` units each), driven by Dasani's higher average price (**$0.56** vs. **$0.47**). Similarly, **Powerade** (`$0.54`/unit) generates higher revenue than **Fanta** (`$0.44`/unit) on lower unit volume.
* **Regional Hydration Nuance:** The **South** is the only region where **Dasani Water ($267.8K)** outsells classic **Coca-Cola ($248.0K)**.

| Beverage Brand | Total Sales | Sales Share | Units Sold | Operating Profit | Weighted Margin | Avg Price/Unit |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| **Coca-Cola** | $2,015,890.00 | 23.2% | 4,133,250 | $793,197.25 | 39.35% | $0.48 |
| **Dasani Water** | $1,725,837.50 | 19.9% | 3,000,250 | $655,700.00 | 37.99% | $0.56 |
| **Diet Coke** | $1,481,425.00 | 17.1% | 3,001,500 | $494,317.50 | 33.37% | $0.47 |
| **Sprite** | $1,235,587.50 | 14.2% | 2,701,250 | $430,519.63 | 34.84% | $0.43 |
| **Powerade** | $1,193,637.50 | 13.7% | 2,120,750 | $427,071.88 | 35.78% | $0.54 |
| **Fanta** | $1,031,650.00 | 11.9% | 2,191,250 | $372,825.63 | 36.14% | $0.44 |

---

### 4. Seasonality & Monthly Trends
* **Dual-Peak Demand Curve:** Sales start slow in Q1—hitting an annual low in **March ($483,530)**—before surging into a **Summer Peak in July ($1,041,438)** and a **Holiday Peak in December ($1,045,775)** (+116.3% above March).
* **Summer Concentration:** **June through August** accounts for **33.3%** of total annual revenue, with **Dasani Water** briefly surpassing Coca-Cola in monthly sales during **June ($213.4K vs. $193.8K)** and **November ($181.9K vs. $150.8K)**.

---

## Actionable Business Recommendations

1. **Optimize West & FizzySip Cost Structure:** Because FizzySip already commands the highest retail price ($0.61/unit), margin expansion in the West should focus on auditing logistics costs, distribution allowances, and trade discounts in low-margin states (such as Alaska and Washington) rather than raising prices.
2. **Scale High-Margin Volume in the South & Southeast:** Leverage BevCo's **41.97%** operating margin by expanding promotional displays and multi-pack offers for **Coca-Cola** and **Dasani Water** across southern markets.
3. **Align Inventory & Promotions to Seasonal Waves:** Front-load inventory ahead of the **June–August** summer surge (prioritizing Dasani and Coca-Cola in the West) and lock in **November–December** holiday shelf space, while running targeted Q1 promotions to lift the **February–April trough**.
4. **Diversify Retail Partner Concentration:** With Sodapop and FizzySip representing **80.5%** of sales, selectively expanding SKU distribution with **DreamCo** and **BevCo** will reduce channel dependency risk.

---

## Repository Files
* `Coke-sales-analysis-solution.xlsx` — Complete Excel workbook containing the cleaned dataset, formulas, regional heatmap, and visualizations.
* `README.md` — Project overview, analytical methodology, key findings, and business recommendations.
