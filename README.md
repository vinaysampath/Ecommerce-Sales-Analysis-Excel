# E-Commerce Sales Performance Dashboard & Data Analysis (Excel)

## Project Overview
This repository showcases an end-to-end data analysis and business intelligence solution engineered using Microsoft Excel. The project transforms over 3,500 rows of raw, unpolished transactional entries into a dynamic, executive-ready performance dashboard. 

The primary objective is to audit high-level corporate KPIs (Sales, Revenue, Profitability), analyze market distribution across regions, evaluate category-level margins, and decode multi-year temporal trends to provide stakeholders with data-driven strategic direction.

---

## Workbook Architecture & Data Engineering Flow
The project is built across five strategically separated worksheets, establishing a robust data lifecycle pipeline:

1. **`ecommerce_sales_data` (Data Ingestion)** Contains the raw, untouched transactional history consisting of 3,500 orders with attributes including `Order Date`, `Product Name`, `Category`, `Region`, `Quantity`, `Sales`, and `Profit`.
   
2. **`Vlookup Table` (System Configuration & Metadata)** Serves as a centralized reference table governing operational discount rates dynamically linked by product department:
   * **Accessories:** 10%
   * **Electronics:** 5%
   * **Office:** 2%

3. **`Working sheet` (Data Transformation & Feature Engineering)** The primary computing ledger where raw records are normalized and enriched using advanced Excel logical, text, and lookup formulas. Columns added include:
   * `OrderID`: Generated primary index keys mapping rows.
   * `Month`: Derived using text formatting to extract calendar months for seasonal trends.
   * `Discount`: Dynamically extracted from configuration tables using lookup arrays:
     ```excel
     =VLOOKUP(C2, 'Vlookup Table'!$A$2:$B$4, 2, FALSE)
     ```
   * `Profit Margin`: A calculated financial attribute deriving exact ratio yields per item:
     ```excel
     =[@Profit] / [@Sales]
     ```

4. **`Pivot Table` (Data Aggregation & Multi-Dimensional Analysis)** Houses multi-axis summary matrix frameworks that group data patterns out of running text rows. It isolates four core dimensions:
   * Regional distribution of Sales and Total Profits.
   * Total Top-Line Sales aggregated by Product Categories.
   * Profit generation performance by individual Product Names.
   * Multi-Year Macro Sales Trends (tracking annual shifts across 2022, 2023, and 2024).

5. **`Dashboard` (Executive Data Visualization)** The interactive front-end display layer. Combines aggregated pivot tables, dynamic conditional color scales, metric callout cards, and formatted native visualizations linked together using interactive **Timeline Slicers** for agile exploratory filtering.

---

## Executive Key Insights Discovered

### 📊 Financial Health Overview
* **Cumulative Top-Line Revenue:** \$10,667,881
* **Cumulative Bottom-Line Net Profit:** \$1,844,665.21
* **Global Corporate Profit Margin:** ~17.29%

### 🌐 Regional Footprint & Distribution
The dataset shows a balanced, highly stable revenue distribution across all active geographic market segments, indicating steady national product demand:
* **West Region:** Leading market segment with **\$2,844,450** in Sales and **\$495,358.73** in Net Profit.
* **East Region:** Secures the second rank generating **\$2,675,110** in Sales and **\$464,888.46** in Net Profit.
* **South Region:** Follows with **\$2,659,548** in Sales and **\$458,103.27** in Net Profit.
* **North Region:** Represents the lowest-velocity territory, yet contributes a healthy **\$2,488,773** in Sales and **\$426,314.75** in Net Profit.

### 📦 Product & Merchandising Velocity
* **Category Dominance:** The **Electronics** product catalog acts as the primary volume driver, generating **\$5,326,074** (nearly 50% of total revenue), followed by **Accessories** at **\$4,247,591**, and **Office Supplies** at **\$1,094,216**.
* **Top Individual Profit Drivers:** **Cameras** lead individual product profitability, returning **\$207,630.99** in cumulative net profit margins. Conversely, **Tablets** represent the lowest individual profit generator at **\$167,505.01**.

### 🗓️ Chronological Macro Trends
Looking at year-over-year (YoY) metrics shows steady operational scale with a major revenue surge in 2023:
* **2022 Sales Baseline:** \$3,255,970
* **2023 Sales Spike (Peak Year):** \$3,786,592 *(Representing a ~16.3% Year-over-Year volume expansion)*
* **2024 Sales Stabilization:** \$3,625,319

---

## Technical Skills & Excel Functions Demonstrated
* **Advanced Lookup & Reference:** `VLOOKUP`, Absolute Cell Referencing (`$A$2:$B$4`), multi-sheet matrix arrays.
* **Logical & Mathematical Modeling:** `SUM`, `AVERAGE`, financial ratio calculations, relational row division.
* **Data Transformation & Structuring:** Automated date parsing, text extraction, data range cleaning, primary key indexing.
* **Business Intelligence Data Aggregation:** Advanced Multi-Field Pivot Tables, Custom Calculated Fields, Value Field Settings optimization.
* **Front-End Dashboard UI/UX Design:** Interactive Slicer implementation, Conditional Formatting color hierarchies, multi-series chart design, and clean alignment practices for executive review.
