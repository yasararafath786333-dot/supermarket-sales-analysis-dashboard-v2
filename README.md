# Supermarket Sales Analysis Dashboard (Version 2)

**Student:** R. Yasar Arafath | **Tool used:** Microsoft Excel

## 1. Project overview
This dashboard was prepared for Rick to present to the supermarket's management team. It turns 8,523 raw product-outlet records into an organized Excel dashboard covering headline sales metrics, category contributions, outlet format comparisons, Low Fat vs. Regular demand, the visibility-to-sales relationship, and a full statistical breakdown of sales variation and outliers.

## 2. Dataset
The original file (`Supermarket Sales Analysis Dashboard (V.2).xlsx`, sheet `BlinkIT Grocery Data`) contains **8,523 rows and 12 columns**, tracking **1,559 unique items** across **16 product categories** and **10 outlets** (4 outlet types, 3 city location tiers, establishment years 2011–2022). No currency symbol is specified in the raw Excel file (`General` format), so all sales figures are reported in source units.

## 3. Data preparation
- **Checks done:** Checked for duplicates, blank cells, and inconsistent text labels. Found **0 exact duplicate rows** and **0 duplicate `(Item Identifier, Outlet Identifier)` pairs**.
- **Issues cleaned (`data/cleaned_data.xlsx`):**
  - Standardized 545 inconsistent `Item Fat Content` labels (`LF`: 316, `low fat`: 112, `reg`: 117) into **`Low Fat` (5,517 rows)** and **`Regular` (3,006 rows)** while preserving the raw column for auditability.
  - Flagged **1,463 missing `Item Weight` values (17.2%)** — all 528 records in `OUT019` and all 935 records in `OUT027`. Added `Item_Weight_Imputed` using each item's cross-outlet median weight (leaving 4 unmatched rows blank).
  - Flagged **526 zero `Item Visibility` entries (6.2%)** as `Zero (Unrecorded)` instead of deleting them, and computed average visibility both with and without zeros.
- **Fields I created:** `Fat_Content_Clean`, `Visibility_Flag`, `Visibility_Band`, `Sales_Bin` (8 bins from `31–60` to `240–267`), `Z_Score`, and `Outlier_Flag` (`|Z| > 2`).
- **How I treated cancelled and returned orders:** There is no `Order Status`, cancellation, or return column in this dataset; every record shows positive sales (`31.29` to `266.89`), so all 8,523 rows are included in totals.

## 4. KPI definitions
- **Total Sales Revenue** = `SUM(Cleaned_Data!K2:K8524)` → **1,201,681.49 (1.20M)**
- **Total Records** = `COUNTA(Cleaned_Data!B2:B8524)` → **8,523**
- **Average Sales per Record** = `AVERAGE(Cleaned_Data!K2:K8524)` → **140.99**
- **Median Sales** = `MEDIAN(Cleaned_Data!K2:K8524)` → **143.01**
- **Average Visibility (all rows)** = `AVERAGE(Cleaned_Data!I2:I8524)` → **0.0661 (6.61%)**
- **Average Visibility (excl. 526 zeros)** = `AVERAGEIF(Cleaned_Data!I2:I8524, ">0")` → **0.0705 (7.05%)**
- **Average Customer Rating** = `AVERAGE(Cleaned_Data!L2:L8524)` → **3.97 / 5**
- **Visibility–Sales Correlation** = `CORREL(Cleaned_Data!I2:I8524, Cleaned_Data!K2:K8524)` → **-0.0013**
- **Sales Dispersion** = `STDEV.S` **62.28** | `VAR.S` **3,878.18** | `IQR (Q3 - Q1)` **91.82** | `CV` **44.2%**

## 5. Dashboard preview
![Dashboard](screenshots/dashboard.png)

## 6. Key findings
1. **Top 4 categories generate just over half of total revenue:** **Fruits and Vegetables (178,124.08 | 14.82%)**, **Snack Foods (175,433.92 | 14.60%)**, **Household (135,976.53 | 11.32%)**, and **Frozen Foods (118,558.88 | 9.87%)** combine for **608,093.41 (50.60%)**, while the other 12 categories make up **593,588.08 (49.40%)**. **Seafood** is lowest at **9,077.87 (0.76%)** across 64 items.
2. **Outlet sales depend on format count and SKU depth:** **Supermarket Type1** produces **787,549.89 (65.5%)** across 6 outlets, followed by **Grocery Store (151,939.15 | 12.6% across 2 outlets)**, **Supermarket Type2 (131,477.78 | 10.9%)**, and **Supermarket Type3 (130,714.67 | 10.9%)**. Individual supermarkets each earn **129K–133K**, while the two Grocery Stores (`OUT010`: 78.1K, `OUT019`: 73.8K) stock fewer SKUs (~542 vs. ~930).
3. **Low Fat vs. Regular split is uniform, and visibility does not drive sales:** After label cleanup, **Low Fat** makes up **64.6% (776,319.69)** and **Regular** **35.4% (425,361.80)** — staying between **63% and 66% Low Fat** at every outlet (inflated partly because all 1,599 `NC*` non-consumable items carry a `Low Fat` label). Product visibility shows essentially zero linear correlation with sales (**`r = -0.0013`**, `p = 0.9034`; **`r = -0.0057`** excluding zeros). Grocery Stores display ~1.7× higher visibility per item (`0.1049` vs. `~0.060`) only because they carry fewer items.
4. **Wide, symmetric sales distribution with no extreme outliers:** Sales run from **31.29** (`DRK12` Soft Drinks) to **266.89** (`FDS13` & `FDR25` Canned), with a **235.60** range, **62.28** standard deviation (`CV = 44.2%`), **+0.13** skewness, and **-0.89** excess kurtosis. Neither the **IQR rule** (`[-43.90, 323.37]`) nor **`|Z| > 3`** flags any statistical outliers; **`|Z| > 2`** flags **14 high-end records** above `265.54` and **0** low-end records.
5. **Average item sales vary by category, not by outlet:** **Household (149.42)** earns the highest average sales per record and **Baking Goods (126.38)** the lowest, whereas average sales are nearly identical across outlet types (`139.80–141.68`), location tiers (`140.87–141.17`), and outlet sizes (`139.88–142.04`).

## 7. Recommendations
1. **Prioritize shelf availability for the core four categories:** Keep stock and replenishment tightest on **Fruits and Vegetables, Snack Foods, Household, and Frozen Foods** (50.6% of total revenue), and review whether low-volume lines like **Seafood (0.76%)** and **Breakfast (1.30%)** warrant broader SKU options or leaner shelf allocation.
2. **Stop relying on extra shelf visibility alone to lift item sales:** Because visibility and sales show no linear relationship (`r = -0.0013`), evaluate **pricing, bundle offers, and category assortment depth**—especially inside smaller **Grocery Stores (`OUT010`, `OUT019`)**, where expanding SKU variety matters more than giving existing items more shelf share.
3. **Fix upstream data capture in the POS/ERP system:** Standardize `Item Fat Content` dropdowns (and add a `"Non-Consumable"` category for `NC*` SKUs), capture missing `Item Weight` records for `OUT019` and `OUT027`, and replace `0.0000` visibility entries with true shelf measurements.

## 8. How to use the dashboard
- Open the **`Dashboard`** tab for the 6 headline KPI cards, 6 core charts, and bottom summary box. All cards and summary tables link dynamically to **`Cleaned_Data`** (`SupermarketSalesV2`).
- Use **`Objective_1`** through **`Objective_4`** for full breakdowns, including the Top 4 vs. Remaining 12 table, the `16 × 4` Item Type × Outlet Type matrix, the visibility correlation box, descriptive statistics (`AVERAGE` through `KURT`), the 8-bin histogram, and the high-end/bottom-5 watch list.
- Use filter dropdowns on **`Cleaned_Data`** (or insert linked PivotTable Slicers in Desktop Excel) to slice by Outlet Type, Location Tier, Category, or Fat Content.

## 9. Limitations
- **No currency, quantity, cost, or profit columns:** The source file contains no currency symbol, unit quantity sold, COGS, or profit margin data, so analysis is restricted to recorded `Sales` values in source units.
- **No transaction date or order status:** Individual order dates and cancellation/return flags are absent, so time-series trends can only be viewed by `Outlet Establishment Year` rather than monthly sales growth.
- **Source data anomalies:** `Item Weight` is blank across all of `OUT019` and `OUT027` (1,463 rows), 526 rows record `0` visibility, and 1,599 non-consumable items are labeled `Low Fat` in the raw file.
-
