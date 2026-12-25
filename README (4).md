<div align="center">

# -- ! Retail Sales Analytics — Final Project ! --
### *Data Model, Pivot Dashboard, Customer Analysis, Regression & Scenario Analysis in Microsoft Excel*

<br/>

> *"Good analysis doesn't just report what sold — it shows where to act next."*

</div>

---

## 📋 Table of Contents

- [📌 Overview](#-overview)
- [🎯 Problem Statement](#-problem-statement)
- [✨ Key Features](#-key-features)
- [🏗️ Project Structure](#️-project-structure)
- [🔄 Project Workflow](#-project-workflow)
- [📥 Part A — Dataset (Sales Data)](#-part-a--dataset-sales-data)
- [📊 Part B — Analysis Sheets](#-part-b--analysis-sheets)
- [🛠️ Tech Stack](#️-tech-stack)
- [📈 Results & Insights](#-results--insights)
- [⚠️ Notes & Possible Improvements](#️-notes--possible-improvements)
- [🏆 Advantages](#-advantages)
- [🚀 How to Use](#-how-to-use)
- [📄 License](#-license)
- [👤 Author](#-author)
- [🙏 Acknowledgements](#-acknowledgements)

---

## 📌 Overview

**Retail Sales Analytics — Final Project** is a five-sheet Microsoft Excel workbook that analyses **250 retail transactions** from April 2024 to April 2025. It brings together an interactive **dashboard** (five pivot charts, three slicers and a timeline) built on the Excel **Data Model**, a **customer analysis** built with dynamic-array functions, a **regression** of sales amount on unit price, and **scenario** and **goal-seek** analysis.

This project is designed to:
- Practise the full Excel analytics workflow, from raw data to dashboard and recommendations
- Build pivot tables, pivot charts, slicers and a timeline on the Excel Data Model
- Use modern functions such as `FILTER`, `UNIQUE` and `XLOOKUP`
- Apply Scenario Manager, Goal Seek and the Data Analysis ToolPak (regression)
- Turn numbers into written business insights (data storytelling)

---

## 🎯 Problem Statement

> **Objective:** Analyse retail transaction data to find *which products, regions, payment methods and customer segments drive revenue, who the high-value customers are, how unit price relates to sales, and what pricing changes would do to revenue.*

| 📂 Sheet | 📄 Purpose | 🔍 Main Tools |
|----------|-----------|---------------|
| **Dashboard** | Interactive sales dashboard | Pivot charts, slicers, timeline, insight box |
| **Sales Data** | Source dataset (Excel Table, 250 rows × 20 columns) | Calculated columns, `DATEDIF`, `EOMONTH`, `LEFT` |
| **Statistical Analysis** | Regression, scenario summary and goal seek | Data Analysis ToolPak, Scenario Manager, Goal Seek |
| **Customer Analysis** | Product filter, customer list, high-value customers, top region and top customer | `FILTER`, `UNIQUE`, `XLOOKUP`, `IF`, `INDEX`/`MODE`/`MATCH` |
| **Pivot Tables** | Seven pivot tables, five of which feed the dashboard charts | PivotTables on the Data Model |

---

## ✨ Key Features

| Feature | Description |
|--------|-------------|
| 🎛️ **Slicers & Timeline** | Filter by **Region**, **Payment Method**, **Category** and a **Customer Since** timeline |
| 📊 **Five Pivot Charts** | Column, pie, doughnut, column and bar charts on one dashboard |
| 🗃️ **Data Model** | Pivot tables are built on the Excel Data Model (Power Pivot), with a table sized exactly to the 250 data rows |
| 🔍 **Dynamic Arrays** | `FILTER` and `UNIQUE` return multiple values that spill automatically |
| 🏅 **Customer Segmentation** | Customers flagged *High-Value* or *Standard* with a threshold rule, plus *Top Region* and *Top Customer* callouts |
| 📐 **Regression** | Linear regression: Total Amount vs Unit Price (250 observations) |
| 🔁 **Scenario Analysis** | Worst, Base and Best case revenue using Scenario Manager |
| 🎯 **Goal Seek** | Finds the price needed to reach a target revenue |
| 📝 **Data Storytelling** | Written insights and a recommended action on the dashboard |

---

## 🏗️ Project Structure

```
📦 retail-sales-analytics/
│
├── 📄 Final_Project_1.xlsx    ← Workbook (5 sheets)
│
└── 📄 README.md               ← Project documentation
```

**Workbook sheets:**

```
Final_Project_1.xlsx
 ├── Dashboard               ← 5 pivot charts, 3 slicers, 1 timeline, insights
 ├── Sales Data              ← 250 transactions × 20 columns (Table1)
 ├── Statistical Analysis    ← Regression, scenarios, goal seek
 ├── Customer Analysis       ← FILTER, UNIQUE, XLOOKUP, high-value customers
 └── Pivot Tables            ← 7 pivot tables (5 feed the dashboard charts)
```

---

## 🔄 Project Workflow

```
Raw Sales Data (250 transactions)
            │
            ▼
┌──────────────────────────────────┐
│  Prepare Excel Table             │  ← Calculated columns (days, month end, initials)
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Load to Data Model              │  ← Power Pivot connection
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Build Pivot Tables & Charts     │  ← Product, Category, Region, Payment, Segment
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Assemble Dashboard              │  ← Slicers + timeline + insights
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Customer Analysis               │  ← FILTER, UNIQUE, XLOOKUP, IF
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Statistical & Scenario Analysis │  ← Regression, Scenario Manager, Goal Seek
└──────────────────────────────────┘
```

---

## 📥 Part A — Dataset (Sales Data)

### 📝 1. About the Data

| Property | Value |
|----------|-------|
| 🧾 **Transactions** | 250 (TRX0001 onwards) |
| 📅 **Date Range** | 11 Apr 2024 – 11 Apr 2025 |
| 👥 **Customers** | 50 |
| 📦 **Products** | 10 (Laptop, Smartphone, Monitor, Keyboard, Headphones, Desk, Office Chair, Bookshelf, Blender, Coffee Maker) |
| 🗂️ **Categories** | Appliances, Electronics, Furniture |
| 🌍 **Regions** | Central, East, North, South, West |
| 💳 **Payment Methods** | Cash, Credit Card, Debit Card, PayPal |
| 🏷️ **Customer Segments** | Basic, Standard, Premium |
| ✅ **Missing Values** | None |

### 🗂️ 2. Column Reference

| Column | Type | Description |
|--------|------|-------------|
| `Transaction ID` | Text | Unique transaction number (TRXxxxx) |
| `Date` | Date | Date of the sale |
| `Customer ID` / `Customer Name` | Text | Customer code and name |
| `Product ID` / `Product Name` | Text | Product code and name |
| `Category` | Text | Appliances, Electronics or Furniture |
| `Quantity` | Number | Units sold |
| `Unit Price` | Number | Price per unit |
| `Payment Method` | Text | Cash, Credit Card, Debit Card, PayPal |
| `Region` | Text | Sales region |
| `Customer Segment` | Text | Basic, Standard or Premium |
| `Customer Since` | Date | Date the customer joined |
| `Total Amount` | Number | Transaction value (Quantity × Unit Price) |
| `Total Days` | Formula | `=DATEDIF('Sales Data'!$M2, TODAY(), "D")` — days since the customer joined |
| `Month End` | Formula | `=EOMONTH('Sales Data'!$B2, 0)` — last day of the sale month |
| `Timestamp` | Formula | `=NOW()` — time of last recalculation |
| `First Name` / `Last Name` | Text | Name split into two columns |
| `Abbreviations` | Formula | `=LEFT([First Name],1) & LEFT([Last Name],1)` — customer initials |

### 📊 3. Summary by Product

| Product | Sales (₹) | Transactions |
|---------|-----------|--------------|
| Laptop | 67,499.25 | 24 |
| Smartphone | 67,199.04 | 31 |
| Desk | 23,399.22 | 26 |
| Monitor | 21,999.12 | 26 |
| Bookshelf | 15,298.98 | 35 |
| Office Chair | 10,399.48 | 15 |
| Keyboard | 8,009.11 | 34 |
| Headphones | 7,049.53 | 16 |
| Blender | 5,219.13 | 29 |
| Coffee Maker | 3,119.61 | 14 |
| **Total** | **2,29,192.47** | **250** |

---

## 📊 Part B — Analysis Sheets

### 📌 4. Dashboard

The dashboard combines **five pivot charts** (built from the first five pivot tables on the *Pivot Tables* sheet) with **three slicers** (Region, Payment Method, Category), a **Customer Since timeline** and a *Data Storytelling Insights* box.

| Chart | Type | Pivot Table Source | Shows |
|-------|------|--------------------|-------|
| Total Sales by Product | Column | Product Name → Total Sales | Laptop and Smartphone dominate |
| Total Quantities by Region | Pie | Region → Total Quantity | Unit share by region |
| Total Sales by Payment Method | Doughnut | Payment Method → Total Sales | Spread across four methods |
| Total Sales by Customer Segments | Column | Segment → Total Sales | Premium leads |
| Total Quantities by Category | Bar | Category → Total Quantity | Electronics sells the most units |

**Insights written on the dashboard:**
- **Top Products** — Laptop (≈ 67.5K) and Smartphone (≈ 67.2K) drive about 60% of sales; Coffee Maker (≈ 3.1K) is the lowest.
- **Category Leader** — Electronics (395 units) leads Furniture (232) and Appliances (126).
- **Regions & Payments** — Sales are well balanced across regions and payment methods (Credit Card 27%, PayPal and Cash 25%, Debit 23%).
- **Action** — Bundle Laptops and Smartphones in the South and West regions and discount slow-moving Appliances.

---

### 🗃️ 5. Pivot Tables

| Pivot Table | Rows | Value | Used for |
|-------------|------|-------|----------|
| 1 | Product Name | Total Sales | Dashboard chart |
| 2 | Category | Total Quantity | Dashboard chart |
| 3 | Region | Total Quantity | Dashboard chart |
| 4 | Payment Method | Total Sales | Dashboard chart |
| 5 | Customer Segment → Product Name | Total Sales | Dashboard chart |
| 6 | Region | Total Sales | *Top Region* callout on Customer Analysis |
| 7 | Customer Name | Total Sales (50 customers, sorted high to low) | *Top Customer* callout on Customer Analysis |

**Total Sales by Region and Payment Method:**

| Region | Sales (₹) | Units | | Payment Method | Sales (₹) |
|--------|-----------|-------|-|----------------|-----------|
| East | 59,288.39 | 161 | | Credit Card | 61,447.96 |
| North | 50,808.31 | 169 | | PayPal | 58,198.41 |
| West | 41,408.68 | 132 | | Cash | 57,427.79 |
| Central | 41,288.34 | 166 | | Debit Card | 52,118.31 |
| South | 36,398.75 | 125 | | **Total** | **2,29,192.47** |

**By category and segment:**

| Category | Sales (₹) | Units | | Segment | Sales (₹) |
|----------|-----------|-------|-|---------|-----------|
| Electronics | 1,71,756.05 | 395 | | Premium | 84,657.12 |
| Furniture | 49,097.68 | 232 | | Standard | 82,357.54 |
| Appliances | 8,338.74 | 126 | | Basic | 62,177.81 |

---

### 🏅 6. Customer Analysis

| Task | Formula | Result |
|------|---------|--------|
| **Multi-criteria filter** | `=FILTER('Sales Data'!A2:N251, ('Sales Data'!F2:F251="Blender") * ('Sales Data'!K2:K251="North"), "Not Found")` | 3 Blender sales in the North region (TRX0043, TRX0067, TRX0006) |
| **Unique customers** | `=UNIQUE('Sales Data'!C2:C251)` | List of customer IDs |
| **Customer name** | `=XLOOKUP(B35, 'Sales Data'!C2:C251, 'Sales Data'!D2:D251, "-", 0)` | Name for each customer ID |
| **Customer amount** | `=XLOOKUP(C35, 'Sales Data'!D2:D251, 'Sales Data'!N2:N251, "_", 0)` | Total Amount looked up by name |
| **Status** | `=IF(D35>=2000, "High-Value", "Standard")` | High-Value when the amount is ₹2,000 or more |
| **High-value list** | `=FILTER(B35:E84, E35:E84="High-Value", "-")` | Customers flagged High-Value |
| **Most purchased product** | `=INDEX('Sales Data'!F2:F251, MODE(MATCH('Sales Data'!F2:F251, 'Sales Data'!F2:F251, 0)))` | **Bookshelf** |
| **Total revenue** | `=SUM('Sales Data'!N2:N251)` | **₹2,29,192.47** |

**Callouts added on the sheet:**

| Callout | Value | Source |
|---------|-------|--------|
| 🌍 **Top regional Sales** | **East** — ₹59,288.39 | Region pivot table |
| 🏆 **Top Customer** | **Mark Carter** — ₹15,659.65 | Customer Name pivot table |

**High-Value Customers shown in the workbook:**

| Customer ID | Name | Amount (₹) | Status |
|-------------|------|-----------|--------|
| CUST009 | Robert Thomas | 2,699.97 | High-Value |
| CUST038 | Michelle Rogers | 2,099.97 | High-Value |
| CUST018 | Barbara Young | 3,499.95 | High-Value |
| CUST012 | Patricia Moore | 2,799.96 | High-Value |
| CUST008 | Jennifer Taylor | 3,499.95 | High-Value |

---

### 📐 7. Statistical Analysis — Regression (Data Analysis ToolPak)

> **Model:** Total Amount (Y) regressed on Unit Price (X) using 250 transactions.

| Metric | Value |
|--------|-------|
| Multiple R | 0.8354 |
| R Square | 0.6980 |
| Adjusted R Square | 0.6968 |
| Standard Error | 568.55 |
| Observations | 250 |
| F statistic | 573.12 |
| Significance F | 2.03 × 10⁻⁶⁶ |
| Intercept | -14.34 (p = 0.787, not significant) |
| Unit Price coefficient | **3.1385** (p < 0.001; 95% CI 2.88 – 3.40) |

**Fitted equation:**
```
Total Amount ≈ -14.34 + 3.1385 × Unit Price
```

**Interpretation:** unit price explains about **70%** of the variation in transaction value, and the relationship is statistically significant. Higher-priced products such as laptops and smartphones produce much larger transactions.

---

### 🔁 8. Scenario Summary (Scenario Manager)

> Compares total revenue under three assumptions by changing one input cell.

| Scenario | Multiplier | Total Revenue (₹) |
|----------|-----------|-------------------|
| 🔴 Worst Case | 0.90 | 2,06,273.22 |
| ⚪ Base Case | 1.00 | 2,29,192.47 |
| 🟢 Best Case | 1.15 | 2,63,571.34 |

---

### 🎯 9. Goal Seek

> **Question:** What price is needed to reach a target revenue of ₹12,000 at a fixed quantity?

| Item | Starting Point | After Goal Seek |
|------|----------------|-----------------|
| Price | 150 | **266.67** |
| Quantity | 45 | 45 |
| Total Revenue (`=Price × Quantity`) | 6,750 | **12,000** |

**Insight in the workbook:** to reach the ₹12,000 target through price alone, the price must rise from 150 to about **266.67**.

---

## 🛠️ Tech Stack

| Tool | Purpose |
|------|---------|
| 📗 **Microsoft Excel 2021 / 365 (desktop)** | Workbook, formulas, dashboard |
| 🗃️ **Excel Data Model (Power Pivot)** | Data source for the pivot tables |
| 📊 **PivotTables & PivotCharts** | Aggregations and charts |
| 🎛️ **Slicers & Timeline** | Interactive filtering |
| 🔍 **`FILTER`, `UNIQUE`, `XLOOKUP`, `INDEX`, `MATCH`, `MODE`, `IF`** | Customer analysis formulas |
| 📅 **`DATEDIF`, `EOMONTH`, `TODAY`, `NOW`** | Date calculations |
| 🔤 **`LEFT`** | Customer initials |
| 📐 **Data Analysis ToolPak** | Regression |
| 🔁 **Scenario Manager & Goal Seek** | What-if analysis |

> ⚠️ Dynamic arrays (`FILTER`, `UNIQUE`, `XLOOKUP`), the Data Model and the timeline need **Excel 2021 or Microsoft 365 for desktop**.

---

## 📈 Results & Insights

- 💵 **Overall** — 250 transactions generated **₹2,29,192.47** in revenue (753 units, average ₹916.77 per transaction) from 50 customers.
- 💻 **Two products lead** — Laptop (₹67,499) and Smartphone (₹67,199) together bring in about 59% of revenue, while Coffee Maker (₹3,120) is the weakest.
- 🗂️ **Electronics dominate** — Electronics earns about 75% of revenue (₹1,71,756) and sells the most units (395), while Appliances contribute under 4%.
- 🌍 **Regions** — **East** has the highest sales (₹59,288) and **South** the lowest (₹36,399), which is also the region with the fewest units (125).
- 💳 **Payment methods** — Revenue is evenly split: Credit Card (27%), PayPal (25%), Cash (25%), Debit Card (23%).
- 👥 **Segments** — Premium customers lead with ₹84,657 (about 37% of revenue), narrowly ahead of Standard (₹82,358).
- 📅 **Trend** — Monthly sales peak in **January 2025 (₹25,799)** and **December 2024 (₹23,039)**, and dip in September and November 2024.
- 📐 **Price drives value** — Regression gives R² = 0.70, with each ₹1 of unit price linked to about ₹3.14 of transaction value.
- 🔁 **Scenarios** — A 15% improvement lifts revenue to ₹2,63,571, while a 10% decline cuts it to ₹2,06,273.

---

## ⚠️ Notes & Possible Improvements

These are observations from reading the workbook, offered as ideas for a future version:

| Area | Observation | Suggestion |
|------|-------------|------------|
| 👥 **High-Value Customers** | `XLOOKUP` returns the **first** matching transaction, so the amount is one order value, not a customer's total spend. The new *Customer Name* pivot table shows true totals, and **36 of 50** customers reach ₹2,000 or more (top: Mark Carter, ₹15,659.65), not 5. | Base the High-Value flag on the customer totals (a `SUMIFS` or the pivot table) instead of `XLOOKUP`. |
| 🔗 **Formula ranges** | The customer lookup ranges are relative (`C2:C251`, `C3:C251`, ... `C51:C293`) and shift down each row. | Lock them, e.g. `$C$2:$C$251`. |
| 📝 **Dashboard text** | The insight says regional shares of "sales" (North and Central 22%, South 17%), but those percentages match **units** by region; by sales, East leads. The text also uses `$` while the rest of the workbook uses ₹. | Reword the text and use one currency symbol. |
| 📐 **Regression** | Total Amount is Quantity × Unit Price, so part of the relationship with Unit Price is built in. | Add Quantity as a second variable or use a different outcome. |
| 📌 **Static callouts** | *Top regional Sales* and *Top Customer* are typed values, not formulas, so they will not update when the data changes. | Link them to the pivot tables with `GETPIVOTDATA` or `INDEX`. |
| ⏱️ **Volatile formulas** | `TODAY()` in *Total Days* and `NOW()` in *Timestamp* change every time the workbook recalculates. | Use fixed dates if you need stable values. |

---

## 🏆 Advantages

| Advantage | Detail |
|-----------|--------|
| 🎓 **Beginner to Intermediate Friendly** | Covers pivot tables, the Data Model, dynamic arrays, regression and what-if in one file |
| 🎛️ **Interactive** | Slicers and a timeline update every chart together |
| 📚 **Educational** | Each sheet teaches a distinct Excel analysis technique |
| 🔄 **Reusable Structure** | Source data lives in an Excel Table, so new rows are easy to add |
| 🧪 **Extensible** | Easy to add forecasting, Power Query steps or more measures |

---

## 🚀 How to Use

1. **Open** `Final_Project_1.xlsx` in Microsoft Excel 2021 or 365 (desktop).
2. **Explore the Dashboard** — click the Region, Payment Method and Category slicers, or drag the Customer Since timeline.
3. **Review Pivot Tables** to see the seven summaries (five behind the dashboard charts, two for the Customer Analysis callouts).
4. **Check Customer Analysis** — change the product and region in the `FILTER` formula to see other results.
5. **Open Statistical Analysis** for the regression, scenario summary and goal-seek example.
6. **Add new data** to the `Sales Data` table, then use **Data → Refresh All** to update the pivot tables.

---

## 📄 License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for full details.

```
MIT License — Free to use, modify, and distribute with attribution.
```

---

## 👤 Author

<div align="center">

### Dhaval Kachiya

[![GitHub](https://img.shields.io/badge/GitHub-yourhandle-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-Connect-0077B5?style=for-the-badge&logo=linkedin&logoColor=white)](https://www.linkedin.com/in/)

> *"Every dataset has a story — build the workbook that tells it."*

**📍 Location:** India \
**🛠️ Skills:** Microsoft Excel · Pivot Tables · Data Model · Dashboards · Regression · What-If Analysis

</div>

---

## 🙏 Acknowledgements

- 📗 [Microsoft Excel Support](https://support.microsoft.com/excel) — Official function and feature reference
- 📖 [Exceljet](https://exceljet.net/) — Clear formula examples
- 🎓 [Kaggle Learn](https://www.kaggle.com/learn) — Data analysis courses
- 💬 [Stack Overflow Community](https://stackoverflow.com/) — Problem-solving support

---

<div align="center">

---

*Made with ❤️ and ☕ — Last updated: 24 December, 2026*

</div>
