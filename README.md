# 🥤 Ghana Beverage Distribution Analysis

An end-to-end Excel analytics project that turns raw, messy sales data from a beverage distributor into a clean data model, verified DAX measures and an interactive dashboard, using **Power Query, Power Pivot, DAX and advanced Excel formulas**.

> ⚠️ **Note:** The data in this project is **synthetic**. All companies, customers, sales reps and figures were generated for a portfolio exercise. Data-quality problems were planted in the raw data on purpose, to practise real-world cleaning.

<p align="center">
  <img src="images./dashboard.png" alt="Ghana Beverage Distribution Dashboard" width="100%">
</p>

---

# 📖 Project Overview

A beverage distributor sells malt drinks, soft drinks, water, juice, energy drinks, tea and dairy drinks across **10 regions of Ghana**, through wholesalers, supermarkets, retail shops, hotels/restaurants and kiosks. It ships from three depots: **Tema, Kumasi and Tamale**.

The sales data arrived with errors: dates in mixed formats, inconsistent sales rep names, duplicate rows and missing quantities. This project cleans that data, models it in Power Pivot, and builds a dashboard that answers management's questions for **January 2025 – June 2026**.

The project covers the full analysis process, from data cleaning and modelling to DAX calculations, formula-based tools, dashboard design and business recommendations.

---

# 🎯 Project Objectives

- Clean and validate raw sales data in Power Query, and document every fix.
- Build a star-schema data model in Power Pivot.
- Write and verify DAX measures for revenue, margin, targets, growth and stock.
- Answer the key business questions:
  - How much did we sell, and are we on target by region and month?
  - Which regions, channels and products drive revenue and margin?
  - Which customers matter most, and which have gone quiet?
  - Where is stock building up or running low?
  - How much revenue is lost to returns and cancellations?
- Build an interactive dashboard and a formula-driven customer lookup tool.

---

# 🛠 Tools & Technologies

| Area | Tools & Techniques |
|---|---|
| **Data Cleaning** | Power Query: locale-aware type conversion, Trim / Clean / Capitalize, conditional columns, duplicate removal, null handling, column profiling |
| **Data Modelling** | Power Pivot: 7-table star schema, 8 relationships, marked Calendar date table |
| **DAX** | SUMX, FILTER, RELATED, CALCULATE, DIVIDE, DISTINCTCOUNT, SAMEPERIODLASTYEAR, TOTALYTD, LASTNONBLANK, EDATE, VAR / RETURN |
| **Advanced Excel** | XLOOKUP, INDEX/MATCH, SUMIFS, COUNTIFS, MAXIFS, FILTER, UNIQUE, SORTBY, SEQUENCE, LET, spill references, data validation |
| **Reporting** | PivotTables and PivotCharts from the Data Model, CUBEVALUE KPI cards, connected slicers |

---

# 📂 Dataset

| Table | Rows | Description |
|---|---|---|
| Sales | 9,547 raw → **9,471 clean** | One row per order line: date, customer, product, rep, cases, discount, status |
| Products | 18 | Category, unit price, unit cost (GH₵), units per case |
| Customers | 46 | Region, town, channel, customer since |
| Regions | 10 | Region and zone |
| Targets | 179 | Monthly sales target per region (GH₵) |
| Inventory | 972 | Month-end opening, received, shipped and closing stock per product per depot |

**Revenue** = Cases × Units per case × Unit price × (1 − Discount), counting **Delivered** orders only.

---

# 🧹 Data Cleaning (Power Query)

I profiled every column on the **entire dataset** before changing anything, and logged each fix:

| # | Issue Found | Fix | Rows |
|---|---|---|---|
| 1 | 30 order dates stored as text in `dd/mm/yyyy`. A default type change **errored on some and silently swapped day and month on others** (e.g. `03/10/2025` became 10 March instead of 3 October) | Change Type → *Using Locale* → English (UK) | 30 |
| 2 | **23 distinct sales rep names for 12 reps**: upper-case values with extra spaces, plus 2 rows of corrupted export text | Trim, Clean, Capitalize Each Word, and a conditional column for the corrupted rows | 41 |
| 3 | Fully duplicated order lines. Removed **after** standardising names, so formatting differences couldn't hide duplicates | Remove Duplicates on all columns | 61 removed |
| 4 | Blank quantities, **all on Delivered orders** | Removed (revenue can't be calculated without quantity). Revenue is slightly understated; in production these OrderIDs would go back to the sales team | 15 removed |
| 5 | Regions table loaded without headers (`Column1–3`) | Use First Row as Headers | — |

**Result:** 9,547 → **9,471** clean rows, 12 reps, 46 customers, 18 products, with every key matching its lookup table.

<p align="center">
  <img src="images./power-query-steps.png" alt="Power Query Applied Steps" width="100%">
</p>

---

# 🔗 Data Model (Power Pivot)

- **Fact tables:** Sales, Targets, Inventory
- **Dimension tables:** Products, Customers, Regions, Calendar
- **Relationships:** Sales → Products / Customers / Calendar · Customers → Regions · Targets → Regions / Calendar · Inventory → Products / Calendar

<p align="center">
  <img src="images./data-model.png" alt="Power Pivot Data Model" width="100%">
</p>

---

# 🧮 DAX Measures

```dax
Revenue := SUMX(
    FILTER(Sales, Sales[Status] = "Delivered"),
    Sales[QtyCases] * RELATED(Products[UnitsPerCase])
        * RELATED(Products[UnitPrice_GHS]) * (1 - Sales[DiscountPct])
)

Cost := SUMX(
    FILTER(Sales, Sales[Status] = "Delivered"),
    Sales[QtyCases] * RELATED(Products[UnitsPerCase]) * RELATED(Products[UnitCost_GHS])
)

Gross Margin    := [Revenue] - [Cost]
Margin %        := DIVIDE([Gross Margin], [Revenue])
Orders          := CALCULATE(DISTINCTCOUNT(Sales[OrderID]), Sales[Status] = "Delivered")
Avg Order Value := DIVIDE([Revenue], [Orders])
Cases Sold      := CALCULATE(SUM(Sales[QtyCases]), Sales[Status] = "Delivered")

Target               := SUM(Targets[SalesTarget_GHS])
Target Achievement % := DIVIDE([Revenue], [Target])

Revenue YTD  := TOTALYTD([Revenue], 'Calendar'[Date])
YoY Growth % := IF(ISBLANK([Revenue]), BLANK(),
                   DIVIDE([Revenue] - [Revenue LY], [Revenue LY]))

-- Returned Value and Cancelled Value use the Revenue formula with
-- Status = "Returned" and Status = "Cancelled"
Lost Sales := [Returned Value] + [Cancelled Value]
```

## 💡 Two Measures That Needed More Thought

**1. Like-for-like year-on-year comparison**

The data ends in June 2026, but the Calendar table covers the whole of 2026. The standard `SAMEPERIODLASTYEAR` formula therefore compared **6 months of 2026 with 12 months of 2025**, and reported a misleading **−52.7%** drop. I capped last year's revenue at the same point in the year:

```dax
Revenue LY :=
VAR CutOff = EDATE(CALCULATE(MAX(Sales[OrderDate]), ALL(Sales)), -12)
RETURN
    IF(ISBLANK([Revenue]), BLANK(),
       CALCULATE([Revenue],
                 SAMEPERIODLASTYEAR('Calendar'[Date]),
                 'Calendar'[Date] <= CutOff))
```

✅ The true like-for-like figure is **−1.5%**.

**2. Closing stock is a snapshot, not a total**

Adding month-end stock across 12 months gave about 119,000 cases per depot, a number that means nothing. Stock is semi-additive, so the measure returns the **last available month** in any period:

```dax
Closing Stock :=
CALCULATE(
    SUM(Inventory[ClosingStock_Cases]),
    LASTNONBLANK('Calendar'[Date], CALCULATE(SUM(Inventory[ClosingStock_Cases])))
)
```

---

# 🔍 Customer Lookup Tool (Advanced Excel)

Choose a customer from a drop-down list and the sheet returns their details, performance for a chosen date range, their days since last order with a **"Quiet 60+ days"** flag, and their **top 5 products**. It's all done with formulas, no PivotTables:

- **XLOOKUP** and **INDEX/MATCH** for customer details
- **SUMIFS / COUNTIFS / MAXIFS** for revenue, order lines and last order date
- **ROWS(UNIQUE(FILTER(...)))** for distinct order counts
- **LET + SORTBY + SEQUENCE + XLOOKUP** for a spilled top-5 list, with a **spill reference** (`E5#`) feeding the revenue column
- Dates entered with **DATE()** to avoid day/month mix-ups across regional settings

<p align="center">
  <img src="images./customer-lookup.png" alt="Customer Lookup Tool" width="100%">
</p>

---

# 📊 Dashboard Features

- **KPI cards** (CUBEVALUE, linked to the slicers): Revenue, Gross Margin %, % of Target (with the target value), Orders, Lost Sales
- **Charts:** Monthly Revenue vs Target, Revenue by Channel, Closing Stock by Depot, Revenue by Region, Top 10 Products
- **Slicers:** Year, Channel, Category, Region, connected to every chart and card
- **Key Insights** panel with recommendations

*The Region and Channel slicers don't filter the stock chart. Stock is held at depots, not by region or customer, so there's no relationship between them, and that's correct.*

---

# 📈 Key Metrics

| KPI | Value |
|---|---|
| Revenue (delivered) | **GH₵17.92M** |
| Gross Margin | **30.8%** |
| Target Achievement | **98.5%** (2025: 97.9% · H1 2026: 99.8%) |
| Orders | **3,770** (avg GH₵4,754) |
| Lost Sales (returns + cancellations) | **GH₵0.93M** (about 5% of revenue) |

---

# 📌 Key Insights & Recommendations

1. **Growth is slowing.** January and February 2026 grew **+30%** and **+10%** year-on-year, but April to June fell **11–13%**. Like-for-like H1 2026 is **−1.5%**.
   → *Investigate what changed from April (pricing, competitors, supply).*
2. **Revenue is concentrated.** Greater Accra and Ashanti bring in **69%** of revenue, and wholesalers **65%**, with an average order of GH₵10,432 against GH₵1,300 for kiosks.
   → *Reduce dependence on a few large wholesalers.*
3. **December drives the year.** December 2025 (GH₵1.43M) was almost double February.
   → *Build depot stock from October.*
4. **Margin opportunity in water.** Bottled Water 500ml earns about **44%** margin, against about **27%** for Chocolate Drink.
   → *Push higher-margin lines through retail and kiosks.*
5. **Upper West is the only region above target** (101.0%) and has the highest margin (36.3%). Greater Accra has the lowest margin (31.0%), probably because of wholesale discounts.
6. **One customer has gone quiet.** C044 hasn't ordered in **92 days**.
   → *Sales follow-up.*

---

# 📁 Repository Structure

```
ghana-beverage-distribution-analysis
│
├── README.md
├── Beverage_Distribution_Analysis.xlsx      # Dashboard, model, PivotTables, lookup tool
│
├── data
│   └── Ghana_Beverage_Distribution_Data.xlsx   # Raw synthetic data (unchanged)
│
└── images
    ├── dashboard.png
    ├── power-query-steps.png
    ├── data-model.png
    └── customer-lookup.png
```

---

# ▶️ How to Use

1. Download the repository and open `Beverage_Distribution_Analysis.xlsx` in **Excel for Windows (Microsoft 365)**. Power Pivot doesn't run on Mac or Excel Online.
2. If prompted, enable content, then use the slicers on the **Dashboard** sheet.
3. To refresh from the raw file, update the source path under **Data → Get Data → Data Source Settings**.

---

# 👩🏽‍💻 Author

**Rachel Konadu Gyamfi**
Data Analyst · Power BI · SQL · Excel · Python

[LinkedIn](https://linkedin.com/in/rachel-konadu-gyamfi) · [GitHub](https://github.com/cyber-rachel)
