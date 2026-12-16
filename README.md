# 🎬 Cinema & Production Gear Sales Analytics

An end-to-end business-intelligence project built **entirely in Microsoft Excel**. Raw, deliberately messy data from a cinema-equipment rental shop is cleaned with **Power Query**, modeled as a **star schema in Power Pivot** with **DAX** measures, explored with **PivotTables**, and presented in an interactive **dashboard**.

<img width="1568" height="700" alt="image" src="https://github.com/user-attachments/assets/0306f5e8-75ed-42e2-aba0-b63a4b002abe" />

---

## 📑 Table of Contents

1. [Project Overview](#1-project-overview)
2. [Tools & Skills](#2-tools--skills)
3. [Repository Structure](#3-repository-structure)
4. [Source Data](#4-source-data)
5. [Stage 1 — Data Cleaning (Power Query)](#5-stage-1--data-cleaning-power-query)
6. [Stage 2 — Data Modeling (Power Pivot & DAX)](#6-stage-2--data-modeling-power-pivot--dax)
7. [Stage 3 — PivotTables](#7-stage-3--pivottables)
8. [Stage 4 — Dashboard](#8-stage-4--dashboard)
9. [Key Insights](#9-key-insights)
10. [Validation Checks](#10-validation-checks)
11. [Assumptions & Limitations](#11-assumptions--limitations)
12. [Lessons Learned](#12-lessons-learned)
13. [How to Reproduce](#13-how-to-reproduce)

---

## 1. Project Overview

**Scenario.** A cinema-equipment rental shop (cameras, lenses, lighting, audio, grip, monitors) records about **100 orders every month** through manual data entry. At the end of 2024 the analyst receives three exports — `Customers`, `Products`, `Orders_01` — exactly as they were typed in: inconsistent text, mixed date formats, numbers stored as text, missing values, duplicate rows, and IDs that do not exist in the master tables.

**Goal.** Turn this unreliable data into trustworthy KPIs and a dashboard that answers:

- Which **regions, categories and products** drive revenue?
- Who are the **most valuable clients**?
- How do **orders and sales** evolve over the year?
- What are the **average order value** and **average monthly sales**?

> ℹ️ The dataset is **synthetic**, created for training purposes and intentionally seeded with data-quality problems. 1,200 orders cover January–December 2024.

---

## 2. Tools & Skills

| Area | What was used |
|---|---|
| Data cleaning / ETL | Excel **Power Query** (M language, custom columns, error handling) |
| Data modeling | **Power Pivot** — star schema, relationships, Calendar table |
| Calculations | **DAX** — `SUMX`, `RELATED`, `AVERAGEX`, `DISTINCTCOUNT`, `DIVIDE`, `CALCULATE` |
| Analysis | **PivotTables** on the Data Model |
| Visualization | PivotCharts, KPI cards, Slicers, Timeline |

**Skills demonstrated:** data profiling · text standardization · type conversion · handling nulls, duplicates and orphan keys · parsing mixed date formats · dimensional modeling · measure design · dashboard storytelling · assumption documentation.

---

## 3. Repository Structure

```

cinema-gear-sales-analytics-excel/
├── README.md
├── NOTES.md
├── Cinema_Gear_Sales_Analytics.xlsx   ← final workbook
├── Customers.xlsx                     ← raw data
├── Products.xlsx
├── Orders_01.xlsx
├── DashBoard.png
├── PivotTables.png
├── Schema.png
└── power-query/
    ├── Customers.m
    ├── Products.m
    └── Orders_01.m

```

---
## 4. Source Data

| Table | Grain | Raw rows | Columns |
|---|---|---|---|
| **Customers** | one row per customer | 308 (8 duplicates) | `CustomerID`, `CustomerName`, `Region` |
| **Products** | one row per rentable item | 32 | `ProductID`, `ProductName`, `Category`, `Price` |
| **Orders_01** | one row per order | 1,200 | `OrderID`, `CustomerID`, `ProductID`, `OrderDate`, `Quantity` |

**Categories:** Camera · Lenses · Lighting · Audio · Grip & Support · Monitors & Accessories
**Regions:** Cairo · Alexandria · Giza · Mansoura · Aswan · Luxor

---

## 5. Stage 1 — Data Cleaning (Power Query)

### Guiding principles

1. **Never silently delete business rows.** An order with a missing customer is still revenue, so it is kept and linked to a placeholder member instead of being dropped.
2. **Placeholders are explicit:** `CustomerID = -1 → "Unknown Customer"` and `ProductID = -1 → "Unknown Product"` (price 0).
3. **Clean on a copy, then swap.** New columns are created with custom M code, validated, and only then replace the original column.
4. **Document every assumption** — see [`NOTES.md`](NOTES.md).

### 5.1 Customers (308 raw rows → 300 customers + 1 placeholder)

| Problem found | Treatment |
|---|---|
| 8 exact duplicate rows | `Table.Distinct` on `CustomerID` |
| Leading / trailing / double spaces in names | `Text.Trim`, then replace double spaces with one space |
| Mixed casing (`HUSSEIN FAHMY`, `hassan ibrahim`) | `Text.Proper` |
| Missing customer names (4) | `"Unknown Customer " & CustomerID` — each unknown customer stays **unique** |
| Region typos and variants (`Alex`, `Gizah`, `Mansoora`, `Cairoo`, `aswan`, `CAIRO`) | Trim → `Text.Proper` → targeted replaces |
| Missing region (5) | Replaced with `"Unknown"` |
| Need a key for orders without a customer | Appended a one-row `UnknownCustomer` table (`-1`) |

Final check: `Region` contains exactly **7 distinct values** (6 regions + `Unknown`).

### 5.2 Products (32 products + 1 placeholder)

| Problem found | Treatment |
|---|---|
| Price stored as text with suffixes (`28,000 EGP`, `1,200EGP`, `6000$`) | Removed currency text and thousands separators |
| Price written in words (`Eleven Hundred`, `Two Thousand Eight Hundred`…) | Converted to numerals |
| Missing price (1 product) | Imputed with **500** — documented assumption |
| Negative price (1 product) | Sign corrected to positive — documented assumption |
| Category variants (`camera`, `Cameras`, `Monitors`, `Accessories`) | Trim → `Text.Proper` → standardized to 6 official categories |
| Extra spaces / inconsistent casing in names | `Text.Trim`, `Text.Proper` |
| Need a key for orders without a product | Appended a one-row `unknownProduct` table (`-1`, price 0) |
| Price type | Changed to `Currency` |

### 5.3 Orders_01 (1,200 rows — all retained)

| Problem found | Treatment |
|---|---|
| `OrderDate` is a mix of Excel serial numbers and text in several formats (`2024-03-15`, `15/03/2024`, `06.01.2024`, `March 15, 2024`) | Custom parser (below) → real `Date` type |
| Blank dates | Kept as `null` (no honest value can be invented) |
| `Quantity` contains words (`two`, `Three`), text (`5 pcs`), zero, negatives, extreme values (50, 99, 100) | Custom parser (below) |
| Missing `CustomerID` / `ProductID` | Replaced with `-1` |
| IDs that **do not exist** in the master tables (customers 301–315, products 33–40) | Mapped to `-1` via `List.Contains` against the cleaned master tables |
| Column naming | Date and quantity columns renamed `新的日期` (OrderDate) and `数量` (Quantity) |

**Date parser** — handles serial numbers first, then day-first text, then month-first text, and never produces an error:

```m
let v = [OrderDate] in
if v = null then null
else if v is number then Date.From(v)
else
  let t = Text.Trim(Text.From(v)) in
  try Date.FromText(t, [Culture="en-GB"])
  otherwise try Date.FromText(t, [Culture="en-US"])
  otherwise null
```

**Quantity parser** — words → numbers, digits extracted from text, invalid values → `null`:

```m
let
  v = [Quantity],
  n = if v = null then null
      else if v is number then v
      else
        let t = Text.Lower(Text.Trim(Text.From(v))) in
        if t = "one" then 1 else if t = "two" then 2 else if t = "three" then 3
        else if t = "four" then 4 else if t = "five" then 5
        else try Number.From(Text.Select(t, {"0".."9"})) otherwise null
in
  if n = null then null
  else if n = 0 then null
  else if n > 10 then null
  else Number.Abs(n)
```

**Orphan-key mapping** — keeps every order while guaranteeing referential integrity:

```m
each if List.Contains(Customers[CustomerID], [CustomerID]) then [CustomerID] else -1
each if List.Contains(Products[ProductID],  [ProductID])  then [ProductID]  else -1
```

> The full Power Query scripts are in [`/power-query`](power-query/).

---

## 6. Stage 2 — Data Modeling (Power Pivot & DAX)

### Star schema

<img width="1220" height="980" alt="image" src="https://github.com/user-attachments/assets/ed9f8dff-d91e-46ed-b7fc-2591d463978a" />



| Table | Type | Role |
|---|---|---|
| `Orders_01` | Fact | Transactions: IDs, order date, quantity + all measures |
| `Customers` | Dimension | Customer name and region |
| `Products` | Dimension | Product, category and daily rental price |
| `Calendar` | Dimension | `Date`, `Year`, `Month Number`, `Month`, `MMM-YYYY`, `Day Of Week`, Date Hierarchy |

All relationships are **one-to-many**, single direction (dimension → fact).

### DAX measures

```dax
Total Sales =
SUMX ( Orders_01, Orders_01[数量] * RELATED ( Products[Price] ) )

Total Quantity = SUM ( Orders_01[数量] )

Total Orders = DISTINCTCOUNT ( Orders_01[OrderID] )

Average Order Value = DIVIDE ( [Total Sales], [Total Orders] )

Total Customers =
CALCULATE ( DISTINCTCOUNT ( Customers[CustomerID] ), Customers[CustomerID] <> -1 )

Average Monthly Sales =
AVERAGEX (
    FILTER ( VALUES ( Calendar[Month] ), NOT ISBLANK ( Calendar[Month] ) ),
    [Total Sales]
)
```

> **Sales definition:** `Total Sales = Quantity × listed daily rental price`. Rental duration is not captured in the source data, so each unit is counted as one rental-day.

---

## 7. Stage 3 — PivotTables

<img width="1382" height="814" alt="image" src="https://github.com/user-attachments/assets/b5dde232-f055-418f-8b31-d586841540a3" />

All PivotTables read from the Data Model and share the same measures.

| # | PivotTable | Purpose |
|---|---|---|
| 1 | Top 15 products — orders & sales | Best-performing equipment |
| 2 | Top 10 customers — sales, orders, average order value | Client concentration |
| 3 | Sales by region | Geographic split |
| 4 | Total quantity by year | Volume check, exposes undated orders |
| 5 | Customers & orders by region | Customer base vs. activity |
| 6 | Sales & orders by category | Category mix |
| 7 | KPI block | Source for the dashboard cards |

---

## 8. Stage 4 — Dashboard

| Component | Content |
|---|---|
| **KPI cards** | Total Sales · Total Quantity · Total Customers · Total Orders · Avg Monthly Sales |
| **Sales Share by Region** | Pie chart of revenue per region |
| **Product Performance: Orders vs. Sales** | Columns = orders, line = sales, per product |
| **Our Most Valuable Clients** | Top customers: orders, average order value, sales |
| **Customers & Orders by Region** | Clustered columns |
| **Category Performance Overview** | Sales and orders per category |
| **Slicers & timeline** | Region · Month · Category · ProductName · Date timeline (quarters) |

All visuals are connected to the same slicers, so every KPI recalculates when the user filters.

---

## 9. Key Insights

| Total Sales | Total Orders | Customers | Avg Order Value | Avg Monthly Sales |
|:-:|:-:|:-:|:-:|:-:|
| **$4,163,840** | **1,200** | **300** | **$3,470** | **$345,978** |

- 🎥 **Cameras are the profit engine:** ≈ **$1.45M (≈ 35% of sales)** from only **86 orders (≈ 7% of orders)** — high ticket, low frequency.
- 💡 **Lighting is the volume leader** (271 orders, the most) but contributes only ≈ **14%** of sales; **Audio** has 245 orders for ≈ **8%** — high frequency, low ticket.
- 📍 **Cairo, Alexandria and Giza generate ≈ two-thirds of revenue** (Cairo alone ≈ 29%, $1.21M).
- 🏆 The **top 15 products (out of 32) generate ≈ 70% of sales**; the single best seller is **Red Komodo 6K ($380K from 15 orders)**.
- 👥 The **top 10 clients account for ≈ 18% of sales**, so revenue is **not dangerously concentrated** in a few customers.

---

## 10. Validation Checks

| Check | Result |
|---|---|
| Total orders by region = total orders by category = 1,200 | ✅ |
| Total sales by region = total sales by category = $4,163,840.37 | ✅ |
| Customers = 301 rows − 1 placeholder = 300 | ✅ |
| Quantity: 3,068 (dated) + 11 (undated) = 3,079 | ✅ |
| Region has exactly 7 distinct values; no `(blank)` in slicers | ✅ |

---

## 11. Assumptions & Limitations

The full log with business impact is in [**`NOTES.md`**](NOTES.md). Highlights:

- Missing price imputed (500) and negative price sign-corrected for two products.
- Quantities `0` or `> 10` are treated as invalid and set to `null` (they still count as orders but add no revenue).
- Orders with missing/unknown customer or product are kept under placeholder `-1` members.
- 4 orders have no date; they appear under `(blank)` in time views and are excluded from *Average Monthly Sales*.
- A few dates typed with day and month swapped cannot be detected reliably, so monthly order counts are not exactly 100 in every month.
- Currency is displayed with `$`; this is a display convention.

---

## 12. Lessons Learned

- **Replace Values matches partial text.** Replacing `Monitors` with `Monitors & Accessories` also hit cells that already contained it. *Match entire cell contents* (or ordering the replaces carefully) avoids this.
- **Don't delete, link to a placeholder.** Removing rows with null keys would have removed real revenue.
- **Unique unknowns for dimensions, one shared unknown for categories.** Unknown *customers* keep their ID in the name; unknown *regions* share a single `Unknown` value so charts don't explode.
- **Count customers in the right table.** A distinct count from the dimension ignores slicers on the fact table — and includes the placeholder member.
- **Reconcile every total** from two directions before trusting a dashboard.

---

## 13. How to Reproduce

1. Download the three source files (`Customers.xlsx`, `Products.xlsx`, `Orders_01.xlsx`) from the repository root.
2. Open the final workbook and go to **Data → Queries & Connections**.
3. In each query, edit the `Source` step and point it to the **local path** of the corresponding file (the scripts reference the author's local folder).
4. Click **Refresh All**.
5. Open **Power Pivot → Diagram View** to inspect the model, and the dashboard sheet to explore.

*Requires Excel 2016+ / Microsoft 365 (Windows) with the Power Pivot add-in enabled.*

---

## 👤 Author

**[Asmaa Said]**
[LinkedIn](https://www.linkedin.com/in/asmaa-said-si93) · [GitHub](https://github.com/Aasmaa-Said)
