# 📝 Project Notes — Assumptions, Decisions & Data-Quality Log

This file documents **every judgment call** made while preparing the *Cinema & Production Gear Sales Analytics* workbook, so that anyone reading the dashboard knows which numbers rest on an assumption and how big the impact is.

> **Rule followed in this project:** when the data is wrong or missing, *don't guess silently* — apply a clear rule, write it down, and measure its impact.

---

## 1. Dataset Summary

| Item | Detail |
|---|---|
| Business | Cinema-equipment rental shop |
| Period | January – December 2024 |
| Orders | 1,200 (≈ 100 per month by design) |
| Customers | 300 real customers + 1 placeholder (`-1`) |
| Products | 32 real products + 1 placeholder (`-1`) |
| Origin | **Synthetic** training data, intentionally seeded with quality problems |
| Source files | `Customers.xlsx`, `Products.xlsx`, `Orders_01.xlsx` |

---

## 2. Data-Quality Log

### 2.1 Customers

| # | Issue | Handling | Why |
|---|---|---|---|
| C1 | 8 duplicate rows (same `CustomerID`, name, region) | Removed duplicates on `CustomerID` | Identical copies; the key must be unique for a one-to-many relationship |
| C2 | Extra leading/trailing/double spaces in names | `Trim` + collapse double spaces | Prevents the same customer appearing as two items |
| C3 | Mixed casing | `Text.Proper` | Consistent labels in charts and slicers |
| C4 | 4 missing names | `Unknown Customer <ID>` | Each customer keeps a **unique** name so they are not merged into one fake customer |
| C5 | Region typos/variants (`Alex`, `Gizah`, `Mansoora`, `Cairoo`, lowercase/uppercase) | Trim → `Proper` → targeted replaces | Region is a grouping field; variants split totals |
| C6 | 5 missing regions | `Unknown` (one shared value) | Region is a category, so a single `Unknown` group is correct |

### 2.2 Products

| # | Issue | Handling | Why |
|---|---|---|---|
| P1 | Prices stored as text with suffixes (`EGP`, `$`) and thousands separators | Stripped text, converted to `Currency` | Needed for numeric calculations |
| P2 | Prices written in words | Converted to numerals manually | Only 4 cases; a rule-based parser is unnecessary |
| P3 | 1 missing price (Kino Flo Diva-Lite) | Imputed **500** | See assumption A1 |
| P4 | 1 negative price (Canon C70) | Sign flipped to **5,000** | See assumption A2 |
| P5 | Category variants (`camera`, `Cameras`, `Monitors`, `Accessories`) | Standardized to 6 categories | Prevents duplicate categories in visuals |
| P6 | Name spacing/casing | `Trim` + `Text.Proper` | Consistency (see limitation L5) |

### 2.3 Orders

| # | Issue | Handling | Why |
|---|---|---|---|
| O1 | Dates stored as Excel serials and as text in several formats | Custom parser → `Date` | One consistent date column for time analysis |
| O2 | 4 blank dates | Left `null` | No honest replacement exists |
| O3 | Quantity as words / text (`two`, `Three`, `5 pcs`) | Converted to numbers | Recover valid information |
| O4 | Quantity `0` | Set to `null` | A zero-unit rental order is not meaningful |
| O5 | Negative quantity (−1, −2) | Absolute value | Treated as a sign typo (see A3) |
| O6 | Extreme quantities (50, 99, 100) | Set to `null` (rule: `> 10`) | Implausible for a single equipment order (see A4) |
| O7 | Missing `CustomerID` (3) or `ProductID` (2) | Replaced with `-1` | Keep the order; link to a placeholder |
| O8 | IDs not found in master tables (6 customers, 3 products) | Mapped to `-1` | Avoid `(blank)` members; keep referential integrity |

---

## 3. Business Assumptions & Their Impact

| ID | Assumption | Impact |
|---|---|---|
| **A1** | Missing price of **Kino Flo Diva-Lite** set to **500** (true value unknown) | 40 orders · **$48,500** of sales (≈ 1.2% of total) depend on this value |
| **A2** | Negative price of **Canon C70** is a sign error → **+5,000** | 19 orders · **$215,000** of sales (≈ 5.2% of total) |
| **A3** | Negative quantities are sign typos → absolute value | Small; affects only the handful of orders involved |
| **A4** | Any quantity **above 10** is invalid | Those orders still count in *Total Orders* but add **$0** sales and 0 units |
| **A5** | `Total Sales = Quantity × listed daily rental price` | Rental duration is not in the data, so each unit = one rental-day. Real revenue may be higher |
| **A6** | Orders with unknown/orphan customer → `Unknown Customer (-1)` | 9 orders (3 missing + 6 orphan IDs) |
| **A7** | Orders with unknown/orphan product → `Unknown Product (-1)`, price 0 | **5 orders**, **$0** revenue (2 missing + 3 orphan IDs) |
| **A8** | Unknown region is a single shared value | **27 orders · $84,872 (≈ 2.0% of sales)** sit under `Unknown` |
| **A9** | Undated orders stay undated | 11 units / 4 orders appear under `(blank)` in time views; ≈ $12K of sales are excluded from *Average Monthly Sales* |

> If any assumption is wrong, the affected figures can be recalculated by changing a single step in Power Query and refreshing the model.

---

## 4. Placeholder Members

| Table | Key | Name | Other fields | Purpose |
|---|---|---|---|---|
| Customers | `-1` | `Unknown Customer` | Region = `Unknown` | Orders with missing/invalid customer |
| Products | `-1` | `Unknown Product` | Category = `Unknown`, Price = 0 | Orders with missing/invalid product |

**Handling rule:** the placeholder customer is **excluded from `Total Customers`** (300, not 301).

---

## 5. Known Limitations

| ID | Limitation |
|---|---|
| **L1** | **Swapped day/month dates.** A few dates typed as `10/1/2024` instead of `1/10/2024` are valid dates and cannot be detected automatically. They land in the wrong month, so monthly order counts are not exactly 100 each. |
| **L2** | **No rental duration.** Sales are a proxy (see A5). |
| **L3** | **Currency symbol.** Measures are formatted with `$`; the source prices were entered in EGP. The symbol is a display convention only. |
| **L4** | **Column names.** The date and quantity columns are named `新的日期` (OrderDate) and `数量` (Quantity) in the data model. |
| **L5** | **Cosmetic name casing.** `Text.Proper` altered some product names (`Arri Alexa Mini Lf`, `Sony Fx3`, `Sigma Cine 24-70Mm F2.8`). It does not affect any calculation. |
| **L6** | **Single year.** Only 2024 is available, so no year-over-year comparison is possible. |

---

## 6. Reconciliation Checks

| Check | Expected | Result |
|---|---|---|
| Orders by region (sum) | 1,200 | ✅ |
| Orders by category (sum) | 1,200 | ✅ |
| Sales by region (sum) | $4,163,840.37 | ✅ |
| Sales by category (sum) | $4,163,840.37 | ✅ |
| Customers | 301 rows − 1 placeholder = 300 | ✅ |
| Quantity | 3,068 + 11 undated = 3,079 | ✅ |
| `(blank)` members in Region / Category / Product slicers | none | ✅ |

---

## 7. Questions I Would Ask the Data Owner (if this were real data)

1. What is the real price of **Kino Flo Diva-Lite**, and is **Canon C70 = −5,000** a sign error?
2. Are quantities above 10 genuine bulk orders or data-entry errors?
3. Which customers/products do IDs **301–315** and **33–40** belong to?
4. Should a rental order include **duration (days)** so revenue can be calculated precisely?
5. What is the correct date for the 4 undated orders?
6. Which date format does the entry system use (day-first or month-first)?

---

## 8. Change Log

| Version | Description |
|---|---|
| v1.0 | Initial cleaning, star schema, PivotTables and dashboard |
