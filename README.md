# 📦 Retail Inventory & Sales Dashboard (Advanced Excel)

An interactive Excel workbook for a 4-store grocery and FMCG retailer in Madhya Pradesh. Store managers use it to see the quarter's sales at a glance and, more importantly, to know **which products to reorder before they run out** and which ones are tying up cash.

**Tools:** Advanced Excel · structured tables · SUMIFS · INDEX/MATCH · SMALL · IFERROR · nested IF · ROUNDUP · RANK · data validation · conditional formatting · dynamic charts
**Data:** 276 invoices · 4 stores · 15 SKUs in 5 categories · Oct–Dec 2025

📥 **[Download the workbook](Retail_Inventory_Sales_Dashboard.xlsx)** (open in Excel 2016 or later)

> The data is synthetic and was generated for this project.

![Preview of the Excel dashboard: KPI cards, revenue by category and stock status](dashboard-preview.svg)

---

### 📌 Business problem

Store managers were reordering by gut feel. Fast sellers such as rice and atta ran out while slow items sat on shelves for months. They needed a simple file that they already know how to use, without new software.

---

### 🗂 Workbook structure

| Sheet | Purpose | Key techniques |
|---|---|---|
| **Dashboard** | One-page view with a store filter | Drop-down filter in `C5`, KPI cards, SUMIFS with an "All stores" switch, RANK, auto-built reorder list, line and bar charts |
| **Products** | Inventory master with stock logic | Structured references, SUMIFS from the sales table, days of cover, reorder point, 4-level stock status with colour coding, data bars for margin |
| **Sales** | Transaction log (Excel table) | INDEX/MATCH price lookup, discount-adjusted revenue, drop-down validation for store and SKU, unit limits |
| **Settings** | Assumptions in one place | Period length, safety-stock buffer, overstock threshold, all referenced by formulas |
| **Lists** | Validation sources | Store and SKU lists |

---

### 🧮 Inventory logic

| Metric | Formula idea |
|---|---|
| Units sold | `SUMIFS(Sales[Units], Sales[SKU], [@SKU])` |
| Closing stock | Opening + received − sold |
| Avg daily sales | Units sold ÷ days in period |
| Days of cover | Closing stock ÷ avg daily sales |
| Reorder point | `ROUNDUP(avg daily sales × supplier lead time × (1 + safety buffer), 0)` |
| Stock status | Out of stock → Reorder now → Overstock (over 45 days of cover) → Healthy |

The **reorder list** on the dashboard fills itself: a helper column numbers every SKU that needs action, and `INDEX` with `SMALL` pulls them into the list in order, so nothing has to be filtered by hand.

---

### 📊 Q4 2025 results

| Revenue | Units sold | Gross profit | Stock value | SKUs needing action |
|---|---|---|---|---|
| ₹4,15,452 | 1,489 | ₹97,961 | ₹53,018 | 4 |

| Stock status | SKUs |
|---|---|
| 🔴 Out of stock | Fruit Juice 1L |
| 🟠 Reorder now | Basmati Rice 5kg, Atta 10kg, Toothpaste 150g |
| 🔵 Overstock | Instant Coffee, Floor Cleaner, Dark Chocolate |
| 🟢 Healthy | 8 SKUs |

---

### 💡 Insights & recommendations

1. **Grocery is 52% of revenue but has the thinnest margins** (14–21%). *Recommendation:* never let grocery staples run out, because they bring customers in, but grow Personal Care and Beverages (28–34% margin) for profit.
2. **The three fastest movers are low on stock.** Rice, atta and toothpaste have 2–4 days of cover against a 5–8 day supplier lead time. *Recommendation:* raise purchase orders this week.
3. **₹21,540 is tied up in 3 overstocked SKUs** with 55–73 days of cover. *Recommendation:* pause their orders and bundle them with fast movers.
4. **Indore – Palasia leads all stores** (₹1.17 L) and Vijay Nagar trails (₹0.94 L). *Recommendation:* compare product range and shelf layout between the two.
5. **December revenue fell 11% after November.** *Recommendation:* plan a New Year offer on overstocked items.

---

### ▶️ How to use

1. Download the workbook and open the **Dashboard** sheet.
2. Pick a store in the yellow cell `C5` to filter revenue, units, monthly and category figures.
3. Add new sales at the bottom of the **Sales** table; every sheet updates automatically.
4. Change the safety buffer or overstock threshold in **Settings** to test different stock policies.

---

### 🧭 Approach

1. **Requirements from store managers.** They needed to know what to reorder this week, which stock was tying up cash and how each store was trending, in a tool they already use.
2. **One source of truth.** Every sale lives in one Excel table; every other number is a formula on top of it, so adding a row updates the whole file.
3. **Inventory rules as settings.** Days in period, safety buffer and overstock threshold sit on the Settings sheet, so managers can test a different stock policy without touching a formula.
4. **Exceptions first.** The dashboard leads with what needs action (the reorder list and stock status), not just totals.

### 📐 Key formulas

| Purpose | Formula |
|---|---|
| Units sold per SKU | `=SUMIFS(Sales[Units],Sales[SKU],A2)` |
| Closing stock | `=H2+I2-J2` (opening + received − sold) |
| Reorder point | `=ROUNDUP(L2*G2*(1+Settings!$B$4),0)` |
| Stock status | `=IF(K2<=0,"Out of stock",IF(K2<=N2,"Reorder now",IF(M2>Settings!$B$5,"Overstock","Healthy")))` |
| Store filter on KPIs | `=IF($C$5="All stores",SUM(Sales[Revenue]),SUMIFS(Sales[Revenue],Sales[Store],$C$5))` |
| Price lookup in sales | `=INDEX(Products[Selling Price],MATCH(D2,Products[SKU],0))` |
| Auto-built reorder list | `=IFERROR(INDEX(Products[SKU],SMALL(Products[Reorder Seq],1)),"")` |

### ✅ Data quality controls

- Drop-down lists for store and SKU stop typos from breaking the lookups.
- Units are limited to whole numbers between 1 and 50.
- Every lookup is wrapped in `IFERROR` so a missing SKU shows a blank, not an error.

### ⚠️ Assumptions and limitations

- The data is synthetic and covers one quarter (Oct–Dec 2025).
- Lead times are fixed per supplier; real lead times vary.
- Average daily sales uses the whole quarter; a weighted recent average would react faster to trends.

### 🔜 Next steps

- Load sales automatically from the billing system with Power Query.
- Add an ABC classification so the most valuable SKUs get tighter stock rules.
- Move the dashboard to Power BI once more than one person needs it at the same time.

---

👤 **Premveer Yadav** · Business Analyst · [LinkedIn](https://www.linkedin.com/in/premveeryadavofficial/)
