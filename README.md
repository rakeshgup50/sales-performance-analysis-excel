<h1 align="center">📊 Sales Performance Analysis 2024-2025</h1>
<p align="center"><b>Excel Dashboard Project</b> | Data Cleaning • Pivot Tables • KPI Dashboard • Business Insights</p>

<p align="center">
  <img src="https://img.shields.io/badge/Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white" />
  <img src="https://img.shields.io/badge/Data_Cleaning-1F4E79?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Pivot_Tables-2E75B6?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Dashboard-ED7D31?style=for-the-badge" />
</p>

> 💡 **Headline finding:** Discounts above 10% on **Electronics** lost about **₹2.05 Cr** of profit, while every other category stayed profitable even at high discounts. A targeted discount cap, not a blanket one, is the fastest way to lift profit.

![Excel Dashboard](screenshots/Excel_Dashboard.jpg)

## 📑 Contents
[Business Problem](#-business-problem) · [Dataset](#-dataset) · [Data Cleaning](#-data-cleaning) · [Formulas Used](#-formulas-used) · [Approach](#-approach) · [KPIs](#-kpis) · [Key Insights](#-key-insights) · [Recommendations](#-recommendations) · [Limitations](#-limitations) · [Repository](#-repository-structure) · [About Me](#-about-me)

## 🎯 Business Problem
A retail business sells across 5 regions and 14 states. Revenue looks flat, so management wants to know:
1. How are sales, profit and margin trending?
2. Which categories, products and regions really drive **profit** (not just revenue)?
3. Is discounting hurting profitability?
4. What should the business do next?

## 🗂️ Dataset
`data/Sales_Analysis.csv` (raw data): 78,908 rows × 14 columns, 1 Jan 2024 to 31 Dec 2025 (currency assumed INR).

| Column | Description |
|---|---|
| Order_ID, Order_Date | Order id and date |
| Region, State | 5 regions, 14 states |
| Category, Product | 5 categories, 21 products |
| Customer_ID, Segment | 14,928 customers; Consumer / Corporate / Small Business |
| Quantity, Unit_Price, Discount | Order details (discount takes only 0%, 5%, 10%, 15%, 20%) |
| Payment_Mode | UPI, Card, NetBanking, COD |
| Sales, Profit | Final sales amount and profit per order |

## 🧹 Data Cleaning
| Issue | Count | Action |
|---|---|---|
| Exact duplicate rows | 300 | Removed, leaving **78,608** clean rows |
| Missing Region | 800 | Filled from State using a State-to-Region map and `XLOOKUP` (each state belongs to exactly one region) |
| Missing Discount | 502 | Filled with 0% (assumption: no discount given) |
| Sales differs from Qty × Price × (1 − Discount) | 299 | Flagged `Sales_Check = Mismatch` and kept for review (Sales is about 90% of the expected value) |

## 🧮 Formulas Used
<details>
<summary>Click to view formulas</summary>

**Missing Region** (State-to-Region map table named `Map`)
```excel
=XLOOKUP([@State], Map[State], Map[Region])
```

**Helper columns** (Excel Table)
| Column | Formula |
|---|---|
| Year | `=YEAR([@Order_Date])` |
| Month | `=TEXT([@Order_Date],"mmm")` |
| Month_No | `=MONTH([@Order_Date])` |
| Quarter | `="Q"&ROUNDUP(MONTH([@Order_Date])/3,0)` |
| Margin_Pct | `=[@Profit]/[@Sales]` |
| Loss_Flag | `=IF([@Profit]<0,"Loss","Profit")` |
| Discount_Band | `=IF([@Discount]=0,"0%",IF([@Discount]<=0.05,"1-5%",IF([@Discount]<=0.1,"6-10%",IF([@Discount]<=0.15,"11-15%","16-20%"))))` |
| Sales_Check | `=IF(ABS([@Quantity]*[@Unit_Price]*(1-[@Discount])-[@Sales])>1,"Mismatch","OK")` |

**Dashboard KPI cards**
| KPI | Formula |
|---|---|
| Total Sales | `=SUM(tblSales[Sales])` |
| Total Profit | `=SUM(tblSales[Profit])` |
| Margin % | `=SUM(tblSales[Profit])/SUM(tblSales[Sales])` |
| Total Orders | `=COUNTA(tblSales[Order_ID])` |

**Pivot Table calculated field**
```excel
Margin = Profit/Sales
```

**Axis number format** (to show values in millions)
```excel
0,,"M"
```

</details>

## 🛠️ Approach
1. Loaded the CSV, converted it to an Excel Table and cleaned it.
2. Added helper columns with formulas.
3. Built pivot tables for month, category, product, region/state, discount band, segment, payment mode and loss orders.
4. Built pivot charts, KPI cards and slicers (Year, Region, Category) on one dashboard sheet.

## 📈 KPIs
| KPI | Value |
|---|---|
| 💰 Total Sales | ₹231.98 Cr (2,319.76 M) |
| 📦 Total Profit | ₹21.22 Cr (212.24 M) |
| 📊 Profit Margin | **9.1%** |
| 🧾 Total Orders | 78,608 |
| ⚠️ Loss-making orders | 14,239 (18.1%), total loss ₹2.69 Cr |

## 🔍 Key Insights
**Growth**
- Sales were flat: ₹116.24 Cr (2024) vs ₹115.74 Cr (2025), **-0.4%**. Profit fell **-1.5%** (₹10.69 Cr to ₹10.53 Cr) and margin slipped from 9.20% to 9.10%.
- The whole decline comes from **Q4**: Oct-Dec 2025 sales were **-4.5%** vs Oct-Dec 2024, while Jan-Sep 2025 was **+1.5%**.
- Festive season matters: Oct-Dec months sell about **40% more** than the Jan-Sep monthly average.

**Products and categories**
- Electronics is **57% of sales but only 30% of profit** (4.7% margin). Laptop alone sells ₹75 Cr at 4.7% margin.
- Furniture earns **45% of all profit** from about 28% of sales (14.6% margin). Sofa is the #1 profit product (₹6.07 Cr).
- Clothing has the best margin (27.8%) but just 3.7% of sales, the biggest untapped opportunity.
- Grocery: 1% of sales and 0.3% of profit. Almost no value.

**Discounts (the biggest leak)**
| Discount | Orders | Margin |
|---|---|---|
| 0% | 31,510 | 16.5% |
| 5% | 15,651 | ~10% |
| 10% | 15,615 | ~4% |
| 15% | 7,947 | -1.5% |
| 20% | 7,885 | -7.4% |

- 20% of orders carry a discount above 10%, and together they **lose ₹1.81 Cr**.
- The loss is **Electronics-specific**: Electronics orders above 10% discount lose **₹2.05 Cr**, while Clothing and Furniture remain profitable at the same discount levels.
- 68% of all loss-making orders are above 10% discount.

**Geography and customers**
- South (30%) and West (28%) lead sales. Top profit states: Kerala, Karnataka, Tamil Nadu.
- Margin is almost identical across regions (9.1-9.3%), segments and payment modes, so profit differences come from **product mix and discounting**, not geography.
- Consumer is 60% of sales. The top 10 customers are under 0.4% of sales, so there is no customer dependency.

## ✅ Recommendations
1. **Cap Electronics discounts at 10%.** Even bringing those loss-making orders to break-even would add about ₹2 Cr, roughly **+9.7% profit**. *This estimate assumes sales volume does not drop after the discount cap.*
2. Push high-margin Clothing and Furniture through bundles and campaigns.
3. Review supplier cost and pricing for Laptop, Tablet and Smartphone (high volume, about 4.7% margin).
4. Strengthen Q4 festive campaigns and inventory planning, since Q4 2025 slipped.
5. Fix data capture at source (duplicates, missing region/discount, Sales calculation mismatches).

## ⚠️ Limitations
- Currency assumed to be INR; 502 missing discounts assumed to be 0%.
- 299 Sales mismatches were flagged, not corrected.
- The profit impact in the recommendation is an estimate, not a guarantee.

## 📁 Repository Structure
```
├── Sales_Analysis.xlsx          # Excel workbook (cleaning, pivots, dashboard)
├── data/
│   └── Sales_Analysis.csv       # Raw dataset
├── screenshots/
│   └── Excel_Dashboard.jpg      # Dashboard preview
└── README.md
```

## 👤 About Me
**Rakesh Kumar**, aspiring Data Analyst from Delhi. Skills: Excel, Power BI, SQL (MySQL).
GitHub: [rakeshgup50](https://github.com/rakeshgup50)

## 📫 Contact
- LinkedIn: [Rakesh Kumar](https://www.linkedin.com/in/rakesh-kumar-4825413ab)
- Email: rakeshgup50@gmail.com
