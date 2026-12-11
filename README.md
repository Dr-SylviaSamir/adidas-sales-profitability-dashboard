# 👟 Adidas Sales & Profitability Dashboard (Excel)

An interactive Excel dashboard that turns **1,200 Adidas sales orders** into clear answers about revenue, profit, products, regions, sales channels, payment methods and seasonality — built with **PivotTables, slicers and linked dashboard visuals**.

<img width="512" height="512" alt="12341353" src="https://github.com/user-attachments/assets/51ba5a40-e042-44eb-858e-28d127fe36cd" />
<img width="1280" height="720" alt="units_sold_colored_icon_in_powerpoint_pptx_png_and_editable_eps_format_slide01" src="https://github.com/user-attachments/assets/427d2f65-ec27-400e-87bb-c3d0e073c9f9" />
<img width="781" height="281" alt="Screenshot 2026-11-27 225439" src="https://github.com/user-attachments/assets/d220ef55-31db-49a8-b1ae-a4c606e7281d" />
<img width="499" height="53" alt="Screenshot 2026-11-27 225246" src="https://github.com/user-attachments/assets/aad7ccad-124a-449d-b58d-6f4355d40d9c" />
<img width="666" height="136" alt="Screenshot 2026-11-27 183925" src="https://github.com/user-attachments/assets/096afd76-1b0f-4eae-ac37-f0b772b09222" />
<img width="1284" height="1024" alt="glowing-blue-adidas-logo-shjelo6cxuuf95z0" src="https://github.com/user-attachments/assets/e7d2e575-a693-4469-a074-4b74fa3cd8fa" />
[Adidas-US-Interactive-Sales-Project.xlsx](https://github.com/user-attachments/files/36242682/Adidas-US-Interactive-Sales-Project.xlsx)
<img width="1014" height="412" alt="adidas dashboard" src="https://github.com/user-attachments/assets/0ee8b55c-8bbd-48ac-9137-9f3ade268859" />


---

## 📌 Table of Contents
1. [Project Overview](#-project-overview)
2. [Business Questions](#-business-questions)
3. [Dataset Description](#-dataset-description)
4. [Workbook Structure](#-workbook-structure)
5. [Pivot Tables](#-pivot-tables)
6. [Dashboard Build](#-dashboard-build)
7. [Key Insights](#-key-insights)
8. [Tools & Skills](#-tools--skills)
9. [How to Use](#-how-to-use)
10. [Repository Structure](#-repository-structure)

---

## 🎯 Project Overview
This project analyses Adidas sales transactions across **5 regions**, **4 store types**, **3 product categories** and **8 payment methods**. All numbers are summarised in a dedicated *Pivot Tables* sheet, then linked to a one-page, fully interactive *Dashboard* sheet with KPI cards, charts and slicers.

## ❓ Business Questions
- How much revenue and profit did we generate, and what is the overall profit margin?
- Which products are best sellers and which are the weakest?
- Which category is the most profitable relative to its revenue?
- Which regions and sales channels (store types) drive the business?
- Which payment methods do customers prefer?
- How do sales change from month to month?

## 🗂 Dataset Description
Source sheet: `Adidas-US-Interactive-Sales-Project` — **1,200 rows × 17 columns**.

| Column | Description |
|---|---|
| `Order_ID` | Unique order identifier |
| `Order_Date` | Date of the order |
| `Month` | Month name, derived with `=TEXT(Order_Date,"mmmm")` |
| `SKU` | Product SKU code |
| `Product_Name` | Product sold (e.g. Predator Freak, Ultraboost Light) |
| `Category` | Footwear / Apparel / Accessories |
| `Region` | Egypt, Iraq, Oman, KSA, Lebanon |
| `Store_Type` | Online, Retail, Outlet, Wholesale |
| `Units_Sold` | Quantity sold |
| `Unit_Price` | Price per unit |
| `Operating Margin` | Calculated column `=Profit/Revenue` |
| `Discount` | Discount applied |
| `Revenue` | Sales revenue of the order |
| `Profit` | Profit of the order |
| `Customer_Age` | Age of the customer |
| `Gender` | Customer gender |
| `Payment_Method` | PayPal, NetBanking, Apple Pay, Debit Card, UPI, Cash, Credit Card, Google Pay |

## 🧱 Workbook Structure
| Sheet | Purpose |
|---|---|
| **Data** | The raw orders table with helper columns (`Month`, `Operating Margin`) |
| **Pivot Tables** | 8 PivotTables that calculate every KPI and chart source |
| **Dashboard** | The final interactive report (KPI cards, charts, slicers) |

## 📊 Pivot Tables
All PivotTables read from the same data table, so a single refresh updates everything.

<img width="781" height="281" alt="Screenshot 2026-11-27 225439" src="https://github.com/user-attachments/assets/ae4a1505-3c02-4d88-b8c4-ac40ebb07c32" />
<img width="499" height="53" alt="Screenshot 2026-11-27 225246" src="https://github.com/user-attachments/assets/316c968b-8ab6-4eaf-993a-df67a9505ec6" />
<img width="666" height="136" alt="Screenshot 2026-11-27 183925" src="https://github.com/user-attachments/assets/8d6993db-5e4c-438e-8457-4105f05d6343" />


| # | PivotTable | Rows | Values | Used for |
|---|---|---|---|---|
| 1 | **KPI summary** | – | Sum of Revenue, Sum of Profit, Count of `Order_ID`, Sum of Units Sold, Profit Margin % | The 5 KPI cards |
| 2 | **Top 7 products by Revenue** | `Product_Name` | Sum of Revenue | Top-7 bar chart (Top 10/7 value filter, sorted descending) |
| 3 | **Bottom 7 products by Revenue** | `Product_Name` | Sum of Revenue | Bottom-7 bar chart (Bottom 7 filter, sorted) |
| 4 | **Payment Method** | `Payment_Method` | Sum of Revenue | Payment method column chart |
| 5 | **Store Type** | `Store_Type` | Sum of Revenue | Store type pie chart |
| 6 | **Categories** | `Category` | Sum of Revenue + **Profit Margin %** | Combo chart (columns + line) |
| 7 | **Region** | `Region` | Sum of Revenue | Region doughnut chart |
| 8 | **Month** | `Month` | Sum of Revenue | Monthly trend line chart |

**Calculated field – Profit Margin %**
```
Profit Margin % = Profit / Revenue
```
Created in *PivotTable Analyze → Fields, Items & Sets → Calculated Field*, so the margin is correct at every level (category, grand total, slicer selection) instead of averaging row-level margins.

**Steps to reproduce**
1. Select the data table → `Insert → PivotTable → Existing Worksheet` (sheet *Pivot Tables*).
2. Drag the fields to Rows / Values as listed above.
3. For Top/Bottom 7: `Row Labels ▾ → Value Filters → Top 10…` (set to Top 7, or Bottom 7) by Sum of Revenue.
4. Sort each table descending by revenue (months in calendar order).
5. Format values as currency / percentage and rename headers (e.g. `Total Revenue`).

## 🖥 Dashboard Build
<img width="1014" height="412" alt="adidas dashboard" src="https://github.com/user-attachments/assets/d0127e5f-ab00-4ab8-9fc2-405f7cc3c2b6" />


1. **Layout** – dark-blue title banner, a KPI strip on top, then a grid of white rounded "cards" for the charts, with a slicer panel on the right.
2. **KPI cards** – each value is pulled with `GETPIVOTDATA`, for example:
   ```excel
   =GETPIVOTDATA("Total Revenue",'Pivot Tables'!$A$1)
   =GETPIVOTDATA("Total Profit",'Pivot Tables'!$A$1)
   =GETPIVOTDATA("Number of Orders",'Pivot Tables'!$A$1)
   ```
   Icons (revenue, profit, orders, units sold, margin) sit beside each KPI.
3. **PivotCharts** (one per PivotTable, then moved to the Dashboard sheet with field buttons hidden):

| Visual | Chart type | Source |
|---|---|---|
| Store Type by Revenue | Pie | PivotTable 5 |
| Top 7 products by Revenue | Horizontal bar | PivotTable 2 |
| Categories: Revenue vs Profit Margin % | Combo (column + line on secondary axis) | PivotTable 6 |
| Sales by Region | Doughnut | PivotTable 7 |
| Bottom 7 products by Revenue | Horizontal bar | PivotTable 3 |
| Payment Method | Column | PivotTable 4 |
| Total Sales by Month | Smoothed line with markers (peak/low points highlighted) | PivotTable 8 |

4. **Slicers** – `Category`, `Store_Type` and `Product_Name`, connected to **all 8 PivotTables** through *Report Connections*, so one click filters every KPI and chart.
5. **Final polish** – gridlines and headings hidden, consistent Adidas-style blue / yellow palette, data labels in thousands (`K`), sheet protected from accidental edits.

## 💡 Key Insights
| Metric | Value |
|---|---|
| Total Revenue | **$287,378** |
| Total Profit | **$85,070** |
| Orders | **1,200** |
| Units Sold | **3,550** |
| Profit Margin | **29.6%** |

- 👟 **Footwear** brings the most revenue (**$179,006**, ~62%) with a 29.5% margin; **Accessories** are the smallest category but the most profitable relative to sales (**32.9%** margin); Apparel is lowest at 28.5%.
- 🏆 **Top product:** Predator Freak (~$31.6K), followed by Ultraboost Light and Primegreen Jacket. **Weakest:** Sports Bottle, Essentials Tee and Performance Socks.
- 🛒 **Online** is the leading channel (**46%**), followed by Retail (36%); Outlet (12%) and Wholesale (6%) are small.
- 🌍 **Egypt (30%)** and **Iraq (28%)** lead the regions, with Oman at 24%; KSA (12%) and Lebanon (6%) have clear growth potential.
- 💳 Revenue is spread evenly across payment methods; **PayPal** is first ($42.3K).
- 📅 Revenue peaks in **March and May (~$29.6K)** and drops to its lowest in **November ($16.1K)**.

## 🛠 Tools & Skills
- **Microsoft Excel** – PivotTables, Calculated Fields, PivotCharts, Slicers, `GETPIVOTDATA`, `TEXT`
- **Dashboard design** – KPI cards, layout, colour palette, interactivity
- **Data analysis** – revenue, profit & margin analysis across products, categories, regions and channels

## ▶️ How to Use
1. Download `Adidas-US-Interactive-Sales-Project.xlsx` from this repository.
2. Open it in Excel (desktop version recommended for slicers).
3. Go to the **Dashboard** sheet and use the slicers (Category, Store Type, Product) to filter the whole report.
4. After editing the data, press `Data → Refresh All`.

## 📁 Repository Structure
```
adidas-sales-profitability-dashboard/
├── Adidas-US-Interactive-Sales-Project.xlsx   # Data + Pivot Tables + Dashboard
├── README.md
└── assets/
    ├── adidas_dashboard.png                   # Final dashboard
    ├── pivot_tables_1.png                     # Pivot tables screenshots
    └── pivot_tables_2.png
```

---
⭐ If you like this project, give it a star!
