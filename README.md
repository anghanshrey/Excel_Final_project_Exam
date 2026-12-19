## 📌 Project Overview
An end-to-end **Executive Sales Analytics & Performance Dashboard** built in Microsoft Excel using a **1,000-row Sales Transaction Dataset**. Designed for the **Final Practical Exam**, this interactive multi-sheet workbook transforms raw, uncleaned sales records into executive-ready insights through systematic data preparation, dynamic lookup formulas, cross-tabulation pivot summaries, conditional formatting, and a 4-chart interactive dashboard.

---

## 📋 Exam Task Breakdown & Weightage

| Sr. No. | Task Description | Skills Tested | Time Estimate | Weightage | Target Worksheet |
| :---: | :--- | :--- | :---: | :---: | :--- |
| **1** | **Dataset Selection & Import** | Data import, Initial Cleaning | 15 Min | `5.00%` | `Raw_Data` |
| **2** | **Data Cleaning & Preparation** | Remove duplicates, Handle missing values, Format data types | 25 Min | `10.00%` | `Cleaned_Data` |
| **3** | **Create Pivot Tables** | Data Analysis, Summarization | 30 Min | `15.00%` | `Pivot_Analysis` |
| **4** | **Advanced Formulas** | VLOOKUP, INDEX-MATCH, IF conditions, nested functions | 35 Min | `15.00%` | `Advanced_Formulas` |
| **5** | **Data Visualization** | Charts, Conditional Formatting | 40 Min | `20.00%` | `Visualizations` |
| **6** | **Interactive Dashboard** | Slicers, Timeline, Dynamic ranges | 45 Min | `25.00%` | `Dashboard` |
| **7** | **Documentation** | Sheet organization, Naming conventions, Instructions | 20 Min | `10.00%` | `Documentation` |

---

## 🛠️ Data Cleaning & Preparation (ETL Workflow)
Raw transactional records (`1,000 rows`) required structured preprocessing before analysis:
1. **Removed Exact Duplicates:** Deduplicated repeated order entries, reducing the raw table from `1,000 rows` to `980 unique orders`.
2. **Standardized Text & Casing:** Applied `TRIM()` and `PROPER()` functions on `Region` values to eliminate leading/trailing spaces and inconsistent lowercase strings.
3. **Handled Missing Values:** Imputed missing `Quantity` records using the dataset median and filled missing `Discount_Rate` values with `0.0%`.
4. **Standardized Data Types:** Unified mixed text date formats (`DD/MM/YYYY` and `YYYY-MM-DD`) into ISO dates (`YYYY-MM-DD`) and formatted currency (`$#,##0.00`) and percentages (`0.0%`).
5. **Feature Engineering:** Created dynamic calculated columns for `Month_Num`, `Month_Name`, `Gross_Sales`, `Discount_Amount`, `Net_Revenue`, `Order_Tier`, and `Sales_Commission`.

---

## 🧮 Key Excel Formulas & Logic

```excel
// Dynamic Gross Sales, Discount & Net Revenue
=H2*I2
=M2*J2
=M2-N2

// Nested IF Order Tier Classification
=IF(O2>=3000, "Enterprise", IF(O2>=1000, "Mid-Market", "Standard"))

// Tiered Sales Commission Calculation
=IF(O2>=3000, O2*0.08, IF(O2>=1000, O2*0.05, O2*0.03))

// Error-Handled Order Lookups (VLOOKUP & INDEX-MATCH)
=IFERROR(VLOOKUP(B7, Cleaned_Data!A2:Q981, 5, FALSE), "Order Not Found")
=IFERROR(INDEX(Cleaned_Data!G2:G981, MATCH(B7, Cleaned_Data!A2:A981, 0)), "Order Not Found")

// Dynamic Dashboard KPI Filtering (SUMIFS & COUNTIFS)
=SUMIFS(Cleaned_Data!O2:O981, Cleaned_Data!C2:C981, IF(C5="All","*",C5), Cleaned_Data!F2:F981, IF(E5="All","*",E5))
```

* **Dynamic Lookups:** Built an interactive Order Lookup tool combining `VLOOKUP`, `INDEX-MATCH`, `IFERROR`, and `IF(AND(...))` rules to classify high-value regional priority orders.
* **Conditional Formatting:** Applied a dynamic **Color Scale** on monthly net revenue and **Positive/Negative Growth Rules** (`Green` / `Red`) on Month-over-Month (`MoM %`) performance.

---

## 💡 Key Analytical Highlights
* **Clean Executive Dashboard Layout:** Separated analytical summary tables onto `Pivot_Analysis` so the `Dashboard` displays a focused top KPI strip (`Total Net Revenue`, `Unique Orders`, `Units Sold`, `Avg Order Value`, `Total Commission`) alongside a **2×2 visual chart grid**.
* **Multi-Dimensional Visuals:**
  * **Net Revenue by Customer Segment** (Column Chart — dynamically linked to Region & Category filters)
  * **2025 Monthly Net Revenue Trajectory** (Line Chart tracking full-year revenue momentum)
  * **Net Revenue by Product Category** (Column Chart comparing Electronics, Furniture, Office Supplies, and Accessories)
  * **Net Revenue by Sales Representative** (Horizontal Bar Chart ranking sales rep performance)
* **Auditability & Reproducibility:** Every KPI, summary table, and chart updates automatically via live Excel formulas without manual recalculation.

---

## 📂 Repository Structure
* `ShreyAnghan_ExcelDashboard.xlsx` – Complete multi-sheet Excel practical exam workbook with cleaned data, formulas, pivot summaries, charts, and interactive dashboard.
* `sales_dataset.xlsx` – Raw 1,000-row sales dataset used as the primary input source.
* `dashboard_preview.png` – High-resolution screenshot of the final Excel Executive Dashboard.
* `README.md` – Project documentation, formula reference, and exam task mapping.

---

## 🚀 How to Use
1. Download `ShreyAnghan_ExcelDashboard.xlsx` from this repository.
2. Open the workbook in **Microsoft Excel** (Desktop or Excel 365).
3. Navigate to the **`Dashboard`** tab and use the interactive dropdown filters in **Row 5** (**Filter Region** in `C5` and **Filter Category** in `E5`) to slice KPI cards and charts dynamically.
4. Explore **`Cleaned_Data`**, **`Pivot_Analysis`**, **`Advanced_Formulas`**, and **`Visualizations`** to inspect underlying formulas and data transformations.

---

### 👤 Author
**Shrey Anghan**  
*Data Analyst | Python & SQL Developer | Excel & Power BI*  
🔗 GitHub: [@anghanshrey](https://github.com)  
📫 Connect with me on [LinkedIn](https://www.linkedin.com)
