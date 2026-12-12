📊 Sales Revenue Dashboard & KPI Tracker

An interactive, dynamic Microsoft Excel dashboard designed to analyze sales performance, track key revenue metrics, and visualize regional and product-level trends.

![Dashboard Preview](Dashboard)

## 📌 Project Overview
This project transforms raw transactional data into a clean, star-schema data model using Power Query. It features a single-screen presentation layer with custom KPI cards, dynamic charts, and interactive slicers, alongside a dedicated KPI tracking sheet for target vs. actual analysis.

- **Tools Used:** Microsoft Excel (Power Query, Power Pivot, PivotTables, VBA)
- **Data Size:** 500+ sales transactions, 100 customers, 50 products.
- **Data Source:** Synthetic/Educational dataset (no real PII).

## ✨ Key Features
- **Power Query Data Pipeline:** Cleaned and transformed raw data, generated custom columns (Cost, Sales, Profit, Quarter, Month), and structured dimensions.
- **Interactive Dashboard:** A completely custom UI/UX built inside Excel. Includes 5 KPI cards (Revenue, Orders, Quantity, AOV, Customers), 8 dynamic charts, and connected slicers.
- **KPI Tracker Sheet:** Compares Actual performance against business Targets, calculating variance and using conditional formatting (RAG status) to highlight underperforming metrics.
- **VBA Automation:** A custom macro bound to a "Refresh" button allows users to update the entire dashboard with one click.

## 📂 Workbook Structure
| Sheet Name | Purpose |
| :--- | :--- |
| `Dashboard` | The main presentation layer with KPI cards, charts, and slicers. |
| `KPI Tracker` | Actual vs. Target comparisons with RAG (Red/Amber/Green) status. |
| `Pivot Table` | The analytical engine containing all source PivotTables and Charts. |
| `Clean Data` | The core Fact Table processed and enriched via Power Query. |
| `Customer Details` | Customer dimension table (ID, Name, Region). |
| `Product Details` | Product dimension table (ID, Category, Unit Price). |
| `Raw_data` | Untouched raw data source. |

## 🧮 Formulas & Functions Used
To ensure data integrity and dynamic reporting, the workbook utilizes:
 **Power Query M:** For data ingestion and transformation (`Table.Distinct`, `Table.AddColumn`).
 **`GETPIVOTDATA`:** To link the KPI Cards directly to the PivotTables.
 **`SUMIFS` / `INDEX-MATCH`:** For cross-referencing dimension tables.
 **Advanced Formatting:** `TEXT()`, `ROUNDUP()`, and custom number formatting for financial metrics.
 **VBA (`ThisWorkbook.RefreshAll`):** To automate data refreshing.
  
## 🛠️ Data Cleaning & Transformation Pipeline

Data integrity was a priority for this project. The raw dataset contained anomalies, including missing values, duplicates, and nulls, which caused initial discrepancies in revenue totals. 

To ensure 100% accuracy, the following pipeline was implemented:

 **1. AI-Assisted Data Auditing (GPT for Excel)**
 Utilized the **GPT for Excel** add-in to scan the raw dataset for data quality issues.
 The AI successfully flagged **13 blank cells** in critical columns (such as `Customer ID`) and identified anomalies in the transaction sequence.
Data_Clean_Using_Ai![Preview](Data_Clean_Using_Ai)
**2. Power Query ETL (Extract, Transform, Load)**
The raw data was ingested into **Power Query** where the following cleaning steps were applied:
 **Removed Duplicates:** Identified and removed 6 duplicate transaction records.
 **Handled Nulls:** Applied a "Remove Empty" filter on the `Order ID` column to drop incomplete records (e.g., transaction `ORD00013` which had a `null` customer).
 **Result:** The dataset was successfully standardized to exactly **500 clean, unique transaction rows**, ensuring all PivotTables and KPI cards reconcile perfectly to the final revenue total.
   Power Query Use![Preview](Power_Query_Use)
   
   ## ⚙️ Automation & Macros

The workbook features a fully automated data-cleaning pipeline triggered by a custom UI button, ensuring that the dashboard is always working with 100% clean data.

### 1. One-Click Data Cleaning (Office Scripts)
A custom red **"Clean Data"** button is bound to an Office Script (TypeScript). When clicked, it automatically executes the following ETL (Extract, Transform, Load) steps on the raw data:
 Removes duplicate `Order ID` records from the `Raw_data` table.
 Recalculates the `Cost Price` (`=M2/J2`).
 Recalculates `Total Cost` and auto-fills it down the column.
 Recalculates `Profit` (`=N2-M2`).

**The Office Script Code:**
typescript
function main(workbook: ExcelScript.Workbook) {
	let selectedSheet = workbook.getActiveWorksheet();
	// Set range B1 on selectedSheet
	selectedSheet.getRange("B1").setValue("Order Date");
	let raw_data = workbook.getTable("Raw_data");
	// Remove duplicates from table raw_data
	raw_data.getRange().removeDuplicates([0], true);
	// Set range K2 on selectedSheet
	selectedSheet.getRange("K2").setFormula("=M2/J2");
	// Set range N2 on selectedSheet
	selectedSheet.getRange("N2").setFormula("=L2*J2");
	// Auto fill range
	selectedSheet.getRange("N2").autoFill("N2:N498", ExcelScript.AutoFillType.fillDefault);
	// Set range O2 on selectedSheet
	selectedSheet.getRange("O2").setFormula("=N2-M2");
}  
Automation![Preview](Micro)
🚀 How to Use
1. Download the **"Sales_Revenue_KPI_Dashboard.xlsx"** file from this repository.
2. Open it in Microsoft Excel (Windows is recommended for full VBA support).
3. If prompted, click **"Enable Content"** or **"Enable Macros"** at the top.
4. Go to the **Dashboard** tab.
5. Use the **Month**, **Item Category**, and **Region** slicers to filter all charts and KPIs dynamically.
6. Click the **"🔄 Refresh Data"** button to trigger the VBA macro and update the workbook.

## 📈 Key Insights Extracted
 **Regional Dominance:** The East region generates the highest sales (₹407K) and profit (₹137K).
 **Product Performance:** Chairs are the top-selling category by both revenue and volume, while USB Drives generate strong margins.
 **Customer Concentration:** The top 5 customers (Vivian, Alaia, Harold, Maria, Aurora) account for over ₹120K in revenue.

## 📜 License
This project is open-source and available under the MIT License. Data is synthetic and intended for portfolio/educational purposes only.
