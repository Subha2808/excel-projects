Sales Revenue Dashboard with KPI Tracker (Advanced Excel Project)
An interactive Excel dashboard that analyses 500 sample sales orders (Jan–Dec 2026) across 4 regions, 4 categories and 8 salespeople.
Features
Region and Category dropdown filters (Data Validation) that drive every KPI and chart
6 KPI cards: Revenue, Profit, Profit Margin, Orders, Average Order Value, Target Achieved %
5 charts: Monthly Revenue vs Target, Revenue by Region, Category Share, Top 5 Products, Salesperson vs Target
Target tracking with Conditional Formatting; auto-updating Key Insights
VBA macros: RefreshDashboard, ClearFilters, ExportDashboardPDF, AddNewOrder
Workbook Sheets
Sheet	Purpose
Dashboard	KPIs, filters, charts, insights
Raw_Data	500 orders + calculated Revenue, Cost, Profit, Margin
Calculations	SUMIFS / COUNTIFS / INDEX-MATCH / RANK helper tables
Targets	Monthly regional targets and annual salesperson targets (inputs)
Macros_Info	VBA source code and setup steps
Excel Functions Used
SUMIFS, COUNTIFS, IF, IFERROR, INDEX, MATCH, RANK, SUM, COUNTIF, MONTH, TEXT
How to Use
Open `Sales\_Revenue\_Dashboard\_KPI\_Tracker.xlsx` (or the .xlsm after importing `DashboardMacros.bas`).
Choose a Region / Category in the yellow cells on the Dashboard.
Edit targets on the Targets sheet or add orders to Raw_Data.
Files
`Sales\_Revenue\_Dashboard\_KPI\_Tracker.xlsx` – workbook
`DashboardMacros.bas` – VBA macros
`Dashboard\_Screenshot.png` – dashboard screenshot
`Advanced\_Excel\_Project\_Report.docx` – project report
Note: all data is sample data created for learning purposes.
