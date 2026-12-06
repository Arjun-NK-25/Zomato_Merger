# Zomato Historical Data Merger — Google Apps Script

A Google Apps Script (code.gs) tool that merges historical Zomato order exports (CSV, Excel, or Google Sheets) from a Google Drive folder into a single spreadsheet, then builds data-quality, dashboard, and analysis sheets on top of the merged data.

## Features

* **Merger sidebar** (`Open Merger`) — paste a Google Drive folder link, pick source files and columns, and merge them into a new or existing spreadsheet tab. A `Source File` column is appended to every row for lineage tracking.
* **Data Quality Report** — per-column profile of the merged data: total/non-empty/empty rows, empty %, unique values, duplicates, and inferred data type.
* **Management Dashboard** — KPI cards (Total Orders, Total Revenue, Average Order Value, Average Rating, Cancellation/Rejection Rate) plus breakdown tables and charts by Year, Order Status, City, Top 10 Restaurants, and Source File.
* **Year-wise Analysis** — orders, revenue, AOV, cancelled/rejected count, and cancellation rate per year.
* **Interactive Analysis** — filter KPIs by Year, City, Order Status, and Source File; results refresh automatically via an `onEdit` installable trigger installed on external spreadsheets.
* **Restaurant Analysis** — top-restaurant performance view.

## Menu

Once installed, the spreadsheet gets a **Zomato Merger** menu:

| Menu item | Action |
| --- | --- |
| Open Merger | Opens the merge sidebar UI |
| Create Data Quality Report | Profiles every column of the merged data |
| Create Dashboard | Builds the KPI dashboard with charts |
| Create Year-wise Analysis | Builds per-year performance stats |
| Create Analysis Sheet | Builds the interactive filterable analysis (installs the onEdit trigger) |
| Create Restaurant Analysis | Builds the top-restaurant analysis |
| Refresh Analysis KPIs | Manual fallback to recompute the analysis KPIs |

## Screenshots

*(Add your screenshots to an `images/` folder in this repo, then update the links below.)*

### Merger Sidebar

![Merger Sidebar](images/merger-sidebar.png)

*Select a Drive folder, pick source files and columns, and merge into a new or existing spreadsheet.*

### Management Dashboard

![Dashboard KPIs](images/dashboard.png)

*KPI cards (Total Orders, Revenue, AOV, Average Rating, Cancellation Rate) with Year / Status / City / Restaurant breakdowns and charts.*

### Data Quality Report

![Data Quality Report](images/data-quality-report.png)

*Per-column profiling: empty %, unique values, duplicates, and inferred data types.*

### Interactive Analysis

![Interactive Analysis](images/interactive-analysis.png)

*Filter KPIs by Year, City, Order Status, and Source File — results refresh automatically via the onEdit trigger.*

## Prerequisites

* A Google account with access to the source files in Google Drive.
* The **Google Drive API (Advanced Drive Service)** must be enabled in the Apps Script project — it is used to convert `.xlsx` files temporarily for reading.
* An `Index.html` file in the Apps Script project for the sidebar UI (`HtmlService.createHtmlOutputFromFile('Index')`).

## Installation

1. Open your Google Sheet and go to **Extensions → Apps Script**.
2. Copy the contents of `Zomato_Merger_Corrected.gs` into the script editor (as `Code.gs`).
3. In the Apps Script editor, enable the **Drive API** under **Services (+)** → *Advanced Google Services*.
4. Add the `Index.html` sidebar file if you don't have it yet.
5. Reload the spreadsheet — the **Zomato Merger** menu appears.

## Expected Merged Data Columns

The dashboard and analyses rely on these headers (case/whitespace-insensitive):

`Order ID`, `Order Placed at`, `Order Status`, `City`, `Total`, `Rating`, `Restaurant ID`

Missing selected columns in a source file are filled with blank values; duplicate headers block the merge.

## Notes

* Excel files are converted to a temporary Google Sheet for reading, then the temp file is deleted.
* Currency symbols (₹/$/€/£) and thousands separators are stripped when parsing numeric fields.
* The `Refresh Analysis KPIs` menu item doubles as a manual fallback if the onEdit trigger is unavailable.

## License

For personal/portfolio use.
