# Sales Revenue Dashboard & KPI Tracker

An Excel-based sales analytics project for exploring revenue performance and comparing key metrics with targets.

![MIT License](https://img.shields.io/badge/License-MIT-yellow.svg)
![Platform: Microsoft Excel](https://img.shields.io/badge/Platform-Microsoft%20Excel-217346?logo=microsoftexcel&logoColor=white)

This repository contains an Excel dashboard project and screenshots. It has no automated build pipeline, so a build-status badge does not apply.

## Overview

The project is intended to turn sales transactions into an interactive view of revenue, orders, quantity, average order value, customers, and product or regional trends. Its KPI tracker is described as comparing actual results with targets. The project exists to make these sales measures easier to explore and to support business reporting from a single workbook.

**Repository limitation:** the committed `Sales_Revenue_KPI_Dashboard.xlsx` is currently only two bytes and is not a valid Excel workbook. The screenshots and the existing project description are present, but the workbook's sheets, formulas, queries, charts, and macros cannot be inspected or run from this file. Replace it with a valid workbook before following the workbook usage instructions below.

## Key features

The existing project description identifies these intended features; they cannot be independently verified until a valid workbook is available:

- KPI cards for revenue, orders, quantity, average order value, and customers.
- Interactive charts and slicers for exploring sales trends.
- A KPI tracker for actual-versus-target analysis, including variance and status formatting.
- A Power Query transformation pipeline and PivotTable-based analysis.
- A documented Office Script example for cleaning data and recalculating cost and profit fields.

## Technologies

- Microsoft Excel workbook format.
- Power Query (M), PivotTables, PivotCharts, and slicers, as described by the project.
- Office Scripts (TypeScript), represented by the script example in the original project documentation.
- Excel formulas including `GETPIVOTDATA`, `SUMIFS`, and `INDEX`/`MATCH`, as described by the project.

There are no Python or Node.js source projects or dependency manifests in this repository. No `requirements.txt` or `package.json` is needed. The earlier README also mentioned VBA; however, VBA cannot be embedded in an `.xlsx` file, and the current file is invalid, so that functionality is unverified.

## Project structure

```text
.
├── README.md
├── CONTRIBUTING.md
├── LICENSE
├── .gitignore
├── Sales_Revenue_KPI_Dashboard.xlsx  # Presently an invalid, 2-byte placeholder
├── Dashboard                         # Dashboard screenshot (PNG; extension omitted)
├── Data_Clean_Using_Ai               # Data-audit screenshot (PNG; extension omitted)
├── Power_Query_Use                   # Power Query screenshot (PNG; extension omitted)
├── Macros                             # Automation screenshot (PNG; extension omitted)
└── Column remove                     # Additional screenshot (PNG; extension omitted)
```

The repository is flat; it has no application source, test suite, or API implementation.

## Prerequisites

- Git, if cloning the repository.
- Microsoft Excel with Power Query and PivotTable support to work with a valid copy of the workbook.
- Excel for the web to run Office Scripts, if the final workbook uses the documented script.

## Installation

1. Clone the repository:

   ```bash
   git clone https://github.com/rosan2004/Sales-Revenue-Dashboard-with-KPI-Tracker-.git
   cd Sales-Revenue-Dashboard-with-KPI-Tracker-
   ```

2. Obtain or add a valid `Sales_Revenue_KPI_Dashboard.xlsx` workbook. The file currently in this repository cannot be opened as an Excel workbook.
3. Open the valid workbook in Microsoft Excel. Enable macros or scripts only if you trust and have reviewed the workbook's contents.

There are no package installation steps.

## Usage

Once a valid workbook is available:

1. Open `Sales_Revenue_KPI_Dashboard.xlsx` in Excel.
2. Select the **Dashboard** sheet.
3. Use the workbook's slicers to filter sales measures, if present.
4. Use the KPI tracker to compare actual values with targets, if present.
5. Refresh workbook data using Excel's refresh controls. Use a custom refresh button only if it exists in the validated workbook.

The workbook currently stored in the repository is not runnable. No application command or code API is provided.

The previous README included this Office Script as an example. Its logic is reproduced below and has not been validated because the workbook is unavailable. The comment documents the function without changing its behavior:

```typescript
/** Cleans the active worksheet's sales table and fills the documented cost and profit formulas. */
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
```

## Configuration and environment

There are no project-specific environment variables or configuration files. Data connections, refresh behavior, and workbook settings would be configured within a valid Excel workbook.

## Screenshots and demo

Screenshots currently available in the repository:

### Dashboard

![Sales dashboard screenshot](Dashboard)

### Data cleaning and Power Query

![Data quality review screenshot](Data_Clean_Using_Ai)

![Power Query screenshot](Power_Query_Use)

### Automation

![Automation screenshot](Macros)

These are static images, not a live demo. A valid workbook is needed for an interactive demonstration.

## API documentation

Not applicable. This is a spreadsheet project and does not expose an HTTP or programming API.

## Testing

There is no automated test suite or build command in the repository. After obtaining a valid workbook, verify that it opens in Excel, refreshes its data connections, updates its PivotTables/charts, and calculates KPI values as expected. Those checks cannot be performed against the current two-byte file.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for the fork, branch, commit, and pull request workflow.

## License

This project is distributed under the MIT License. See [LICENSE](LICENSE).

## Author and contact

Maintainer: [@rosan2004](https://github.com/rosan2004). For questions or suggestions, open a GitHub issue in this repository.
