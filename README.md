## Output Preview

The following screenshot shows an example of the processed news monitoring report produced by the automation.

![Daily News Monitoring Report Output](daily-news-monitoring-report-output.png)

# Daily News Monitoring Report Automation with Excel VBA

## Overview

This project demonstrates the automation of a daily news monitoring report preparation workflow using Microsoft Excel VBA.

The automation was developed to reduce repetitive manual data-processing tasks involved in transforming a raw system-exported dataset into a structured, client-ready news monitoring report.

The VBA automation streamlines the report preparation workflow through data cleaning, restructuring, transformation, sorting, hyperlink extraction, and formatting.

## Project Objectives

- Automate repetitive report preparation tasks in Excel.
- Transform raw exported data into a structured reporting format.
- Reduce manual processing time and repetitive operations.
- Improve consistency in report preparation.
- Simplify the daily news monitoring reporting workflow.

## Automation Workflow

The automation performs a series of data-processing and formatting operations, including:

- Detecting the dataset size.
- Formatting and structuring the source data.
- Removing unnecessary columns.
- Extracting hyperlink URLs from news title cells.
- Sorting records according to the report's requirements.
- Transforming media type values.
- Rearranging data into the required report structure.
- Generating coverage-week information.
- Calculating news item quantities.
- Applying formatting and conditional formatting.
- Adjusting column widths for readability.

## VBA Modules

The automation consists of two VBA modules:

| Module | Description |
|---|---|
| `Daily_News_Monitoring_Automation.bas` | Main VBA module containing the report automation workflow. |
| `HyperlinkFunctions.bas` | Supporting VBA module containing the custom `GetURL` function used to extract hyperlink addresses from cells. |

Both modules are required for the automation to function as intended.

## Technical Implementation

- **Microsoft Excel**
- **Visual Basic for Applications (VBA)**
- **Personal Macro Workbook (`PERSONAL.XLSB`)**

The automation was developed and executed through Excel's Personal Macro Workbook, allowing the macro to be used within the Excel environment.

The supporting `GetURL` function is used to retrieve hyperlink addresses from news title cells.

## Repository Contents

```text
Daily_News_Monitoring_Report_Automation_with_Excel_VBA/
│
├── Daily_News_Monitoring_Automation.bas
├── HyperlinkFunctions.bas
└── README.md
```

## Using the VBA Modules

1. Open Microsoft Excel.
2. Press `Alt + F11` to open the Visual Basic Editor.
3. Import the VBA modules into the appropriate VBA project.
4. Ensure the supporting `GetURL` function is available in the required workbook context.
5. Run the `Mobile_Handset_Report` macro on the appropriate source dataset.

The macro relies on its supporting hyperlink function and the relevant Excel workbook and worksheet context.

## Project Purpose

This repository showcases an Excel VBA automation solution developed to streamline a repetitive news monitoring report preparation process and demonstrate practical application of VBA for data processing and reporting automation.

---

**Note:** This repository contains the original VBA source code used in the automation. The code is shared for portfolio and demonstration purposes.
