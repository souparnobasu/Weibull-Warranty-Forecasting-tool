# Weibull Warranty Forecasting Tool

An automated Excel & VBA reliability engineering tool for forecasting long-term field failures (up to 7-year / 84-month horizons) using **Nevada Chart cohort matrices** and **2-Parameter / Mixed Weibull modeling**.

## Key Features
* **Nevada Chart Cohort Modeling:** Organizes production batches and field-failure counts over time to handle right-censored warranty data.
* **2-Parameter & Mixed Weibull Analysis:** Separates early-life vs. wear-out failure modes using nonlinear optimization (Excel Solver GRG Nonlinear) to estimate shape ($\beta$) and scale ($\eta$) parameters.
* **Action-Effectiveness Validation:** Compares pre- and post-countermeasure cohorts to evaluate reliability shifts and expected warranty reductions.
* **Automated Workflow:** VBA scripts streamline data processing and solver runs, reducing manual spreadsheet effort.

## Repository Contents
* `Mixed_Weibull_Template-v2.xlsm` – Macro-enabled Excel workbook template.
* `VBA Source Code.txt` – Exported VBA source code for review without downloading Excel.

## How to Use
1. Download `Mixed_Weibull_Template-v2.xlsm`.
2. Open it in Microsoft Excel and **Enable Macros**.
3. Ensure the **Solver Add-in** is enabled (`File > Options > Add-ins > Excel Add-ins > Go > Solver Add-in`).
4. Enter your cohort / failure data into the input sheet and run the macro.

## Disclaimer
All sample data included in this template is **synthetic** and provided strictly for demonstration purposes.
