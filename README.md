
# Contact Centre Interval Performance Dashboard Report| Excel

## 1. Project Overview

This project demonstrates the development of an Excel-based contact centre reporting solution designed to improve visibility into operational performance, contact demand and workforce coverage.

The reporting approach was informed by an operational challenge encountered while supporting a multi-language contact centre environment. Performance information was spread across different data sources, making it difficult to consolidate operational results, investigate service-level performance and provide management with a clear picture of what was happening throughout the day.

To address this challenge, I developed a formula-driven reporting framework that brings together contact volumes, forecast data, service-level performance and workforce requirements into a consolidated hourly dashboard.


The workbook contains three language-specific reporting views:

- Philippines (PH)
- Malaysia (MY)
- Singapore (SG)

Each dashboard follows the same reporting structure, with formulas referencing the relevant language-specific data.

The portfolio version uses regenerated, synthetic data to demonstrate the reporting methodology while protecting confidential client and customer information.

## Access the Project

**[View the Excel Dashboard Workbook](https://1drv.ms/x/c/81618CF7E005D48B/IQAy69Q8f32sRpLSoAZVDgCtAQX-MimJJbmowp39CNcJzho?e=62zKI6)**

The workbook contains three language-specific reporting dashboards (PH, MY and SG), together with supporting source-data worksheets and Excel calculations.

The portfolio version uses synthetic data and is shared for demonstration purposes.

## 2. Business Problem

Contact centre operations generate large volumes of information across different reporting sources. When these sources are not consolidated, it becomes difficult for operations and workforce management teams to understand the relationship between demand, service performance and staffing.

The key challenges addressed by this project included:

- **Fragmented operational data:** Contact volumes, forecasts, attendance and staffing requirements were maintained in separate data sources.
- **Limited performance visibility:** Individual KPI results did not always provide enough context to explain why service levels were missed.
- **Staffing visibility:** Comparing required headcount against scheduled and present agents was necessary to identify potential coverage gaps.
- **Different reporting intervals:** Source information was recorded in 30-minute intervals, while operational reporting required an hourly view.
- **Multi-language reporting:** PH, MY and SG operations required separate reporting views while maintaining a consistent reporting structure.

The objective was to move beyond reporting what happened and make it easier to understand the operational factors influencing performance.

## 3. Business Questions

The dashboard was designed to help answer the following operational questions:

1. How does actual contact demand compare with forecast?
2. Which intervals experience the highest contact volumes?
3. Is handling time performing within the expected target?
4. How does contact demand affect service-level performance?
5. Does the required headcount align with scheduled and present staffing?
6. Are there potential staffing gaps that require operational attention?
7. Which intervals require closer monitoring when planning breaks and managing workforce coverage?

## 4. The Solution

I developed a formula-driven Excel reporting framework consisting of source-data worksheets and three language-specific dashboard views.

### 4.1 Consolidated Data Structure

The workbook brings together information from multiple source worksheets, including:

- Raw contact records
- Attendance information
- Contact forecasts
- Interval-wise headcount requirements
- Reporting dates

This structure allows the dashboard to retrieve and calculate the relevant information without manually searching through individual source datasets.

### 4.2 Three Language-Specific Dashboards

The workbook contains separate reporting views for PH, MY and SG.

Although each dashboard uses the same layout and calculation methodology, the formulas reference the relevant language when retrieving and aggregating data.

This provides consistency across the three operations while allowing each language to be reviewed independently.

### 4.3 Dynamic Date Selection

A date selector controls the reporting period displayed on the dashboard.

When a different date is selected, the formulas retrieve the corresponding forecast, contact performance and staffing information from the source worksheets.

This reduces manual data manipulation and allows users to review different reporting dates using the same dashboard structure.

### 4.4 Hourly Performance Reporting

The original source data is recorded in 30-minute intervals. The dashboard consolidates this information into hourly reporting intervals.

The reporting view includes:

| Metric | Description |
|---|---|
| Forecast | Expected contact volume |
| Offered | Actual contacts offered |
| O2F | Offered-to-forecast ratio |
| AHT | Average handling time |
| AHT Ratio | Actual AHT compared with the target |
| Answered % | Percentage of offered contacts answered |
| 30s SL | Percentage of offered contacts answered within 30 seconds |
| HC Required | Calculated staffing requirement |
| Scheduled | Number of agents scheduled |
| Present | Number of agents present |

The combined view makes it easier to review contact demand, operational performance and workforce coverage within the same reporting interval.

## 5. Tools & Methods

**Tools used:**
- Microsoft Excel
- Excel formulas and functions
- Data validation
- Multi-worksheet data referencing
- Operational reporting and workforce analysis

## Supporting Documentation

- [Calculation Logic](documentation/Calculation-Logic.md) – Explanation of the Excel formulas, metric definitions and hourly aggregation methodology.

**Excel functions used:**

| Function | Application |
|---|---|
| INDEX | Retrieves values from specific source-data ranges |
| MATCH | Identifies the relevant date, interval or reporting criteria |
| SUMIFS | Aggregates contact volumes and other values using multiple conditions |
| AVERAGEIFS | Calculates average handling time for filtered contact records |
| COUNTIFS | Counts records meeting multiple criteria |
| IF | Applies conditional reporting logic |
| SUMPRODUCT | Supports interval-based aggregation and conditional calculations |


## 6. Reporting Logic & Business Calculations

An important part of the solution was ensuring that each metric was aggregated using an appropriate calculation method when converting 30-minute source data into hourly reporting.

| Metric | Calculation approach |
|---|---|
| Forecast | Sum of the two corresponding 30-minute forecast intervals |
| Offered | Total contacts offered during the hour |
| O2F | Offered ÷ Forecast |
| AHT | Average handling time calculated from the underlying contact records |
| AHT Ratio | Actual AHT ÷ Target AHT |
| Answered % | Answered contacts ÷ Offered contacts |
| 30s SL | Contacts answered within 30 seconds ÷ Offered contacts |
| HC Required | Average of the two corresponding 30-minute staffing requirements |

Different metrics require different aggregation methods.

For example, contact volumes are summed to produce an hourly total. However, AHT is calculated from the underlying contact records rather than simply averaging two half-hour AHT figures.

Similarly, hourly service level is calculated using the total number of contacts answered within the service-level threshold divided by total offered contacts.

This approach helps preserve the meaning of the underlying operational metrics.

## 7. Dashboard Preview

The workbook contains three reporting views built around the same dashboard structure.

### Philippines (PH)

![Philippines Dashboard](images/PH-Dashboard.png)

### Malaysia (MY)

![Malaysia Dashboard](images/MY-Dashboard.png)

### Singapore (SG)

![Singapore Dashboard](images/SG-Dashboard.png)

## 8. Operational Value & Business Interpretation

The dashboard connects contact centre performance indicators with workforce information, helping operations teams investigate the factors behind performance results.

Some examples of how the reporting can support operational decisions include:

**Demand and forecast monitoring**

Comparing offered contacts against forecast helps identify intervals where actual demand exceeds expected volumes. Higher-than-forecast demand may require closer monitoring of staffing and service-level performance.

**Service-level investigation**

Reviewing service level alongside offered contacts and AHT provides additional context when investigating performance deterioration. Increased demand, longer handling times and insufficient staffing can all contribute to service-level pressure.

**Workforce coverage**

Comparing required headcount against scheduled and present agents helps highlight potential staffing gaps.

**Break planning and intraday decisions**

The hourly staffing view provides useful context when planning breaks and managing agent availability, helping operations teams consider coverage requirements before making intraday adjustments.

The overall value of the solution is its ability to bring separate operational indicators into one reporting view, making performance easier to monitor and investigate.

## 9. Repository Contents

| File / Folder | Description |
|---|---|
| Excel Dashboard Workbook | Formula-driven reporting solution containing the PH, MY and SG dashboards and supporting source worksheets |
| Dashboard Screenshots | Visual previews of the three language-specific reporting views |

## 10. Key Takeaway

This project demonstrates how Microsoft Excel can be used to develop a structured operational reporting solution that combines contact centre performance, demand forecasting and workforce information.

Beyond presenting operational KPIs, the dashboard provides a consolidated view that supports performance monitoring, staffing visibility and more informed intraday operational decisions.

It also demonstrates practical application of Excel formulas, multi-source data consolidation, interval-based calculations and business-focused reporting within a workforce management environment.
