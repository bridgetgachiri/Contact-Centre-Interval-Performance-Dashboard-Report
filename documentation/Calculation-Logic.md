
# Calculation Logic – Contact Centre Interval Performance Dashboard

## 1. Overview

This document explains the calculation methodology used in the Excel-based contact centre reporting solution.

The workbook consolidates contact demand, forecast, handling time, service-level performance and workforce information into an hourly reporting view.

The solution uses Excel formulas to retrieve, filter, aggregate and calculate operational metrics from multiple source worksheets.

The same calculation methodology is applied across the three language-specific dashboards:

- Philippines (PH)
- Malaysia (MY)
- Singapore (SG)

The formulas use the relevant language criteria when retrieving and aggregating data for each reporting view.

The portfolio workbook uses synthetic data for demonstration purposes.

---

## 2. Reporting Structure

The reporting solution uses information from multiple source worksheets:

| Source worksheet | Purpose |
|---|---|
| Call Raw Data | Contains individual contact records and contact-handling information. |
| Forecast | Contains forecast contact volumes at 30-minute intervals. |
| Attendance Sheet | Contains workforce attendance information. |
| Interval-wise HC Req | Contains calculated staffing requirements at 30-minute intervals. |
| Dates | Supports the reporting date selection and date references. |

The dashboard retrieves the relevant information using the selected reporting date, interval and language.

---

## 3. Hourly Aggregation Methodology

The source data is recorded at 30-minute intervals, while the dashboard presents results in hourly intervals.

The hourly reporting structure combines the two corresponding half-hour intervals.

However, not every metric can be aggregated using the same method.

The calculation approach depends on the nature of the metric:

| Data type | Aggregation method |
|---|---|
| Contact volumes | Sum the two half-hour intervals. |
| Average handling time | Calculate from the underlying contact records. |
| Service level | Divide total contacts meeting the threshold by total offered contacts. |
| Staffing requirement | Average the two corresponding half-hour staffing requirements. |

Using the appropriate aggregation method helps maintain the accuracy and meaning of each operational metric.

---

## 4. Metric Calculations

### 4.1 Forecast

**Purpose:** Measures the expected number of contacts for each reporting interval.

The source forecast is recorded in 30-minute intervals. The dashboard consolidates the two corresponding half-hour forecast values to produce an hourly forecast.

**Calculation:**

Hourly Forecast = First 30-Minute Forecast + Second 30-Minute Forecast

**Excel functions used:**
- SUMPRODUCT
- INDEX
- MATCH

**Implementation approach:**

INDEX and MATCH retrieve the forecast values associated with the selected reporting date.

SUMPRODUCT supports the interval-based aggregation of the two corresponding half-hour forecast values.

**Operational relevance:**

Forecast provides the expected demand baseline against which actual offered contacts are compared.

### 4.2 Offered Contacts

**Purpose:** Measures the actual number of contacts offered during the reporting interval.

The dashboard retrieves contact volumes from the raw contact data using multiple criteria.

These criteria include:
- Selected language or operation.
- Selected reporting date.
- Relevant reporting interval.

**Excel function used:**
- SUMIFS

**Calculation:**

Hourly Offered = Total qualifying contacts offered during the hour

**Operational relevance:**

Offered contacts represent actual demand entering the operation.

Comparing offered contacts against forecast helps identify periods where actual demand is higher or lower than expected.

### 4.3 Offered-to-Forecast Ratio (O2F)

**Purpose:** Measures actual offered demand against forecast demand.

**Calculation:**

O2F = Offered Contacts / Forecast Contacts

**Excel logic:**

```excel
=Offered/Forecast
```

**Interpretation:**

- Above 100%: Actual demand exceeded forecast.
- At 100%: Actual demand matched forecast.
- Below 100%: Actual demand was below forecast.

**Operational relevance:**

A higher O2F ratio may indicate that more contacts entered the operation than expected, potentially creating additional pressure on staffing and service levels.

### 4.4 Average Handling Time (AHT)

**Purpose:** Measures the average time spent handling a contact.

AHT is calculated using the underlying contact records rather than simply averaging the two half-hour AHT results.

**Excel function used:**
- AVERAGEIFS

**Calculation:**

AHT = Total Handling Time / Number of Qualifying Contacts

The calculation filters the underlying records using the selected reporting date, interval and language.

The source handling-time values are stored in seconds. The workbook converts the calculated result into Excel's time representation by dividing by 86,400.

**Excel conversion:**

```excel
=AVERAGEIFS(HandlingTimeRange,CriteriaRange1,Criteria1,
CriteriaRange2,Criteria2,CriteriaRange3,Criteria3)/86400
```

The result can then be displayed using an appropriate time format.

**Operational relevance:**

Higher AHT means agents spend more time handling each contact on average. This can reduce available capacity and contribute to service-level pressure when demand is high.

### 4.5 AHT Ratio

**Purpose:** Compares actual average handling time against the established AHT target.

**Calculation:**

AHT Ratio = Actual AHT / Target AHT

**Excel logic:**

```excel
=Actual_AHT/Target_AHT
```

**Interpretation:**

- Above 100%: Actual AHT is higher than target.
- At 100%: Actual AHT matches target.
- Below 100%: Actual AHT is lower than target.

**Operational relevance:**

The ratio provides a quick indication of handling-time performance against the operational target.

### 4.6 Answered Percentage

**Purpose:** Measures the proportion of offered contacts that were answered.

The dashboard aggregates answered contacts from the underlying contact data and compares them against total offered contacts.

**Excel function used:**
- SUMIFS

**Calculation:**

Answered % = Total Answered Contacts / Total Offered Contacts

**Operational relevance:**

This metric provides visibility into the proportion of incoming demand successfully answered during the reporting interval.

### 4.7 30-Second Service Level (30s SL)

**Purpose:** Measures the percentage of offered contacts answered within the 30-second service-level threshold.

The dashboard retrieves the number of contacts meeting the 30-second threshold and compares this against total offered contacts.

**Excel function used:**
- SUMIFS

**Calculation:**

30s SL = Contacts Answered Within 30 Seconds / Total Offered Contacts

**Operational relevance:**

Service level is a key indicator of customer accessibility and operational responsiveness.

When service level deteriorates, reviewing offered demand, AHT and workforce coverage together can help identify possible contributing factors.

### 4.8 Required Headcount

**Purpose:** Provides the hourly staffing requirement based on the two corresponding 30-minute staffing intervals.

The source headcount requirements are stored at 30-minute intervals.

The dashboard retrieves the two corresponding values using date and interval matching.

**Excel functions used:**
- INDEX
- MATCH
- AVERAGE

**Calculation:**

Hourly Required HC = (First 30-Minute HC Requirement + Second 30-Minute HC Requirement) / 2

**Operational relevance:**

The hourly staffing requirement provides a reference point for evaluating workforce coverage.

It can be compared against scheduled and present headcount to identify potential staffing gaps.

---

## 5. Workforce Coverage Metrics

The dashboard also includes:

- Scheduled Headcount
- Present Headcount

These metrics provide additional workforce visibility alongside the calculated staffing requirement.

The three measures support the following comparisons:

| Comparison | Operational question |
|---|---|
| Required vs Scheduled | Has the operation scheduled enough agents to meet the staffing requirement? |
| Required vs Present | Does the actual workforce available meet the staffing requirement? |
| Scheduled vs Present | Is there a difference between planned staffing and actual attendance? |

These comparisons help identify potential coverage gaps and provide context when investigating service-level performance.

---

## 6. Excel Functions and Their Applications

The reporting solution uses several Excel functions to retrieve, aggregate and calculate operational information.

| Excel function | Application in the workbook |
|---|---|
| INDEX | Retrieves values from specified source-data ranges. |
| MATCH | Identifies the relevant date or interval position in a source range. |
| SUMIFS | Aggregates values based on multiple reporting criteria. |
| AVERAGEIFS | Calculates average handling time using filtered contact records. |
| COUNTIFS | Counts records meeting multiple conditions. |
| IF | Applies conditional reporting logic. |
| SUMPRODUCT | Supports conditional and interval-based forecast aggregation. |
| AVERAGE | Calculates the hourly average of the two corresponding half-hour staffing requirements. |

The combination of these functions allows the dashboard to retrieve and calculate reporting metrics dynamically without manually consolidating each reporting interval.

---

## 7. Reporting Controls and Dynamic Data Retrieval

The dashboard uses a date selector to control the reporting period.

When the selected date changes, the formulas retrieve the corresponding information from the source worksheets.

The language-specific reporting views use the same calculation methodology while applying the appropriate language criteria.

This structure supports consistent reporting across PH, MY and SG.

---

## 8. Business Application of the Calculations

The value of the reporting solution comes from reviewing the metrics together rather than interpreting each KPI in isolation.

For example:

**Scenario 1: Actual demand exceeds forecast**

When O2F is above 100%, actual contact demand is higher than expected. This may require closer monitoring of staffing coverage and service-level performance.

**Scenario 2: AHT is above target**

When AHT exceeds the target, agents may spend longer handling each contact. This can affect the number of contacts the operation can manage with its available workforce.

**Scenario 3: Present headcount is below required headcount**

A difference between required and present staffing may indicate a coverage gap. This provides a reason to investigate attendance, staffing availability and intraday resource allocation.

**Scenario 4: Service level deteriorates**

Reviewing service level alongside offered demand, AHT and workforce coverage helps provide a more complete picture of the operational conditions contributing to performance.

These examples demonstrate how the dashboard connects performance reporting with workforce management decisions.

---

## 9. Data Integrity and Validation

The calculations are designed to use the appropriate source data and aggregation method for each metric.

Validation should include:

- Confirming that the selected reporting date retrieves the correct source data.
- Checking that PH, MY and SG dashboards apply the correct language criteria.
- Reconciling hourly forecast values against their two source intervals.
- Reconciling offered contact volumes against the underlying contact records.
- Checking AHT against the filtered contact records.
- Confirming that service-level calculations use the correct numerator and offered-contact denominator.
- Comparing hourly headcount requirements with the corresponding half-hour source values.

These checks help establish confidence in the reporting output and reduce the risk of misleading operational conclusions.

---

## 10. Conclusion

This Excel reporting solution demonstrates how multiple operational data sources can be consolidated into a structured, date-driven reporting framework.

By applying appropriate calculation methods to contact volumes, handling time, service level and staffing requirements, the dashboard provides a more complete view of contact centre performance.

The project demonstrates practical application of Excel formulas, multi-criteria data retrieval, interval-based aggregation and operational reporting within a workforce management environment.

