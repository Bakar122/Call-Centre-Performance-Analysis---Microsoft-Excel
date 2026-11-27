# Call Centre Performance Analysis | Microsoft Excel

![Excel](https://img.shields.io/badge/Microsoft-Excel-217346)
![PivotTables](https://img.shields.io/badge/Excel-PivotTables-green)
![Operational Analysis](https://img.shields.io/badge/Analytics-Operational%20Analysis-blue)
![Customer Analytics](https://img.shields.io/badge/Analytics-Customer%20Analytics-orange)
![Dashboard](https://img.shields.io/badge/Reporting-Interactive%20Dashboard-purple)

## Project Overview

This project presents an interactive call centre performance dashboard developed using Microsoft Excel to investigate operational efficiency, customer satisfaction, representative performance and customer purchasing activity.

Using a dataset containing 1,000 call records, the project combines structured Excel tables, calculated fields, PivotTables, interactive slicers, conditional formatting and data visualisations to transform operational data into meaningful management information.

The dashboard enables stakeholders to monitor call volumes, identify demand patterns, evaluate customer satisfaction and compare individual representative performance.

The objective is to support operational planning, customer service improvements and data-driven performance management.

## Dashboard Preview

![Call Centre Performance Dashboard](Dashboard_Preview.png)

## Executive Summary

| Key Performance Indicator | Result |
|---|---:|
| Total Calls | 1,000 |
| Total Purchase Amount | 96,623 |
| Total Call Duration | 89,850 minutes |
| Average Call Duration | 89.85 minutes |
| Average Customer Satisfaction | 3.89/5 |
| Calls With Rounded Five-Star Ratings | 307 |
| Five-Star Rated Call Percentage | 30.70% |
| Average Purchase Amount per Call | 96.62 |
| Call Centre Representatives | 5 |
| Geographical Locations | 3 |
| Busiest Day | Saturday |
| Highest Call Volume Representative | R02 |
| Highest Purchase Amount Representative | R03 |

The analysis identifies variations in call demand across reporting periods, differences in representative performance and opportunities for further customer satisfaction analysis.

The headline metrics have been checked against the workbook's saved PivotTable results.

Monetary values are presented without a currency symbol because the original dashboard contains inconsistent pound and dollar formatting.

## Business Problem

Call centres require reliable performance reporting to understand customer demand, monitor service quality and evaluate representative productivity.

Without structured operational reporting, management may struggle to:

- Identify periods of increased call demand.
- Allocate staffing resources effectively.
- Monitor customer satisfaction.
- Evaluate representative performance.
- Investigate customer purchasing behaviour.
- Identify potential service quality issues.
- Compare operational performance across geographical locations.
- Recognise opportunities for customer experience improvements.

This project addresses these requirements through an interactive Excel-based performance reporting solution.

## Project Objectives

- Analyse overall call centre activity.
- Calculate operational and customer service KPIs.
- Evaluate customer satisfaction ratings.
- Identify monthly and daily call volume trends.
- Compare individual representative call volumes.
- Analyse purchase amounts by representative.
- Investigate customer demographic distributions.
- Evaluate customer purchasing activity across geographical locations.
- Develop reusable PivotTables and calculated columns.
- Implement interactive representative filtering.
- Present analytical findings through a consolidated dashboard.
- Generate actionable operational recommendations.

## Tools and Technologies

| Tool / Technique | Application |
|---|---|
| Microsoft Excel | Data analysis and dashboard development |
| Excel Tables | Structured data organisation |
| PivotTables | Multidimensional data aggregation |
| PivotCharts and Charts | Operational performance visualisation |
| Structured References | Maintainable Excel formulas |
| IF | Financial year classification |
| MONTH and YEAR | Date-based calculations |
| TEXT | Day-of-week extraction |
| IFS | Call duration categorisation |
| ROUND | Customer rating classification |
| Slicers | Interactive representative filtering |
| Conditional Formatting | Visual identification of performance differences |
| Data Bars | Customer purchasing comparisons |
| KPI Cards | Headline operational reporting |
| GitHub | Project documentation and version control |

## Dataset Overview

The project uses a call centre practice dataset supplied through Chandoo's Excel dashboard learning materials.

The dataset contains call-level information together with supporting customer demographic details.

### Dataset Characteristics

| Characteristic | Description |
|---|---|
| Call Records | 1,000 |
| Representatives | R01, R02, R03, R04 and R05 |
| Customer Locations | Cincinnati, Cleveland and Columbus |
| Customer Rating Scale | Up to five stars |
| Data Granularity | Individual call records |
| Supporting Data | Customer demographics |
| Source Format | Microsoft Excel |

### Call Data Dictionary

| Field | Description |
|---|---|
| Call Number | Unique call reference |
| Customer ID | Identifier associated with the customer |
| Duration | Recorded call duration |
| Representative | Representative handling the call |
| Date of Call | Date associated with the call |
| Purchase Amount | Monetary purchase value associated with the call |
| Satisfaction Rating | Recorded customer satisfaction score |

### Supporting Customer Fields

| Field | Description |
|---|---|
| Customer ID | Customer identifier |
| Gender | Customer gender classification |
| Age | Recorded customer age |
| City | Customer geographical location |

### Derived Analytical Fields

| Field | Purpose |
|---|---|
| FY | Financial year classification |
| Day of Week | Daily call volume analysis |
| Duration Bucket | Grouping calls by duration |
| Rating Rounded | Categorising satisfaction ratings |

These derived fields support consistent reporting across multiple analytical dimensions.

## Workbook Structure

| Worksheet | Function |
|---|---|
| Dashboard | Interactive operational performance reporting |
| Pivottables | Supporting aggregated calculations |
| Data | Call records, customer information and calculated fields |
| Assets | Supporting representative images and dashboard resources |

The separation of source data, analytical calculations and dashboard presentation improves workbook organisation and maintainability.

## Analytical Workflow

```mermaid
flowchart TD
    A[Call Centre Dataset] --> B[Structured Excel Tables]
    B --> C[Calculated Analytical Fields]
    C --> D[PivotTables]
    D --> E[Operational KPIs]
    D --> F[Performance Charts]
    D --> G[Customer Analysis]
    E --> H[Interactive Dashboard]
    F --> H
    G --> H
    H --> I[Management Insights]
    I --> J[Operational Recommendations]
```

## Data Preparation and Transformation

### 1. Structured Data Organisation

The source call records are organised into an Excel table named calls.

Structured Excel tables provide a maintainable foundation for calculated columns, data filtering and subsequent PivotTable reporting.

Customer information is retained separately within the workbook to support demographic and geographical analysis.

### 2. Financial Year Classification

A calculated column assigns each call to a financial year using the following formula:

```excel
=IF(
    MONTH([@[Date of Call]])<=6,
    YEAR([@[Date of Call]]),
    YEAR([@[Date of Call]])+1
)
```

This calculation assumes a financial year ending in June.

Calls recorded between July and December are assigned to the following financial year.

### 3. Day-of-Week Extraction

The day of the week is derived from each call date.

```excel
=TEXT([@[Date of Call]],"DDDD")
```

This allows call demand to be compared across weekdays and weekends.

### 4. Call Duration Categorisation

The workbook uses IFS to classify calls into duration bands.

```excel
=IFS(
    [@Duration]<=10,"Under 10 mins",
    [@Duration]<=30,"10 to 30 mins",
    [@Duration]<=60,"30 to 60 mins",
    [@Duration]<=120,"1 to 2 hours",
    TRUE,"More than 2 hours"
)
```

Duration categorisation provides a foundation for evaluating call complexity and identifying potentially time-intensive service interactions.

The first label includes calls lasting exactly 10 minutes, despite being named "Under 10 mins". This is a minor categorisation improvement opportunity.

### 5. Customer Satisfaction Classification

Customer satisfaction ratings are rounded to whole numbers using ROUND.

```excel
=ROUND([@[Satisfaction Rating]],0)
```

This supports the rating distribution visual and the dashboard's five-star call count.

The original satisfaction rating remains available for calculating the overall average rating.

The five-star classification therefore includes ratings that round to five, rather than exclusively ratings originally recorded as exactly five.

## PivotTable Methodology

The workbook contains nine PivotTables supporting the dashboard's operational reporting.

The PivotTables aggregate call activity, satisfaction ratings, purchase amounts and customer information across relevant reporting dimensions.

### Analytical Aggregations

| Analytical Area | Aggregation Method |
|---|---|
| Total Calls | Count of call records |
| Total Purchase Amount | Sum of purchase amounts |
| Total Duration | Sum of call duration |
| Average Satisfaction | Average of original satisfaction ratings |
| Five-Star Calls | Count of records with rounded five-star ratings |
| Monthly Call Volume | Call count grouped by month |
| Daily Call Volume | Call count grouped by day of week |
| Representative Performance | Call count and purchase amount by representative |
| Customer Demographics | Call activity by gender and city |
| Customer Purchasing | Purchase amounts by customer and representative |

PivotTables provide a repeatable reporting structure without requiring separate manual calculations for every operational metric.

## KPI Calculation Methodology

### Total Calls

Total calls measure the number of recorded service interactions.

**Result: 1,000 calls**

Call volume provides a baseline for understanding operational workload.

### Total Purchase Amount

Total purchase amount represents the sum of monetary purchase values associated with the recorded calls.

**Result: 96,623**

The measure should not automatically be interpreted as profit because operating costs and product margins are unavailable.

### Total Call Duration

Total duration represents the combined duration of all recorded calls.

**Result: 89,850 minutes**

### Average Call Duration

A supporting analytical metric can be calculated as:

Average Call Duration = Total Call Duration / Total Calls

89,850 / 1,000 = 89.85 minutes

This provides additional context regarding the recorded operational workload.

### Average Customer Satisfaction

The average customer satisfaction rating is calculated from the original, unrounded satisfaction values.

**Result: 3.8854 out of 5**

The dashboard presents this result rounded to one decimal place as 3.9.

### Five-Star Rated Calls

The workbook identifies calls whose satisfaction rating rounds to five stars.

**Result: 307 calls**

The proportion of five-star rated calls is:

307 / 1,000 × 100 = 30.70%

The dashboard labels this metric Happy Clients. However, it counts qualifying call records rather than distinct customers.

### Average Purchase Amount per Call

Average Purchase Amount per Call =
Total Purchase Amount / Total Calls

96,623 / 1,000 = 96.62

This is an additional analytical metric derived from the dashboard totals rather than an existing headline dashboard card.

## Dashboard Development

The dashboard combines operational KPIs, trend analysis, representative comparisons and customer demographic reporting.

| Dashboard Component | Analytical Purpose |
|---|---|
| Total Calls KPI | Overall service workload |
| Purchase Amount KPI | Recorded customer purchasing activity |
| Duration KPI | Combined call duration |
| Average Rating KPI | Overall customer satisfaction |
| Happy Clients KPI | Calls with rounded five-star ratings |
| Monthly Call Trend | Identifying changes in monthly demand |
| Day-of-Week Chart | Comparing daily call activity |
| Gender and City Chart | Customer demographic distribution |
| Rating Distribution | Comparing satisfaction rating categories |
| Representative Call Chart | Individual call volume comparisons |
| Representative Amount Chart | Purchase amount comparisons |
| Representative Slicer | Interactive performance filtering |
| Customer Purchase Matrix | Detailed customer and representative purchasing analysis |

Conditional formatting and data bars provide additional visual context for individual customer purchase amounts.

## Key Analytical Findings

### 1. Overall Operational Performance

The dataset contains 1,000 recorded calls with a combined purchase amount of 96,623 and a total duration of 89,850 minutes.

The average recorded call duration is 89.85 minutes.

The average purchase amount per recorded call is approximately 96.62.

These figures establish a baseline for evaluating recorded operational activity.

**Business implication:** Management could monitor call volume, duration and purchase activity together to understand operational workload and commercial performance.

Additional information regarding staffing hours, call complexity and operating costs would be required to assess operational efficiency accurately.

### 2. Customer Satisfaction Performance

The average customer satisfaction rating is approximately 3.89 out of five.

The dashboard also identifies 307 calls with rounded five-star ratings.

These represent 30.70% of total recorded calls.

The rating distribution indicates that four-star and five-star classifications account for substantial proportions of recorded customer feedback.

However, lower-rated calls remain present within the dataset.

**Business implication:** Management should investigate lower-rated interactions to identify recurring customer concerns and potential training opportunities.

### 3. Saturday Records the Highest Call Volume

| Day | Total Calls |
|---|---:|
| Saturday | 161 |
| Wednesday | 153 |
| Sunday | 146 |
| Friday | 141 |
| Tuesday | 138 |
| Monday | 133 |
| Thursday | 128 |
| Total | 1,000 |

Saturday records the highest cumulative call volume, while Thursday records the lowest.

Saturday generates approximately 25.78% more calls than Thursday.

Weekend calls account for 307 interactions, representing 30.70% of total recorded activity.

**Business implication:** Management should investigate weekend staffing requirements and evaluate whether existing service capacity reflects customer demand.

The number of operating days and available staffing hours should be considered before implementing scheduling changes.

### 4. Monthly Call Demand Fluctuates

The monthly call trend identifies March as the highest-volume month.

The dashboard also shows a secondary increase during October, following lower call volumes during the summer months.

August appears to record the lowest monthly call activity.

**Business implication:** Management could investigate the underlying drivers of monthly demand and use historical patterns to inform future workforce planning.

Additional reporting years would be required to establish whether these fluctuations represent recurring seasonality.

### 5. Representative Call Volume Comparison

| Representative | Total Calls | Share of Calls |
|---|---:|---:|
| R02 | 218 | 21.80% |
| R03 | 207 | 20.70% |
| R05 | 200 | 20.00% |
| R01 | 189 | 18.90% |
| R04 | 186 | 18.60% |
| Total | 1,000 | 100.00% |

Representative R02 records the highest call volume.

Representative R04 records the lowest call volume.

The difference between the highest and lowest call counts is 32 calls.

Call volume is relatively evenly distributed across the five representatives.

**Business implication:** Representative performance should be assessed using a balanced combination of call volumes, customer satisfaction, working hours and interaction complexity.

Higher call volume alone does not establish greater productivity or better service quality.

### 6. Representative Purchasing Performance

| Representative | Approximate Purchase Amount |
|---|---:|
| R03 | 20.9K |
| R02 | 20.6K |
| R05 | 20.1K |
| R01 | 18.4K |
| R04 | 16.7K |

Representative R03 records the highest purchase amount, while R02 records the highest call volume.

This distinction demonstrates that the representative handling the most calls does not necessarily generate the highest recorded purchasing activity.

The purchase amounts above are approximate readings from the dashboard's rounded chart labels.

**Business implication:** Management could investigate purchase amount per call alongside customer satisfaction to develop a more balanced view of representative performance.

Customer allocation and the nature of individual interactions should also be considered.

### 7. Geographical Distribution of Calls

| City | Total Calls | Share of Calls |
|---|---:|---:|
| Cleveland | 389 | 38.90% |
| Columbus | 335 | 33.50% |
| Cincinnati | 276 | 27.60% |
| Total | 1,000 | 100.00% |

Cleveland records the highest number of calls, followed by Columbus and Cincinnati.

The geographical visual also provides a comparison of customer gender classifications within each location.

**Business implication:** Management could investigate location-specific demand patterns and customer service requirements before making geographical resource allocation decisions.

### 8. Customer Purchasing Analysis

The customer purchasing matrix provides a detailed breakdown of purchase amounts across customers, geographical locations and representatives.

Conditional formatting highlights variations in individual purchase values.

This supports investigation of purchasing activity at a more granular level than the headline dashboard KPIs.

**Business implication:** Customer-level purchasing analysis could support targeted service reviews and customer engagement strategies.

However, purchasing activity alone does not establish customer profitability or lifetime value.

## Business Recommendations

| Analytical Finding | Recommended Action | Potential Business Benefit |
|---|---|---|
| Saturday records the highest call volume | Review weekend staffing and service capacity | Better alignment between demand and resources |
| Monthly call volumes fluctuate | Develop monthly demand forecasts | Improved workforce planning |
| Average customer rating is 3.89/5 | Investigate lower-rated interactions | Identification of customer service improvement opportunities |
| 30.70% of calls receive rounded five-star ratings | Review characteristics of highly rated interactions | Identification of effective service practices |
| Representative call volumes differ | Evaluate performance using multiple operational KPIs | More balanced representative assessments |
| R03 leads purchase amounts while R02 leads call volumes | Introduce purchase amount per call analysis | Improved understanding of commercial performance |
| Cleveland records the highest call volume | Investigate geographical demand requirements | Better-informed resource allocation |
| Customer purchase amounts vary | Conduct further customer segmentation analysis | More targeted customer engagement |
| Currency formatting is inconsistent | Standardise the workbook's reporting currency | Improved financial reporting accuracy |
| Dashboard title and source dates may differ | Validate and standardise the reporting period | More reliable management reporting |

These recommendations represent potential operational improvements derived from the analysis rather than implemented changes or confirmed financial benefits.

## Practical Business Applications

### Operations Analysis

- Monitoring operational workload.
- Investigating call demand patterns.
- Supporting staffing and resource planning.
- Evaluating representative performance.

### Customer Experience Analysis

- Monitoring customer satisfaction.
- Identifying opportunities for service improvements.
- Investigating customer feedback patterns.
- Supporting customer service training decisions.

### Commercial Analysis

- Monitoring customer purchase amounts.
- Evaluating purchasing activity by representative.
- Investigating geographical purchasing differences.
- Supporting customer segmentation.

### Management Information Reporting

- Developing repeatable operational KPIs.
- Presenting performance information through dashboards.
- Supporting management decision-making.
- Providing structured performance comparisons.

## Data Quality and Analytical Limitations

- The project uses a historical practice dataset rather than live call centre information.
- The workbook's report title references 2025, while source records include dates from 2023. The reporting year should be reconciled before operational use.
- The dashboard displays purchase amounts in pounds while the detailed purchasing matrix uses dollars. The original currency requires confirmation.
- The Happy Clients metric counts calls rather than distinct customers.
- Five-star ratings are based on rounded satisfaction scores.
- The recorded average call duration is relatively high and should be validated against the source data's intended business context.
- Representative call volumes do not account for working hours or case complexity.
- Call volume does not independently establish representative productivity.
- Purchase amounts do not represent profit.
- Call waiting times and abandonment rates are unavailable.
- First-contact resolution and service-level performance cannot be calculated from the available fields.
- Reasons for customer dissatisfaction are not provided.
- Monthly patterns do not establish recurring seasonality without additional reporting periods.
- Some representative image cells contain cached Excel errors that may relate to image compatibility.
- Observed patterns do not establish causal relationships.
- The recommendations require further operational validation before implementation.

## Opportunities for Further Development

Potential enhancements include:

- Average handling time comparisons.
- First-contact resolution reporting.
- Call abandonment rate analysis.
- Average waiting time measurement.
- Service-level agreement monitoring.
- Representative performance scorecards.
- Purchase amount per call by representative.
- Satisfaction analysis by call duration.
- Customer satisfaction by representative.
- Customer retention analysis.
- Repeat caller identification.
- Customer purchasing segmentation.
- Workforce demand forecasting.
- Target versus actual performance reporting.
- Automated Power Query data preparation.
- Scheduled management information reporting.
- Migration to Microsoft Power BI.

These enhancements are proposed future developments and are not presented as completed project features.

## Repository Structure

| File | Description |
|---|---|
| [Call_Centre_Performance_Analysis.xlsx](Call_Centre_Performance_Analysis.xlsx) | Completed interactive Excel dashboard |
| [Call_Centre_Dataset.xlsx](Call_Centre_Dataset.xlsx) | Original call centre source dataset |
| [Dashboard_Preview.png](Dashboard_Preview.png) | Visual preview of the completed dashboard |
| README.md | Project documentation, methodology and analytical findings |

## How to Explore the Dashboard

1. Download Call_Centre_Performance_Analysis.xlsx.
2. Open the workbook using Microsoft Excel Desktop.
3. Navigate to the Dashboard worksheet.
4. Review the headline operational KPIs.
5. Explore monthly and daily call volume trends.
6. Compare individual representative performance.
7. Review customer satisfaction distributions.
8. Investigate customer activity across geographical locations.
9. Use the representative slicer to explore available filtered views.
10. Navigate to the Pivottables worksheet to inspect supporting calculations.
11. Review the Data worksheet to examine the source records and derived analytical fields.

Microsoft Excel Desktop is recommended for the full interactive reporting experience.

Some image-related workbook features may depend on the installed Excel version.

## How to Refresh the Analysis

The workbook uses structured Excel data and supporting PivotTables.

To incorporate additional call records:

1. Validate the new source records.
2. Ensure the records match the existing call table structure.
3. Check customer identifiers and supporting demographic information.
4. Append validated records to the calls table.
5. Confirm calculated columns extend to the new records.
6. Select Data > Refresh All.
7. Review the refreshed PivotTables and dashboard metrics.
8. Validate reporting dates and currency formatting.
9. Reconcile the updated call counts and purchase amounts against the source records.

The process of refreshing the workbook with additional source records has not been independently tested.

## Skills Demonstrated

### Technical Skills

- Microsoft Excel
- Structured Excel tables
- PivotTables
- Excel formulas
- Structured references
- IF and IFS functions
- MONTH and YEAR functions
- TEXT and ROUND functions
- Date-based data transformation
- Data categorisation
- KPI development
- Interactive slicers
- Conditional formatting
- Data bars
- Dashboard design
- Data visualisation
- Operational reporting

### Business and Analytical Skills

- Call centre performance analysis
- Operational workload analysis
- Customer satisfaction reporting
- Representative performance analysis
- Customer purchasing analysis
- Geographical performance analysis
- Workforce planning insights
- Customer experience analysis
- Commercial performance reporting
- Management information reporting
- Analytical problem-solving
- Business recommendation development
- Critical evaluation of reporting limitations

## Conclusion

This project demonstrates how Microsoft Excel can transform detailed call centre records into an interactive operational and commercial reporting solution.

By combining structured data, calculated analytical fields, PivotTables, KPI development and interactive visualisations, the dashboard provides visibility into call demand, customer satisfaction, representative performance and purchasing activity.

The findings identify differences in daily and monthly call volumes, variations in representative performance and opportunities for further customer experience analysis.

The project demonstrates practical analytical and technical capabilities relevant to management information, reporting, operations analysis, performance analysis, customer analytics and commercial analysis roles.

## Data Source and Acknowledgements

**Learning resource:** Become an Excel PRO with this complete Dashboard Project

**Course creator:** Chandoo

**Creator website:**

https://chandoo.org/

**YouTube channel:**

https://www.youtube.com/@chandoo_

The project was completed as a guided Excel learning and professional portfolio development exercise using Chandoo's supporting dashboard materials.

Credit is given to Chandoo for the original learning framework and associated source materials.

The project documentation and supporting interpretation of analytical findings were prepared with AI-assisted technical review.

The original dataset and associated visual assets remain subject to their respective ownership and distribution terms.

This project is intended for educational and professional portfolio demonstration purposes.
