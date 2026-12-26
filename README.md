# OULAD | Student Engagement and Academic Performance

How do students interact with online learning materials, and how do outcomes vary by module? This project connects SQL Server, SSIS and Power BI to explore enrollments, assessment submissions and virtual learning environment (VLE) activity.

**Try the [offline What-If demo](03_PowerBI/WhatIf_Offline_Demo.html)** by downloading the HTML file and opening it in a browser. Select a module and adjust the engagement and late submission assumptions. No database connection is needed.

## Baseline and scenario

| Metric | Reference value |
| --- | ---: |
| Enrollments | 32,593 |
| Passed enrollments | 15,385 |
| Pass rate | 47.20% |
| Submissions | 173,912 |
| Late submissions | 49,318 |
| VLE clicks | 38,343,063 |

The default scenario assumes 10% more clicks, a response parameter of 1.5 and a 10% reduction in late submissions. The simulated pass rate reaches **48.70%**, a gain of 1.5 percentage points. This is a sensitivity exercise. It does not establish that increasing clicks causes students to pass.

[Compare scenario outputs](04_DAX/Scenario_Expected_Results.csv) · [Inspect measures](04_DAX/OULAD_Measures.dax)

## Data model

Seven source files feed SQL Server staging tables. SSIS orchestrates the load into five dimensions (date, course, student, assessment and VLE site) and three fact tables.

| Fact table | Question |
| --- | --- |
| FactEnrollment | How many enrollments resulted in a pass? |
| FactAssessmentResult | How often were submissions late? |
| FactVleActivity | How many clicks did learners generate over time? |

Report pages cover Executive Overview, Detailed Analysis, Time and Performance, and What-If Analysis. The [Power BI folder](03_PowerBI) contains page definitions, Power Query, a date table and relationship specifications. These components require a matching semantic model. The browser upload edition excludes the PBIX and raw data.

## Rebuild on Windows

1. Use a dedicated development SQL Server instance. Follow the [source instructions](05_Source_Data/DATA_SOURCES.md) and prepare courses.xlsx with the worksheet named courses.
2. In SSMS execute [SQL scripts](01_SQL) 01 through 04 in order. They target OULAD_DW. Use a fresh database to protect existing data.
3. Install the SSIS Projects extension for Visual Studio 2022, MSOLEDBSQL and ACE 16. [Import the four packages](VS_BON/README_VISUAL_STUDIO.md) into one project. Check localhost and C:\OULAD connections before running Pkg0_Master.
4. Run SQL checks 05, 06 and 08. Compare row counts after a second package run. Script 07 performs manual loads and is separate from the standard validation sequence.
5. Configure the SQL connection in Power BI Desktop. Use the supplied queries, relationships and measures to reconstruct the model. Run the [DAX checks](04_DAX) against the model before comparing results.

Reference figures come from the supplied scenario export. The Windows pipeline requires local runtime verification.

## Dataset

Kuzilek, Hlosta and Zdrahal (2017). [Open University Learning Analytics Dataset](https://doi.org/10.1038/sdata.2017.171). [Source data](https://analyse.kmi.open.ac.uk/open-dataset) licensed under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The scenario export contains aggregated and simulated values.
