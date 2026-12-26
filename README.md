# Excel Salary Dashboard

![Excel Salary Dashboard]("D:\Projects\Project_1-Salary Dashboard\Salary_Dashboard_Final_Dashboard.gif")

## Project Overview

This Excel dashboard helps job seekers explore salaries for data-related roles and compare compensation by job title, country, and job schedule type.

The project uses a 2023 data jobs dataset provided as part of an Excel course. The dataset includes job titles, salaries, locations, and skills.

**Dashboard workbook:** [1_Salary_Dashboard.xlsx](Salary_Dashboard.xlsx)

## Excel Skills Demonstrated

- **Charts:** Bar charts and map charts
- **Formulas and functions:** `MEDIAN`, `IF`, `SEARCH`, `ISNUMBER`, and `FILTER`
- **Data validation:** Dropdown lists for dashboard filters

## Dataset

The dataset contains information about data-related jobs in 2023, including:

- Job titles
- Salaries
- Locations
- Skills

## Dashboard Features and Analysis

### 1. Median Salary by Job Title

![Median salary bar chart]("D:\Projects\Project_1-Salary Dashboard\Salary_Dashboard_Chart1.png")

- **Excel feature:** Bar chart with formatted salary values.
- **Design:** Horizontal bars make it easier to compare median salaries across job titles.
- **Data organization:** Job titles are sorted by descending median salary.
- **Observation:** In this dataset, senior roles and engineering roles appear among the higher-paying positions compared with analyst roles.

### 2. Median Salary by Country

![Country median salary map]("D:\Projects\Project_1-Salary Dashboard\Salary_Dashboard_Country_Map.gif")

- **Excel feature:** Map chart.
- **Design:** Color coding helps distinguish salary levels by country.
- **Data represented:** Median salary for each country with available data.
- **Purpose:** Makes geographic differences in salaries easier to explore.

## Formulas and Functions

### Median Salary by Job Title

```excel
=MEDIAN(
    IF(
        (jobs[job_title_short]=A2)*
        (jobs[job_country]=country)*
        (ISNUMBER(SEARCH(type,jobs[job_schedule_type])))*
        (jobs[salary_year_avg]<>0),
        jobs[salary_year_avg]
    )
)
```

This formula calculates the median annual salary using multiple criteria:

- Matches the selected job title.
- Matches the selected country.
- Checks whether the job schedule type contains the selected type.
- Excludes records where the average annual salary is zero.

The result is used to populate the dashboard's salary table.

**Supporting table:**

![Median salary background table]("D:\Projects\Project_1-Salary Dashboard\Salary_Dashboard_Background Table 1.png")

**Dashboard implementation:**

![Median salary dashboard section]("D:\Projects\Project_1-Salary Dashboard\Salary_Dashboard_Job_Title.png")

### Count of Job Schedule Types

```excel
=FILTER(J2#,(NOT(ISNUMBER(SEARCH("and",J2#))+ISNUMBER(SEARCH(",",J2#))))*(J2#<>0))
```

This formula uses `FILTER` to return entries from the spilled range `J2#` while excluding entries that contain `and` or a comma, as well as zero values. The resulting list is used to populate the job schedule type table.

**Supporting table:**

![Job schedule type supporting table]("D:\Projects\Project_1-Salary Dashboard\Salary_Dashboard_Background Table 2.png")

**Dashboard implementation:**

![Job schedule type dashboard section]("D:\Projects\Project_1-Salary Dashboard\Salary_Dashboard_Type.png")

## Data Validation

Data validation dropdowns are used for the **Job Title**, **Country**, and **Type** dashboard selections.

This helps users:
- Choose from predefined options.
- Avoid inconsistent or invalid entries.
- Interact with the dashboard more easily.

![Dashboard data validation]("D:\Projects\Project_1-Salary Dashboard\Salary_Dashboard_Data_Validation.gif")

## Conclusion

This project demonstrates how Excel charts, formulas, functions, and data validation can be combined to build an interactive salary dashboard. It provides a way to explore salary patterns across data-related job titles, countries, and job schedule types, and to see how these selections relate to median salaries.
