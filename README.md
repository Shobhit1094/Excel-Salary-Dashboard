# Excel Salary Dashboard
  
![Excel Salary Dashboard](https://github.com/user-attachments/assets/e268ba92-9b7a-49cb-a6a1-b78658f0599a)  

## Project Overview

This Excel dashboard helps job seekers explore salaries for data-related roles and compare compensation by job title, country, and job schedule type.

The project uses a 2023 data jobs dataset provided as part of an Excel course. The dataset includes job titles, salaries, locations, and skills.

**Dashboard workbook:** [Salary_Dashboard.xlsx](Salary_Dashboard.xlsx)

## Excel Skills Demonstrated

- 📉**Charts:** Bar charts and map charts
- 🧮**Formulas and functions:** `MEDIAN`, `IF`, `SEARCH`, `ISNUMBER`, and `FILTER`
- ❎**Data validation:** Dropdown lists for dashboard filters

## Dataset

The dataset contains information about data-related jobs in 2023, including:

- 👨‍💼Job titles
- 💰Salaries
- 📍Locations
- 🛠️Skills

## Dashboard Features and Analysis

### 📉 Charts

### 1. 📊Median Salary by Job Title - Bar Chart

![Median salary bar chart](https://github.com/user-attachments/assets/16521e91-3b23-4044-8e5f-0cb2e3d020e9)

- 🛠️**Excel feature:** Bar chart with formatted salary values.
- 🎨**Design:** Horizontal bars make it easier to compare median salaries across job titles.
- 📉**Data organization:** Job titles are sorted by descending median salary.
- 💡**Observation:** In this dataset, senior roles and engineering roles appear among the higher-paying positions compared with analyst roles.

### 2. 🗺️Median Salary by Country - Map Chart

![Country median salary map](https://github.com/user-attachments/assets/b6b7ff2e-9c87-4b11-988a-80d5843a2cae)

- 🛠️**Excel feature:** Map chart.
- 🎨**Design:** Color coding helps distinguish salary levels by country.
- 📊**Data represented:** Median salary for each country with available data.
- 👁️ **Visual Enhancement:** Makes geographic differences in salaries easier to explore.
- 💡**Insights Gained:** Enables quick grasp of global salary disparities and highlights high/low salary regions.

## 🧮Formulas and Functions

### 💰Median Salary by Job Title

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

**👁️Supporting table:**

![Median salary background table](https://github.com/user-attachments/assets/71424291-4685-458e-a013-29956b76aea1)

**📉Dashboard implementation:**

![Median salary dashboard section](https://github.com/user-attachments/assets/6899d7b0-4506-41d5-a2a8-ce6ea3c27136)

### ⏰Count of Job Schedule Types

```excel
=FILTER(J2#,(NOT(ISNUMBER(SEARCH("and",J2#))+ISNUMBER(SEARCH(",",J2#))))*(J2#<>0))
```

This formula uses `FILTER` to return entries from the spilled range `J2#` while excluding entries that contain `and` or a comma, as well as zero values. The resulting list is used to populate the job schedule type table.

**👁️Supporting table:**

![Job schedule type supporting table](https://github.com/user-attachments/assets/5baaad9c-c17d-4c9f-879b-8b1fc9dd2952)

**📉Dashboard implementation:**

![Job schedule type dashboard section](https://github.com/user-attachments/assets/ffc5d083-e4e8-45c3-a358-4d451a8aa40c)

## ❎Data Validation

Data validation dropdowns are used for the **Job Title**, **Country**, and **Type** dashboard selections.

This helps users:
- Choose from predefined options.
- Avoid inconsistent or invalid entries.
- Interact with the dashboard more easily.

![Dashboard data validation](https://github.com/user-attachments/assets/723c7c5c-19c0-4ed2-8c1b-29955cc13e84)

## Credits & Acknowledgement

This project was developed as part of my self-learning journey in Data Analytics, following a YouTube tutorial. The dataset and project concept were used for learning and practice. I independently worked on understanding the Excel formulas, building the dashboard, and analyzing the data.

## Conclusion

This project demonstrates how Excel charts, formulas, functions, and data validation can be combined to build an interactive salary dashboard. It provides a way to explore salary patterns across data-related job titles, countries, and job schedule types, and to see how these selections relate to median salaries.
