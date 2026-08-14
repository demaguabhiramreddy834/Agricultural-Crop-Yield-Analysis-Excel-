# Agricultural-Crop-Yield-Analysis-Excel-
To analyze crop production and productivity across Indian states, districts, crops, and seasons. The project examines rainfall, temperature, irrigation, fertilizer, and soil factors using data cleaning, transformation, PivotTables, charts, KPIs, slicers, and an interactive dashboard for data-driven agricultural insights

##  Project Overview
Agricultural Crop Yield Analysis is an Excel-based data analytics project designed to analyze crop production and productivity across different Indian states, districts, crops, and seasons.
The project examines important agricultural factors such as **yield, production, cultivated area, rainfall, temperature, irrigation, fertilizer usage, and soil type** to identify patterns and regional differences in agricultural performance.
The final outcome is an **interactive Excel dashboard** containing KPIs, PivotTables, charts, and slicers for data-driven agricultural analysis.

## Objectives
* Analyze crop yield and production across Indian states and districts.
* Identify high-performing and low-performing crops.
* Compare agricultural productivity across different seasons.
* Analyze the relationship between rainfall, temperature, and crop yield.
* Understand the impact of irrigation methods on productivity.
* Analyze fertilizer usage and crop performance.
* Compare productivity across different soil types.
* Identify regional differences in agricultural performance.
* Build an interactive Excel dashboard for agricultural monitoring.

These objectives are aligned with the project case study.

## Dataset
The project uses an Indian agricultural crop yield dataset containing information about crop production, productivity, location, climate, irrigation, fertilizer, and soil conditions.

### Main Dataset Columns
| Column                | Description                                |
| --------------------- | ------------------------------------------ |
| Crop ID               | Unique identifier for each crop record     |
| Date                  | Date of observation                        |
| Year                  | Year of observation                        |
| State                 | Indian state where the crop was cultivated |
| District              | District where the crop was cultivated     |
| Season                | Crop-growing season                        |
| Crop Name             | Name of the cultivated crop                |
| Area (Hectares)       | Cultivated agricultural area               |
| Production (Tonnes)   | Total crop production                      |
| Yield (Kg/Ha)         | Crop productivity                          |
| Irrigation Type       | Method of irrigation                       |
| Fertilizer Type       | Type of fertilizer used                    |
| Fertilizer Used (Kg)  | Quantity of fertilizer used                |
| Rainfall (mm)         | Rainfall received during the crop season   |
| Soil Type             | Type of soil                               |
| Temperature (Celsius) | Average temperature                        |

The case study identifies crop, location, production, yield, irrigation, fertilizer, rainfall, soil, and temperature as key analytical variables.

## Project Workflow
Raw Dataset
     ↓
Data Understanding
     ↓
Data Cleaning
     ↓
Data Transformation
     ↓
PivotTables
     ↓
Data Analysis
     ↓
Charts & Visualizations
     ↓
Interactive Dashboard
     ↓
Business Insights
     ↓
Recommendations

#  1. Data Cleaning
The dataset is checked and prepared before analysis.

### Cleaning activities
* Check for duplicate records.
* Check for missing values.
* Verify numerical values.
* Standardize text values.
* Check state and district names.
* Standardize crop and fertilizer names.
* Verify yield calculations.
  
Excel functions and features used include:
=COUNTBLANK(range)
=ISBLANK(cell)
=PROPER(TRIM(cell))
Duplicates can also be removed using:

**Data → Remove Duplicates**
The case study recommends removing duplicates, handling missing values, and standardizing inconsistent text values before analysis.

# 2. Data Transformation
Additional analytical columns can be created to support the analysis.

### Year-Month
=TEXT(B2,"yyyy-mm")
This is used for monthly/time-based analysis.

### Calculated Yield
Since production is measured in tonnes and area in hectares:
=(I2*1000)/H2
This calculates yield in Kg/Ha.

### Yield Difference
=ROUND(J2-R2,2)
Used to compare the original yield with the calculated yield.

### Yield Validation
=IF(ABS(S2)<=0.01,"Valid","Check")

### Fertilizer Efficiency
=IFERROR(J2/M2,0)
This provides a simple yield-to-fertilizer input efficiency measure.
The case study recommends creating useful derived metrics and preparing data for PivotTables and dashboards.

# 📈 3. PivotTable Analysis
PivotTables are used to summarize the agricultural data.

### State-wise Production
Rows:State
Values:Sum of Production

### State-wise Average Yield
Rows:State
Values:Average of Yield

### Crop-wise Analysis
Rows:Crop Name
Values:Sum of Production,Average of Yield

### Season-wise Analysis
Rows:Season
Values:Sum of Production,Average of Yield

### Irrigation Analysis
Rows:Irrigation Type
Values:Average of Yield

### Fertilizer Analysis
Rows:Fertilizer Type
Values:Average of Yield

### Soil Analysis
Rows:Soil Type
Values:Average of Yield

### District Analysis
Rows:District
Values:Sum of Production,Average of Yield

# 4. Data Visualization
The project uses Excel charts to communicate the analytical findings.

### Charts Included
1. **State-wise Production** – Bar Chart
2. **Crop-wise Yield** – Horizontal Bar Chart
3. **Season-wise Production** – Column Chart
4. **Year-wise Production Trend** – Line Chart
5. **Rainfall vs Yield** – Scatter Plot
6. **Irrigation Type vs Yield** – Column Chart
7. **Fertilizer Type vs Yield** – Column Chart
8. **Soil Type vs Yield** – Column Chart
9. **District-wise Production** – Bar Chart
The case study recommends bar, column, line, area, scatter, PivotTable and other visualizations for these analytical areas.

# 🎛️ 5. Interactive Dashboard
The final Excel dashboard combines the major agricultural KPIs and visualizations into one interactive view.

### KPI Cards
* Total Production
* Total Cultivated Area
* Average Yield
* Average Rainfall

### Dashboard Filters / Slicers
* State
* District
* Crop Name
* Year
* Season
* Fertilizer Type
* Irrigation Type
* Soil Type
Slicers allow users to filter the dashboard interactively and compare specific crops, states, districts, seasons, fertilizer types, and irrigation methods.

#  6. Key Analysis Areas
## Crop Performance
Identify which crops have:
* Highest production
* Lowest production
* Highest average yield
* Lowest average yield

## Regional Performance
Compare:
* State-wise production
* State-wise productivity
* District-wise production
* District-wise yield

## Climate Analysis
Analyze:
* Rainfall vs yield
* Temperature vs yield
* Seasonal production patterns

## Irrigation Analysis
Compare productivity across:
* Canal
* Borewell
* Rainfed
* Drip
* Other available irrigation methods

## Fertilizer Analysis
Compare:
* Fertilizer usage
* Average yield
* Fertilizer efficiency

## Soil Analysis
Compare average crop productivity across different soil types.

# Business Insights
The analysis can help identify:
* High-performing agricultural states and districts.
* High-productivity crops.
* Seasonal production patterns.
* Relationship between climate conditions and yield.
* Irrigation methods associated with higher productivity.
* Fertilizer usage patterns.
* Soil types associated with different productivity levels.
These insights can support agricultural planning, resource allocation, and data-driven decision-making.

#  Tools & Technologies
* **Microsoft Excel**
* PivotTables
* PivotCharts
* Excel Formulas
* Slicers
* Conditional Formatting
* Data Cleaning
* Data Transformation
* Data Visualization
* Dashboard Design

# Project Structure
Agricultural-Crop-Yield-Analysis/
│
├── README.md
│
├── Dataset/
│   └── Agricultural_Crop_Yield.csv
│
├── Excel/
│   └── Agricultural_Crop_Yield_Analysis.xlsx
│
├── Documentation/
│   └── Case_Study_Agricultural_Crop_Yield_Analysis.pdf
│
└── Dashboard/
    └── Agricultural_Crop_Yield_Dashboard.xlsx

# How to Use
1. Download or clone this repository.
2. Open the agricultural dataset.
3. Open the Excel analysis workbook.
4. Review the cleaned and transformed data.
5. Explore the PivotTables.
6. Review the charts and visualizations.
7. Use the slicers to filter the dashboard.
8. Analyze the KPIs and business insights.

# Expected Outcome
The project transforms raw agricultural data into an interactive analytical dashboard that provides a clear view of:

**Crop → Region → Season → Climate → Irrigation → Fertilizer → Soil → Yield**
This helps users understand agricultural productivity and identify important patterns for better planning and decision-making.

# Author
**Abhiramreddy Demagu**
Agricultural Crop Yield Analysis | Excel Data Analytics Project

# Project Highlights
* ✅ Real-world agricultural analytics
* ✅ Data cleaning and preprocessing
* ✅ Excel formulas
* ✅ Data transformation
* ✅ PivotTable analysis
* ✅ Interactive charts
* ✅ KPI cards
* ✅ Slicers
* ✅ Agricultural dashboard
* ✅ Business insights
* ✅ Data-driven recommendations

## License
This project is created for **educational and portfolio purposes**.
