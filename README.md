# Excel-Pivot-based-dataset-analysis
Used Excel and Pivot Tables to analyse multiple datasets
## Day 2 Task 1
### Required Resources
[retail_sales_dataset.xlsx](retail_sales_dataset.xlsx)

### 1.	In the sheet ‘retail_sales_dataset’ add all available data between columns A – H into a ‘table’
![task1_1](image/Day2_task1_1.jpg)
### 2.	Using the ‘filter’ function, filter ‘Age’ to ‘largest to smallest’
![task1_2](image/Day2_task1_2.jpg)
### 3.	Using the ‘SUM’ function, show me the commission total in cell ‘P10’
![task1_3](image/Day2_Task1_3.jpg)
### 4.	Using the ‘AVERAGE’ function, show me the average commission in cell ‘P11’
![task1_4](image/Day2_Task1_4.jpg)
 
## Day 2 Task 2
### Required Resources
[retail_sales_dataset.xlsx](retail_sales_dataset.xlsx)

### 1) Apply filter and sorting to show the best students in each subject.
![Day2_task2_1_1](image/Day2_task2_1_1.png)
![Day2_task2_1_2](image/Day2_task2_1_2.png)
![Day2_task2_1_3](image/Day2_task2_1_3.png)
### 2) Calculate the average for all students and fill into Column E. (Use formula)
![Day2_task2_2](image/Day2_task2_2.png)
### 3) Using the =MAX fucntion, tell me what the students highest score was in column F.
![Day2_task2_3](image/Day2_task2_3.png)
### 4) Apply filter and sorting to show the best student in this classroom by average.
![Day2_task2_4](image/Day2_task2_4.png)
### 5) Apply filter and sorting to show the best student in this classroom by highest score.
![Day2_task2_5](image/Day2_task2_5.png)
### 6) Use conditional formatting to clearly identify the highest and lowest average scores
![Day2_task2_6](image/Day2_task2_6.png)

## Day 3: Task 1
### Objective
Enhance learning the basics of creating a pivot table in Microsoft Excel. Pivot tables provide a way to automatically summarise, analyse, explore, and present data. Charts add visualisations to the data in the pivot table that analyses trends and comparisons.
### Background
The bicycle sales company wants to determine the purchasing patterns of different demographic groups to identify areas where it needs to concentrate its marketing efforts. The company also wants to see if there are purchasing differences between the countries where it operates.
### Required Resources

[Task_1_Bike_Sales_Pivot_Lab](Day_3_Task_1_Bike_Sales_Pivot_Lab.xlsx)

### Part1: Creating an Excel Pivot Table
   #### Create the pivot table
To improve data readability, column widths were adjusted and numeric values were centre-aligned. The analysis focuses on Year, Age Group, Customer Gender, Country, and Order Quantity, while non-essential fields such as Customer Age, State, Product Category, Sub-Category, and Product were hidden to maintain clarity and focus.

A Pivot Table was created in Excel using the Bike Sales dataset to analyse order quantity by age group and country. Initially, the Pivot Table included Year, Age Group, Country, and Order Quantity, grouping countries under each age group and calculating total order quantities. During review, the Year field was removed, as aggregating year values produced no meaningful insight for this analysis.

The Pivot Table was then adjusted to allow expansion and collapse of country-level details within each age group, enabling both high-level and detailed views of the data. To explore an alternative perspective, Country was repositioned as a column field, displaying sales totals by age group across countries.

Further refinements were applied to improve readability and usability. Blank cells were replaced with zero values, numeric columns were centre-aligned, and age groups were reordered from youngest to oldest using filtering and sorting. Finally, Customer Gender was added to the Pivot Table to extend the analysis, with expandable and collapsible views allowing flexible exploration of gender-based patterns within each age group.
  
![task1 Pivot table_](image/day3_task1_pivot_table.png)
### Part2: Visualising Pivot Table Data
A Pivot Table chart was created using a stacked column chart to visually summarise sales performance. The chart was resized and repositioned for clarity, and formatted with the title “Sales Summary.” This visualisation supports the original objective of identifying under-represented demographic groups and comparing market performance across countries.

The chart reveals that the youth age group consistently records the lowest sales across markets, while adult female customers generate the highest sales overall. These patterns raise important business questions, such as why youth sales are weak globally, why Australia shows sales across nearly all categories except male youth, why adult male sales are absent in France, and why the United Kingdom has only one strong market segment.

To improve interpretability, the chart was further refined to display aggregated values by age group only. Gender-level detail was hidden in the Pivot Table, allowing clearer comparison of sales performance across age groups and countries.

![task1 Pivot table visualisation](image/day3_task1_visualisation.png)

### Insight
The analysis shows that Germany’s customer base is concentrated within the adult 35–64 age group. Australia is the only country with sales across all age groups and both genders, indicating broad market coverage. The most profitable segment identified is females aged 35–64 in the United States. In reviewing the visualisations, clustered column charts were found to be more effective than stacked column charts for comparing performance across multiple categories. Additionally, the Pivot data indicates that Canada has no customers in the youth or adult age groups, suggesting an opportunity to expand marketing efforts beyond young adults, with a particular focus on mature consumers.

## Day 3: Task 2
### Objectives
This dataset captures sales performance across different products and counties in England. The objective is to create a Pivot Table to summarise sales by county and product, and to use the SWITCH function to categorise products based on sales volume.

### Create a Pivot Table 
Insert a Pivot Table to summarise the data by County in the rows and Products in the columns. Use Sales Volume as the value to be summarised.
![Pivot table](image/day3_task2_1.png)

### Use the SWITCH function 
A new column in the dataset categorising products by sales volume using the SWITCH function.
![Products by sales volume](image/day3_task2_2.png)
## Day 3: Task 3 
### Objectives
In this lab, Line chart, Column Chart and Pie chart will be to visualise data in Microsoft Excel. It will assists with the analysis and interpretation of data by graphically presenting relationships and trends.
### Required Resources
Microsoft 365 Excel online
dataset [Bike_Sales_Visualisations_Lab](Bike_Sales_Visualisations_Lab.xlsx)
### 1. Creating a Line Chart
This chart will display the Profit and Revenue for the years 2017, 2018, 2019, 2020 and 2021.

The dataset was downloaded and opened in Excel, containing multiple worksheets used for separate visualisations. A line chart was created using revenue and profit data by year to compare trends over time. The chart was formatted to improve clarity by applying USD currency formatting to the vertical axis, adding a clear title, updating legend labels to reflect annual revenue and profit, repositioning the legend to the right, and labelling both axes. These steps resulted in a clear and interpretable visual comparison of revenue and profit trends across years.
![task3 Line Chart](image/day3_task3_1.png)
### 2. Creating a Column Chart
A stacked column chart was created to visualise product revenue by country. The relevant dataset was selected and inserted using the stacked column chart option, displaying countries on the x-axis and revenue values on the y-axis. The chart was then formatted by adding a clear title, applying currency formatting to the vertical axis, positioning the legend to the right, and labelling both axes to improve clarity and readability.
![task3 Column Chart](image/day3_task3_2.png)
### 3. Creating a Pie Chart
A 2D pie chart was created to compare revenue across age groups. The relevant data was selected and visualised using a pie chart, with each segment representing the revenue contribution of an age group. The chart was formatted by adding a descriptive title, positioning the legend to the right, and displaying data labels showing both category names and percentage contributions to enhance interpretability.
![task3 Pie Chart](image/day3_task3_3.png)
