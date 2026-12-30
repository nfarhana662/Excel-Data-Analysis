# Data Analysis in Excel
## Assignment 1: Data Exploration
This Assignment is about exploring data using Microsoft Excel. It includes basic Excel functions to calculate and analyze data easily.
- SUM
- AVERAGE
- COUNT
- IF
- SUMIF
- COUNTIF
- MIN
- MAX

 ## Assignment 2: Data cleaning and Transformation
 This assignment focuses on data cleaning and transformation using Microsoft Excel. 
 In this assignment, I worked with a dataset and used different Excel functions and tools to clean and organize the data.
 - Missing values in the "Price" column: Handled by finding the average using an imputation strategy.
    =IF(ISBLANK(E2),AVERAGE($E$2:$E$35),E2)
 - Missing "Category" values: Handled effectively using a replacement strategy. 
    =IF(ISBLANK(H2),"Unknown",H2)
 - Fixed misspellings and standardized text in the "Product Name" and "Category" columns using the find and replace function.
 - Identified duplicate rows within the dataset and removed them.
 - Split the "Product ID" column into two separate columns for "Manufacturing Date" and "Country Code", using the LEFT and RIGHT functions.
 - Merged the "Product Name" and "Brand Name" columns into one named "Product Brand", using the TEXTJOIN function.
    =TEXTJOIN(" ",true,C2,B2)
 - In the dataset, the "Price" column was converted into the Currency format.
 - "Manufacturing Date" column displays the date in the DD-MM-YYYY format.
     =TEXT(J2,"DD-MM-YYYY")
 - Applied Color Scales conditional formatting in the "Price" column.
 - Highlighted cells in the "Category" column where the value is "Electronics" using a custom conditional formatting rule.  
