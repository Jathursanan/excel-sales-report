 
# Project 002 – Excel Sales Report Automation
 
## Project Overview
 
This project is a Python-based Excel Sales Report Automation tool.
 
It automatically cleans sales data, calculates revenue, generates business summaries, and creates a professionally formatted Excel report.
 
The goal is to reduce manual Excel work and improve data accuracy.
 
## Features
 
- Read Excel sales data using Pandas.
- Inspect dataset information.
- Detect missing values.
- Remove duplicate records.
- Clean customer and product information.
- Handle missing quantity and unit prices.
- Calculate total revenue automatically.
- Generate product sales summaries.
- Generate city sales summaries.
- Generate overall sales reports.
- Export multiple Excel worksheets.
- Apply professional Excel formatting.
- Automatically adjust column widths.
- Add filters and freeze header rows.
- Apply currency formatting in LKR.
 
## Technologies Used
 
- Python
- Pandas
- OpenPyXL
- pathlib
- VS Code
 
## Project Structure
 
excel-sales-report/
│
├── input/
│   └── input.xlsx
│
├── output/
│   └── sales_report.xlsx
│
├── src/
│   └── main.py
│
├── README.md
└── requirements.txt
 
## Installation
 
### 1. Clone the repository
 
```bash
git clone YOUR_GITHUB_REPOSITORY_URL
```
 
### 2. Open the project folder
 
```bash
cd excel-sales-report
```
 
### 3. Install dependencies
 
```bash
pip install -r requirements.txt
```
 
## How to Use
 
1. Place your Excel sales file inside the input folder.
2. Name the file input.xlsx.
3. Run the Python program.
 
```bash
python src/main.py
```
 
4. Find the generated report inside the output folder.
 
## Generated Excel Worksheets
 
### 1. Cleaned Data
Contains cleaned sales transaction records.
 
### 2. Product Summary
Displays total quantity, total revenue, and average revenue by product.
 
### 3. City Summary
Displays total orders and revenue by city.
 
### 4. Overall Summary
Displays total transactions, quantity sold, total revenue, and average revenue.
 
## Example Business Applications
 
- Small businesses
- Retail shops
- Sales departments
- Inventory management
- Business reporting
- Excel data processing
 
## Skills Demonstrated
 
- Python programming
- Data cleaning
- Pandas data manipulation
- Excel automation
- Data aggregation
- Report generation
- File handling
- Error handling
- Professional Excel formatting
 
## Author
 
Jathursanan
 
Python Automation & Data Cleaning Developer
 
---
 
**Project Status:** Completed
 
