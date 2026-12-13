 
 
import pandas as pd
from pathlib import Path
import os
 
from openpyxl import load_workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
 
 
# 1. Project paths
 
BASE_DIR = Path(__file__).resolve().parent.parent
 
INPUT_FILE = BASE_DIR / "input" / "sample_sales.xlsx"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_FILE = OUTPUT_DIR / "sales_report.xlsx"
 
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
 
 
# 2. Read Excel data
 
def read_sales_data(file_path):
 
    print("Reading Excel file...")
 
    if not os.path.exists(file_path):
        raise FileNotFoundError(
            f"Input file not found: {file_path}"
        )
 
    df = pd.read_excel(file_path)
 
    print("Excel file loaded successfully!")
 
    return df
 
 
# 3. Inspect dataset
 
def inspect_data(df):
 
    print("\n========== DATA INFORMATION ==========")
 
    print("\nFirst 5 rows:")
    print(df.head())
 
    print("\nDataset shape:")
    print(df.shape)
 
    print("\nColumn information:")
    df.info()
 
    print("\nMissing values:")
    print(df.isnull().sum())
 
    print("\nDuplicate rows:")
    print(df.duplicated().sum())
 
 
# 4. Clean dataset
 
def clean_data(df):
 
    print("\nCleaning data...")
 
    df = df.copy()
 
    df = df.drop_duplicates()
 
    for column in ["Customer", "Product", "City"]:
 
        if column in df.columns:
            df[column] = df[column].fillna("Unknown")
 
    for column in ["Quantity", "Unit_Price"]:
 
        if column in df.columns:
            df[column] = pd.to_numeric(
                df[column], errors="coerce"
            )
 
    if "Quantity" in df.columns:
        df["Quantity"] = df["Quantity"].fillna(0)
 
    if "Unit_Price" in df.columns:
        df["Unit_Price"] = df["Unit_Price"].fillna(0)
 
    df["Revenue"] = df["Quantity"] * df["Unit_Price"]
 
    print("Data cleaning completed!")
 
    return df
 
 
# 5. Product summary
 
def product_summary(df):
 
    summary = df.groupby("Product").agg(
        Total_Quantity=("Quantity", "sum"),
        Total_Revenue=("Revenue", "sum"),
        Average_Revenue=("Revenue", "mean")
    ).reset_index()
 
    return summary
 
 
# 6. City summary
 
def city_summary(df):
 
    summary = df.groupby("City").agg(
        Total_Orders=("Order_ID", "count"),
        Total_Revenue=("Revenue", "sum")
    ).reset_index()
 
    return summary
 
 
# 7. Overall summary
 
def overall_summary(df):
 
    summary = pd.DataFrame({
        "Metric": [
            "Total Transactions",
            "Total Quantity Sold",
            "Total Revenue",
            "Average Revenue"
        ],
 
        "Value": [
            len(df),
            df["Quantity"].sum(),
            df["Revenue"].sum(),
            df["Revenue"].mean()
        ]
    })
 
    return summary
 
 
# 8. Format Excel report
 
def format_excel_report(file_path):
 
    print("\nFormatting Excel report...")
 
    workbook = load_workbook(file_path)
 
    header_fill = PatternFill(
        fill_type="solid",
        fgColor="17365D"
    )
 
    header_font = Font(
        bold=True,
        color="FFFFFF",
        size=11
    )
 
    alternate_fill = PatternFill(
        fill_type="solid",
        fgColor="DCE6F1"
    )
 
    thin_border = Border(
        bottom=Side(
            style="thin",
            color="D9E2F3"
        )
    )
 
    for sheet in workbook.worksheets:
 
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
 
        # Header formatting
        for cell in sheet[1]:
 
            cell.fill = header_fill
            cell.font = header_font
 
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )
 
        # Data formatting
        for row in range(2, sheet.max_row + 1):
 
            for cell in sheet[row]:
 
                if row % 2 == 0:
                    cell.fill = alternate_fill
 
                cell.border = thin_border
 
                cell.alignment = Alignment(
                    vertical="center"
                )
 
        # Automatic column width
        for column in sheet.columns:
 
            max_length = 0
 
            column_letter = get_column_letter(
                column[0].column
            )
 
            for cell in column:
 
                if cell.value is not None:
 
                    max_length = max(
                        max_length,
                        len(str(cell.value))
                    )
 
            sheet.column_dimensions[
                column_letter
            ].width = min(max_length + 4, 35)
 
        # Currency formatting
        for column_index in range(1, sheet.max_column + 1):
 
            header = str(
                sheet.cell(row=1, column=column_index).value
            )
 
            if "Revenue" in header:
 
                for row_index in range(2, sheet.max_row + 1):
 
                    cell = sheet.cell(
                        row=row_index,
                        column=column_index
                    )
 
                    cell.number_format = '"LKR " #,##0.00'
 
        sheet.row_dimensions[1].height = 25
 
    workbook.save(file_path)
 
    print("Professional formatting completed!")
 
 
# 9. Export Excel report
 
def export_report(
    cleaned_data,
    products,
    cities,
    overall,
    output_file
):
 
    print("\nGenerating Excel report...")
 
    with pd.ExcelWriter(
        output_file,
        engine="openpyxl"
    ) as writer:
 
        cleaned_data.to_excel(
            writer,
            sheet_name="Cleaned Data",
            index=False
        )
 
        products.to_excel(
            writer,
            sheet_name="Product Summary",
            index=False
        )
 
        cities.to_excel(
            writer,
            sheet_name="City Summary",
            index=False
        )
 
        overall.to_excel(
            writer,
            sheet_name="Overall Summary",
            index=False
        )
 
    format_excel_report(output_file)
 
    print("Excel report generated successfully!")
 
 
# 10. Main program
 
def main():
 
    try:
 
        df = read_sales_data(INPUT_FILE)
 
        inspect_data(df)
 
        cleaned_df = clean_data(df)
 
        products = product_summary(cleaned_df)
        cities = city_summary(cleaned_df)
        overall = overall_summary(cleaned_df)
 
        export_report(
            cleaned_df,
            products,
            cities,
            overall,
            OUTPUT_FILE
        )
 
        print("\n========== PROJECT COMPLETED ==========")
 
        print(f"Final report: {OUTPUT_FILE}")
 
    except Exception as error:
 
        print(f"\nERROR: {error}")
 
 
# 11. Run program
 
if __name__ == "__main__":
    main()
 
