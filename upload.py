import pandas as pd
from openpyxl import load_workbook
import os

def append_csv_to_excel(csv_file, excel_file, sheet_name):
    # Read CSV into DataFrame
    df_csv = pd.read_csv(csv_file)

    if not os.path.exists(excel_file):
        # If Excel file doesn't exist, create it with the CSV data
        with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
            df_csv.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"Excel file created and data written to sheet '{sheet_name}'.")
        return

    # Load existing Excel file
    book = load_workbook(excel_file)

    if sheet_name in book.sheetnames:
        # Load existing sheet into DataFrame
        existing_df = pd.read_excel(excel_file, sheet_name=sheet_name)
        # Append new CSV data to existing data
        updated_df = pd.concat([existing_df, df_csv], ignore_index=True)
    else:
        # Sheet doesn't exist, so just use the CSV DataFrame
        updated_df = df_csv

    # Write back to Excel with updated data
    with pd.ExcelWriter(excel_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        updated_df.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"Data from CSV appended to '{sheet_name}' in Excel file.")

# Example usage:
csv_file_path = 'Gujarati.csv'
excel_file_path = 'questions.xlsx'
sheet = 'Gujarati'

append_csv_to_excel(csv_file_path, excel_file_path, sheet)
