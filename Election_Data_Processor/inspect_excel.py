import pandas as pd
import sys

def main():
    file_path = "बूथ कमेटी Test - Copy.xlsx"
    print(f"Reading file: {file_path}")
    
    # Read all sheets
    try:
        xl = pd.ExcelFile(file_path)
        print(f"Sheet names: {xl.sheet_names}")
        
        for sheet_name in xl.sheet_names:
            print(f"\n--- Sheet: {sheet_name} ---")
            df = xl.parse(sheet_name)
            # Print first 30 rows of the dataframe, all columns
            pd.set_option('display.max_columns', None)
            pd.set_option('display.width', 1000)
            print(df.head(30).to_string())
            break # Just look at the first sheet to start with
    except Exception as e:
        print(f"Error reading excel file: {e}")

if __name__ == "__main__":
    main()
