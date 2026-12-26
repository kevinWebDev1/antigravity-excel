import glob
import os
import pandas as pd

FOLDER = r"C:\DMS_Automation\DMS_Downloads_Today"
files = glob.glob(os.path.join(FOLDER, "*.csv"))

if not files:
    print(f"No CSV files found in {FOLDER}")
else:
    for f in files:
        print("=" * 60)
        print("FILE:", os.path.basename(f))
        try:
            df = pd.read_csv(f, nrows=5, low_memory=False)
            print("COLUMNS:", list(df.columns))
            for col in df.columns:
                if any(k in col.lower() for k in ["loc", "dealer", "status"]):
                    print(f"  -> '{col}':", df[col].dropna().unique().tolist()[:5])
        except Exception as e:
            print("Error reading file:", e)