import glob
import os
import pandas as pd

FOLDER = r"C:\DMS_Automation\DMS_Downloads_Today"
files = glob.glob(os.path.join(FOLDER, "*.csv")) + glob.glob(os.path.join(FOLDER, "*.CSV"))

def classify_csv(filepath):
    df = pd.read_csv(filepath, low_memory=False)
    # Strip accidental leading/trailing spaces from column names
    cols = [c.strip() for c in df.columns]
    df.columns = cols

    if "ACTION PLANNED" in cols:
        loc = df["LOC_CD"].dropna().unique().tolist()
        return "ACTION_PLAN", loc, len(df)
    elif "enq_actionactl" in cols:
        loc = df["loc_desc"].dropna().unique().tolist()
        return "ACTION_TAKEN_REMARKS", loc, len(df)
    elif "DELAY DAYS" in cols:
        return "NOT_FOLLOWED_UP_90", ["(no location col)"], len(df)
    elif "Dealer Location" in cols and "Enquiry No." in cols:
        loc = df["Dealer Location"].dropna().unique().tolist()
        # Check if Enquiry Status Date has non-null values (typical of All Status / Total Enq)
        has_status_date = df["Enquiry Status Date"].notna().any()
        report_type = "TOTAL_ENQ_ALL_STATUS" if has_status_date else "OPEN_INQUIRY"
        return report_type, loc, len(df)
    else:
        return "UNKNOWN", [], len(df)

for f in files:
    rtype, loc, rows = classify_csv(f)
    print(f"{os.path.basename(f):35} | {rtype:22} | Rows: {rows:4} | Loc: {loc}")