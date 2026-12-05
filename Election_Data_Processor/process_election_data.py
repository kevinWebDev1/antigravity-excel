import pandas as pd
import kruti2uni

def kruti_to_unicode(text):
    if not isinstance(text, str):
        return text
    # Convert and decode bytes back to string
    try:
        # kru2uni expects a string, returns utf-8 encoded bytes in python 3 (due to encode('utf-8') at the end)
        res = kruti2uni.kru2uni(text)
        if isinstance(res, bytes):
            return res.decode('utf-8').strip()
        return res.strip()
    except Exception as e:
        print(f"Error converting {text}: {e}")
        return text

def process_file():
    input_file = "बूथ कमेटी Test - Copy.xlsx"
    output_file = "Cleaned_Booth_Data.xlsx"
    
    print(f"Reading {input_file}...")
    df_raw = pd.read_excel(input_file, header=None)
    
    all_members = []
    current_metadata = {}
    in_members_table = False
    
    for idx, row in df_raw.iterrows():
        val0 = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
        
        if val0 == "बूथ कमेटी":
            in_members_table = False
            current_metadata = {
                "District": "",
                "Assembly": "",
                "Booth_No": "",
                "Booth_Name": "",
                "Villages": "",
                "Zone_Prabhari": "",
                "Sector_Supervisor": "",
                "Sector_Supervisor_Mobile": "",
                "Booth_Prabhari": "",
                "Booth_Prabhari_Mobile": "",
                "BLO_Name": "",
                "BLO_Mobile": ""
            }
            
            # The headers are already in unicode, so no conversion needed for them
            current_metadata["District"] = str(df_raw.iloc[idx+1, 0]).strip()
            current_metadata["Assembly"] = str(df_raw.iloc[idx+2, 0]).strip()
            
            booth_no_str = str(df_raw.iloc[idx+3, 0]).strip()
            current_metadata["Booth_No"] = booth_no_str.replace("बूथ का नम्बर - ", "")
            booth_name_str = str(df_raw.iloc[idx+3, 4]).strip() if pd.notna(df_raw.iloc[idx+3, 4]) else ""
            current_metadata["Booth_Name"] = kruti_to_unicode(booth_name_str.replace("cwFk dk ukEk &", "").strip())
            
            current_metadata["Villages"] = str(df_raw.iloc[idx+4, 0]).strip().replace("बूथ के अन्तर्गत शामिल गाँव / मजरों / मुहल्लों के नाम - ", "")
            
            zp_str = str(df_raw.iloc[idx+5, 0]).strip() if pd.notna(df_raw.iloc[idx+5, 0]) else ""
            current_metadata["Zone_Prabhari"] = kruti_to_unicode(zp_str.replace("tksu çHkkjh dk uke &", "").strip())
            
            ss_str = str(df_raw.iloc[idx+6, 0]).strip() if pd.notna(df_raw.iloc[idx+6, 0]) else ""
            current_metadata["Sector_Supervisor"] = kruti_to_unicode(ss_str.replace("सेक्टर पर्यवेक्षक का नाम &", "").strip())
            ss_mob = str(df_raw.iloc[idx+6, 5]).strip() if pd.notna(df_raw.iloc[idx+6, 5]) else ""
            current_metadata["Sector_Supervisor_Mobile"] = ss_mob.replace("मोबाइल नम्बर –", "").strip()
            
            bp_str = str(df_raw.iloc[idx+7, 0]).strip() if pd.notna(df_raw.iloc[idx+7, 0]) else ""
            current_metadata["Booth_Prabhari"] = kruti_to_unicode(bp_str.replace("cwFk çHkkjh dk uke &", "").strip())
            bp_mob = str(df_raw.iloc[idx+7, 5]).strip() if pd.notna(df_raw.iloc[idx+7, 5]) else ""
            current_metadata["Booth_Prabhari_Mobile"] = bp_mob.replace("मोबाइल नम्बर –", "").strip()
            
            blo_str = str(df_raw.iloc[idx+8, 0]).strip() if pd.notna(df_raw.iloc[idx+8, 0]) else ""
            if "chå,yå,å" in blo_str or "BLO" in blo_str:
                current_metadata["BLO_Name"] = kruti_to_unicode(blo_str.replace("chå,yå,å dk uke &", "").strip())
                blo_mob = str(df_raw.iloc[idx+8, 5]).strip() if pd.notna(df_raw.iloc[idx+8, 5]) else ""
                current_metadata["BLO_Mobile"] = blo_mob.replace("मोबाइल नम्बर –", "").strip()
                
        elif val0 == "क्र०सं०":
            in_members_table = True
            continue
        elif val0 == "सदस्यों की सूची":
            continue
        elif pd.isna(df_raw.iloc[idx, 0]) or str(df_raw.iloc[idx, 0]).strip() == "":
            continue
        elif in_members_table and val0.isdigit():
            member = current_metadata.copy()
            member["S.No"] = val0
            member["Name"] = kruti_to_unicode(str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else "")
            member["Father's Name"] = kruti_to_unicode(str(row.iloc[2]).strip() if pd.notna(row.iloc[2]) else "")
            member["Age"] = str(row.iloc[3]).strip() if pd.notna(row.iloc[3]) else ""
            member["Caste"] = kruti_to_unicode(str(row.iloc[4]).strip() if pd.notna(row.iloc[4]) else "")
            member["Mobile"] = str(row.iloc[5]).strip() if pd.notna(row.iloc[5]) else ""
            member["Voter ID"] = str(row.iloc[6]).strip() if pd.notna(row.iloc[6]) else ""
            
            all_members.append(member)

    print(f"Extracted {len(all_members)} member records.")
    
    df_out = pd.DataFrame(all_members)
    print(f"Saving to {output_file}...")
    df_out.to_excel(output_file, index=False)
    print("Done!")

if __name__ == "__main__":
    process_file()
