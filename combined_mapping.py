import pandas as pd
import os
import glob
import re

MASTER_COLUMNS = [
    "Brokerage", "First Name", "Last Name", "Work Phone", "Email", "LinkedIn URL",
    "Deal Caption", "Revenue", "EBITDA", "EBITDA Margin", "Industry",
    "Source Website", "Upload", "UploadOnCRM", "Company Location"
]

COLUMN_PATTERNS = {
    "Deal Caption": [r"title", r"description", r"name"],
    "Source Website": [r"upload *link", r"listing *url", r"target *url", r"link", r"url", r"source *website"],
    "Revenue": [r"price", r"gross ?revenue", r"target ?price", r"sales ?revenue", r"asking ?price"],
    "Industry": [r"department", r"type", r"category", r"sector", r"business ?type"],
    "County": [r"county"],
    "State": [r"state"],
    "Country": [r"country"],
    "Company Location": [r"location"],
}

INPUT_FOLDER = "input/"
OUTPUT_FILE = "output/master-deals-combined.xlsx"

def find_column(df, patterns):
    """Return first column in df that matches any pattern (case-insensitive)"""
    for pattern in patterns:
        for col in df.columns:
            if re.fullmatch(pattern, col, re.IGNORECASE):
                return col
    return None

def add_deal_data_to_master_listings(folder_path, output_file):
    all_data = []
    excel_files = glob.glob(os.path.join(folder_path, "*.xlsx"))
    if not excel_files:
        print("❌ No Excel files found in the folder.")
        return

    for file in excel_files:
        print(f"Processing {file}...")
        df = pd.read_excel(file)
        df.columns = df.columns.str.strip()  # Remove extra spaces

        # Fill Brokerage column from filename
        brokerage_name = os.path.splitext(os.path.basename(file))[0]
        df["Brokerage"] = brokerage_name

        # Initialize MASTER_COLUMNS in df if missing
        for col in MASTER_COLUMNS:
            if col not in df.columns:
                df[col] = pd.NA

        # Fill Deal Caption: concatenate Title + Description if available
        title_col = find_column(df, [r"title", r"name"])
        desc_col = find_column(df, [r"description"])

        if title_col or desc_col:
            title_series = df[title_col].astype(str) if title_col else pd.Series([""] * len(df))
            desc_series = df[desc_col].astype(str) if desc_col else pd.Series([""] * len(df))

            df["Deal Caption"] = (
                title_series.replace(["nan", "<NA>"], "") + " " + desc_series.replace(["nan", "<NA>"], "")
            ).str.strip()
        else:
            # If neither exists, just keep Deal Caption as blank
            df["Deal Caption"] = df["Deal Caption"].fillna("")

        # Fill Source Website
        source_col = find_column(df, COLUMN_PATTERNS["Source Website"])
        if source_col:
            df["Source Website"] = df[source_col].combine_first(df["Source Website"])

        # Fill Revenue
        revenue_col = find_column(df, COLUMN_PATTERNS["Revenue"])
        if revenue_col:
            df["Revenue"] = df["Revenue"].combine_first(df[revenue_col].astype(str))

        # Fill Industry
        industry_col = find_column(df, COLUMN_PATTERNS["Industry"])
        if industry_col:
            df["Industry"] = df["Industry"].combine_first(df[industry_col].astype(str))

        # Fill Company Location dynamically
        county_col = find_column(df, COLUMN_PATTERNS["County"])
        state_col = find_column(df, COLUMN_PATTERNS["State"])
        country_col = find_column(df, COLUMN_PATTERNS["Country"])
        location_col = find_column(df, COLUMN_PATTERNS["Company Location"])

        location_parts = []
        for col in [county_col, state_col, country_col, location_col]:
            if col and col in df.columns:
                location_parts.append(df[col].astype(str))
        if location_parts:
            df["Company Location"] = df["Company Location"].combine_first(
                pd.Series([" , ".join(filter(lambda x: x != "nan", vals)) 
                           for vals in zip(*location_parts)])
            )

        # Always empty Upload/UploadOnCRM
        df["Upload"] = ""
        df["UploadOnCRM"] = ""

        # Keep only MASTER_COLUMNS in final_df
        final_df = df[MASTER_COLUMNS].copy()
        all_data.append(final_df)

    # Combine all files
    master_df = pd.concat(all_data, ignore_index=True)
    master_df = master_df.replace({pd.NA: "", "nan": "", "NaN": ""})
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    master_df.to_excel(output_file, index=False)
    print(f"✅ Master file created: {output_file}")

if __name__ == "__main__":
    add_deal_data_to_master_listings(INPUT_FOLDER, OUTPUT_FILE)
