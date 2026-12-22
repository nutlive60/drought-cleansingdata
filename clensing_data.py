import glob
import os
import re

import pandas as pd


data_folder = os.path.join(os.path.dirname(__file__), "data")

def natural_sort_key(path):
    filename = os.path.basename(path)
    return [
        int(part) if part.isdigit() else part.lower()
        for part in re.split(r"(\d+)", filename)
    ]

file_paths = sorted(
    glob.glob(os.path.join(data_folder, "*.xlsx")),
    key=natural_sort_key,
)

file_sheet_rows = []
dataframes = {}

for file_path in file_paths:
    filename = os.path.basename(file_path)
    workbook = pd.ExcelFile(file_path, engine="openpyxl")

    for sheet_name in workbook.sheet_names:
        file_sheet_rows.append({
            "filename": filename,
            "sheet_name": sheet_name,
        })

    dataframes[filename] = {
        sheet_name: pd.read_excel(
            file_path,
            sheet_name=sheet_name,
            engine="openpyxl",
        )
        for sheet_name in workbook.sheet_names
    }

file_sheet_df = pd.DataFrame(
    file_sheet_rows,
    columns=["filename", "sheet_name"],
)

print(file_sheet_df)

dry_season,normal_season = 0.5,0.1

