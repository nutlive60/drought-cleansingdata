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
            header=None,
        )
        for sheet_name in workbook.sheet_names
    }

file_sheet_df = pd.DataFrame(
    file_sheet_rows,
    columns=["filename", "sheet_name"],
)

print(file_sheet_df)

threshold = 0.5
counts = []

for filename, sheets in dataframes.items():
    for sheet_name, df in sheets.items():
        selected = df.iloc[5:37, 0:13]
        numeric_values = selected.apply(
            lambda column: pd.to_numeric(column, errors="coerce")
        )
        counts.append({
            "filename": filename,
            "sheet_name": sheet_name,
            "count_gt_0.5": int(numeric_values.gt(threshold).sum().sum()),
        })

counts_df = pd.DataFrame(
    counts,
    columns=["filename", "sheet_name", "count_gt_0.5"],
)
print(counts_df.to_string(index=False))

