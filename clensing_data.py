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
dataframes = {}
for file_path in file_paths:
    filename = os.path.basename(file_path)
    print(filename)
    dataframes[filename] = pd.read_excel(file_path, engine="openpyxl")
