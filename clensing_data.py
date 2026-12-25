import calendar
import glob
import os
import re
import numpy as np
import pandas as pd

DRY_SEASON_THRESHOLD = 5.0
WET_SEASON_THRESHOLD = 1.0

data_folder = os.path.join(os.path.dirname(__file__), "data")

def natural_sort_key(path):
    filename = os.path.basename(path)
    return [
        int(part) if part.isdigit() else part.lower()
        for part in re.split(r"(\d+)", filename)
    ]

file_paths = sorted(
    (
        path
        for path in glob.glob(os.path.join(data_folder, "*.xlsx"))
        if not os.path.basename(path).startswith("~$")
    ),
    key=natural_sort_key,
)

def calculate_max_cdd(rain_list, threshold):
    if not rain_list:
        return 0
    arr = np.array(rain_list, dtype=float)
    is_dry = np.where(np.isnan(arr), 0, (arr < threshold).astype(int))
    
    max_streak = 0
    current_streak = 0
    for val in is_dry:
        if val == 1:
            current_streak += 1
            if current_streak > max_streak:
                max_streak = current_streak
        else:
            current_streak = 0
    return max_streak

def extract_season_daily_rain(df, start_row, month_cols, year_hint=2007):
    daily_values = []
    # ดึงข้อมูล 31 วัน นับจากแถวถัดจากหัวตาราง "DAYS"
    day_block = df.iloc[start_row : start_row + 31, :]
    
    for col_idx in month_cols:
        month_num = col_idx  # 1 = JAN, ..., 12 = DEC
        max_days = calendar.monthrange(year_hint, month_num)[1]
        
        for day_idx in range(max_days):
            val = day_block.iloc[day_idx, col_idx]
            try:
                num_val = float(val)
                daily_values.append(num_val if not np.isnan(num_val) else np.nan)
            except (TypeError, ValueError):
                daily_values.append(np.nan)
                
    return daily_values

# กำหนด index คอลัมน์ให้ตรงกับภาพ (0=DAYS, 1=JAN, ..., 12=DEC)
WET_COLS = [5, 6, 7, 8, 9, 10]       # พ.ค. - ต.ค. (คอลัมน์ 6-11)
DRY_COLS = [1, 2, 3, 4, 11, 12]      # ม.ค. - เม.ย. และ พ.ย. - ธ.ค. (คอลัมน์ 2-5, 12-13)

results = []

for file_path in file_paths:
    filename = os.path.basename(file_path)
    try:
        workbook = pd.ExcelFile(file_path, engine="openpyxl")
    except (PermissionError, OSError) as error:
        print(f"Skipping {filename}: {error}")
        continue

    for sheet_name in workbook.sheet_names:
        df = pd.read_excel(
            file_path,
            sheet_name=sheet_name,
            engine="openpyxl",
            header=None,
        )

        # ค้นหาแถวที่มีคำว่า DAYS เพื่อหาจุดเริ่มต้นของวันที่ 1 อัตโนมัติ
        days_rows = df.index[df[0].astype(str).str.strip().str.upper() == "DAYS"].tolist()
        if not days_rows:
            print(f"ไม่พบหัวตาราง DAYS ใน {filename} ({sheet_name})")
            continue
        start_row = days_rows[0] + 1

        # ดึงปีจากชื่อชีต (เช่น "2550" -> ค.ศ. 2007)
        year_match = re.search(r"(20\d{2}|25\d{2})", str(sheet_name))
        year_val = int(year_match.group(1)) if year_match else 2007
        if year_val > 2500:
            year_val -= 543

        wet_rain = extract_season_daily_rain(df, start_row, WET_COLS, year_val)
        dry_rain = extract_season_daily_rain(df, start_row, DRY_COLS, year_val)

        results.append({
            "filename": os.path.splitext(filename)[0],  # ตัดนามสกุลไฟล์ออก เหลือแค่ stn0030
            "sheet_name": sheet_name,
            "max_cdd_wet_season": calculate_max_cdd(wet_rain, WET_SEASON_THRESHOLD),
            "max_cdd_dry_season": calculate_max_cdd(dry_rain, DRY_SEASON_THRESHOLD),
        })

def summary_each_station(df):
    station_summary = (
        df.groupby("filename", sort=False, as_index=False)
        .agg(
            year_count=("sheet_name", "count"),                      # จำนวนปีที่นำมาเฉลี่ย
            avg_cdd_wet_season=("max_cdd_wet_season", "mean"),       # ค่าเฉลี่ย Max CDD ฤดูฝน
            avg_cdd_dry_season=("max_cdd_dry_season", "mean"),       # ค่าเฉลี่ย Max CDD ฤดูแล้ง
        )
        .round(2)  # ปัดเศษทศนิยม 2 ตำแหน่ง
    )
    return station_summary

summary_df = pd.DataFrame(results)
print(summary_df.to_string(index=False))

station_summary_df = summary_each_station(summary_df)
print("\nสรุปแต่ละสถานี:")
print(station_summary_df.to_string(index=False))

station_summary_df.to_csv(os.path.join(data_folder, "station_summary.csv"), index=False)