import calendar
import glob
import os
import re
import numpy as np
import pandas as pd

# ==========================================
# 1. ตั้งค่าเกณฑ์วันฝนไม่ตก (มม.) ตามฤดูกาล
# ==========================================
DRY_SEASON_THRESHOLD = 5.0   # เกณฑ์ฤดูแล้ง (< 5.0 มม. = วันฝนไม่ตก)
WET_SEASON_THRESHOLD = 1.0   # เกณฑ์ฤดูฝน (< 1.0 มม. = วันฝนไม่ตก)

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

# ==========================================
# 2. ฟังก์ชันคำนวณ Max CDD จากลิสต์ปริมาณฝนต่อเนื่อง
# ==========================================
def calculate_max_cdd(rain_list, threshold):
    if not rain_list:
        return 0
    arr = np.array(rain_list, dtype=float)
    # ถือว่าฝนน้อยกว่าเกณฑ์ เป็นวันฝนไม่ตก (1), ถ้าฝน >= เกณฑ์ หรือข้อมูลหาย (NaN) ให้รีเซ็ตเป็น 0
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

# ==========================================
# 3. ฟังก์ชันดึงข้อมูลรายวันเรียงตามปฏิทินจริง (ตัดวันที่เกินเดือนออก)
# ==========================================
def extract_season_daily_rain(df, month_cols, year_hint=2023):
    """
    month_cols: list ของ index คอลัมน์ใน pandas (0-based)
    เช่น คอลัมน์ที่ 2 ใน Excel คือ index 1 (เดือน ม.ค.)
    """
    daily_values = []
    # ดึงเฉพาะช่วงแถววันที่ 1-31 (iloc[5:36] = 31 แถวพอดี)
    day_block = df.iloc[5:36, :]
    
    for col_idx in month_cols:
        month_num = col_idx  # col_idx 1 = ม.ค., 2 = ก.พ., ..., 12 = ธ.ค.
        # หาจำนวนวันจริงของเดือนนั้นๆ (เช่น ก.พ. มี 28 หรือ 29 วัน)
        max_days = calendar.monthrange(year_hint, month_num)[1]
        
        for day_idx in range(max_days):
            val = day_block.iloc[day_idx, col_idx]
            try:
                num_val = float(val)
                daily_values.append(num_val if not np.isnan(num_val) else np.nan)
            except (TypeError, ValueError):
                # กรณีเป็นช่องว่าง, "-", หรือตัวอักษร ให้เก็บเป็น NaN (ไม่นับเป็นวันแล้ง)
                daily_values.append(np.nan)
                
    return daily_values

# ==========================================
# 4. วนลูปอ่านไฟล์และสรุปผลลัพธ์
# ==========================================
# แปลงเลขคอลัมน์ของคุณ (1-based) เป็น index ของ pandas (0-based):
# คอลัมน์ 6-11 (มิ.ย.-พ.ย.) -> index 5 ถึง 10
WET_COLS = [5, 6, 7, 8, 9, 10]

# คอลัมน์ 2-5 (ก.พ.-พ.ค.) และ 12-13 (ธ.ค. และ คอลัมน์ 13) -> index 1,2,3,4,11,12
# หมายเหตุ: หากคอลัมน์ 13 เป็นช่อง "รวมทั้งปี (Total)" ให้ลบเลข 12 ออกจากลิสต์ด้านล่างนี้ครับ
DRY_COLS = [1, 2, 3, 4, 11]  # ก.พ., มี.ค., เม.ย., พ.ค., ธ.ค. (หากคอลัมน์ 1 คือ ม.ค. ให้ใส่ 0 เพิ่ม)

results = []

for file_path in file_paths:
    filename = os.path.basename(file_path)
    try:
        workbook = pd.ExcelFile(file_path, engine="openpyxl")
    except (PermissionError, OSError) as error:
        print(f"Skipping {filename}: {error}")
        continue

    # พยายามดึงเลขปี ค.ศ. หรือ พ.ศ. จากชื่อไฟล์/ชีต เพื่อเช็กปีอธิกสุรทิน (ก.พ. 29 วัน)
    year_match = re.search(r"(20\d{2}|25\d{2})", filename)
    year_val = int(year_match.group(1)) if year_match else 2023
    if year_val > 2500:
        year_val -= 543

    for sheet_name in workbook.sheet_names:
        df = pd.read_excel(
            file_path,
            sheet_name=sheet_name,
            engine="openpyxl",
            header=None,
        )

        # ตรวจสอบว่าชีตมีขนาดแถวและคอลัมน์เพียงพอหรือไม่
        if df.shape[0] < 36 or df.shape[1] < 12:
            continue

        # ดึงฝนรายวันต่อเนื่องและคำนวณ Max CDD แยกตามฤดู
        wet_rain = extract_season_daily_rain(df, WET_COLS, year_val)
        dry_rain = extract_season_daily_rain(df, DRY_COLS, year_val)

        max_cdd_wet = calculate_max_cdd(wet_rain, WET_SEASON_THRESHOLD)
        max_cdd_dry = calculate_max_cdd(dry_rain, DRY_SEASON_THRESHOLD)

        results.append({
            "filename": filename,
            "sheet_name": sheet_name,
            "max_cdd_wet_season": max_cdd_wet,
            "max_cdd_dry_season": max_cdd_dry,
        })

summary_df = pd.DataFrame(results)
print(summary_df.to_string(index=False))

# บันทึกผลลัพธ์เป็นไฟล์ Excel/CSV
summary_df.to_csv("summary_max_cdd.csv", index=False, encoding="utf-8-sig")
