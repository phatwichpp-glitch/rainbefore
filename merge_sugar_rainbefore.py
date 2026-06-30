"""
Merge Sugar Data + RainBefore
=====================================
เอาข้อมูลจาก Sugar_data_Try2.xlsx ไปใส่ใน sugar_RainBefore.xlsx
(sugar_RainBefore.xlsx คือไฟล์ Template ของโปรแกรม rainbefore.py — ตั้งชื่อตาม
convention <ชื่อพืช>_RainBefore.xlsx มีคอลัมน์ Rain_3d/5d/7d_before รออยู่แล้ว
แต่ยังว่าง รอให้ rainbefore.py เติมค่าจริงทีหลัง)

แนวคิดหลัก:
  RainBefore (9 คอลัมน์) เป็น "โครงผลลัพธ์หลัก" — คอลัมน์เดิมของมันอยู่ครบ
  Try2 (35 คอลัมน์) ให้แค่ 29 คอลัมน์ที่ RainBefore ไม่มี (At30Days, M_At30days...M11 ฯลฯ)
    ส่วน 6 คอลัมน์ที่ซ้ำกัน (Climate_station, Rain_station, Soil_type, Year,
    Planting_date, Planting_Julian_date) ไม่เอามาซ้ำ

  ใช้คีย์ join (ไม่ใช่ Planting_date ตรง ๆ เพราะ Planting_date ของ RainBefore เป็น
  string "DD/MM/YYYY" ส่วนของ Try2 เป็น datetime — join ตรง ๆ จะ match ไม่ติดเลย):
    Climate_station, Rain_station, Soil_type, Year, Planting_Julian_date

  [สำคัญ] ใช้ Planting_date แบบ datetime จาก Try2 แทนของ RainBefore (string) เสมอ
  เพราะถ้าเก็บเป็น string "DD/MM/YYYY" ไว้ แล้วเอาไฟล์นี้ไปโหลดใน rainbefore.py
  ทีหลัง (_load_template เรียก pd.to_datetime โดยไม่ใส่ dayfirst=True) วันที่กำกวม
  อย่าง "05/03/1981" จะถูกตีความผิดเป็น 5 พ.ค. แทนที่จะเป็น 5 มี.ค.

Join type: inner — เก็บเฉพาะแถวที่จับคู่ได้ทั้งสองไฟล์ (Try2 มีมากกว่า RainBefore)
"""

import os
import sys
from datetime import datetime

import pandas as pd

# คอนโซล Windows บางเครื่องไม่ใช่ UTF-8 (cp1252/cp874) ทำให้ print emoji/ภาษาไทยพัง
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# ── Constants ─────────────────────────────────────────────────────────────────
MAIN_FILE  = r"C:\Users\phatw\Downloads\Sugar_data_Try2.xlsx"      # แหล่งข้อมูลเสริม (29 คอลัมน์)
RAIN_FILE  = r"C:\Users\phatw\Downloads\sugar_RainBefore.xlsx"     # โครงผลลัพธ์หลัก (Template)
OUT_FILE   = r"C:\Users\phatw\Downloads\Sugar_data_merged.xlsx"

JOIN_KEYS  = ["Climate_station", "Rain_station", "Soil_type", "Year", "Planting_Julian_date"]


# ── Helpers ───────────────────────────────────────────────────────────────────

def log(message: str):
    print(f"[{datetime.now().strftime('%H:%M:%S')}]  {message}")


def load_excel(fpath: str, required_cols: list) -> pd.DataFrame:
    """โหลดไฟล์ Excel + ตรวจว่ามีคอลัมน์ที่จำเป็นครบ"""
    if not os.path.isfile(fpath):
        raise FileNotFoundError(f"ไม่พบไฟล์: {fpath}")

    df = pd.read_excel(fpath)
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise KeyError(f"ไม่พบคอลัมน์ {missing} ใน {os.path.basename(fpath)}")

    return df


def merge_into_rainbefore(df_rainbefore: pd.DataFrame, df_main: pd.DataFrame) -> pd.DataFrame:
    """
    Inner join ด้วย JOIN_KEYS โดยให้ df_rainbefore (Template) เป็นโครงผลลัพธ์หลัก
    แล้วต่อคอลัมน์ที่ df_rainbefore ยังไม่มีจาก df_main เข้าไป (คอลัมน์ซ้ำ — เช่น
    Planting_date — ใช้ของ df_main แทนเพราะเป็น datetime จริงเกือบทั้งหมด)

    หมายเหตุ: Planting_date ของ Try2 ที่จริงเป็น "object" dtype ปนกัน — ส่วนใหญ่เป็น
    datetime.datetime แต่มี 115 แถว (พบจริงตอนตรวจ) ที่เป็น string รูปแบบ "D/M/YY"
    (เช่น "1/3/83" = 1 มี.ค. 1983 ไม่ใช่ 3 ม.ค.) ต้อง parse ด้วย dayfirst=True เสมอ
    ไม่งั้นแถวพวกนี้จะได้วันที่ผิดเดือน/วันสลับกัน
    """
    # ── เตือนล่วงหน้าถ้าคีย์ join ไม่ unique (กันแถวซ้ำที่ join แล้วจะ fan-out) ──
    dup_rain = df_rainbefore.duplicated(subset=JOIN_KEYS).sum()
    dup_main = df_main.duplicated(subset=JOIN_KEYS).sum()
    if dup_rain:
        log(f"⚠️  พบคีย์ซ้ำ {dup_rain} แถวใน RainBefore — ผลลัพธ์อาจมีแถวมากกว่าที่คาด")
    if dup_main:
        log(f"⚠️  พบคีย์ซ้ำ {dup_main} แถวใน Try2 — ผลลัพธ์อาจมีแถวมากกว่าที่คาด")

    extra_cols = [c for c in df_main.columns if c not in df_rainbefore.columns]
    log(f"📋  คอลัมน์ที่ดึงมาจาก Try2 ({len(extra_cols)}): {', '.join(extra_cols)}")

    # ตัด Planting_date (string) ออกจากโครงหลักก่อน join — จะใช้ตัว datetime จาก Try2 แทน
    df_rb_base = df_rainbefore.drop(columns=["Planting_date"])
    main_subset = df_main[JOIN_KEYS + ["Planting_date"] + extra_cols].copy()

    # บังคับ parse เป็น datetime ด้วย dayfirst=True เสมอ (ค่าที่เป็น datetime อยู่แล้ว
    # จะผ่านเฉย ๆ ไม่กระทบ — กระทบเฉพาะแถวที่ยังเป็น string "D/M/YY")
    n_str_before = main_subset["Planting_date"].apply(lambda v: isinstance(v, str)).sum()
    main_subset["Planting_date"] = pd.to_datetime(
        main_subset["Planting_date"], dayfirst=True, errors="coerce")
    if n_str_before:
        log(f"🔧  แปลง Planting_date ที่เป็น string {n_str_before} แถวเป็น datetime "
            f"ด้วย dayfirst=True (กัน 1/3/83 ถูกอ่านเป็น 3 ม.ค. แทน 1 มี.ค.)")
    n_unparsed = main_subset["Planting_date"].isna().sum()
    if n_unparsed:
        log(f"⚠️  Planting_date parse ไม่ได้ {n_unparsed} แถว (กลายเป็น NaT)")

    df_merged = df_rb_base.merge(main_subset, on=JOIN_KEYS, how="inner")

    # จัดคอลัมน์ใหม่: โครง RainBefore เดิมก่อน (Planting_date เป็นตัว datetime แล้ว)
    # แล้วตามด้วยคอลัมน์เสริมจาก Try2
    final_cols = list(df_rainbefore.columns) + extra_cols
    df_merged = df_merged[final_cols]

    return df_merged


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    log("📂  กำลังโหลด sugar_RainBefore.xlsx (โครงผลลัพธ์หลัก / Template) ...")
    df_rain = load_excel(RAIN_FILE, JOIN_KEYS + ["Planting_date"])
    log(f"✅  โหลดสำเร็จ: {len(df_rain):,} แถว  |  {len(df_rain.columns)} คอลัมน์")

    log("📂  กำลังโหลด Sugar_data_Try2.xlsx (ข้อมูลเสริม) ...")
    df_main = load_excel(MAIN_FILE, JOIN_KEYS + ["Planting_date"])
    log(f"✅  โหลดสำเร็จ: {len(df_main):,} แถว  |  {len(df_main.columns)} คอลัมน์")

    log("🔗  กำลัง join (inner) ด้วยคีย์: " + ", ".join(JOIN_KEYS))
    df_merged = merge_into_rainbefore(df_rain, df_main)

    n_dropped = len(df_rain) - len(df_merged)
    log(f"✅  Join สำเร็จ: {len(df_merged):,} แถว  |  {len(df_merged.columns)} คอลัมน์")
    if n_dropped:
        log(f"📉  ตัดแถวที่ไม่มีคู่ใน Try2 ออก {n_dropped:,} แถว (จาก {len(df_rain):,} แถวเดิมของ RainBefore)")

    # ── ตรวจสอบความถูกต้องก่อนบันทึก ────────────────────────────────────────
    n_dup_out = df_merged.duplicated(subset=JOIN_KEYS).sum()
    if n_dup_out:
        log(f"⚠️  พบแถวซ้ำในผลลัพธ์ {n_dup_out:,} แถว (ตรวจคีย์ join อีกครั้ง)")
    else:
        log("✅  ไม่มีแถวซ้ำในผลลัพธ์")

    if not pd.api.types.is_datetime64_any_dtype(df_merged["Planting_date"]):
        raise TypeError("Planting_date ในผลลัพธ์ไม่ใช่ datetime — ตรวจ merge_into_rainbefore()")
    log("✅  Planting_date เป็น datetime จริง (ไม่ใช่ string กำกวม) พร้อมใช้กับ rainbefore.py ต่อได้")

    # หมายเหตุ: ไม่เช็ค Planting_date.dt.dayofyear เทียบ Planting_Julian_date เพราะข้อมูล
    # ชุดนี้นับ Planting_Julian_date อิงกับคอลัมน์ Year (ไม่ใช่ปีปฏิทินของ Planting_date เอง)
    # — พืชที่ปลูกช่วง พ.ย./ธ.ค. ของปีก่อนหน้าจะมีค่าติดลบได้ตามปกติ (เช่น ปลูก 1 พ.ย. 1981
    # แต่บันทึก Year=1982 → Planting_Julian_date=-61) ไม่ใช่ข้อผิดพลาด และ
    # Planting_Julian_date เป็นส่วนหนึ่งของคีย์ join อยู่แล้ว จึงตรงกันระหว่างสองไฟล์
    # โดยอัตโนมัติทุกแถวที่ join ติด ไม่ต้องเช็คซ้ำ

    for c in ["Rain_3d_before", "Rain_5d_before", "Rain_7d_before"]:
        if c not in df_merged.columns:
            raise KeyError(f"คอลัมน์ {c} หายไปหลัง merge — โครง RainBefore เดิมต้องอยู่ครบ")
    log("✅  คอลัมน์ Rain_3d/5d/7d_before จาก RainBefore ยังอยู่ครบ (ว่างรอ rainbefore.py เติมค่า)")

    log(f"💾  กำลังบันทึก: {OUT_FILE}")
    df_merged.to_excel(OUT_FILE, index=False)
    log("✅  บันทึกสำเร็จ")

    n_extra = len(df_merged.columns) - len(df_rain.columns)
    log("═" * 60)
    log("📊  สรุปผลลัพธ์")
    log(f"   แถว: {len(df_merged):,}  (คาด {len(df_rain):,} = จำนวนแถวของ RainBefore)")
    log(f"   คอลัมน์: {len(df_merged.columns)}  "
        f"(= {len(df_rain.columns)} เดิมของ RainBefore + {n_extra} เสริมจาก Try2)")
    log(f"   คอลัมน์ทั้งหมด: {list(df_merged.columns)}")
    log(f"   ไฟล์: {OUT_FILE}")
    log("═" * 60)


if __name__ == "__main__":
    main()
