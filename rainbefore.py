"""
Antecedent Rainfall Calculator v2.9
=====================================
Template-Join Mode

แนวคิดหลัก:
  ใช้ Template เป็น skeleton ตรง ๆ แล้ว JOIN ค่า rain เข้าไป
  → Output มีแถวเท่ากับ Template พอดี (ไม่มากกว่า ไม่น้อยกว่า)

Flow:
  1. โหลด Template (พืชใดก็ได้ — cassava/maize/อื่น ๆ) ทั้งไฟล์ (dropna Planting_date)
  2. Group template by Rain_station
  3. สำหรับแต่ละ Rain_station: โหลด _fill file ของสถานีนั้น
     → compute antecedent rain ทุกวัน
     → join กลับเข้า template rows ของสถานีนั้น ด้วย Planting_date
  4. รวมทุก group → export

Changelog v2.9:
  [NEW] แท็บ "รวมไฟล์" (Merge Columns) — เอาคอลัมน์ที่ไฟล์หนึ่งมีแต่อีกไฟล์ไม่มี
      ไปต่อเข้ากับ "ไฟล์โครงผลลัพธ์หลัก" ด้วยการ join แถวตามคีย์ที่เลือก (เลือกอัตโนมัติ
      จากคอลัมน์ร่วม แก้เองได้) เช่น เอาคอลัมน์จาก Sugar_data_Try2.xlsx ไปใส่ใน
      sugar_RainBefore.xlsx — โครงคอลัมน์ของไฟล์หลักอยู่ครบ
      • คอลัมน์ร่วมที่ชื่อมีคำว่า "date" จะเลือกฝั่งที่ parse เป็น datetime ได้ครบกว่า
        อัตโนมัติ (กัน string รูปแบบ "D/M/YY" ถูกอ่านสลับวัน/เดือนถ้าไม่ใส่ dayfirst=True)
      • เลือกได้ว่าจะ Inner Join (เก็บเฉพาะแถวที่ตรงกัน) หรือ Left Join (เก็บทุกแถวของ
        ไฟล์หลัก เติม NaN ถ้าไม่เจอคู่)
      • เตือนอัตโนมัติถ้าคีย์ join ไม่ unique ในไฟล์ใดไฟล์หนึ่ง หรือมีแถวซ้ำเกิดขึ้นหลัง join

Changelog v2.8:
  [NEW] Auto-update ผ่าน GitHub Releases — เช็คเวอร์ชันใหม่อัตโนมัติทุกครั้งที่เปิดโปรแกรม
      (เฉพาะตอนรันเป็น .exe บน Windows) หรือกดปุ่ม "เช็คอัปเดต" เอง ถ้าเจอเวอร์ชันใหม่
      จะดาวน์โหลดอัตโนมัติแล้วรอจังหวะที่ไม่ได้ประมวลผลอยู่ก่อนสลับไฟล์ + รีสตาร์ทให้เอง
      (เก็บไฟล์เก่าไว้เป็น .bak เผื่อย้อนกลับ)
  [NEW] แท็บ Main: "ไฟล์ผลลัพธ์เดิม (Reuse)" — เทียบ Template ใหม่กับไฟล์ผลลัพธ์ที่คำนวณ
      เสร็จแล้วก่อนหน้า แถวที่ตรงกันเป๊ะทุกคอลัมน์ (ยกเว้นค่าฝน) จะดึงค่าฝนจากไฟล์เดิม
      มาใช้ทันทีโดยไม่คำนวณซ้ำ เหลือเฉพาะแถวที่ไม่ตรงให้คำนวณตามปกติ — มีคอลัมน์
      Data_Source บอกที่มาของแต่ละแถว และเวลาทำมือที่ประหยัดได้แยกเป็นอีกหมวดในรายงาน
  [FIX] build_station_file_map ไม่ normalize รหัสสถานีจากชื่อไฟล์ → ไฟล์ที่ขึ้นต้นด้วย
      เลข 0 (เช่น "007_fill.xlsx") ไม่ match กับ Template ที่มี Rain_station=7
  [FIX] save_config ในขั้นตอนประมวลผลหลัก เขียนทับ config ทั้งไฟล์โดยไม่รวมค่าที่บันทึก
      จากแท็บขยายปี (year_spec หาย)
  [FIX] แท็บ "ขยายปี Template" รันงานหนักบน UI thread ตรง ๆ ทำให้หน้าต่างค้างเมื่อสร้าง
      Template หลายสิบปี/หลายกลุ่ม — ย้ายไปรันบน background thread แล้ว
  [FIX] จำนวนค่าฝนติดลบ (negative) ที่ถูกปรับเป็น 0 ถูกคำนวณไว้แต่ไม่เคยแสดงในรายงาน
      Data Quality — ตอนนี้แสดงแล้ว

Changelog v2.7:
  [NEW] ช่อง "ชื่อพืช" (Crop name) — พิมพ์ได้เอง ไม่บังคับ
      • ใช้กับ Template ที่โครงสร้างคอลัมน์เหมือนกันแต่เป็นคนละพืช
      • เติมชื่อพืชลงในชื่อไฟล์ผลลัพธ์อัตโนมัติ ทั้งไฟล์ Master_Antecedent_Rainfall
        และไฟล์ Template หลายปี (Year Expander) ช่วยแยกไฟล์เวลาทำหลายพืช
      • เดาให้อัตโนมัติจากชื่อไฟล์ Template ตอนโหลด (แก้ไขเองได้ตลอด)
      • ใช้ช่องเดียวกันทั้งแท็บ Main และแท็บขยายปี Template (sync กันอัตโนมัติ)
      • บันทึกค่าไว้ใน config ใช้ครั้งต่อไปได้เลย

Changelog v2.6:
  [NEW] แท็บ "ขยายปี Template" (Template Year Expander)
      • โหลด Template ตัวอย่าง (มี 1 ปี หรือหลายปีก็ได้) เป็นต้นแบบ
      • ตรวจจับกลุ่มอัตโนมัติจาก Climate_station / Rain_station / Soil_type ฯลฯ
      • หาช่วงวัน (เดือน-วัน) ของแต่ละกลุ่มจาก Planting_date ที่มีอยู่
      • ระบุปีที่ต้องการ (เช่น 1981-2020 หรือ 1981,1985,1990-1995)
      • สร้างแถวซ้ำรูปแบบเดิมให้ครบทุกปี คำนวณ Planting_Julian_date ใหม่
        ตามปฏิทินจริงของปีนั้น ๆ (รองรับปีอธิกสุรทินถูกต้อง)
      • คอลัมน์ Rain_*d_before จะถูกเว้นว่าง (NaN) รอให้ขั้นตอน Fill Rain เติมภายหลัง
      • บันทึกเป็นไฟล์ Template ใหม่ พร้อมใช้เป็น input ของขั้นตอน START ต่อได้ทันที

Changelog v2.5:
  [NEW] โหมด "ตัด 29 ก.พ." (Skip Leap Day)
      • เมื่อเปิด: ไม่นำ Feb 29 เข้า flat_data เลยตั้งแต่ขั้นตอนอ่านไฟล์
      • ผล: rolling window ของ 1 มี.ค. ในปีอธิกสุรทินจะดึง 28/27/26 ก.พ. ถูกต้อง
             Julian Date ของปีอธิกสุรทิน = ปี 365 วัน (ตรงกับปีปกติ)
      • Template ที่มี Planting_date = 29 ก.พ. → ยังคงอยู่ในผลลัพธ์ แต่ Rain = NaN
        (เพราะ lookup ไม่เจอวันนั้นในข้อมูลฝน)
      • Log แจ้งจำนวนวันที่ถูกตัดในแต่ละสถานี

Changelog v2.4 (correctness + robustness):
  [1] compute_antecedent: reindex เป็นช่วงวันต่อเนื่องก่อน rolling
      → หน้าต่างฝนสะสมไม่ "ข้าม" ช่องวันที่ที่หายไปอีกต่อไป (บั๊กเงียบที่อันตรายสุด)
  [2] นับจำนวนวันที่มีข้อมูลจริงในแต่ละหน้าต่าง (valid days)
      → มีตัวเลือก Strict ให้ผลลัพธ์เป็น NaN เมื่อหน้าต่างมีวัน missing
      → รายงานจำนวนแถวที่หน้าต่างไม่สมบูรณ์ใน Data Quality เสมอ
  [3] ใช้ min_periods = ขนาดหน้าต่าง → วันต้น record ที่มีข้อมูลก่อนหน้าไม่ครบ = NaN
  [4] dedupe วันที่ก่อน join → กัน crash เรื่อง non-unique index ใน .map()
  [+] เรียก messagebox / Toast ผ่าน main thread เสมอ (Tkinter thread-safe)
  [+] อ่าน CSV รองรับหลาย encoding (utf-8-sig / utf-8 / cp874 / tis-620)
  [+] export การันตีคอลัมน์ Rain_*_before เสมอ + ตัวเลือกแนบคอลัมน์คุณภาพข้อมูล
  [+] เตือนเมื่อมีไฟล์ _fill หลายไฟล์ขึ้นต้นด้วยรหัสสถานีเดียวกัน
  [+] log ตัวอย่างวันปลูกที่หาในไฟล์ฝนไม่เจอ
"""

import calendar
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
import urllib.error
import urllib.request
import warnings
from datetime import datetime
from pathlib import Path
from threading import Thread, Event

import numpy as np
import pandas as pd
import tkinter as tk
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from ttkbootstrap.toast import ToastNotification
from tkinter import filedialog, messagebox, scrolledtext

warnings.filterwarnings("ignore")

# ── Constants ─────────────────────────────────────────────────────────────────
MONTH_NAMES = ["Jan","Feb","Mar","Apr","May","Jun",
               "Jul","Aug","Sep","Oct","Nov","Dec"]
CONFIG_FILE = Path.home() / ".antecedent_rain_config.json"
TRACE_VALUE = 0.0
APP_VERSION = "2.9"
WINDOWS = (3, 5, 7)          # หน้าต่างฝนสะสม (วัน)
CSV_ENCODINGS = ("utf-8-sig", "utf-8", "cp874", "tis-620")
MATCH_CHECK_SECONDS_PER_ROW = 1   # เวลาทำมือโดยประมาณสำหรับ "ตรวจว่าแถวตรงกับไฟล์เดิมหรือไม่" ต่อแถว (เร็วกว่าคำนวณใหม่)

# ── [NEW] Auto-update (GitHub Releases) ─────────────────────────────────────
GITHUB_REPO       = "phatwichpp-glitch/rainbefore"
UPDATE_API_URL    = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
UPDATE_MIN_BYTES  = 1_000_000   # ไฟล์ที่ดาวน์โหลดมาเล็กกว่านี้ถือว่าผิดปกติ (ไม่ใช่ exe จริง) ไม่นำไปติดตั้ง


# ── Helpers ───────────────────────────────────────────────────────────────────

def open_folder(path: str):
    try:
        if sys.platform == "win32":    os.startfile(path)
        elif sys.platform == "darwin": import subprocess; subprocess.Popen(["open", path])
        else:                          import subprocess; subprocess.Popen(["xdg-open", path])
    except Exception: pass


def load_config() -> dict:
    try:
        if CONFIG_FILE.exists():
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception: pass
    return {}


def save_config(cfg: dict):
    try:
        CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception: pass


# ── [NEW] Auto-update helpers (GitHub Releases) ──────────────────────────────

def _parse_version(v: str) -> tuple:
    """'v2.8.1' / '2.8' / '2' → (2,8,1) / (2,8) / (2,) — เทียบกันได้ตรง ๆ ด้วย tuple comparison"""
    parts = re.findall(r"\d+", str(v))
    return tuple(int(p) for p in parts) if parts else (0,)


def check_for_update(timeout: int = 6) -> dict:
    """เช็คเวอร์ชันล่าสุดจาก GitHub Releases (UPDATE_API_URL)
    คืน dict {version, url, size, notes, html_url} ถ้ามีเวอร์ชันใหม่กว่า APP_VERSION
    และมีไฟล์ .exe แนบมาด้วย — ไม่งั้นคืน None เสมอ (ไม่โยน exception ออกไป
    เพราะเน็ตล่ม/GitHub ล่ม/rate limit ต้องไม่ทำให้โปรแกรมหลักพัง)"""
    try:
        req = urllib.request.Request(
            UPDATE_API_URL,
            headers={"User-Agent": "AntecedentRainfallCalculator",
                     "Accept": "application/vnd.github+json"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))

        latest_tag = str(data.get("tag_name", "")).strip()
        if not latest_tag or _parse_version(latest_tag) <= _parse_version(APP_VERSION):
            return None

        asset = next((a for a in data.get("assets", [])
                      if str(a.get("name", "")).lower().endswith(".exe")), None)
        if not asset:
            return None

        return {
            "version": latest_tag,
            "url": asset["browser_download_url"],
            "size": asset.get("size", 0),
            "notes": data.get("body", "") or "",
            "html_url": data.get("html_url", ""),
        }
    except Exception:
        return None


def download_update_file(url: str, dest_path: str, timeout: int = 120) -> bool:
    """ดาวน์โหลดไฟล์อัปเดตมาเก็บที่ dest_path คืน True ถ้าสำเร็จและไฟล์มีขนาดสมเหตุสมผล"""
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "AntecedentRainfallCalculator"})
        with urllib.request.urlopen(req, timeout=timeout) as resp, open(dest_path, "wb") as f:
            shutil.copyfileobj(resp, f)
        return os.path.getsize(dest_path) >= UPDATE_MIN_BYTES
    except Exception:
        return False


def fmt_duration(seconds: int) -> str:
    h, r = divmod(seconds, 3600); m, s = divmod(r, 60)
    if h: return f"{h}h {m}m {s}s"
    if m: return f"{m}m {s}s"
    return f"{s}s"


def fmt_date(ts) -> str:
    """แปลง Timestamp → 'd/m/yyyy' string แบบ cross-platform (ไม่ใช้ %-d)"""
    return f"{ts.day}/{ts.month}/{ts.year}"


def _looks_like_calendar_date(df: pd.DataFrame, col: str) -> bool:
    """คอลัมน์ 'วันที่จริง' (เช่น Planting_date) ไม่ใช่ Julian/numeric day
    (เช่น Planting_Julian_date ซึ่งชื่อมีคำว่า date เหมือนกันแต่ dtype เป็นตัวเลข)"""
    if "date" not in col.lower():
        return False
    return not pd.api.types.is_numeric_dtype(df[col])


def _coerce_datetime_dayfirst(series: pd.Series) -> pd.Series:
    """แปลงคอลัมน์ที่อาจเป็น datetime จริงปนกับ string 'D/M/YY' (เช่น export จาก Excel
    บางก้อน) ให้เป็น datetime ทั้งหมด — บังคับ dayfirst=True เสมอกัน 1/3/83 ถูกอ่าน
    เป็น 3 ม.ค. แทนที่จะเป็น 1 มี.ค. ค่าที่เป็น datetime อยู่แล้วจะผ่านเฉย ๆ ไม่กระทบ"""
    if pd.api.types.is_datetime64_any_dtype(series):
        return series
    return pd.to_datetime(series, dayfirst=True, errors="coerce")


def read_csv_robust(fpath: str, **kwargs) -> pd.DataFrame:
    """อ่าน CSV โดยลองหลาย encoding (ไฟล์ไทยจาก Excel มักเป็น cp874/utf-8-sig)"""
    last_err = None
    for enc in CSV_ENCODINGS:
        try:
            return pd.read_csv(fpath, encoding=enc, **kwargs)
        except (UnicodeDecodeError, UnicodeError) as e:
            last_err = e
            continue
    try:
        return pd.read_csv(fpath, encoding="utf-8", encoding_errors="replace", **kwargs)
    except Exception:
        raise last_err if last_err else RuntimeError("ไม่สามารถอ่านไฟล์ CSV ได้")


def parse_rain_value(raw) -> tuple:
    """Return (value_mm, flag) — flag in 'ok','trace','missing','negative'."""
    if pd.isna(raw): return np.nan, "missing"
    s = str(raw).strip().upper()
    if s in ("", "-", "NAN", "NONE", "NA", "N/A"): return np.nan, "missing"
    if s in ("T", "TRACE", "TR"): return TRACE_VALUE, "trace"
    try:
        v = float(s)
        return (0.0, "negative") if v < 0 else (v, "ok")
    except ValueError:
        return np.nan, "missing"


def compute_antecedent(df_rain: pd.DataFrame, strict_window: bool = False, skip_feb29: bool = False) -> pd.DataFrame:
    """
    คำนวณฝนสะสม 3/5/7 วัน ก่อนหน้า (ไม่รวมวันนั้น) — แบบ "อิงวันที่จริง"

    หมายเหตุ v2.5: ถ้าเปิดโหมด skip_feb29 ข้อมูลที่ส่งเข้ามาจะไม่มี Feb 29 แล้ว
    ดังนั้น reindex ที่ทำ full_idx จะมีช่องว่างที่ Feb 29 → กลายเป็น NaN → rolling
    จะ "ข้าม" ช่องนั้น ซึ่งไม่ใช่พฤติกรรมที่ต้องการ

    แก้: ถ้า df_rain ถูก pre-filtered (ไม่มี Feb 29) ให้ reindex เฉพาะวันที่มีใน
    df_rain เท่านั้น (ไม่ใช่ date_range แบบต่อเนื่อง) → rolling จะต่อเนื่องถูกต้อง
    โดยใช้ flag has_gaps เพื่อแยกพฤติกรรม:
      - has_gaps=False (ปกติ): reindex เป็น date_range ต่อเนื่อง (ตรวจจับวันหาย)
      - has_gaps=True (skip_feb29): ไม่ reindex → วันต่อเนื่องตามข้อมูลจริง
    """
    base = df_rain.drop_duplicates(subset="Date", keep="last").copy()
    s = base.set_index("Date")["Rain"].sort_index()

    if s.empty:
        out = pd.DataFrame(columns=["Date", "Rain"])
        for n in WINDOWS:
            out[f"Rain_{n}d"] = []
            out[f"Rain_{n}d_valid"] = []
        return out

    # skip_feb29=True: ข้อมูลถูกตัด Feb 29 แล้ว ไม่ reindex เป็น full date_range
    # (ถ้า reindex จะสร้าง NaN gap ที่ Feb 29 ขึ้นมาใหม่ → rolling ผิดอีก)
    if skip_feb29:
        # ข้อมูลถูกตัด Feb 29 แล้ว → ใช้ index ตามที่มีจริง (ไม่ reindex)
        # rolling จะนับตามลำดับแถว ซึ่งตรงกับเจตนา (Mar 1 ← Feb 28/27/26)
        rain0 = s.fillna(0.0)
        valid = s.notna().astype(float)
        out = pd.DataFrame({"Date": s.index, "Rain": s.values})
        for n in WINDOWS:
            total  = rain0.shift(1).rolling(window=n, min_periods=n).sum().round(1)
            nvalid = valid.shift(1).rolling(window=n, min_periods=n).sum()
            if strict_window:
                total = total.where(nvalid >= n)
            out[f"Rain_{n}d"] = total.values
            out[f"Rain_{n}d_valid"] = nvalid.fillna(0).to_numpy().astype(int)
    else:
        # โหมดปกติ: reindex เป็นช่วงวันต่อเนื่อง (ตรวจจับวันหาย)
        full_idx = pd.date_range(s.index.min(), s.index.max(), freq="D")
        s = s.reindex(full_idx)
        rain0 = s.fillna(0.0)
        valid = s.notna().astype(float)
        out = pd.DataFrame({"Date": s.index, "Rain": s.values})
        for n in WINDOWS:
            total  = rain0.shift(1).rolling(window=n, min_periods=n).sum().round(1)
            nvalid = valid.shift(1).rolling(window=n, min_periods=n).sum()
            if strict_window:
                total = total.where(nvalid >= n)
            out[f"Rain_{n}d"] = total.values
            out[f"Rain_{n}d_valid"] = nvalid.fillna(0).to_numpy().astype(int)

    return out


def read_fill_file(fpath: str, strict_window: bool = False,
                   skip_feb29: bool = False) -> tuple:
    """
    อ่านไฟล์ _fill แล้วคืน (df_rain, quality_dict)
    df_rain: Date (datetime), Rain, Rain_3d/5d/7d, Rain_3d/5d/7d_valid

    v2.5: skip_feb29=True → ข้าม Feb 29 ทุกปีอธิกสุรทิน ไม่นำเข้า flat_data
          ผลคือ rolling window ของ 1 มี.ค. = 28/27/26 ก.พ. (Julian Date ตรง)
    """
    if fpath.lower().endswith(".csv"):
        df_raw = read_csv_robust(fpath, header=None)
    else:
        with pd.ExcelFile(fpath) as xls:
            sname = next((s for s in xls.sheet_names if "fill" in s.lower()),
                         xls.sheet_names[0])
            df_raw = pd.read_excel(xls, sheet_name=sname, header=None)

    flat_data = []
    n_trace = n_missing = n_negative = 0
    n_year_cols = 0
    n_feb29_skipped = 0   # นับวันที่ถูกตัด

    for col in range(1, df_raw.shape[1]):
        cell_val = df_raw.iloc[1, col]
        if pd.isna(cell_val): continue
        yr_m = re.search(r"(19\d{2}|20\d{2})", str(cell_val).strip())
        if not yr_m: continue
        yr = int(yr_m.group(1))
        n_year_cols += 1

        is_leap = calendar.isleap(yr)
        days_pm = [31, 29 if is_leap else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]

        n_days_read = 0
        for mo in range(12):
            row0 = 2 + sum(days_pm[:mo])
            for day in range(1, days_pm[mo] + 1):
                # ── [NEW v2.5] ตัด Feb 29 ──────────────────────────────────
                if skip_feb29 and is_leap and mo == 1 and day == 29:
                    n_feb29_skipped += 1
                    continue   # ข้ามวันนี้ ไม่นำเข้า flat_data
                # ───────────────────────────────────────────────────────────

                rr = row0 + day - 1
                raw_val = df_raw.iloc[rr, col] if rr < len(df_raw) else np.nan
                val, flag = parse_rain_value(raw_val)
                if flag == "trace":      n_trace    += 1
                elif flag == "missing":  n_missing  += 1
                elif flag == "negative": n_negative += 1
                try:
                    flat_data.append({"Date": datetime(yr, mo + 1, day), "Rain": val})
                    n_days_read += 1
                except ValueError:
                    pass

    quality = {"rows": len(flat_data), "trace": n_trace,
               "missing": n_missing, "negative": n_negative,
               "year_cols": n_year_cols, "feb29_skipped": n_feb29_skipped}

    if not flat_data:
        return pd.DataFrame(), quality

    df_rain = pd.DataFrame(flat_data)

    # ส่ง skip_feb29 ตรงเข้า compute_antecedent (ไม่ใช้ custom attr เพราะ .copy() ทำให้หาย)
    df_rain = compute_antecedent(df_rain, strict_window=strict_window, skip_feb29=(skip_feb29 and n_feb29_skipped > 0))
    return df_rain, quality


def build_station_file_map(input_files: list) -> tuple:
    """
    station_id (str, normalized ผ่าน norm_station_id) → filepath
    โดย station_id ดิบ = ตัวเลขนำหน้าชื่อไฟล์
    คืน (mapping, collisions)  โดย collisions = [(station_id, [ไฟล์ที่ชนกัน]), ...]

    หมายเหตุ: ต้อง normalize sid ด้วย norm_station_id() เช่นเดียวกับฝั่ง Template
    (df_tmpl["_st_key"]) ไม่เช่นนั้นไฟล์ที่ชื่อขึ้นต้นด้วยเลข 0 นำหน้า เช่น
    '007_fill.xlsx' จะไม่ match กับสถานี Rain_station=7 ใน Template เลย
    """
    mapping = {}
    seen = {}
    for fpath in input_files:
        bname = os.path.basename(fpath)
        m = re.match(r"^(\d+)", bname)
        if m:
            sid = norm_station_id(m.group(1))
            seen.setdefault(sid, []).append(bname)
            mapping[sid] = fpath
    collisions = [(sid, names) for sid, names in seen.items() if len(names) > 1]
    return mapping, collisions


def norm_station_id(v) -> str:
    """แปลง station id ทุกรูปแบบ (int, float, str) → str ไม่มีทศนิยม"""
    try:
        return str(int(float(v)))
    except Exception:
        return str(v).strip()


# ── [NEW v2.7] Crop name helpers ────────────────────────────────────────────

def sanitize_filename_part(s: str) -> str:
    """ทำความสะอาดข้อความก่อนใช้เป็นส่วนหนึ่งของชื่อไฟล์ (ตัดอักขระต้องห้าม/เว้นวรรค)"""
    s = (s or "").strip()
    if not s:
        return ""
    s = re.sub(r'[\\/:*?"<>|]', "", s)
    s = re.sub(r"\s+", "_", s)
    return s.strip("_")


def guess_crop_name(filepath: str) -> str:
    """เดาชื่อพืชจากชื่อไฟล์ Template เช่น 'Maize_xxx.xlsx' → 'Maize'"""
    base = os.path.splitext(os.path.basename(filepath))[0]
    m = re.match(r"^([A-Za-zก-๙]+)", base)
    return m.group(1) if m else ""


# ── [NEW] Reuse-from-previous-file helpers ──────────────────────────────────

def get_row_identity_cols(df: pd.DataFrame) -> list:
    """คอลัมน์ที่ใช้ระบุ 'ตัวตน' ของแถว สำหรับเทียบ Template ใหม่กับไฟล์ผลลัพธ์เดิม
    = ทุกคอลัมน์ ยกเว้นคอลัมน์ผลลัพธ์ฝน (Rain_*d_before) และคอลัมน์คุณภาพข้อมูล (มีคำว่า valid)"""
    out = []
    for c in df.columns:
        cl = c.lower()
        if re.match(r"^rain_\d+d_before$", cl):
            continue
        if "valid" in cl:
            continue
        out.append(c)
    return out


def _normalize_key_value(v) -> str:
    """แปลงค่าคอลัมน์ identity ให้เป็น string เปรียบเทียบกันได้ ไม่สนใจ float vs int
    (เช่น 7 / 7.0 / '7' ต้องถือว่าเท่ากัน) — กันปัญหา dtype mismatch ระหว่าง 2 ไฟล์"""
    if pd.isna(v):
        return "<NA>"
    if isinstance(v, (int, np.integer)):
        return str(int(v))
    if isinstance(v, (float, np.floating)):
        return str(int(v)) if float(v).is_integer() else repr(float(v))
    return str(v).strip()


# ── Main Application ──────────────────────────────────────────────────────────

class AntecedentRainApp:

    def __init__(self, root):
        self.root = root
        self.root.title(f"🌧️  Antecedent Rainfall Calculator  v{APP_VERSION}")
        self.root.geometry("1100x900")
        self._center_window(1100, 900)

        self.input_files:   list = []
        self.template_file: str  = ""
        self.output_dir:    str  = ""
        self._tmpl_df:      pd.DataFrame = pd.DataFrame()

        # ── [NEW] Reuse จากไฟล์ผลลัพธ์เดิม ──────────────────────────────────
        self.reuse_file:    str  = ""
        self._reuse_df:     pd.DataFrame = pd.DataFrame()
        # ────────────────────────────────────────────────────────────────────

        # ── [NEW v2.9] รวมไฟล์ (Merge Columns) ────────────────────────────────
        self.merge_base_file:  str = ""
        self._merge_base_df:   pd.DataFrame = pd.DataFrame()
        self.merge_extra_file: str = ""
        self._merge_extra_df:  pd.DataFrame = pd.DataFrame()
        self.merge_key_vars:   dict = {}     # col_name -> tk.BooleanVar
        self.merge_inner_only  = tk.BooleanVar(value=True)
        # ────────────────────────────────────────────────────────────────────

        # ── [NEW v2.6] Template Year Expander ──────────────────────────────
        self.tmpl_sample_file:      str  = ""
        self._tmpl_sample_df:       pd.DataFrame = pd.DataFrame()
        self._tmpl_sample_meta_cols: list = []
        # ────────────────────────────────────────────────────────────────────

        self._cancel_event = Event()
        self._start_time   = None

        # ── [NEW] Auto-update ────────────────────────────────────────────────
        self._busy = False                # True ระหว่างกำลังประมวลผล/ขยายปี — เลื่อนการรีสตาร์ทอัปเดตถ้ายังไม่ว่าง
        self._pending_update = None       # (version, downloaded_exe_path) รอ apply
        # ────────────────────────────────────────────────────────────────────

        cfg = load_config()
        self.export_csv            = tk.BooleanVar(value=cfg.get("export_csv", False))
        self.strict_window         = tk.BooleanVar(value=cfg.get("strict_window", False))
        self.include_quality_cols  = tk.BooleanVar(value=cfg.get("include_quality_cols", False))
        # ── [NEW v2.5] ──────────────────────────────────────────────────────
        self.skip_feb29            = tk.BooleanVar(value=cfg.get("skip_feb29", False))
        # ────────────────────────────────────────────────────────────────────
        # ── [NEW v2.6] ──────────────────────────────────────────────────────
        self.year_spec_var         = tk.StringVar(value=cfg.get("year_spec", ""))
        # ────────────────────────────────────────────────────────────────────
        # ── [NEW v2.7] ──────────────────────────────────────────────────────
        self.crop_name_var         = tk.StringVar(value=cfg.get("crop_name", ""))
        # ────────────────────────────────────────────────────────────────────
        if cfg.get("output_dir") and os.path.isdir(cfg["output_dir"]):
            self.output_dir = cfg["output_dir"]

        self._build_ui()
        if self.output_dir:
            self.lbl_folder.config(text=self.output_dir, bootstyle="primary")

        self._update_clock()
        self.log(f"🚀  Antecedent Rainfall Calculator v{APP_VERSION} พร้อมทำงาน")
        self.log("📋  Template-Join Mode — Output = แถวใน Template เป๊ะ ๆ")
        self.log("✅  v2.5: เพิ่มโหมด 'ตัด 29 ก.พ.' (Skip Leap Day)")
        self.log("✅  v2.6: เพิ่มแท็บ 'ขยายปี Template' (Template Year Expander)")
        self.log("✅  v2.7: เพิ่มช่อง 'ชื่อพืช' ใส่ในชื่อไฟล์ผลลัพธ์ได้")
        self.log("✅  v2.8: เพิ่ม Auto-update + ไฟล์ผลลัพธ์เดิม (Reuse) + แก้บั๊กหลายจุด")
        self.log("✅  v2.9: เพิ่มแท็บ 'รวมไฟล์' (Merge Columns)")

        # ── [NEW] เช็คอัปเดตอัตโนมัติตอนเปิดโปรแกรม (เฉพาะตอนรันเป็น .exe บน Windows) ─
        if getattr(sys, "frozen", False) and sys.platform == "win32":
            Thread(target=self._check_update_bg, daemon=True).start()
        # ────────────────────────────────────────────────────────────────────────

    # ─────────────────────────────────────────────────────────────────────────
    # Thread-safe UI helpers
    # ─────────────────────────────────────────────────────────────────────────

    def _ui_info(self, title, msg):
        self.root.after(0, lambda: messagebox.showinfo(title, msg))

    def _ui_warn(self, title, msg):
        self.root.after(0, lambda: messagebox.showwarning(title, msg))

    def _ui_error(self, title, msg):
        self.root.after(0, lambda: messagebox.showerror(title, msg))

    def _ui_toast(self, title, msg):
        def _show():
            ToastNotification(title=title, message=msg,
                              duration=4000, bootstyle=SUCCESS).show_toast()
        self.root.after(0, _show)

    # ─────────────────────────────────────────────────────────────────────────
    # [NEW] Auto-update (GitHub Releases) — เช็คทุกครั้งที่เปิดโปรแกรม (ถ้าเป็น .exe)
    # หรือกดปุ่ม "เช็คอัปเดต" เอง — เจอเวอร์ชันใหม่จะดาวน์โหลดอัตโนมัติ แล้วรอจังหวะ
    # ที่ไม่ได้ประมวลผลอยู่ (self._busy) ก่อนสลับไฟล์ + รีสตาร์ทให้เอง
    # ─────────────────────────────────────────────────────────────────────────

    def _check_update_bg(self, manual: bool = False):
        info = check_for_update()
        if not info:
            if manual:
                self._ui_info("เช็คอัปเดต", f"คุณใช้เวอร์ชันล่าสุดอยู่แล้ว (v{APP_VERSION})")
            return

        self.log(f"🆕  พบเวอร์ชันใหม่ v{info['version']} (ปัจจุบัน v{APP_VERSION}) "
                 f"— กำลังดาวน์โหลดอัตโนมัติ ...", "success")
        tmp_path = os.path.join(tempfile.gettempdir(),
                                f"rainbefore_update_{info['version']}.exe")
        ok = download_update_file(info["url"], tmp_path)

        if not ok:
            self.log("⚠️  ดาวน์โหลดอัปเดตอัตโนมัติล้มเหลว (เน็ตล่ม/ไฟล์ไม่สมบูรณ์) "
                     "— เปิดหน้าดาวน์โหลดให้แทน", "warn")
            if info.get("html_url"):
                self.root.after(0, lambda: open_folder(info["html_url"]))
            if manual:
                self._ui_warn("ดาวน์โหลดล้มเหลว",
                              f"พบเวอร์ชันใหม่ v{info['version']} แต่ดาวน์โหลดอัตโนมัติไม่สำเร็จ\n"
                              "เปิดหน้าดาวน์โหลดให้แล้ว กรุณาโหลด/ติดตั้งเอง")
            return

        self.log(f"✅  ดาวน์โหลดอัปเดต v{info['version']} เสร็จแล้ว "
                 f"— จะรีสตาร์ทอัตโนมัติเมื่อไม่ได้ประมวลผลอยู่", "success")
        self._pending_update = (info["version"], tmp_path)
        self.root.after(0, self._maybe_apply_pending_update)

    def _maybe_apply_pending_update(self):
        if not self._pending_update:
            return
        if self._busy:
            # กำลังประมวลผล/ขยายปีอยู่ — เลื่อนไปเช็คใหม่อีก 5 วิ ไม่ขัดจังหวะงานที่ทำค้างอยู่
            self.root.after(5000, self._maybe_apply_pending_update)
            return

        version, tmp_path = self._pending_update
        self._pending_update = None
        self._ui_toast("🆕 กำลังอัปเดต", f"กำลังอัปเดตเป็น v{version} แล้วรีสตาร์ทโปรแกรม ...")
        self.log(f"🔁  กำลังอัปเดตเป็น v{version} และรีสตาร์ทโปรแกรม ...", "success")
        self.root.after(1500, lambda: self._apply_update_and_restart(tmp_path))

    def _apply_update_and_restart(self, new_exe_path: str):
        """สลับไฟล์ exe เก่า → ใหม่ ด้วย batch script ที่รอให้ process ปัจจุบันปิดก่อน
        (ไฟล์ exe ที่กำลังรันอยู่ลบ/เขียนทับตรง ๆ ไม่ได้บน Windows) แล้วเปิดตัวใหม่ขึ้นมาเอง
        ไฟล์เก่าถูกเก็บไว้เป็น .bak เผื่อต้องย้อนกลับ"""
        try:
            cur_exe = sys.executable
            pid = os.getpid()
            bat_path = os.path.join(tempfile.gettempdir(), "rainbefore_update.bat")
            bat_content = (
                "@echo off\r\n"
                ":wait\r\n"
                f'tasklist /FI "PID eq {pid}" 2^>NUL | find "{pid}" >NUL\r\n'
                "if not errorlevel 1 (\r\n"
                "    timeout /t 1 /nobreak >NUL\r\n"
                "    goto wait\r\n"
                ")\r\n"
                f'move /Y "{cur_exe}" "{cur_exe}.bak" >NUL\r\n'
                f'move /Y "{new_exe_path}" "{cur_exe}" >NUL\r\n'
                f'start "" "{cur_exe}"\r\n'
                'del "%~f0"\r\n'
            )
            with open(bat_path, "w", encoding="utf-8") as f:
                f.write(bat_content)
            subprocess.Popen(["cmd", "/c", bat_path],
                             creationflags=subprocess.CREATE_NO_WINDOW)
        except Exception as e:
            self.log(f"❌  อัปเดตอัตโนมัติล้มเหลว: {e}", "error")
            return
        self.root.after(300, lambda: (self.root.destroy(), os._exit(0)))

    # ─────────────────────────────────────────────────────────────────────────
    # UI
    # ─────────────────────────────────────────────────────────────────────────

    def _center_window(self, w, h):
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth()  // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"+{x}+{y}")

    def _build_ui(self):
        top = ttk.Frame(self.root, padding=(16, 10), bootstyle="info")
        top.pack(fill=X)
        ttk.Label(top, text=f"🌧️  Antecedent Rainfall  v{APP_VERSION}",
                  font=("Tahoma", 15, "bold"), bootstyle="inverse-info").pack(side=LEFT)
        ttk.Label(top, text="Template-Join Mode  •  Output = Template แถวต่อแถว",
                  font=("Tahoma", 10), bootstyle="inverse-info").pack(side=LEFT, padx=12)
        ttk.Button(top, text="🔄  เช็คอัปเดต", bootstyle="light-outline", padding=2,
                   command=lambda: Thread(target=self._check_update_bg,
                                          args=(True,), daemon=True).start()
                   ).pack(side=RIGHT)

        self.nb = ttk.Notebook(self.root, bootstyle="info")
        self.nb.pack(fill=BOTH, expand=YES, padx=10, pady=(6, 0))

        tab_main  = ttk.Frame(self.nb, padding=10)
        tab_yexp  = ttk.Frame(self.nb, padding=10)
        tab_merge = ttk.Frame(self.nb, padding=10)
        tab_stats = ttk.Frame(self.nb, padding=10)
        tab_help  = ttk.Frame(self.nb, padding=10)
        self.nb.add(tab_main,  text="  ⚙️  Main  ")
        self.nb.add(tab_yexp,  text="  🆕  ขยายปี Template  ")
        self.nb.add(tab_merge, text="  🔗  รวมไฟล์  ")
        self.nb.add(tab_stats, text="  📊  Data Quality  ")
        self.nb.add(tab_help,  text="  ❓  Help  ")

        self._build_main_tab(tab_main)
        self._build_yearexpand_tab(tab_yexp)
        self._build_merge_tab(tab_merge)
        self._build_stats_tab(tab_stats)
        self._build_help_tab(tab_help)

        sb = ttk.Frame(self.root, padding=(8, 3), bootstyle="secondary")
        sb.pack(fill=X, side=BOTTOM)
        self.lbl_status = ttk.Label(sb, text="Ready",
                                     bootstyle="inverse-secondary", font=("Consolas", 9))
        self.lbl_status.pack(side=LEFT)
        self.lbl_clock = ttk.Label(sb, text="",
                                    bootstyle="inverse-secondary", font=("Consolas", 9))
        self.lbl_clock.pack(side=RIGHT)

    def _build_main_tab(self, parent):
        left = ttk.Frame(parent, width=440)
        left.pack(side=LEFT, fill=Y, padx=(0, 14))
        left.pack_propagate(False)
        right = ttk.Frame(parent)
        right.pack(side=RIGHT, fill=BOTH, expand=YES)

        # 1. Files
        fc = ttk.Labelframe(left, text=" 📂  1. ไฟล์ข้อมูล ", padding=12)
        fc.pack(fill=X, pady=(0, 8))

        ttk.Button(fc, text="เลือกไฟล์ข้อมูลดิบ (_fill)  [*.xlsx / *.csv]",
                   command=self.browse_files, bootstyle="primary-outline").pack(fill=X, pady=(0, 3))
        self.lbl_file_count = ttk.Label(fc, text="ยังไม่ได้เลือกไฟล์", bootstyle="secondary")
        self.lbl_file_count.pack(anchor=W, pady=(0, 8))

        ttk.Button(fc, text="เลือกไฟล์ Template  (พืชใดก็ได้ .xlsx)",
                   command=self.browse_template, bootstyle="warning-outline").pack(fill=X, pady=(0, 3))
        self.lbl_template = ttk.Label(fc, text="ยังไม่ได้เลือก Template",
                                       bootstyle="secondary", wraplength=390)
        self.lbl_template.pack(anchor=W, pady=(0, 8))

        # ── [NEW v2.7] ชื่อพืช (ไม่บังคับ) ─────────────────────────────────
        ttk.Label(fc, text="🌱  ชื่อพืช (ไม่บังคับ — ใส่ในชื่อไฟล์ผลลัพธ์)",
                  font=("Tahoma", 8), bootstyle="secondary").pack(anchor=W)
        ttk.Entry(fc, textvariable=self.crop_name_var,
                  font=("Tahoma", 10)).pack(fill=X, pady=(0, 8))
        # ────────────────────────────────────────────────────────────────────

        ttk.Button(fc, text="เลือกโฟลเดอร์ผลลัพธ์",
                   command=self.browse_folder, bootstyle="info-outline").pack(fill=X, pady=(0, 3))
        self.lbl_folder = ttk.Label(fc, text="ยังไม่ได้เลือก",
                                     bootstyle="secondary", wraplength=390)
        self.lbl_folder.pack(anchor=W, pady=(0, 6))

        ttk.Button(fc, text="📁  เปิดโฟลเดอร์ผลลัพธ์",
                   command=self._open_output_folder, bootstyle="secondary-outline").pack(fill=X)

        # 2. Template info
        ic = ttk.Labelframe(left, text=" 📋  2. Template Summary ", padding=12)
        ic.pack(fill=X, pady=(0, 8))
        self.lbl_tmpl_info = ttk.Label(ic, text="— ยังไม่ได้โหลด Template —",
                                        bootstyle="secondary", font=("Consolas", 9),
                                        wraplength=390, justify=LEFT)
        self.lbl_tmpl_info.pack(anchor=W)
        self.btn_tmpl_detail = ttk.Button(ic, text="🔎  ดูรายละเอียด",
                                           command=self._show_tmpl_detail,
                                           bootstyle="warning-outline", padding=2)

        # ── [NEW] 3. Reuse จากไฟล์ผลลัพธ์เดิม (ไม่บังคับ) ───────────────────
        rc = ttk.Labelframe(left, text=" 🔁  3. ไฟล์ผลลัพธ์เดิม (Reuse — ไม่บังคับ) ", padding=12)
        rc.pack(fill=X, pady=(0, 8))
        ttk.Label(rc, text="ถ้าเลือก: แถวที่ตรงกับไฟล์เดิม 100% (ทุกคอลัมน์ยกเว้นค่าฝน)\n"
                            "จะดึงค่าฝนจากไฟล์เดิมมาใช้เลย ไม่คำนวณซ้ำ — เหลือเฉพาะ\n"
                            "แถวที่ไม่ตรงให้โปรแกรมคำนวณตามปกติ",
                  font=("Tahoma", 8), bootstyle="secondary", wraplength=390,
                  justify=LEFT).pack(anchor=W, pady=(0, 6))
        ttk.Button(rc, text="เลือกไฟล์ผลลัพธ์เดิม (Master_Antecedent_Rainfall_*.xlsx)",
                   command=self.browse_reuse_file, bootstyle="success-outline").pack(fill=X, pady=(0, 3))
        self.lbl_reuse_file = ttk.Label(rc, text="ไม่ได้ใช้ฟีเจอร์นี้",
                                         bootstyle="secondary", wraplength=390)
        self.lbl_reuse_file.pack(anchor=W)
        ttk.Button(rc, text="✖  ล้างไฟล์ผลลัพธ์เดิม",
                   command=self._clear_reuse_file, bootstyle="secondary-outline", padding=2).pack(anchor=W, pady=(4, 0))

        # 4. Options ─────────────────────────────────────────────────────────
        oc = ttk.Labelframe(left, text=" ⚙️  4. ตัวเลือก ", padding=12)
        oc.pack(fill=X, pady=(0, 8))

        ttk.Checkbutton(oc, text="Export CSV ด้วย (นอกจาก XLSX)",
                        variable=self.export_csv,
                        bootstyle="round-toggle").pack(anchor=W, pady=2)

        ttk.Checkbutton(oc,
                        text="Strict: ถ้าหน้าต่างมีวัน missing → ผลลัพธ์ = NaN",
                        variable=self.strict_window,
                        bootstyle="round-toggle").pack(anchor=W, pady=2)

        ttk.Checkbutton(oc,
                        text="แนบคอลัมน์คุณภาพข้อมูล (Rain_*d_validdays)",
                        variable=self.include_quality_cols,
                        bootstyle="round-toggle").pack(anchor=W, pady=2)

        # ── [NEW v2.5] ตัด 29 ก.พ. ─────────────────────────────────────────
        sep = ttk.Separator(oc, orient="horizontal")
        sep.pack(fill=X, pady=(6, 4))

        feb29_frame = ttk.Frame(oc)
        feb29_frame.pack(anchor=W, fill=X)

        ttk.Checkbutton(
            feb29_frame,
            text="📅  ตัดวันที่ 29 ก.พ. ออก (Skip Leap Day)",
            variable=self.skip_feb29,
            bootstyle="warning-round-toggle",
            command=self._on_skip_feb29_toggle,
        ).pack(anchor=W)

        self.lbl_feb29_hint = ttk.Label(
            feb29_frame,
            text="   → Julian Date ปีอธิกสุรทิน = ปีปกติ\n"
                 "      (1 มี.ค. นับวันย้อนหลัง 28/27/26 ก.พ.)",
            font=("Tahoma", 8), bootstyle="warning",
        )
        # แสดง hint เฉพาะเมื่อเปิดโหมด
        if self.skip_feb29.get():
            self.lbl_feb29_hint.pack(anchor=W, pady=(2, 0))
        # ────────────────────────────────────────────────────────────────────

        # 4. Actions
        ac = ttk.Frame(left); ac.pack(fill=X, pady=6)
        ttk.Button(ac, text="🔍  Preview ไฟล์ _fill แรก",
                   command=self._preview_first_file, bootstyle="light").pack(fill=X, pady=(0, 4))
        self.btn_run = ttk.Button(ac, text="🚀  START — Fill Rain into Template",
                                  command=self.start_thread, bootstyle="success", padding=12)
        self.btn_run.pack(fill=X, pady=(0, 4))
        self.btn_cancel = ttk.Button(ac, text="⛔  ยกเลิก",
                                     command=self._request_cancel,
                                     bootstyle="danger-outline", state=DISABLED)
        self.btn_cancel.pack(fill=X)

        # Right: progress + log
        pf = ttk.Frame(right); pf.pack(fill=X, pady=(0, 4))
        ttk.Label(pf, text="⏳  Progress:", font=("Tahoma", 10, "bold")).pack(side=LEFT, padx=(0, 6))
        self.progress_var = tk.DoubleVar(value=0)
        ttk.Progressbar(pf, variable=self.progress_var, maximum=100,
                        bootstyle="success-striped").pack(side=LEFT, fill=X, expand=YES)
        self.lbl_pct = ttk.Label(pf, text="0%", font=("Tahoma", 10, "bold"),
                                  bootstyle="success", width=6)
        self.lbl_pct.pack(side=LEFT, padx=(6, 0))

        lh = ttk.Frame(right); lh.pack(fill=X, pady=(8, 2))
        ttk.Label(lh, text="🖥️  SYSTEM LOG", font=("Consolas", 11, "bold")).pack(side=LEFT)
        ttk.Button(lh, text="🗑  ล้าง", bootstyle="secondary-outline",
                   command=self._clear_log, padding=2).pack(side=RIGHT)

        self.log_text = scrolledtext.ScrolledText(
            right, bg="#1a1a2e", fg="#00e5ff", font=("Consolas", 10),
            borderwidth=0, state=DISABLED, insertbackground="#00e5ff")
        self.log_text.pack(fill=BOTH, expand=YES)
        self.log_text.tag_config("warn",    foreground="#ffcc00")
        self.log_text.tag_config("error",   foreground="#ff4444")
        self.log_text.tag_config("success", foreground="#00ff99")
        self.log_text.tag_config("info",    foreground="#00e5ff")

    # ── [NEW v2.5] toggle hint label ────────────────────────────────────────
    def _on_skip_feb29_toggle(self):
        if self.skip_feb29.get():
            self.lbl_feb29_hint.pack(anchor=W, pady=(2, 0))
            self.log("📅  Skip Leap Day เปิดแล้ว — Feb 29 จะถูกตัดออกจากข้อมูลฝน", "warn")
        else:
            self.lbl_feb29_hint.pack_forget()
            self.log("📅  Skip Leap Day ปิดแล้ว — ใช้ข้อมูลทุกวันตามปกติ")
    # ────────────────────────────────────────────────────────────────────────

    # ═════════════════════════════════════════════════════════════════════════
    # [NEW v2.6] Template Year Expander — สร้าง Template ซ้ำหลายปีจากตัวอย่าง 1 ปี
    # ═════════════════════════════════════════════════════════════════════════

    def _build_yearexpand_tab(self, parent):
        left = ttk.Frame(parent, width=440)
        left.pack(side=LEFT, fill=Y, padx=(0, 14))
        left.pack_propagate(False)
        right = ttk.Frame(parent)
        right.pack(side=RIGHT, fill=BOTH, expand=YES)

        intro = ttk.Label(
            left,
            text="📌  ใช้ Template ที่มีอยู่แล้ว (เช่น 1 ปี) เป็นต้นแบบ\n"
                 "     แล้วสร้างแถวรูปแบบเดียวกันซ้ำให้ครบทุกปีที่ต้องการ\n"
                 "     (ช่วงวันที่ปลูกแบบเดิม, Julian date คำนวณใหม่ตามปฏิทินจริง)",
            font=("Tahoma", 9), bootstyle="secondary", wraplength=420, justify=LEFT)
        intro.pack(anchor=W, pady=(0, 10))

        # 1. เลือกไฟล์ต้นแบบ
        fc = ttk.Labelframe(left, text=" 📂  1. Template ตัวอย่าง ", padding=12)
        fc.pack(fill=X, pady=(0, 8))
        ttk.Button(fc, text="เลือกไฟล์ Template ตัวอย่าง  [*.xlsx]",
                   command=self.browse_template_sample,
                   bootstyle="warning-outline").pack(fill=X, pady=(0, 3))
        self.lbl_sample_file = ttk.Label(fc, text="ยังไม่ได้เลือกไฟล์",
                                          bootstyle="secondary", wraplength=390)
        self.lbl_sample_file.pack(anchor=W, pady=(0, 8))

        # ── [NEW v2.7] ชื่อพืช (ไม่บังคับ) — ใช้ตัวแปรร่วมกับแท็บ Main ─────
        ttk.Label(fc, text="🌱  ชื่อพืช (ไม่บังคับ — ใส่ในชื่อไฟล์ผลลัพธ์)",
                  font=("Tahoma", 8), bootstyle="secondary").pack(anchor=W)
        ttk.Entry(fc, textvariable=self.crop_name_var,
                  font=("Tahoma", 10)).pack(fill=X)
        # ────────────────────────────────────────────────────────────────────

        # 2. ระบุปี
        yc = ttk.Labelframe(left, text=" 📅  2. ปีที่ต้องการสร้าง ", padding=12)
        yc.pack(fill=X, pady=(0, 8))
        ttk.Label(yc, text="พิมพ์ปี เช่น  1981-2020  หรือ  1981,1985,1990-1995",
                  font=("Tahoma", 8), bootstyle="secondary").pack(anchor=W, pady=(0, 4))
        ttk.Entry(yc, textvariable=self.year_spec_var,
                  font=("Consolas", 11)).pack(fill=X)

        # 3. Actions
        ac = ttk.Frame(left); ac.pack(fill=X, pady=6)
        self.btn_year_expand = ttk.Button(ac, text="🚀  สร้าง Template หลายปี",
                   command=self.run_year_expand,
                   bootstyle="success", padding=12)
        self.btn_year_expand.pack(fill=X)
        ttk.Label(
            ac, text="ผลลัพธ์จะบันทึกลงโฟลเดอร์ผลลัพธ์เดียวกับแท็บ Main\n"
                     "(เลือกโฟลเดอร์ผลลัพธ์ในแท็บ Main ก่อน ถ้ายังไม่ได้เลือก)",
            font=("Tahoma", 8), bootstyle="secondary", wraplength=420,
            justify=LEFT).pack(anchor=W, pady=(6, 0))

        # Right: preview / log
        lh = ttk.Frame(right); lh.pack(fill=X, pady=(0, 2))
        ttk.Label(lh, text="🔎  ANALYSIS / RESULT", font=("Consolas", 11, "bold")).pack(side=LEFT)
        ttk.Button(lh, text="🗑  ล้าง", bootstyle="secondary-outline",
                   command=self._clear_ye_log, padding=2).pack(side=RIGHT)

        self.ye_text = scrolledtext.ScrolledText(
            right, bg="#1a1a2e", fg="#00e5ff", font=("Consolas", 10),
            borderwidth=0, state=DISABLED, insertbackground="#00e5ff")
        self.ye_text.pack(fill=BOTH, expand=YES)
        self.ye_text.tag_config("warn",    foreground="#ffcc00")
        self.ye_text.tag_config("error",   foreground="#ff4444")
        self.ye_text.tag_config("success", foreground="#00ff99")
        self.ye_text.tag_config("info",    foreground="#00e5ff")

        self._log_ye("🆕  แท็บขยายปี Template พร้อมใช้งาน")
        self._log_ye("   เลือกไฟล์ Template ตัวอย่าง แล้วระบุปีที่ต้องการ จากนั้นกดสร้าง")

    def _log_ye(self, message: str, level: str = "info"):
        tag = level
        if level == "info":
            if "⚠️" in message or "WARNING" in message.upper(): tag = "warn"
            elif "❌" in message or "ERROR" in message.upper():  tag = "error"
            elif "✅" in message or "✨" in message:              tag = "success"

        def _upd():
            self.ye_text.config(state=tk.NORMAL)
            self.ye_text.insert(
                tk.END, f"[{datetime.now().strftime('%H:%M:%S')}]  {message}\n", tag)
            self.ye_text.see(tk.END)
            self.ye_text.config(state=tk.DISABLED)
        self.root.after(0, _upd)

    def _clear_ye_log(self):
        self.ye_text.config(state=tk.NORMAL)
        self.ye_text.delete(1.0, tk.END)
        self.ye_text.config(state=tk.DISABLED)

    # ── Browsing / loading sample template ──────────────────────────────────

    def browse_template_sample(self):
        file = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls")])
        if not file:
            return
        self.tmpl_sample_file = file
        name = os.path.basename(file)
        self.lbl_sample_file.config(text=f"Template ตัวอย่าง: {name}", bootstyle="warning")

        # ── [NEW v2.7] เดาชื่อพืชจากชื่อไฟล์ ถ้ายังไม่ได้กรอกเอง ───────────
        if not self.crop_name_var.get().strip():
            guess = guess_crop_name(file)
            if guess:
                self.crop_name_var.set(guess)
                self._log_ye(f"🌱  เดาชื่อพืชจากชื่อไฟล์: '{guess}' (แก้ไขได้ที่ช่อง 'ชื่อพืช')")
        # ────────────────────────────────────────────────────────────────────

        self._load_template_sample(file)

    @staticmethod
    def _get_meta_cols(df: pd.DataFrame) -> list:
        """คอลัมน์ 'คงที่ต่อกลุ่ม' = ทุกคอลัมน์ ยกเว้น Year / Planting_date /
        Planting_Julian_date / Rain_*d_before / คอลัมน์คุณภาพข้อมูล (มีคำว่า valid)"""
        exclude_exact = {"Year", "Planting_date", "Planting_Julian_date"}
        out = []
        for c in df.columns:
            if c in exclude_exact:
                continue
            cl = c.lower()
            if re.match(r"^rain_\d+d_before$", cl):
                continue
            if "valid" in cl:
                continue
            out.append(c)
        return out

    def _load_template_sample(self, file: str):
        self._log_ye("📂  กำลังโหลด Template ตัวอย่าง ...")
        try:
            df = pd.read_excel(file)
            if "Planting_date" not in df.columns:
                raise KeyError("ไม่พบคอลัมน์ 'Planting_date' ใน Template")

            df = df.dropna(subset=["Planting_date"]).copy()
            df["Planting_date"] = pd.to_datetime(df["Planting_date"], errors="coerce")
            df = df.dropna(subset=["Planting_date"]).reset_index(drop=True)

            if df.empty:
                raise ValueError("ไม่พบแถวที่มี Planting_date ที่ใช้ได้เลย")

            meta_cols = self._get_meta_cols(df)
            self._tmpl_sample_df = df
            self._tmpl_sample_meta_cols = meta_cols

            groups = (df.groupby(meta_cols, dropna=False, sort=False)
                      if meta_cols else [((), df)])
            n_groups = len(groups) if meta_cols else 1

            self._log_ye(f"✅  โหลดสำเร็จ: {len(df):,} แถว  |  {n_groups} กลุ่ม", "success")
            self._log_ye(f"   คอลัมน์: {', '.join(df.columns.tolist())}")
            self._log_ye(f"   คอลัมน์กลุ่ม (คงที่/ปี): {', '.join(meta_cols) if meta_cols else '(ไม่มี — ทั้งไฟล์เป็นกลุ่มเดียว)'}")

            for key, grp in groups:
                grp_sorted = grp.sort_values("Planting_date")
                d0, d1 = grp_sorted["Planting_date"].iloc[0], grp_sorted["Planting_date"].iloc[-1]
                yrs = (sorted(grp_sorted["Year"].dropna().astype(int).unique().tolist())
                       if "Year" in grp_sorted.columns else [])
                key_vals = key if isinstance(key, tuple) else (key,)
                key_str = (", ".join(f"{c}={v}" for c, v in zip(meta_cols, key_vals))
                           if meta_cols else "(ทั้งไฟล์)")
                self._log_ye(f"   • {key_str}")
                self._log_ye(f"       ช่วงวัน: {d0.strftime('%d/%m')} → {d1.strftime('%d/%m')}"
                             f"  ({len(grp_sorted)} วัน/ปี)  |  ปีตัวอย่างในไฟล์: {yrs}")

            self._log_ye("📅  พร้อมแล้ว — ใส่ปีที่ต้องการแล้วกด 'สร้าง Template หลายปี'")

        except Exception as e:
            self._tmpl_sample_df = pd.DataFrame()
            self._tmpl_sample_meta_cols = []
            self._log_ye(f"❌  โหลด Template ตัวอย่างล้มเหลว: {e}", "error")
            messagebox.showerror("Template Error", str(e))

    # ── Year spec parsing ────────────────────────────────────────────────────

    @staticmethod
    def parse_year_spec(spec: str) -> list:
        """แปลงข้อความปี เช่น '1981-2020' หรือ '1981,1985,1990-1995' → list[int] เรียงแล้ว"""
        spec = (spec or "").strip()
        if not spec:
            raise ValueError("กรุณาระบุปีที่ต้องการ เช่น 1981-2020 หรือ 1981,1985,1990-1995")
        years = set()
        for token in re.split(r"[,\s]+", spec):
            if not token:
                continue
            m = re.match(r"^(\d{4})\s*-\s*(\d{4})$", token)
            if m:
                a, b = int(m.group(1)), int(m.group(2))
                if a > b:
                    a, b = b, a
                years.update(range(a, b + 1))
            elif re.match(r"^\d{4}$", token):
                years.add(int(token))
            else:
                raise ValueError(f"รูปแบบปีไม่ถูกต้อง: '{token}'  (ใช้ปี ค.ศ. 4 หลัก เช่น 1981 หรือ 1981-2020)")
        if not years:
            raise ValueError("ไม่พบปีที่ถูกต้องจากข้อความที่ระบุ")
        return sorted(years)

    # ── Date-pattern expansion ───────────────────────────────────────────────

    @staticmethod
    def _expand_group_dates(dates: pd.Series) -> list:
        """
        รับ Planting_date ของกลุ่มเดียว (เรียงตามวันที่) → คืน list ของ
        ((month, day), year_offset) ตามลำดับเดิม โดย year_offset จะ +1 ทุกครั้งที่
        เดือน-วัน 'ย้อนกลับ' (ใช้รองรับช่วงปลูกที่คาบเกี่ยวข้ามปี เช่น พ.ย.→ม.ค.)
        """
        dates_sorted = dates.sort_values()
        pairs = [(d.month, d.day) for d in dates_sorted]
        out, prev, off = [], None, 0
        for p in pairs:
            if prev is not None and p < prev:
                off += 1
            out.append((p, off))
            prev = p
        return out

    def _generate_multiyear_df(self, years: list) -> tuple:
        """สร้าง DataFrame Template หลายปีจาก self._tmpl_sample_df + ปีที่เลือก
        คืน (df_out, warnings_list)"""
        df = self._tmpl_sample_df
        meta_cols = self._tmpl_sample_meta_cols
        out_cols = df.columns.tolist()
        rain_cols  = [c for c in out_cols if re.match(r"^rain_\d+d_before$", c.lower())]
        valid_cols = [c for c in out_cols if "valid" in c.lower()]

        warnings_list = []
        rows = []

        groups = (df.groupby(meta_cols, dropna=False, sort=False)
                  if meta_cols else [((), df)])

        for key, grp in groups:
            key_vals = key if isinstance(key, tuple) else (key,)
            meta_dict = dict(zip(meta_cols, key_vals)) if meta_cols else {}
            pattern = self._expand_group_dates(grp["Planting_date"])

            for y in years:
                for (m, d), yoff in pattern:
                    actual_year = y + yoff
                    try:
                        pdate = datetime(actual_year, m, d)
                    except ValueError:
                        warnings_list.append(
                            f"ข้าม {d:02d}/{m:02d}/{actual_year} (ไม่ใช่วันที่จริง เช่น 29 ก.พ. ในปีที่ไม่ใช่ปีอธิกสุรทิน)")
                        continue
                    row = dict(meta_dict)
                    row["Year"] = y
                    row["Planting_date"] = pdate
                    row["Planting_Julian_date"] = pdate.timetuple().tm_yday
                    for c in rain_cols:
                        row[c] = np.nan
                    for c in valid_cols:
                        row[c] = np.nan
                    rows.append(row)

        df_out = pd.DataFrame(rows)
        if df_out.empty:
            return df_out, warnings_list

        df_out = df_out[out_cols]
        sort_cols = (meta_cols if meta_cols else []) + ["Planting_date"]
        df_out = df_out.sort_values(sort_cols).reset_index(drop=True)
        return df_out, warnings_list

    # ── Run ───────────────────────────────────────────────────────────────────

    def run_year_expand(self):
        if self._tmpl_sample_df.empty:
            messagebox.showwarning("ยังไม่มี Template", "กรุณาเลือกไฟล์ Template ตัวอย่างก่อน")
            return
        if not self.output_dir:
            messagebox.showwarning("ยังไม่ได้เลือกโฟลเดอร์ผลลัพธ์",
                                   "กรุณาเลือกโฟลเดอร์ผลลัพธ์ในแท็บ Main ก่อน")
            return
        try:
            years = self.parse_year_spec(self.year_spec_var.get())
        except ValueError as e:
            messagebox.showwarning("ปีไม่ถูกต้อง", str(e))
            return

        # [FIX] เดิม method นี้รันบน UI thread ตรง ๆ — Template หลายสิบปี/หลายกลุ่ม
        # จะทำให้หน้าต่างค้าง ตอนนี้ย้ายงานหนักไปรันบน background Thread เหมือน
        # _process_core และเรียก UI ผ่าน _ui_*/​_log_ye (thread-safe) เท่านั้น
        self.btn_year_expand.config(state=DISABLED)
        Thread(target=self._year_expand_core, args=(years,), daemon=True).start()

    def _year_expand_core(self, years: list):
        self._busy = True   # [NEW] กันการสลับไฟล์อัปเดตขัดจังหวะงานที่กำลังรัน
        try:
            self._log_ye(f"🚀  กำลังสร้าง Template ปี {years[0]}–{years[-1]} ({len(years)} ปี) ...")
            try:
                df_out, warns = self._generate_multiyear_df(years)
            except Exception as e:
                self._log_ye(f"❌  เกิดข้อผิดพลาด: {e}", "error")
                self._log_ye(traceback.format_exc(), "error")
                self._ui_error("เกิดข้อผิดพลาด", str(e))
                return

            if df_out.empty:
                self._log_ye("❌  ไม่สามารถสร้างแถวใดได้เลย (ตรวจสอบ Template ตัวอย่าง/ปีที่ระบุ)", "error")
                self._ui_warn("ไม่มีผลลัพธ์", "ไม่สามารถสร้างแถวใดได้เลย")
                return

            if warns:
                shown = warns[:20]
                for w in shown:
                    self._log_ye(f"⚠️  {w}", "warn")
                if len(warns) > len(shown):
                    self._log_ye(f"⚠️  ... และอีก {len(warns) - len(shown)} รายการ", "warn")

            base = os.path.splitext(os.path.basename(self.tmpl_sample_file))[0]
            ts = datetime.now().strftime("%Y%m%d_%H%M")
            # ── [NEW v2.7] ใส่ชื่อพืชนำหน้าชื่อไฟล์ถ้ามีการระบุ ──────────────────
            crop = sanitize_filename_part(self.crop_name_var.get())
            crop_prefix = f"{crop}_" if crop else ""
            out_path = os.path.join(
                self.output_dir,
                f"{crop_prefix}{base}_MultiYear_{years[0]}-{years[-1]}_{ts}.xlsx")
            # ────────────────────────────────────────────────────────────────────

            try:
                df_out.to_excel(out_path, index=False)
            except Exception as e:
                self._log_ye(f"❌  บันทึกไฟล์ล้มเหลว: {e}", "error")
                self._ui_error("บันทึกล้มเหลว", str(e))
                return

            self._log_ye(f"✅  สร้างสำเร็จ: {len(df_out):,} แถว  |  ไฟล์: {os.path.basename(out_path)}", "success")
            if warns:
                self._log_ye(f"⚠️  ข้ามไปทั้งหมด {len(warns)} วัน (ดูรายละเอียดด้านบน)", "warn")
            self.log(f"✅  ขยาย Template หลายปีสำเร็จ: {os.path.basename(out_path)}  ({len(df_out):,} แถว)", "success")

            save_config({**load_config(),
                         "year_spec": self.year_spec_var.get(),
                         "crop_name": self.crop_name_var.get()})  # [NEW v2.7]

            self._ui_toast("✅ สำเร็จ", f"สร้าง Template {len(df_out):,} แถว สำหรับ {len(years)} ปี")
            self._ui_info(
                "สำเร็จ",
                f"สร้าง Template หลายปีสำเร็จ!\n\n"
                f"ไฟล์: {os.path.basename(out_path)}\n"
                f"จำนวนแถว: {len(df_out):,}\n"
                f"ปี: {years[0]}–{years[-1]}  ({len(years)} ปี)"
                + (f"\n\n⚠️  ข้ามไป {len(warns)} วัน (วันที่ไม่มีจริง เช่น 29 ก.พ.)" if warns else "")
                + "\n\nนำไฟล์นี้ไปใช้เป็น Template ในแท็บ Main เพื่อเติมข้อมูลฝนต่อได้เลย")
        finally:
            self._busy = False   # [NEW]
            self.root.after(0, lambda: self.btn_year_expand.config(state=NORMAL))

    # ═════════════════════════════════════════════════════════════════════════
    # [NEW v2.9] รวมไฟล์ (Merge Columns) — เอาคอลัมน์เสริมจากไฟล์หนึ่งไปต่อใน
    # ไฟล์โครงผลลัพธ์หลัก (เช่น เอา Sugar_data_Try2.xlsx ไปใส่ใน sugar_RainBefore.xlsx)
    # ═════════════════════════════════════════════════════════════════════════

    def _build_merge_tab(self, parent):
        left = ttk.Frame(parent, width=440)
        left.pack(side=LEFT, fill=Y, padx=(0, 14))
        left.pack_propagate(False)
        right = ttk.Frame(parent)
        right.pack(side=RIGHT, fill=BOTH, expand=YES)

        intro = ttk.Label(
            left,
            text="📌  เอาคอลัมน์ที่ไฟล์หนึ่งมีแต่อีกไฟล์ไม่มี ไปต่อเข้ากับ\n"
                 "     'ไฟล์โครงผลลัพธ์หลัก' โดย join แถวด้วยคีย์ที่เลือก\n"
                 "     (เช่น เอาคอลัมน์จาก Sugar_data_Try2.xlsx ไปใส่ใน\n"
                 "     sugar_RainBefore.xlsx — โครงคอลัมน์ของไฟล์หลักจะอยู่ครบ)",
            font=("Tahoma", 9), bootstyle="secondary", wraplength=420, justify=LEFT)
        intro.pack(anchor=W, pady=(0, 10))

        # 1. เลือกไฟล์
        fc = ttk.Labelframe(left, text=" 📂  1. เลือกไฟล์ ", padding=12)
        fc.pack(fill=X, pady=(0, 8))
        ttk.Button(fc, text="เลือกไฟล์โครงผลลัพธ์หลัก  [*.xlsx]",
                   command=self.browse_merge_base, bootstyle="warning-outline").pack(fill=X, pady=(0, 3))
        self.lbl_merge_base = ttk.Label(fc, text="ยังไม่ได้เลือกไฟล์",
                                        bootstyle="secondary", wraplength=390)
        self.lbl_merge_base.pack(anchor=W, pady=(0, 8))

        ttk.Button(fc, text="เลือกไฟล์ข้อมูลเสริม  [*.xlsx]",
                   command=self.browse_merge_extra, bootstyle="primary-outline").pack(fill=X, pady=(0, 3))
        self.lbl_merge_extra = ttk.Label(fc, text="ยังไม่ได้เลือกไฟล์",
                                         bootstyle="secondary", wraplength=390)
        self.lbl_merge_extra.pack(anchor=W)

        # 2. คีย์ join
        kc = ttk.Labelframe(left, text=" 🔑  2. คีย์สำหรับ Join ", padding=12)
        kc.pack(fill=X, pady=(0, 8))
        ttk.Label(kc, text="เลือกคอลัมน์ที่ใช้จับคู่แถว (ค่าต้องตรงกันเป๊ะทั้งสองไฟล์)\n"
                            "ระบบเลือกให้อัตโนมัติเมื่อโหลดไฟล์ครบ 2 ไฟล์ — แก้ไขเองได้",
                  font=("Tahoma", 8), bootstyle="secondary", wraplength=390,
                  justify=LEFT).pack(anchor=W, pady=(0, 6))
        self.merge_key_frame = ttk.Frame(kc)
        self.merge_key_frame.pack(fill=X)
        ttk.Label(self.merge_key_frame, text="— เลือกไฟล์ทั้งสองก่อน —",
                  bootstyle="secondary").pack(anchor=W)

        # 3. ตัวเลือก
        oc = ttk.Labelframe(left, text=" ⚙️  3. ตัวเลือก ", padding=12)
        oc.pack(fill=X, pady=(0, 8))
        ttk.Checkbutton(oc, text="เก็บเฉพาะแถวที่จับคู่ได้ทั้งสองไฟล์ (Inner Join)",
                        variable=self.merge_inner_only,
                        bootstyle="round-toggle").pack(anchor=W, pady=2)
        ttk.Label(oc, text="ปิด = Left Join (เก็บทุกแถวของไฟล์หลัก เติม NaN ถ้าไม่เจอคู่)",
                  font=("Tahoma", 8), bootstyle="secondary", wraplength=390).pack(anchor=W)

        # 4. Actions
        ac = ttk.Frame(left); ac.pack(fill=X, pady=6)
        self.btn_merge_run = ttk.Button(ac, text="🚀  รวมไฟล์", command=self.run_merge_files,
                                        bootstyle="success", padding=12)
        self.btn_merge_run.pack(fill=X)
        ttk.Label(
            ac, text="ผลลัพธ์จะบันทึกลงโฟลเดอร์ผลลัพธ์เดียวกับแท็บ Main\n"
                     "(เลือกโฟลเดอร์ผลลัพธ์ในแท็บ Main ก่อน ถ้ายังไม่ได้เลือก)",
            font=("Tahoma", 8), bootstyle="secondary", wraplength=420,
            justify=LEFT).pack(anchor=W, pady=(6, 0))

        # Right: log
        lh = ttk.Frame(right); lh.pack(fill=X, pady=(0, 2))
        ttk.Label(lh, text="🔎  ANALYSIS / RESULT", font=("Consolas", 11, "bold")).pack(side=LEFT)
        ttk.Button(lh, text="🗑  ล้าง", bootstyle="secondary-outline",
                   command=self._clear_merge_log, padding=2).pack(side=RIGHT)

        self.merge_text = scrolledtext.ScrolledText(
            right, bg="#1a1a2e", fg="#00e5ff", font=("Consolas", 10),
            borderwidth=0, state=DISABLED, insertbackground="#00e5ff")
        self.merge_text.pack(fill=BOTH, expand=YES)
        self.merge_text.tag_config("warn",    foreground="#ffcc00")
        self.merge_text.tag_config("error",   foreground="#ff4444")
        self.merge_text.tag_config("success", foreground="#00ff99")
        self.merge_text.tag_config("info",    foreground="#00e5ff")

        self._log_merge("🆕  แท็บรวมไฟล์พร้อมใช้งาน")
        self._log_merge("   เลือกไฟล์โครงผลลัพธ์หลักและไฟล์ข้อมูลเสริม จากนั้นกดรวมไฟล์")

    def _log_merge(self, message: str, level: str = "info"):
        tag = level
        if level == "info":
            if "⚠️" in message or "WARNING" in message.upper(): tag = "warn"
            elif "❌" in message or "ERROR" in message.upper():  tag = "error"
            elif "✅" in message or "✨" in message:              tag = "success"

        def _upd():
            self.merge_text.config(state=tk.NORMAL)
            self.merge_text.insert(
                tk.END, f"[{datetime.now().strftime('%H:%M:%S')}]  {message}\n", tag)
            self.merge_text.see(tk.END)
            self.merge_text.config(state=tk.DISABLED)
        self.root.after(0, _upd)

    def _clear_merge_log(self):
        self.merge_text.config(state=tk.NORMAL)
        self.merge_text.delete(1.0, tk.END)
        self.merge_text.config(state=tk.DISABLED)

    # ── Browsing / loading ───────────────────────────────────────────────────

    def browse_merge_base(self):
        file = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if not file:
            return
        self.merge_base_file = file
        self.lbl_merge_base.config(text=f"โครงหลัก: {os.path.basename(file)}", bootstyle="warning")
        self._load_merge_file(file, is_base=True)

    def browse_merge_extra(self):
        file = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if not file:
            return
        self.merge_extra_file = file
        self.lbl_merge_extra.config(text=f"เสริม: {os.path.basename(file)}", bootstyle="primary")
        self._load_merge_file(file, is_base=False)

    def _load_merge_file(self, file: str, is_base: bool):
        self._log_merge(f"📂  กำลังโหลด {os.path.basename(file)} ...")
        try:
            df = pd.read_excel(file)
            if df.empty:
                raise ValueError("ไฟล์นี้ไม่มีข้อมูลเลย")
        except Exception as e:
            if is_base:
                self._merge_base_df = pd.DataFrame()
            else:
                self._merge_extra_df = pd.DataFrame()
            self._log_merge(f"❌  โหลดล้มเหลว: {e}", "error")
            messagebox.showerror("โหลดไฟล์ล้มเหลว", str(e))
            return

        if is_base:
            self._merge_base_df = df
        else:
            self._merge_extra_df = df
        self._log_merge(f"✅  โหลดสำเร็จ: {len(df):,} แถว  |  {len(df.columns)} คอลัมน์", "success")

        if not self._merge_base_df.empty and not self._merge_extra_df.empty:
            self._analyze_merge_files()

    def _analyze_merge_files(self):
        """เปรียบเทียบโครงสร้าง 2 ไฟล์ + สร้าง checkbox คีย์ join ให้อัตโนมัติ"""
        df_base  = self._merge_base_df
        df_extra = self._merge_extra_df

        shared     = [c for c in df_base.columns if c in df_extra.columns]
        base_only  = [c for c in df_base.columns if c not in df_extra.columns]
        extra_only = [c for c in df_extra.columns if c not in df_base.columns]

        self._log_merge(f"📋  คอลัมน์ร่วม ({len(shared)}): {', '.join(shared) or '(ไม่มี)'}")
        self._log_merge(f"📋  เฉพาะไฟล์หลัก ({len(base_only)}): {', '.join(base_only) or '(ไม่มี)'}")
        self._log_merge(f"📋  คอลัมน์ที่จะถูกเพิ่มจากไฟล์เสริม ({len(extra_only)}): "
                        f"{', '.join(extra_only) or '(ไม่มี)'}")

        for w in self.merge_key_frame.winfo_children():
            w.destroy()
        self.merge_key_vars = {}

        if not shared:
            ttk.Label(self.merge_key_frame, text="⚠️  ไม่มีคอลัมน์ร่วมกันเลย — join ไม่ได้",
                      bootstyle="danger").pack(anchor=W)
            self._log_merge("❌  ไม่มีคอลัมน์ร่วมกันเลยระหว่างสองไฟล์ — เลือกไฟล์อื่น", "error")
            return

        for col in shared:
            is_date_like = _looks_like_calendar_date(df_base, col) or _looks_like_calendar_date(df_extra, col)
            var = tk.BooleanVar(value=not is_date_like)
            self.merge_key_vars[col] = var
            suffix = "  (คอลัมน์วันที่ — มักไม่ใช้เป็นคีย์)" if is_date_like else ""
            ttk.Checkbutton(self.merge_key_frame, text=col + suffix, variable=var,
                            bootstyle="round-toggle").pack(anchor=W)

        self._log_merge("📅  พร้อมแล้ว — ตรวจคีย์ join ด้านบนแล้วกด 'รวมไฟล์'")

    # ── Run ───────────────────────────────────────────────────────────────────

    def run_merge_files(self):
        if self._merge_base_df.empty or self._merge_extra_df.empty:
            messagebox.showwarning("ยังไม่มีไฟล์", "กรุณาเลือกไฟล์โครงผลลัพธ์หลักและไฟล์เสริมก่อน")
            return
        if not self.output_dir:
            messagebox.showwarning("ยังไม่ได้เลือกโฟลเดอร์ผลลัพธ์",
                                   "กรุณาเลือกโฟลเดอร์ผลลัพธ์ในแท็บ Main ก่อน")
            return
        key_cols = [c for c, v in self.merge_key_vars.items() if v.get()]
        if not key_cols:
            messagebox.showwarning("ยังไม่ได้เลือกคีย์", "กรุณาเลือกคอลัมน์อย่างน้อย 1 คอลัมน์เป็นคีย์ join")
            return

        self.btn_merge_run.config(state=DISABLED)
        Thread(target=self._merge_core, args=(key_cols,), daemon=True).start()

    def _merge_core(self, key_cols: list):
        self._busy = True
        try:
            df_base  = self._merge_base_df.copy()
            df_extra = self._merge_extra_df.copy()
            join_type = "inner" if self.merge_inner_only.get() else "left"

            # ── เตือนถ้าคีย์ join ไม่ unique (กันแถวซ้ำที่ join แล้วจะ fan-out) ──
            dup_base  = df_base.duplicated(subset=key_cols).sum()
            dup_extra = df_extra.duplicated(subset=key_cols).sum()
            if dup_base:
                self._log_merge(f"⚠️  พบคีย์ซ้ำ {dup_base:,} แถวในไฟล์หลัก "
                                f"— ผลลัพธ์อาจมีแถวมากกว่าที่คาด", "warn")
            if dup_extra:
                self._log_merge(f"⚠️  พบคีย์ซ้ำ {dup_extra:,} แถวในไฟล์เสริม "
                                f"— ผลลัพธ์อาจมีแถวมากกว่าที่คาด", "warn")

            extra_unique_cols = [c for c in df_extra.columns if c not in df_base.columns]
            shared_non_key = [c for c in df_base.columns
                              if c in df_extra.columns and c not in key_cols]

            # ── คอลัมน์ร่วมที่ไม่ใช่คีย์ (เช่น Planting_date) — ถ้าเป็นคอลัมน์ "date"
            #    เลือกฝั่งที่ parse เป็น datetime ได้ครบกว่า (กัน string "D/M/YY" ที่
            #    parse แบบไม่ใส่ dayfirst=True แล้วผิด) ไม่งั้นใช้ของไฟล์หลักตามปกติ ──
            extra_subset_cols = list(key_cols)
            for col in shared_non_key:
                if not (_looks_like_calendar_date(df_base, col) or _looks_like_calendar_date(df_extra, col)):
                    continue   # ไม่ใช่ date-like (เช่น Julian date ที่เป็นตัวเลข) → เก็บของไฟล์หลักไว้เฉย ๆ
                base_dt  = _coerce_datetime_dayfirst(df_base[col])
                extra_dt = _coerce_datetime_dayfirst(df_extra[col])
                base_ok  = int(base_dt.notna().sum())
                extra_ok = int(extra_dt.notna().sum())
                if extra_ok >= base_ok:
                    df_base = df_base.drop(columns=[col])
                    df_extra[col] = extra_dt
                    extra_subset_cols.append(col)
                    self._log_merge(f"🔧  ใช้ {col} จากไฟล์เสริม (parse เป็น datetime ได้ "
                                    f"{extra_ok:,}/{len(df_extra):,} แถว) แทนของไฟล์หลัก", "warn")
                else:
                    df_base[col] = base_dt
                    self._log_merge(f"🔧  ใช้ {col} จากไฟล์หลัก (parse เป็น datetime ได้ "
                                    f"{base_ok:,}/{len(df_base):,} แถว)")

            extra_subset = df_extra[extra_subset_cols + extra_unique_cols]
            self._log_merge(f"🔗  กำลัง {join_type} join ด้วยคีย์: {', '.join(key_cols)}")
            df_merged = df_base.merge(extra_subset, on=key_cols, how=join_type)

            n_dup_out = df_merged.duplicated(subset=key_cols).sum()
            if n_dup_out:
                self._log_merge(f"⚠️  พบแถวซ้ำในผลลัพธ์ {n_dup_out:,} แถว (ตรวจคีย์ join อีกครั้ง)", "warn")
            else:
                self._log_merge("✅  ไม่มีแถวซ้ำในผลลัพธ์", "success")

            n_dropped = len(df_base) - len(df_merged) if join_type == "inner" else 0
            self._log_merge(f"✅  Join สำเร็จ: {len(df_merged):,} แถว  |  "
                            f"{len(df_merged.columns)} คอลัมน์", "success")
            if n_dropped > 0:
                self._log_merge(f"📉  ตัดแถวที่ไม่มีคู่ในไฟล์เสริมออก {n_dropped:,} แถว", "warn")

            ts = datetime.now().strftime("%Y%m%d_%H%M")
            base_name = os.path.splitext(os.path.basename(self.merge_base_file))[0]
            out_path = os.path.join(self.output_dir, f"{base_name}_merged_{ts}.xlsx")
            df_merged.to_excel(out_path, index=False)
            self._log_merge(f"💾  บันทึก: {os.path.basename(out_path)}", "success")
            self.log(f"✅  รวมไฟล์สำเร็จ: {os.path.basename(out_path)}  "
                     f"({len(df_merged):,} แถว)", "success")

            self._ui_toast("✅ รวมไฟล์สำเร็จ",
                           f"{len(df_merged):,} แถว → {os.path.basename(out_path)}")
            self._ui_info(
                "สำเร็จ",
                f"รวมไฟล์สำเร็จ!\n\n"
                f"ไฟล์: {os.path.basename(out_path)}\n"
                f"แถว: {len(df_merged):,}\n"
                f"คอลัมน์: {len(df_merged.columns)}\n\n"
                f"นำไฟล์นี้ไปใช้ต่อได้เลย")

        except Exception as e:
            self._log_merge(f"❌  เกิดข้อผิดพลาด: {e}", "error")
            self._log_merge(traceback.format_exc(), "error")
            self._ui_error("เกิดข้อผิดพลาด", str(e))
        finally:
            self._busy = False
            self.root.after(0, lambda: self.btn_merge_run.config(state=NORMAL))

    def _build_stats_tab(self, parent):
        ttk.Label(parent, text="Data Quality Report",
                  font=("Tahoma", 13, "bold")).pack(anchor=W, pady=(0, 6))
        self.stats_text = scrolledtext.ScrolledText(
            parent, bg="#0d1117", fg="#c9d1d9", font=("Consolas", 10),
            borderwidth=0, state=DISABLED)
        self.stats_text.pack(fill=BOTH, expand=YES)

    def _build_help_tab(self, parent):
        help_text = f"""
ANTECEDENT RAINFALL CALCULATOR  v{APP_VERSION}  — Template-Join Mode
═══════════════════════════════════════════════════════════════

📌  แท็บ "ขยายปี Template" (Template Year Expander) — NEW v2.6
──────────────────────────────────────────────────────────────
  ใช้เมื่อ: มี Template ตัวอย่างอยู่แล้ว 1 ปี (หรือหลายปี) แล้วต้องการ
            สร้างแถวรูปแบบเดิมซ้ำให้ครบทุกปีที่ต้องการ โดยไม่ต้องพิมพ์มือ

  วิธีใช้:
    1. เลือกไฟล์ Template ตัวอย่าง (ต้องมีคอลัมน์ Planting_date)
    2. โปรแกรมจะตรวจช่วงวันปลูก (เดือน-วัน) ของแต่ละกลุ่มสถานี/ชุดดินให้อัตโนมัติ
    3. พิมพ์ปีที่ต้องการ เช่น "1981-2020" หรือ "1981,1985,1990-1995"
    4. กด "สร้าง Template หลายปี" → ได้ไฟล์ Template ใหม่ในโฟลเดอร์ผลลัพธ์
       (เลือกโฟลเดอร์ผลลัพธ์ในแท็บ Main ก่อน)

  หลักการ:
    • ใช้ช่วงวัน (เดือน-วัน) เดิมจาก Template ตัวอย่าง ทำซ้ำทุกปีที่ระบุ
    • Planting_Julian_date คำนวณใหม่ตามปฏิทินจริงของปีนั้น ๆ (รองรับปีอธิกสุรทิน)
    • คอลัมน์ Rain_*d_before จะเว้นว่างไว้ (NaN) — ใช้ไฟล์ผลลัพธ์นี้เป็น
      Template ในแท็บ Main เพื่อเติมข้อมูลฝนต่อได้ทันที
    • ถ้าช่วงวันคาบเกี่ยวข้ามปี (เช่น พ.ย. → ม.ค.) โปรแกรมจะเลื่อนปีให้ถูกต้อง
    • ถ้า Template ตัวอย่างมี Planting_date = 29 ก.พ. และปีที่สร้างไม่ใช่
      ปีอธิกสุรทิน วันนั้นจะถูกข้าม (แจ้งเตือนใน log)

📌  วิธีใช้งาน
───────────────
1. เลือกไฟล์ข้อมูลดิบ (_fill) — xlsx หรือ csv หลายไฟล์ได้
   → ชื่อไฟล์ต้องขึ้นต้นด้วยรหัสสถานี เช่น "450006_fill.xlsx"
2. เลือกไฟล์ Template (พืชใดก็ได้ เช่น cassava_RainBefore.xlsx, maize_RainBefore.xlsx, ฯลฯ)
3. เลือกโฟลเดอร์ผลลัพธ์
4. กด START

📌  หลักการ Template-Join
──────────────────────────
  โหลด Template ทั้งไฟล์ (เป็น output skeleton)
  group by Rain_station
  join rain values เข้าทีละสถานี ด้วย Planting_date
  → Output มีแถวเท่า template พอดี 100%

📌  โหมด "ตัด 29 ก.พ." (Skip Leap Day) — NEW v2.5
──────────────────────────────────────────────────
  ปัญหา: ปีอธิกสุรทิน (366 วัน) มี Feb 29 ทำให้ Julian Date
          ของ 1 มี.ค. = 91 แทนที่จะเป็น 60 (Feb 29 = 60)
          ขยับทุกวันหลัง Feb 28 ไป +1 จากปีปกติ

  วิธีแก้: เปิด "ตัด 29 ก.พ." → Feb 29 จะไม่ถูกนำเข้าข้อมูลฝนเลย
           ผลลัพธ์: rolling window ของ 1 มี.ค. จะดึง 28/27/26 ก.พ. ถูกต้อง
                   Julian Date ตลอดทั้งปีตรงกับปี 365 วัน

  หมายเหตุ:
  • ถ้า Template มีแถว Planting_date = 29 ก.พ. → Rain_*d_before = NaN
    (เพราะวันนั้นไม่อยู่ในข้อมูลฝนอีกต่อไป)
  • จำนวนวันที่ตัดออกจะแสดงในแท็บ Data Quality (คอลัมน์ feb29_cut)

📌  การคำนวณฝนสะสม (v2.4 — อิงวันที่จริง)
──────────────────────────────────────────
  • เติมช่วงวันให้ต่อเนื่องก่อนคำนวณ → หน้าต่างฝนสะสมไม่ข้ามช่องวันที่หายไป
  • วันต้น record ที่มีข้อมูลก่อนหน้าไม่ครบหน้าต่าง → ผลลัพธ์ = NaN (ถูกต้องตามจริง)
  • missing ในหน้าต่าง: ปกตินับเป็น 0 สำหรับผลรวม แต่จะนับ valid-days ไว้เสมอ
  • (เมื่อเปิด Skip Leap Day: ไม่ reindex เป็น full date_range
     เพราะ Feb 29 ถูกตัดแล้ว → rolling นับตามลำดับแถวจริง)

📌  ช่อง "ชื่อพืช" (Crop name) — NEW v2.7
──────────────────────────────────────────
  ไม่บังคับกรอก แต่มีประโยชน์เวลา Template มีโครงสร้างคอลัมน์เหมือนกัน
  แต่ใช้กับคนละพืช (เช่น เอา Template เดิมไปทำกับอ้อย/ข้าว/มันสำปะหลัง)

  • โปรแกรมจะลองเดาชื่อพืชจากชื่อไฟล์ Template ให้อัตโนมัติตอนโหลด
    (แก้ไขเองได้ตลอดเวลา)
  • ชื่อพืชจะถูกใส่ในชื่อไฟล์ผลลัพธ์ทั้ง 2 จุด:
      - แท็บ Main      → Master_Antecedent_Rainfall_<ชื่อพืช>_<วันเวลา>.xlsx
      - แท็บขยายปี      → <ชื่อพืช>_<ชื่อไฟล์ต้นแบบ>_MultiYear_<ช่วงปี>_<วันเวลา>.xlsx
  • ช่องนี้ใช้ร่วมกันทั้ง 2 แท็บ พิมพ์ที่ไหนก็ sync กันอัตโนมัติ
  • เว้นว่างไว้ได้ถ้าไม่ต้องการแยกชื่อไฟล์ตามพืช

📌  ตัวเลือกสำคัญ
──────────────────
  ☐ Strict: ถ้าหน้าต่างมีวัน missing → ผลลัพธ์เป็น NaN (เข้มงวดสุด)
  ☐ แนบคอลัมน์คุณภาพข้อมูล: เพิ่ม Rain_3d/5d/7d_validdays
  ☐ ตัด 29 ก.พ. (Skip Leap Day): Julian Date ตรงปีปกติ  ← NEW

📌  Template columns ที่รองรับ — รองรับพืชทุกชนิด
────────────────────────────────────────────────────
  โปรแกรมไม่ได้ผูกกับพืชชนิดใดชนิดหนึ่ง ใช้ได้กับ Template ของพืชอะไรก็ได้
  (cassava, maize, ข้าว, อ้อย, มันสำปะหลัง, ฯลฯ) ตราบใดที่มีโครงสร้างคอลัมน์ดังนี้:

  ต้องมี (บังคับ):
    Planting_date   — วันที่ปลูก

  แนะนำให้มี (ใช้เพื่อแยกสถานี/สรุปผล):
    Rain_station    — รหัสสถานีฝน (ถ้าไม่มีคอลัมน์นี้ จะใช้คอลัมน์แรกแทน)
    Year            — ปี

  เพิ่มเข้ามาอัตโนมัติระหว่างประมวลผล (ไม่ต้องมีในไฟล์ต้นฉบับ):
    Rain_3d_before, Rain_5d_before, Rain_7d_before

  คอลัมน์อื่น ๆ เช่น Climate_station, Soil_type ฯลฯ — มีหรือไม่มีก็ได้
  โปรแกรมจะคงค่าเดิมไว้ในผลลัพธ์ทุกคอลัมน์โดยอัตโนมัติ

📌  ค่า missing
────────────────
  วันที่อยู่ใน Template แต่ไม่มีใน _fill → NaN
  ไม่มีไฟล์ _fill สำหรับสถานีนั้น → แถวยังอยู่ rain = NaN + แจ้งเตือน

📌  Config บันทึกที่
────────────────────
  {CONFIG_FILE}
"""
        t = scrolledtext.ScrolledText(parent, bg="#0d1117", fg="#c9d1d9",
                                       font=("Consolas", 10), borderwidth=0,
                                       state=tk.NORMAL, wrap=tk.WORD)
        t.insert(tk.END, help_text)
        t.config(state=tk.DISABLED)
        t.pack(fill=BOTH, expand=YES)

    # ─────────────────────────────────────────────────────────────────────────
    # BROWSING
    # ─────────────────────────────────────────────────────────────────────────

    def browse_files(self):
        files = filedialog.askopenfilenames(
            filetypes=[("Excel / CSV Files", "*.xlsx *.xls *.csv")])
        if files:
            self.input_files = list(files)
            self.lbl_file_count.config(
                text=f"เลือกแล้ว {len(files)} ไฟล์", bootstyle="primary")
            self.log(f"📁  เลือก _fill ไฟล์ {len(files)} รายการ")

    def browse_template(self):
        file = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls")])
        if not file:
            return
        self.template_file = file
        name = os.path.basename(file)
        self.lbl_template.config(text=f"Template: {name}", bootstyle="warning")
        self.log(f"📄  Template: {name}")

        # ── [NEW v2.7] เดาชื่อพืชจากชื่อไฟล์ ถ้ายังไม่ได้กรอกเอง ───────────
        if not self.crop_name_var.get().strip():
            guess = guess_crop_name(file)
            if guess:
                self.crop_name_var.set(guess)
                self.log(f"🌱  เดาชื่อพืชจากชื่อไฟล์: '{guess}' (แก้ไขได้ที่ช่อง 'ชื่อพืช')")
        # ────────────────────────────────────────────────────────────────────

        self._load_template(file)

    def _load_template(self, file: str):
        self.log("📂  กำลังโหลด Template ...")
        try:
            df = pd.read_excel(file)
            if "Planting_date" not in df.columns:
                raise KeyError("ไม่พบคอลัมน์ 'Planting_date' ใน Template")

            df_clean = df.dropna(subset=["Planting_date"]).copy()
            df_clean["Planting_date"] = pd.to_datetime(
                df_clean["Planting_date"], errors="coerce")
            df_clean = df_clean.dropna(subset=["Planting_date"])
            df_clean["Planting_date"] = df_clean["Planting_date"].dt.normalize()

            if "Year" in df_clean.columns:
                df_clean["Year"] = pd.to_numeric(
                    df_clean["Year"], errors="coerce").astype("Int64")

            self._tmpl_df = df_clean
            n_total = len(df_clean)

            station_col = "Rain_station" if "Rain_station" in df_clean.columns \
                          else df_clean.columns[0]
            stations = (df_clean[station_col].dropna()
                        .apply(norm_station_id).unique().tolist())

            yr_min = int(df_clean["Year"].dropna().min()) \
                if "Year" in df_clean.columns and df_clean["Year"].notna().any() else "?"
            yr_max = int(df_clean["Year"].dropna().max()) \
                if "Year" in df_clean.columns and df_clean["Year"].notna().any() else "?"

            per_st = (df_clean.assign(_st=df_clean[station_col]
                      .apply(norm_station_id)).groupby("_st").size())

            # ตรวจว่า Template มี Feb 29 กี่แถว (แจ้งเพื่อเตือน)
            n_feb29_in_tmpl = int(
                ((df_clean["Planting_date"].dt.month == 2) &
                 (df_clean["Planting_date"].dt.day == 29)).sum())

            summary = (f"✅  โหลดสำเร็จ: {n_total:,} แถว\n"
                       f"   ปี {yr_min}–{yr_max}  |  {len(stations)} สถานี\n"
                       f"   คอลัมน์: {', '.join(df_clean.columns.tolist())}")
            if n_feb29_in_tmpl:
                summary += f"\n   ⚠️  มี Planting_date = 29 ก.พ. จำนวน {n_feb29_in_tmpl} แถว"
            self.lbl_tmpl_info.config(text=summary, bootstyle="success")
            self.btn_tmpl_detail.pack(anchor=W, pady=(6, 0))

            self.log(f"✅  Template โหลดแล้ว: {n_total:,} แถว  |  ปี {yr_min}–{yr_max}")
            if n_feb29_in_tmpl:
                self.log(f"   ⚠️  พบ Planting_date = 29 ก.พ. {n_feb29_in_tmpl} แถว "
                         f"(จะเป็น NaN ถ้าเปิด Skip Leap Day)", "warn")
            self.log(f"   สถานี ({len(stations)}): {', '.join(stations)}")
            for st, cnt in per_st.items():
                self.log(f"     {st}: {cnt:,} แถว")

        except Exception as e:
            self.log(f"❌  โหลด Template ล้มเหลว: {e}", "error")
            messagebox.showerror("Template Error", str(e))

    # ── [NEW] Reuse จากไฟล์ผลลัพธ์เดิม ──────────────────────────────────────

    def browse_reuse_file(self):
        file = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls")])
        if not file:
            return
        self.reuse_file = file
        self._load_reuse_file(file)

    def _clear_reuse_file(self):
        self.reuse_file = ""
        self._reuse_df = pd.DataFrame()
        self.lbl_reuse_file.config(text="ไม่ได้ใช้ฟีเจอร์นี้", bootstyle="secondary")
        self.log("🔁  ล้างไฟล์ผลลัพธ์เดิมแล้ว — ปิดการใช้ Reuse")

    def _load_reuse_file(self, file: str):
        self.log("📂  กำลังโหลดไฟล์ผลลัพธ์เดิม (Reuse) ...")
        try:
            with pd.ExcelFile(file) as xls:
                sname = next((s for s in xls.sheet_names
                              if "all_stations" in s.lower() or "stations" in s.lower()),
                             xls.sheet_names[0])
                df = pd.read_excel(xls, sheet_name=sname)

            if "Planting_date" not in df.columns:
                raise KeyError("ไม่พบคอลัมน์ 'Planting_date' ในไฟล์ผลลัพธ์เดิม")
            rain_cols = [c for c in df.columns if re.match(r"^rain_\d+d_before$", c.lower())]
            if not rain_cols:
                raise KeyError("ไม่พบคอลัมน์ Rain_*d_before ในไฟล์ผลลัพธ์เดิม "
                               "(ไฟล์นี้ต้องเป็นไฟล์ผลลัพธ์ที่คำนวณฝนเสร็จแล้ว)")

            df["Planting_date"] = pd.to_datetime(df["Planting_date"], errors="coerce", dayfirst=True)
            df = df.dropna(subset=["Planting_date"]).copy()
            df["Planting_date"] = df["Planting_date"].dt.normalize()

            self._reuse_df = df
            name = os.path.basename(file)
            self.lbl_reuse_file.config(
                text=f"ไฟล์เดิม: {name}  ({len(df):,} แถว)", bootstyle="success")
            self.log(f"✅  โหลดไฟล์ผลลัพธ์เดิมสำเร็จ: {len(df):,} แถว  |  "
                     f"{os.path.basename(file)}", "success")
            self.log("   เมื่อกด START จะเทียบกับ Template และนำแถวที่ตรงกันมาใช้ซ้ำอัตโนมัติ")

        except Exception as e:
            self.reuse_file = ""
            self._reuse_df = pd.DataFrame()
            self.lbl_reuse_file.config(text="ไม่ได้ใช้ฟีเจอร์นี้", bootstyle="secondary")
            self.log(f"❌  โหลดไฟล์ผลลัพธ์เดิมล้มเหลว: {e}", "error")
            messagebox.showerror("Reuse File Error", str(e))

    def _split_matched_rows(self, df_tmpl: pd.DataFrame, df_reuse: pd.DataFrame) -> tuple:
        """
        เทียบ df_tmpl กับไฟล์ผลลัพธ์เดิม (df_reuse) — ใช้ทุกคอลัมน์ที่ไม่ใช่ผลลัพธ์ฝน/
        คุณภาพข้อมูล (get_row_identity_cols) เป็น key ของการ "ตรงกัน"

        แถวที่ตรงกันเป๊ะ (ทุกคอลัมน์ identity เท่ากัน) → ดึง Rain_*d_before (และคอลัมน์
        คุณภาพถ้ามี) จากไฟล์เดิมมาใส่ในผลลัพธ์ทันที ไม่ต้องคำนวณใหม่
        คืน (df_unmatched, df_matched, identity_cols)
        """
        id_cols_new = get_row_identity_cols(df_tmpl)
        id_cols_old = get_row_identity_cols(df_reuse)
        identity_cols = [c for c in id_cols_new if c in id_cols_old]

        if "Planting_date" not in identity_cols:
            return df_tmpl, pd.DataFrame(), []

        rain_cols = [c for c in df_reuse.columns if re.match(r"^rain_\d+d_before$", c.lower())]
        valid_rename = {f"Rain_{n}d_validdays": f"_valid_{n}" for n in WINDOWS}
        valid_cols_old = [c for c in valid_rename if c in df_reuse.columns]

        left = df_tmpl.reset_index(drop=True).copy()
        right = df_reuse[identity_cols + rain_cols + valid_cols_old].copy()

        key_l = "__key__"
        for side in (left, right):
            parts = []
            for c in identity_cols:
                if c == "Planting_date":
                    parts.append(pd.to_datetime(side[c], errors="coerce").dt.strftime("%Y-%m-%d").fillna("<NA>"))
                else:
                    parts.append(side[c].map(_normalize_key_value))
            side[key_l] = parts[0].astype(str)
            for p in parts[1:]:
                side[key_l] = side[key_l] + "||" + p.astype(str)

        right = right.drop_duplicates(subset=key_l, keep="last").set_index(key_l)
        right = right[rain_cols + valid_cols_old]

        matched_mask = left[key_l].isin(right.index)
        df_matched = left[matched_mask].copy()
        df_unmatched = left[~matched_mask].drop(columns=[key_l]).copy()

        looked_up = right.reindex(df_matched[key_l])
        looked_up.index = df_matched.index
        for c in rain_cols:
            df_matched[c] = looked_up[c]
        for c_old, c_new in valid_rename.items():
            if c_old in valid_cols_old:
                df_matched[c_new] = looked_up[c_old]
            else:
                df_matched[c_new] = np.nan   # ไฟล์เดิมไม่มีคอลัมน์คุณภาพแนบมา — ไม่ทราบความสมบูรณ์ของหน้าต่าง
        df_matched = df_matched.drop(columns=[key_l])

        return df_unmatched, df_matched, identity_cols

    def browse_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.output_dir = folder
            self.lbl_folder.config(text=folder, bootstyle="primary")
            self.log(f"📍  Output: {folder}")

    def _open_output_folder(self):
        if self.output_dir and os.path.isdir(self.output_dir):
            open_folder(self.output_dir)
        else:
            messagebox.showwarning("ยังไม่ได้เลือก", "กรุณาเลือกโฟลเดอร์ผลลัพธ์ก่อน")

    def _show_tmpl_detail(self):
        if self._tmpl_df.empty:
            messagebox.showinfo("ยังไม่มีข้อมูล", "กรุณาเลือก Template ก่อน")
            return
        df = self._tmpl_df
        win = tk.Toplevel(self.root)
        win.title("📋  Template Detail")
        win.geometry("500x480")
        t = scrolledtext.ScrolledText(win, font=("Consolas", 9),
                                       bg="#0d1117", fg="#c9d1d9", borderwidth=0)
        t.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        station_col = "Rain_station" if "Rain_station" in df.columns else df.columns[0]
        lines = [f"Template: {os.path.basename(self.template_file)}",
                 f"Total rows: {len(df):,}",
                 f"Columns: {', '.join(df.columns.tolist())}", ""]

        for st, grp in df.assign(
                _st=df[station_col].apply(norm_station_id)).groupby("_st"):
            yrs = sorted(grp["Year"].dropna().astype(int).unique()) \
                if "Year" in grp.columns else []
            yr_str = f"{yrs[0]}–{yrs[-1]}" if yrs else "?"
            lines.append(f"  {station_col}={st}  →  {len(grp):,} แถว  ปี {yr_str}")
            sample = grp["Planting_date"].dt.strftime("%d/%m").unique()[:6]
            lines.append(f"    ตัวอย่างวัน: {list(sample)} ...")

        t.insert(tk.END, "\n".join(lines))
        t.config(state="disabled")
        ttk.Button(win, text="ปิด", command=win.destroy,
                   bootstyle="secondary-outline").pack(pady=(0, 8))

    # ─────────────────────────────────────────────────────────────────────────
    # LOG / PROGRESS
    # ─────────────────────────────────────────────────────────────────────────

    def log(self, message: str, level: str = "info"):
        tag = "info"
        if "⚠️" in message or "WARNING" in message.upper(): tag = "warn"
        elif "❌" in message or "ERROR" in message.upper():  tag = "error"
        elif "✅" in message or "✨" in message:              tag = "success"
        def _upd():
            self.log_text.config(state=tk.NORMAL)
            self.log_text.insert(
                tk.END, f"[{datetime.now().strftime('%H:%M:%S')}]  {message}\n", tag)
            self.log_text.see(tk.END)
            self.log_text.config(state=tk.DISABLED)
        self.root.after(0, _upd)

    def _log_stats(self, text: str):
        def _upd():
            self.stats_text.config(state=tk.NORMAL)
            self.stats_text.delete(1.0, tk.END)
            self.stats_text.insert(tk.END, text)
            self.stats_text.config(state=tk.DISABLED)
        self.root.after(0, _upd)

    def _clear_log(self):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state=tk.DISABLED)

    def update_progress(self, value: float):
        def _upd():
            v = min(100.0, max(0.0, value))
            self.progress_var.set(v)
            self.lbl_pct.config(text=f"{v:.0f}%")
        self.root.after(0, _upd)

    def set_status(self, text: str):
        self.root.after(0, lambda: self.lbl_status.config(text=text))

    def _update_clock(self):
        self.lbl_clock.config(text=datetime.now().strftime("%Y-%m-%d  %H:%M:%S"))
        if self._start_time is not None:
            elapsed = int((datetime.now() - self._start_time).total_seconds())
            self.set_status(f"⏱  กำลังประมวลผล …  {fmt_duration(elapsed)}")
        self.root.after(1000, self._update_clock)

    # ─────────────────────────────────────────────────────────────────────────
    # PREVIEW
    # ─────────────────────────────────────────────────────────────────────────

    def _preview_first_file(self):
        if not self.input_files:
            messagebox.showwarning("ยังไม่มีไฟล์", "กรุณาเลือกไฟล์ _fill ก่อน")
            return
        file = self.input_files[0]
        try:
            if file.lower().endswith(".csv"):
                df = read_csv_robust(file, header=None, nrows=12)
            else:
                with pd.ExcelFile(file) as xls:
                    sname = next((s for s in xls.sheet_names if "fill" in s.lower()),
                                 xls.sheet_names[0])
                    df = pd.read_excel(xls, sheet_name=sname, header=None, nrows=12)
            win = tk.Toplevel(self.root)
            win.title(f"Preview: {os.path.basename(file)}")
            win.geometry("700x350")
            t = scrolledtext.ScrolledText(win, font=("Consolas", 9))
            t.pack(fill=tk.BOTH, expand=True)
            t.insert(tk.END, df.to_string(index=False))
            t.config(state=tk.DISABLED)
        except Exception as e:
            messagebox.showerror("Preview Error", str(e))

    # ─────────────────────────────────────────────────────────────────────────
    # VALIDATION & RUN
    # ─────────────────────────────────────────────────────────────────────────

    def _validate(self):
        if not self.input_files:
            return False, "กรุณาเลือกไฟล์ _fill ก่อน"
        if self._tmpl_df.empty:
            return False, "กรุณาเลือกไฟล์ Template ก่อน"
        if not self.output_dir:
            return False, "กรุณาเลือกโฟลเดอร์ผลลัพธ์"
        return True, ""

    def _request_cancel(self):
        self._cancel_event.set()
        self.log("⛔  กำลังหยุด …")

    def start_thread(self):
        ok, err = self._validate()
        if not ok:
            messagebox.showwarning("กรุณาตรวจสอบ", err)
            return
        self._cancel_event.clear()
        self._clear_log()
        self.progress_var.set(0)
        self.lbl_pct.config(text="0%")
        self._start_time = datetime.now()
        Thread(target=self._process_core, daemon=True).start()

    # ─────────────────────────────────────────────────────────────────────────
    # CORE PROCESSING  — Template-Join
    # ─────────────────────────────────────────────────────────────────────────

    def _process_core(self):
        self.root.after(0, lambda: self.btn_run.config(state=DISABLED))
        self.root.after(0, lambda: self.btn_cancel.config(state=NORMAL))
        self._busy = True   # [NEW] กันการสลับไฟล์อัปเดตขัดจังหวะงานที่กำลังรัน

        strict      = self.strict_window.get()
        skip_feb29  = self.skip_feb29.get()        # [NEW v2.5]
        valid_cols  = [f"_valid_{n}" for n in WINDOWS]

        try:
            if strict:
                self.log("🔒  Strict mode: หน้าต่างที่มีวัน missing → NaN", "warn")
            if skip_feb29:
                self.log("📅  Skip Leap Day: ตัด Feb 29 ออกจากข้อมูลฝนทุกปีอธิกสุรทิน", "warn")

            df_tmpl = self._tmpl_df.copy()

            # ── [NEW] Reuse จากไฟล์ผลลัพธ์เดิม ──────────────────────────────
            reuse_active = not self._reuse_df.empty
            df_matched = pd.DataFrame()
            if reuse_active:
                self.log("🔁  พบไฟล์ผลลัพธ์เดิม — กำลังเทียบ Template เพื่อหาแถวที่ตรงกัน ...")
                n_before = len(df_tmpl)
                df_tmpl, df_matched, identity_cols = self._split_matched_rows(df_tmpl, self._reuse_df)
                if not identity_cols:
                    self.log("⚠️  ไม่พบคอลัมน์ที่เทียบกันได้ระหว่าง Template กับไฟล์เดิม "
                             "(ต้องมี Planting_date ร่วมกันอย่างน้อย) — ข้าม Reuse", "warn")
                else:
                    self.log(f"🔁  เทียบด้วยคอลัมน์: {', '.join(identity_cols)}")
                    self.log(f"✅  พบแถวตรงกันเป๊ะ {len(df_matched):,}/{n_before:,} แถว "
                             f"— นำค่าฝนจากไฟล์เดิมมาใช้ทันที (ไม่คำนวณซ้ำ)", "success")
                    self.log(f"🧮  เหลือแถวที่ต้องคำนวณใหม่ {len(df_tmpl):,} แถว")
            # ──────────────────────────────────────────────────────────────────

            station_col = "Rain_station" if "Rain_station" in df_tmpl.columns \
                          else df_tmpl.columns[0]

            df_tmpl["_st_key"] = df_tmpl[station_col].apply(norm_station_id)

            file_map, collisions = build_station_file_map(self.input_files)
            self.log(f"🗺️  พบ _fill ไฟล์: {sorted(file_map.keys())}")
            for sid, names in collisions:
                self.log(f"⚠️  รหัสสถานี {sid} มีหลายไฟล์ {names} → ใช้ '{os.path.basename(file_map[sid])}'",
                         "warn")

            stations_in_tmpl = df_tmpl["_st_key"].unique().tolist()
            self.log(f"📋  สถานีใน Template: {stations_in_tmpl}")

            missing_files = [s for s in stations_in_tmpl if s not in file_map]
            if missing_files:
                self.log(f"⚠️  ไม่มีไฟล์ _fill สำหรับ: {missing_files}", "warn")

            quality_rows  = []
            result_parts  = []
            total_st      = len(stations_in_tmpl)           # ใช้นับ progress/loop
            total_st_fill = len([s for s in stations_in_tmpl if s in file_map])  # มีไฟล์จริง

            def _blank_cols(df_sub):
                for n in WINDOWS:
                    df_sub[f"Rain_{n}d_before"] = np.nan
                    df_sub[f"_valid_{n}"] = 0
                return df_sub

            def _append_result(df_sub):
                if reuse_active:
                    df_sub["_data_source"] = "คำนวณใหม่ (Computed)"
                result_parts.append(df_sub)

            for idx, st_key in enumerate(stations_in_tmpl, 1):
                if self._cancel_event.is_set():
                    break

                self.set_status(f"กำลังประมวลผล Station {st_key}  ({idx}/{total_st})")
                self.log(f"[{idx}/{total_st}]  📡  Station {st_key}")

                df_sub = df_tmpl[df_tmpl["_st_key"] == st_key].copy()

                if st_key not in file_map:
                    df_sub = _blank_cols(df_sub)
                    _append_result(df_sub)
                    quality_rows.append({"st": st_key, "note": "⚠️ ไม่มีไฟล์ _fill",
                                         "tmpl": len(df_sub)})
                    self.update_progress(idx / total_st * 100)
                    continue

                try:
                    # ── [NEW v2.5] ส่ง skip_feb29 เข้าไป ──────────────────
                    df_rain, quality = read_fill_file(
                        file_map[st_key],
                        strict_window=strict,
                        skip_feb29=skip_feb29,
                    )
                    # ────────────────────────────────────────────────────────
                except Exception as e:
                    self.log(f"⚠️  อ่านไฟล์ {st_key} ล้มเหลว: {e}", "warn")
                    df_sub = _blank_cols(df_sub)
                    _append_result(df_sub)
                    quality_rows.append({"st": st_key, "note": f"❌ อ่านไฟล์ล้มเหลว: {e}",
                                         "tmpl": len(df_sub)})
                    self.update_progress(idx / total_st * 100)
                    continue

                if df_rain.empty:
                    self.log(f"⚠️  ไม่มีข้อมูลใน _fill ของ {st_key}", "warn")
                    df_sub = _blank_cols(df_sub)
                    _append_result(df_sub)
                    quality_rows.append({"st": st_key, "note": "⚠️ ไฟล์ว่าง",
                                         "tmpl": len(df_sub)})
                    self.update_progress(idx / total_st * 100)
                    continue

                # ── LOG feb29 ที่ตัดออก ─────────────────────────────────
                n_feb29_cut = quality.get("feb29_skipped", 0)
                if skip_feb29 and n_feb29_cut:
                    self.log(f"    📅  ตัด Feb 29 ออก {n_feb29_cut} วัน", "warn")

                lookup = (df_rain.drop_duplicates(subset="Date", keep="last")
                                 .set_index("Date"))

                for n in WINDOWS:
                    df_sub[f"Rain_{n}d_before"] = df_sub["Planting_date"].map(
                        lookup[f"Rain_{n}d"])
                    df_sub[f"_valid_{n}"] = (df_sub["Planting_date"]
                                             .map(lookup[f"Rain_{n}d_valid"])
                                             .fillna(0).astype(int))

                found_mask = df_sub["Planting_date"].isin(lookup.index)
                n_found    = int(found_mask.sum())
                n_no_date  = len(df_sub) - n_found
                n_value    = int(df_sub["Rain_3d_before"].notna().sum())
                inc_mask = found_mask & (
                    (df_sub["_valid_3"] < 3) |
                    (df_sub["_valid_5"] < 5) |
                    (df_sub["_valid_7"] < 7))
                n_incomplete = int(inc_mask.sum())

                quality_rows.append({
                    "st": st_key, "fill": quality["rows"], "tmpl": len(df_sub),
                    "found": n_found, "value": n_value, "no_date": n_no_date,
                    "incomplete": n_incomplete,
                    "trace": quality["trace"], "missing": quality["missing"],
                    "negative": quality.get("negative", 0),  # [FIX] เคยคำนวณแต่ไม่เคยแสดงในรายงาน
                    "feb29_cut": n_feb29_cut,   # [NEW v2.5]
                })

                self.log(
                    f"    ✅  {len(df_sub):,} แถว template  |  มีค่า {n_value:,}  |  "
                    f"หาวันไม่เจอ {n_no_date}  |  หน้าต่างไม่ครบ {n_incomplete}", "success")

                if n_no_date:
                    sample = (df_sub.loc[~found_mask, "Planting_date"]
                              .head(5).dt.strftime("%d/%m/%Y").tolist())
                    self.log(f"      ตัวอย่างวันที่หาไม่เจอ: {sample}", "warn")

                _append_result(df_sub)
                self.update_progress(idx / total_st * 100)

            if self._cancel_event.is_set():
                self.log("⛔  หยุดโดยผู้ใช้")
                return

            if not result_parts and df_matched.empty:
                self.log("❌  ไม่มีข้อมูลเลย", "error")
                self._ui_warn("ไม่พบข้อมูล", "ไม่สามารถประมวลผลได้")
                return

            if not df_matched.empty:
                quality_rows.append({"st": "(reused)", "tmpl": len(df_matched),
                                     "note": f"🔁 นำกลับมาใช้จากไฟล์เดิม {len(df_matched):,} แถว (ไม่คำนวณซ้ำ)"})

            self.log("🔗  รวมข้อมูลทุกสถานี ...")
            if reuse_active and not df_matched.empty:
                df_matched["_data_source"] = "เดิม (Reused)"
            df_all = pd.concat(result_parts + ([df_matched] if not df_matched.empty else []),
                               ignore_index=True)
            df_all = df_all.drop(columns=["_st_key"], errors="ignore")

            for c in valid_cols:
                if c not in df_all.columns:
                    df_all[c] = 0
            df_all[valid_cols] = df_all[valid_cols].fillna(0).astype(int)

            if pd.api.types.is_datetime64_any_dtype(df_all["Planting_date"]):
                df_all["Planting_date"] = df_all["Planting_date"].apply(fmt_date)

            rain_cols = [f"Rain_{n}d_before" for n in WINDOWS]
            for col in rain_cols:
                if col in df_all.columns:
                    df_all[col] = df_all[col].round(1)

            orig_cols = [c for c in self._tmpl_df.columns if c in df_all.columns]
            for c in rain_cols:
                if c not in orig_cols:
                    orig_cols.append(c)

            if reuse_active:
                df_all = df_all.rename(columns={"_data_source": "Data_Source"})
                orig_cols.append("Data_Source")

            if self.include_quality_cols.get():
                rename_map = {f"_valid_{n}": f"Rain_{n}d_validdays" for n in WINDOWS}
                df_all = df_all.rename(columns=rename_map)
                orig_cols += [f"Rain_{n}d_validdays" for n in WINDOWS]
            df_all = df_all.drop(columns=valid_cols, errors="ignore")

            df_export = df_all[orig_cols]

            stat_cols = [c for c in rain_cols if c in df_export.columns]
            st_col_export = "Rain_station" if "Rain_station" in df_export.columns \
                            else df_export.columns[0]
            df_stats = (df_export.groupby(st_col_export)[stat_cols]
                        .agg(["mean", "max", "std"]).round(2))
            df_stats.columns = ["_".join(c) for c in df_stats.columns]
            df_stats = df_stats.reset_index()

            ts  = datetime.now().strftime("%Y%m%d_%H%M")
            # ── [NEW v2.7] ใส่ชื่อพืชลงในชื่อไฟล์ผลลัพธ์ถ้ามีการระบุ ─────────
            crop = sanitize_filename_part(self.crop_name_var.get())
            crop_part = f"_{crop}" if crop else ""
            out = os.path.join(
                self.output_dir, f"Master_Antecedent_Rainfall{crop_part}_{ts}.xlsx")
            # ────────────────────────────────────────────────────────────────
            with pd.ExcelWriter(out, engine="openpyxl") as writer:
                df_export.to_excel(writer, index=False, sheet_name="All_Stations")
                df_stats.to_excel(writer, index=False, sheet_name="Summary_Stats")

            if self.export_csv.get():
                csv_out = out.replace(".xlsx", ".csv")
                df_export.to_csv(csv_out, index=False, encoding="utf-8-sig")
                self.log(f"📄  CSV: {os.path.basename(csv_out)}")

            elapsed_s  = int((datetime.now() - self._start_time).total_seconds())
            total_rows = len(df_export)
            total_incomplete = sum(q.get("incomplete", 0) for q in quality_rows)
            total_feb29_cut  = sum(q.get("feb29_cut", 0) for q in quality_rows)
            total_negative   = sum(q.get("negative", 0) for q in quality_rows)
            n_matched = len(df_matched)

            # คำนวณเวลาทำมือจากข้อมูลจริงที่ประมวลผล
            #   - ต่อสถานีที่มีไฟล์จริง : setup VLOOKUP + ตรวจสอบ       ~30 นาที
            #   - ต่อแถวที่ได้ค่าจริง   : lookup + กรอก                  ~2 วิ/แถว
            #   - ต่อแถวปัญหา           : ตรวจสอบ no_date / incomplete  ~30 วิ/แถว
            #   - ต่อแถวที่นำกลับมาใช้ซ้ำ (Reuse) : ตรวจว่าตรงกับไฟล์เดิมมั้ย ~MATCH_CHECK_SECONDS_PER_ROW วิ/แถว
            #     (เร็วกว่าคำนวณใหม่ทั้งหมด — ถ้าตรวจช้ากว่าคำนวณใหม่ก็ไม่มีประโยชน์ที่จะ reuse)
            total_value_rows = sum(q.get("value", 0) for q in quality_rows)
            total_no_date    = sum(q.get("no_date", 0) for q in quality_rows)
            match_check_h = n_matched * MATCH_CHECK_SECONDS_PER_ROW / 3600
            manual_h = (
                total_st_fill * 30 * 60
                + total_value_rows * 2
                + (total_no_date + total_incomplete) * 30
            ) / 3600 + match_check_h

            self.log("═" * 52, "success")
            self.log("✨  ประมวลผลสำเร็จ!", "success")
            self.log(f"📄  ผลลัพธ์: {os.path.basename(out)}", "success")
            self.log(f"🧾  แถวทั้งหมด: {total_rows:,}  (= Template เป๊ะ ๆ)", "success")
            if reuse_active and n_matched:
                self.log(f"🔁  นำกลับมาใช้จากไฟล์เดิม: {n_matched:,} แถว  |  "
                         f"คำนวณใหม่: {total_rows - n_matched:,} แถว", "success")
            if skip_feb29 and total_feb29_cut:
                self.log(f"📅  ตัด Feb 29 รวม {total_feb29_cut} วัน (ทุกสถานี)", "warn")
            if total_incomplete:
                self.log(f"⚠️  หน้าต่างไม่สมบูรณ์รวม {total_incomplete:,} แถว "
                         f"(ดูรายละเอียดแท็บ Data Quality)", "warn")
            if total_negative:
                self.log(f"⚠️  พบค่าฝนติดลบ {total_negative:,} ค่า (ถูกปรับเป็น 0 อัตโนมัติ)", "warn")
            self.log(f"⏱️  เวลาจริง: {fmt_duration(elapsed_s)}", "success")
            self.log(
                f"💰  เวลาทำมือ (ประมาณ): {manual_h:.2f} ชม.  → เอาไปกรอกเบิกได้เลย!\n"
                f"      (สถานีที่มีข้อมูล {total_st_fill}/{total_st} × 30 นาที  +  แถวมีค่า {total_value_rows:,} × 2 วิ"
                f"  +  แถวปัญหา {total_no_date + total_incomplete:,} × 30 วิ"
                + (f"  +  แถว reuse {n_matched:,} × {MATCH_CHECK_SECONDS_PER_ROW} วิ" if reuse_active and n_matched else "")
                + ")",
                "success"
            )
            self.log("═" * 52, "success")

            self._log_stats(self._build_quality_report(
                quality_rows, df_stats, strict, skip_feb29))
            self.root.after(0, lambda: self.nb.select(3))  # Data Quality tab is now index 3 (after Main/ขยายปี/รวมไฟล์)

            save_config({**load_config(),
                         "output_dir": self.output_dir,
                         "export_csv": self.export_csv.get(),
                         "strict_window": self.strict_window.get(),
                         "include_quality_cols": self.include_quality_cols.get(),
                         "skip_feb29": self.skip_feb29.get(),    # [NEW v2.5]
                         "crop_name": self.crop_name_var.get()})  # [NEW v2.7]

            self._ui_toast("✅ สำเร็จ",
                           f"{total_rows:,} แถว  |  ประหยัด {manual_h:.1f} ชม.")

            self._ui_info(
                "ภารกิจสำเร็จ",
                f"เสร็จสมบูรณ์!\n\n"
                f"• ไฟล์: {os.path.basename(out)}\n"
                f"• แถวทั้งหมด: {total_rows:,}  (= Template เป๊ะ ๆ)\n"
                f"• สถานี: {total_st}\n"
                + (f"• นำกลับมาใช้จากไฟล์เดิม: {n_matched:,} แถว  |  คำนวณใหม่: {total_rows - n_matched:,} แถว\n"
                   if reuse_active and n_matched else "")
                + (f"• ตัด Feb 29: {total_feb29_cut} วัน\n" if skip_feb29 else "")
                + (f"• ค่าฝนติดลบ (ปรับเป็น 0): {total_negative:,} ค่า\n" if total_negative else "")
                + f"• หน้าต่างไม่สมบูรณ์: {total_incomplete:,} แถว\n\n"
                f"⏱️  เวลาจริง: {fmt_duration(elapsed_s)}\n"
                f"💰  เวลาทำมือ (ประมาณ): {manual_h:.2f} ชม.\n"
                f"    ├ สถานีที่มีข้อมูล {total_st_fill}/{total_st} × 30 นาที\n"
                f"    ├ แถวมีค่า {total_value_rows:,} × 2 วิ\n"
                f"    ├ แถวปัญหา {total_no_date + total_incomplete:,} × 30 วิ\n"
                + (f"    └ แถว reuse {n_matched:,} × {MATCH_CHECK_SECONDS_PER_ROW} วิ\n\n"
                   if reuse_active and n_matched else "\n")
                + f"ขอให้สนุกกับงานและเวลาที่ประหยัดไปได้นะครับ! 😎")

        except Exception as e:
            self.log(f"❌  ERROR: {e}", "error")
            self.log(traceback.format_exc(), "error")
            self._ui_error("เกิดข้อผิดพลาด", str(e))
        finally:
            self._start_time = None
            self._busy = False   # [NEW]
            self.update_progress(100)
            self.set_status("Ready")
            self.root.after(0, lambda: self.btn_run.config(state=NORMAL))
            self.root.after(0, lambda: self.btn_cancel.config(state=DISABLED))

    # ─────────────────────────────────────────────────────────────────────────
    # QUALITY REPORT
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _build_quality_report(quality_rows: list, df_stats: pd.DataFrame,
                              strict: bool, skip_feb29: bool = False) -> str:
        qr  = "DATA QUALITY REPORT\n" + "═" * 92 + "\n"
        mode_parts = []
        if strict:      mode_parts.append("STRICT (missing ในหน้าต่าง → NaN)")
        if skip_feb29:  mode_parts.append("SKIP LEAP DAY (ตัด Feb 29)")
        qr += f"Mode: {' + '.join(mode_parts) if mode_parts else 'NORMAL'}\n"
        qr += "═" * 92 + "\n"
        qr += (f"{'Station':<12}{'fill':<8}{'tmpl':<8}{'found':<8}"
               f"{'value':<8}{'no_date':<9}{'incomplt':<9}{'feb29_cut':<10}"
               f"{'trace':<7}{'missing':<9}{'negative'}\n")
        qr += "─" * 92 + "\n"
        for q in quality_rows:
            if "note" in q:
                qr += f"{q['st']:<12}{'':<8}{q.get('tmpl',''):<8}{q['note']}\n"
            else:
                qr += (f"{q['st']:<12}{q['fill']:<8}{q['tmpl']:<8}{q['found']:<8}"
                       f"{q['value']:<8}{q['no_date']:<9}{q['incomplete']:<9}"
                       f"{q.get('feb29_cut', 0):<10}"
                       f"{q['trace']:<7}{q['missing']:<9}{q.get('negative', 0)}\n")
        qr += "═" * 92 + "\n"
        qr += ("\nคำอธิบายคอลัมน์:\n"
               "  fill      = จำนวนวันที่อ่านได้จากไฟล์ _fill\n"
               "  tmpl      = จำนวนแถวใน Template ของสถานีนี้\n"
               "  found     = วันปลูกที่หาเจอในไฟล์ฝน\n"
               "  value     = แถวที่ได้ค่า Rain_3d_before (ไม่เป็น NaN)\n"
               "  no_date   = วันปลูกที่หาในไฟล์ฝนไม่เจอ\n"
               "  incomplt  = หน้าต่างฝนสะสมมีวัน missing (ค่าอาจเพี้ยน/NaN ถ้า strict)\n"
               "  feb29_cut = จำนวนวัน Feb 29 ที่ถูกตัดออก (เมื่อเปิด Skip Leap Day)\n"
               "  trace/missing = จำนวนวัน trace / missing ในไฟล์ _fill\n"
               "  negative  = จำนวนค่าฝนติดลบที่พบ (ถูกปรับเป็น 0 อัตโนมัติ)\n")
        qr += f"\nSummary Statistics:\n{df_stats.to_string(index=False)}\n"
        return qr


# ── Entry Point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    root = ttk.Window(themename="cosmo")
    app  = AntecedentRainApp(root)
    root.mainloop()