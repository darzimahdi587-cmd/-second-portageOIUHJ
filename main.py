# -*- coding: utf-8 -*-
"""
نرم‌افزار جامع منابع انسانی — نسخه Pro (بازنویسی کامل + بهینه‌سازی کارایی)
-----------------------------------------------------------------------------
این نسخه:
• هنگ و کندی اجرای برنامه را با اجرای عملیات سنگین در نخِ پس‌زمینه (thread) رفع می‌کند
و UI را پاسخ‌گو نگه می‌دارد (بدون تغییر رفتار/خروجی منطق).
• تمام نام توابع و قابلیت‌ها را حفظ می‌کند؛ منطق انتقال/تجمیع همان است اما تمیز و پایدار شده.
• ارجاع‌های ناقص، کدهای تکراری، خطاهای NameError/AttributeError و بلاک‌های سرگردان حذف/اصلاح شدند.
• کار با فایل‌های اکسل را با کش‌ کردن نگاشت برچسب↔فایل، نگاشت ماه↔سطر، و پیمایش‌های کم‌هزینه بهینه می‌کند.
• خطایابی و پیام‌های مناسب (GUI/CLI) اضافه شده است.

نیازمندی‌ها (پیشنهادی برای داشبور و پس‌زمینه):
pip install openpyxl matplotlib pillow arabic-reshaper python-bidi

اگر matplotlib یا Pillow نصب نبود، بخش‌های مربوطه به‌صورت ایمن غیرفعال می‌شوند.
"""
from __future__ import annotations

from pathlib import Path
from datetime import datetime
from typing import Dict, Tuple, Optional, List, Any, Iterable
import argparse
import threading
import queue
import os
import math

# Excel
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.cell.cell import MergedCell

# GUI
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter import font as tkfont

# Matplotlib (اختیاری برای داشبورد)
HAS_MPL = True
try:
    import matplotlib
    import matplotlib.font_manager as fm
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    from matplotlib.figure import Figure
    import matplotlib.patheffects as pe
except Exception:
    HAS_MPL = False

# Pillow (اختیاری برای پس‌زمینه صفحه خوش‌آمد)
HAS_PIL = True
try:
    from PIL import Image, ImageTk
except Exception:
    HAS_PIL = False


# ====================== پیکربندی و ثابت‌ها ======================
DEFAULT_BASE = Path(r"D:\گزارش جامع\تجمیعی تست نرم افزراگزارش جامع")
AGG_KEYWORD = "گزارش تجمیعی"

# شیت‌ها (مقصد/منبع)
AGG_SHEET_HEADCOUNT = "تعداد نیروی انسانی"
SRC_SHEET_STRUCT = "ساختار سازمانی"
SRC_SHEET_HEADCOUNT = "تعداد کل"
SRC_SHEET_HIREFIRE = "جذب و تسویه"
AGG_SHEET_HIREFIRE = "جذب و تسویه"
SRC_SHEET_PAYROLL = "حقوق و دستمزد"
AGG_SHEET_PAYROLL = "حقوق و دستمزد"
SRC_SHEET_RD = "قضایی و انضباطی"
SRC_SHEET_RD_ALT = "قضایی و انظباتی"
AGG_SHEET_RD = "تشویق و تنبیه ثبت شده"
SRC_SHEET_SIDE_BENEFITS = "پرداخت مزایای جانبی"
AGG_SHEET_SIDE_BENEFITS = "مزایای جانبی"
AGG_SHEET_EMPTY_POSTS = "عناوین پست های خالی" # <- شیت مقصد اصلاح شده

# جدول مقصد «تعداد نیروی انسانی»
DATA_START_ROW = 4 # در برخی فایل‌ها سرستون‌ها از ردیف 4 به بعد است
FILE_INDEX_COL = 2 # B

# حقوق و دستمزد (برای داشبورد)
AGG_SAL_ROW_HEADER = 2
AGG_SAL_MONTHS_START_COL = column_index_from_string("D")
AGG_SAL_FILE_NAME_COL = column_index_from_string("B")

# ماه‌ها
MONTHS = [
    "فروردین",
    "اردیبهشت",
    "خرداد",
    "تیر",
    "مرداد",
    "شهریور",
    "مهر",
    "آبان",
    "آذر",
    "دی",
    "بهمن",
    "اسفند",
]


# ====================== ابزارهای داده/متنی ======================
def _normalize_persian(s: Any) -> str:
    if s is None:
        return ""
    s = str(s)
    return (
        s.replace("ي", "ی")
        .replace("ك", "ک")
        .replace("\u200c", "")
        .replace("\xa0", " ")
        .strip()
    )


def _to_ascii_digits(s: str) -> str:
    table = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
    return s.translate(table)


def _canon_key(name: Any) -> str:
    s = _to_ascii_digits(_normalize_persian(name)).lower() if name is not None else ""
    if s.endswith(".xlsx"):
        s = s[:-5]
    s = s.strip()
    digits = "".join(ch for ch in s if ch.isdigit())
    if digits:
        try:
            return str(int(digits))
        except Exception:
            pass
    import re as _re

    return _re.sub(r"\s+", "", s)


def norm(x: Any) -> Optional[float]:
    if x is None:
        return None
    s = (
        _to_ascii_digits(str(x).strip())
        .replace("٬", "")
        .replace(",", "")
        .replace("٫", ".")
    )
    if s == "":
        return None
    try:
        return float(s)
    except Exception:
        return None


def parse_col_index(x: Optional[str | int]) -> Optional[int]:
    if x is None:
        return None
    if isinstance(x, int):
        return x
    s = str(x).strip()
    return int(s) if s.isdigit() else column_index_from_string(s)


def load_wb_for_read(path: Path, *, data_only=True, read_only=True):
    """باز کردن فقط-خواندنی برای منابع"""
    return load_workbook(path, data_only=data_only, read_only=read_only)


def load_wb_for_write(path: Path):
    """باز کردن برای نوشتن (در صورت باز بودن در Excel خطا می‌دهد)"""
    try:
        return load_workbook(path, data_only=False, read_only=False)
    except PermissionError as e:
        raise RuntimeError(
            f"فایل «{path.name}» در Excel باز است. لطفاً آن را ببندید و دوباره تلاش کنید."
        ) from e
    except Exception:
        # تلاش دوم: در برخی فایل‌ها data_only=False مشکل‌ساز است
        return load_workbook(path, data_only=True, read_only=False)


def safe_write(ws, row: int, col: int, value):
    cell = ws.cell(row=row, column=col)
    if isinstance(cell, MergedCell):
        # نوشتن در گوشه بالای محدوده‌ی ادغام‌شده
        for rng in ws.merged_cells.ranges:
            if cell.coordinate in rng:
                cell = ws.cell(row=rng.min_row, column=rng.min_col)
                break
    cell.value = value


def find_aggregate_file(folder: Path, keyword: str) -> Optional[Path]:
    cands = [f for f in folder.glob("*.xlsx") if keyword in f.name]
    return max(cands, key=lambda p: p.stat().st_mtime) if cands != [] else None


# ---------------------- نگاشت فایل‌های منبع ----------------------
class SourceIndex:
    """ایندکس سریع برای نگاشت برچسب ستون B به فایل .xlsx متناظر در پوشه‌ی base"""

    def __init__(self, base: Path, *, exclude_keyword: str = ""):
        self.base = base
        self._by_key: Dict[str, Path] = {}
        self._by_name: Dict[str, Path] = {}
        self._build(exclude_keyword)

    def _build(self, exclude_keyword: str):
        for p in self.base.glob("*.xlsx"):
            if exclude_keyword and exclude_keyword in p.name:
                continue
            key = _canon_key(p.stem)
            self._by_key.setdefault(key, p)
            self._by_name.setdefault(_normalize_persian(p.name), p)
            # اگر نام فایل عدد خالص باشد، همان را هم ایندکس کن
            digits = "".join(ch for ch in p.stem if ch.isdigit())
            if digits:
                self._by_key.setdefault(str(int(digits)), p)

    def find(self, label_in_b: Any) -> Optional[Path]:
        if not label_in_b:
            return None
        raw = _normalize_persian(label_in_b)
        # اول: تطبیق نام کامل (با پسوند)
        p = self._by_name.get(raw if raw.endswith(".xlsx") else f"{raw}.xlsx")
        if p:
            return p
        # دوم: تطبیق کلید کانُن‌شده
        key = _canon_key(raw)
        return self._by_key.get(key)


def _month_row_map(ws, month_col: int) -> Dict[str, int]:
    """روی ستون ماه پیمایش می‌کند اما به‌صورت هوشمند زودتر متوقف می‌شود.
    - ws.max_row در برخی فایل‌ها به‌خاطر فرمت‌شدن کل ستون بسیار بزرگ است.
    - بنابراین: سقف 800 ردیف + توقف بعد از 80 ردیف خالی پیوسته.
    """
    mp: Dict[str, int] = {}
    max_probe = min(getattr(ws, 'max_row', 800) or 800, 800)
    empty_run = 0
    for rr in range(1, max_probe + 1):
        val = ws.cell(row=rr, column=month_col).value
        m = _normalize_persian(val)
        if m:
            empty_run = 0
            if m in MONTHS and m not in mp:
                mp[m] = rr
            if len(mp) >= 12:
                break
        else:
            empty_run += 1
        if empty_run >= 80 and len(mp) >= 3:
            break
    return mp


def _rows_with_labels(ws, start_row: int, label_col: int = 2) -> List[Tuple[int, str]]:
    """سطرهای دارای برچسب (ستون B) را از ردیف start_row تا انتها برمی‌گرداند."""
    out: List[Tuple[int, str]] = []
    for r in range(start_row, ws.max_row + 1):
        v = _normalize_persian(ws.cell(row=r, column=label_col).value)
        if v:
            out.append((r, v))
    return out

def extract_empty_posts(base: Path, agg_path: Path, *, overwrite: bool = True):
    """
    [بهینه‌سازی شده و اصلاح شده]
    استخراج «عناوین پست های خالی» با یک بار پیمایش فایل منبع.
    منبع: شیت «ساختار سازمانی» (مقدار ستون K که در ستون C نباشد)
    مقصد: شیت «عناوین پست های خالی»
    - ستون B: نام فایل منبع
    - ستون C: پست خالی (از ستون K منبع)
    - ستون D: داده متناظر (از ستون L منبع)
    """
    wb_dst = load_wb_for_write(agg_path)
    if overwrite and AGG_SHEET_EMPTY_POSTS in wb_dst.sheetnames:
        del wb_dst[AGG_SHEET_EMPTY_POSTS]
    ws_dst = wb_dst.create_sheet(AGG_SHEET_EMPTY_POSTS)

    # [اصلاح شده] تعریف ستون‌های مقصد و منبع
    dest_col_B_idx = column_index_from_string("B") # مقصد B: نام فایل
    dest_col_C_idx = column_index_from_string("C") # مقصد C: پست خالی (از K)
    dest_col_D_idx = column_index_from_string("D") # مقصد D: داده (از L)

    src_col_C_idx = column_index_from_string("C") # منبع C: پست‌های موجود
    src_col_K_idx = column_index_from_string("K") # منبع K: کاندیدای پست خالی
    src_col_L_idx = column_index_from_string("L") # منبع L: داده متناظر
    start_row = 7

    # پیدا کردن ردیف خالی بعدی (شروع از 2)
    if overwrite or ws_dst.max_row <= 1:
        next_dest_row = 2
    else:
        next_dest_row = ws_dst.max_row + 1

    # نوشتن هدر اگر شیت جدید بود (در ردیف 1)
    if next_dest_row == 2 and ws_dst.cell(row=1, column=dest_col_B_idx).value is None:
        safe_write(ws_dst, 1, dest_col_B_idx, "نام فایل منبع")
        safe_write(ws_dst, 1, dest_col_C_idx, "عنوان پست خالی")
        # [اصلاح شده] هدر ستون D
        safe_write(ws_dst, 1, dest_col_D_idx, "داده ستون L منبع")

    src_files = [p for p in base.glob("*.xlsx") if AGG_KEYWORD not in p.name]

    for src_path in sorted(src_files):
        try:
            wb_src = load_wb_for_read(src_path, data_only=True, read_only=True)
            if SRC_SHEET_STRUCT not in wb_src.sheetnames:
                wb_src.close()
                continue
            ws_src = wb_src[SRC_SHEET_STRUCT]

            # [بهینه‌سازی شده] مقادیر ستون C و کاندیداهای ستون K/L را در یک پاس می‌خوانیم

            # --- اسکن مستقل ستون‌های C و K از ردیف 7 به بعد ---
            # 1) لیست عناوین موجود (ستون C) تا اولین خانه خالیِ C
            values_in_C = set()
            r = start_row
            header_row = start_row - 1 # هدر معمولاً یک ردیف بالاتر است
            # تشخیص ستون‌ها بر اساس هدر، در صورت امکان
            try:
                def _find_col_by_header(ws, row_idx, keywords, default_idx):
                    maxc = min(getattr(ws, 'max_column', 40) or 40, 40)
                    for cc in range(1, maxc+1):
                        hv = _normalize_persian(ws.cell(row=row_idx, column=cc).value)
                        if hv and any(k in hv for k in keywords):
                            return cc
                    return default_idx
                # اگر هدرها حاضر باشند، ایندکس‌ها را به‌روز کن
                src_col_C_idx = _find_col_by_header(ws_src, header_row, ["عنوان", "پست"], src_col_C_idx)
                src_col_K_idx = _find_col_by_header(ws_src, header_row, ["خالی", "پست خالی", "عنوان"], src_col_K_idx)
                src_col_L_idx = _find_col_by_header(ws_src, header_row, ["نوع", "عضویت", "اطلاعات"], src_col_L_idx)
            except Exception:
                pass

            max_rows = min(getattr(ws_src, 'max_row', 20000) or 20000, 20000)

            while r <= max_rows:
                vC = _normalize_persian(ws_src.cell(row=r, column=src_col_C_idx).value)
                if not vC:
                    break # اولین خالی در C
                values_in_C.add(vC)
                r += 1

            # 2) لیست کاندیداها از ستون K (با مقدار کمکی از L) تا اولین خانه خالیِ K
            k_candidates: List[Tuple[Any, str, Any]] = []
            r = start_row
            while r <= max_rows:
                vK_raw = ws_src.cell(row=r, column=src_col_K_idx).value
                vK_norm = _normalize_persian(vK_raw)
                if not vK_norm:
                    break # اولین خالی در K
                vL_raw = ws_src.cell(row=r, column=src_col_L_idx).value
                k_candidates.append((vK_raw, vK_norm, vL_raw))
                r += 1

            wb_src.close() # بستن فایل منبع بلافاصله پس از خواندن


            # اگر شیت خالی بود، ادامه بده
            if not values_in_C and not k_candidates:
                continue

            # ۳. پردازش کاندیداها (حالا که لیست C کامل است)
            seen_pairs = set()
            for val_K_raw, val_K_norm, val_L_raw in k_candidates:
                if val_K_norm not in values_in_C:
                    pair = (src_path.name, str(val_K_raw))
                    if pair in seen_pairs:
                        continue
                    seen_pairs.add(pair)
                    # نوشتن در فایل مقصد طبق ساختار جدید (B, C, D)
                    safe_write(ws_dst, next_dest_row, dest_col_B_idx, src_path.name)
                    safe_write(ws_dst, next_dest_row, dest_col_C_idx, val_K_raw)
                    safe_write(ws_dst, next_dest_row, dest_col_D_idx, val_L_raw)
                    next_dest_row += 1

        except Exception as e:
            # در صورت خطا در یک فایل، لاگ کن و ادامه بده
            print(f"خطا در پردازش فایل {src_path.name} برای پست‌های خالی: {e}")

    wb_dst.save(agg_path)
    wb_dst.close()
