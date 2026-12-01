from __future__ import annotations
from pathlib import Path
from datetime import datetime
from typing import Optional
from datetime import datetime
import pandas as pd
import requests
import openpyxl
import math
import re
import json
from bs4 import BeautifulSoup
import pandas as pd
import traceback
import time
import random

from codal_api import get_monthly_activity_reports
from tse_market_db_v1.db import (SessionLocal, init_db, upsert_company, upsert_monthly_activity_report, store_monthly_activity_rows, MonthlyActivityReport)
from sqlalchemy import select

# ============================================================
# تنظیمات
# ============================================================

MANUAL_SYMBOLS = None

# مثال:
# MANUAL_SYMBOLS = ["پاسا"]

MANUAL_FROM_DATE = "1405/01/01"
MANUAL_TO_DATE = "1405/12/29"

REBUILD_ONLY = False

# بازه جست‌وجوی اطلاعیه‌ها - تاریخ شمسی
FROM_JDATE = "1405/04/25"
TO_JDATE = "1405/12/29"

# تاریخ‌های حالت خودکار؛ از codal_manager.py قابل تنظیم هستند.
AUTO_FROM_JDATE = FROM_JDATE
AUTO_TO_JDATE = TO_JDATE

# پوشه دانلودها کنار فایل اسکریپت ساخته می‌شود
BASE_DIR = Path(__file__).resolve().parent
DOWNLOAD_DIR = BASE_DIR / "monthlyActivityReports"
EXCEL_FILE = BASE_DIR / "Stocks.xlsx"

# اگر True باشد، بعد از دانلود ساختار شیت‌ها را چاپ می‌کند
INSPECT_DOWNLOADED_FILE = False

# فقط چند سطر اول هر شیت چاپ شود
INSPECT_ROWS_PER_SHEET = 30

# زمان انتظار دانلود
REQUEST_TIMEOUT = 90

PERSIAN_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹", "0123456789")
ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")

CODAL_BASE_URL = "https://www.codal.ir"


def normalize_text(value) -> str:
    """یکسان‌سازی متن فارسی/عربی برای مقایسه مطمئن‌تر."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""

    text = str(value).strip()

    # یکسان‌سازی حروف عربی و فارسی
    text = (
        text
        .replace("ي", "ی")
        .replace("ى", "ی")
        .replace("ك", "ک")
        .replace("ۀ", "ه")
        .replace("ة", "ه")
    )

    # حذف فاصلهٔ مجازی و یکسان‌سازی فاصله‌ها
    text = text.replace("\u200c", " ")
    text = re.sub(r"\s+", " ", text)

    # تبدیل اعداد فارسی یا عربی به انگلیسی
    text = text.translate(PERSIAN_DIGITS).translate(ARABIC_DIGITS)

    return text


def parse_codal_number(value):
    """
    نمونه‌ها:
      ۳,۲۰۹,۸۹۳,۸۴۵ -> 3209893845
      (۱,۲۹۴,۸۶۸,۰۱۹) -> -1294868019
      -              -> None
    """
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None

    text = normalize_text(value)
    text = text.translate(PERSIAN_DIGITS).translate(ARABIC_DIGITS)
    text = text.replace(",", "").replace("٬", "").replace(" ", "")

    if text in {"", "-", "—", "–", "nan", "None"}:
        return None

    negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()")

    try:
        number = float(text)
        if negative:
            number = -number

        return int(number) if number.is_integer() else number
    except ValueError:
        return None


def table_to_text(df: pd.DataFrame) -> str:
    return " ".join(
        normalize_text(value)
        for value in df.fillna("").to_numpy().flatten()
    )



def _excel_address_to_position(address: str):
    """Convert an Excel address such as AB12 to (row, column)."""
    match = re.fullmatch(r"([A-Z]+)(\d+)", str(address or "").upper())
    if not match:
        return None
    column = 0
    for char in match.group(1):
        column = column * 26 + ord(char) - 64
    return int(match.group(2)), column


def extract_monthly_activity_table_rows(file_path):
    """
    Extract the complete production/sales table for database storage.

    Supports both generations of Codal reports:
    - New reports: table cells are embedded in JavaScript datasource JSON.
    - Legacy reports: table is rendered directly as an HTML table.
    """
    html = Path(file_path).read_text(encoding="utf-8", errors="replace")
    match = re.search(r"\b(?:var|let|const)\s+datasource\s*=\s*", html)
    if match:
        decoder = json.JSONDecoder()
        try:
            datasource, _ = decoder.raw_decode(html[match.end():].lstrip())
        except json.JSONDecodeError as exc:
            raise RuntimeError(f"Invalid datasource JSON: {exc}") from exc

        selected = None
        for sheet in datasource.get("sheets", []):
            for table in sheet.get("tables", []):
                title = normalize_text(table.get("title_Fa", ""))
                code = str(table.get("code", "")).strip()
                if code == "1197" or "تولید و فروش" in title:
                    selected = table
                    break
            if selected is not None:
                break
        if selected is None:
            raise RuntimeError("جدول تولید و فروش در datasource پیدا نشد.")

        grid = {}
        max_column = 0
        for cell in selected.get("cells", []):
            position = _excel_address_to_position(cell.get("address"))
            if position is None:
                continue
            row_no, col_no = position
            grid.setdefault(row_no, {})[col_no] = cell.get("value")
            max_column = max(max_column, col_no)

        if not grid or max_column == 0:
            raise RuntimeError("سلول معتبری در جدول تولید و فروش datasource پیدا نشد.")

        # Use the first populated row as the column header. All header/data
        # rows are still preserved verbatim in the stored row/cell records.
        header_row_numbers = sorted(grid)[:1]
        headers = []
        for col_no in range(1, max_column + 1):
            parts = []
            for row_no in header_row_numbers:
                value = grid.get(row_no, {}).get(col_no)
                if value is not None and str(value).strip():
                    part = str(value).strip()
                    if part not in parts:
                        parts.append(part)
            headers.append(" / ".join(parts) or f"Column {col_no}")

        result = []
        for row_no in sorted(grid):
            values = [grid[row_no].get(col_no) for col_no in range(1, max_column + 1)]
            if not any(value is not None and str(value).strip() for value in values):
                continue
            label = next(
                (str(value).strip() for value in values
                 if isinstance(value, str) and value.strip()),
                None,
            )
            result.append({
                "row_number": row_no,
                "item_label": label,
                "normalized_label": normalize_text(label) if label else None,
                "values": [
                    {"header": headers[index],
                     "value": None if value is None else str(value).strip()}
                    for index, value in enumerate(values)
                ],
            })
        if not result:
            raise RuntimeError("جدول تولید و فروش خالی است.")
        return result

    # Legacy reports have real HTML tables. Find the production/sales table
    # without assuming fixed columns or a particular industry.
    try:
        tables = pd.read_html(file_path, header=[0, 1], displayed_only=False)
    except Exception as exc:
        raise RuntimeError(f"خواندن جدول HTML قدیمی ناموفق بود: {exc}") from exc

    for dataframe in tables:
        if dataframe.empty:
            continue
        content = normalize_text(
            " ".join(str(value) for value in dataframe.fillna("").to_numpy().flatten())
        )
        if "تولید" not in content or "فروش" not in content:
            continue

        headers = []
        for column in dataframe.columns:
            if isinstance(column, tuple):
                parts = [str(item).strip() for item in column
                         if str(item).strip() and str(item).lower() != "nan"]
                headers.append(" / ".join(parts) or f"Column {len(headers)+1}")
            else:
                headers.append(str(column).strip())

        result = []
        for source_index, series in dataframe.iterrows():
            values = list(series.tolist())
            if not any(value is not None and str(value).strip()
                       and str(value).lower() != "nan" for value in values):
                continue
            label = next(
                (str(value).strip() for value in values
                 if isinstance(value, str) and value.strip()),
                None,
            )
            cells = []
            for index, value in enumerate(values):
                try:
                    is_missing = pd.isna(value)
                except (TypeError, ValueError):
                    is_missing = False
                cells.append({
                    "header": headers[index] if index < len(headers) else f"Column {index+1}",
                    "value": None if is_missing else str(value).strip(),
                })
            try:
                row_number = int(source_index) + 1
            except (TypeError, ValueError):
                row_number = len(result) + 1
            result.append({
                "row_number": row_number,
                "item_label": label,
                "normalized_label": normalize_text(label) if label else None,
                "values": cells,
            })
        if result:
            return result

    raise RuntimeError("جدول تولید و فروش در فایل گزارش پیدا نشد.")


def extract_monthly_activity_from_html_legacy(file_path):

    # -----------------------------
    # Read all tables
    # -----------------------------
    tables = pd.read_html(file_path, header=[0,1])

    target = None

    for df in tables:

        text = " ".join(
            str(x)
            for x in df.astype(str).fillna("").values.flatten()
        )

        if (
            "جمع فروش داخلی" in text
            and "جمع فروش صادراتی" in text
            and "جمع" in text
        ):
            target = df.copy()
            break

    if target is None:
        raise RuntimeError("Monthly activity table not found.")

    # -----------------------------
    # Flatten columns
    # -----------------------------
    cols = []

    for c in target.columns:

        if isinstance(c, tuple):
            name = " ".join(
                str(x).strip()
                for x in c
                if str(x) != "nan"
            )
        else:
            name = str(c)

        cols.append(normalize_text(name))

    target.columns = cols

    # -----------------------------
    # First column = description
    # -----------------------------
    desc_col = target.columns[0]

    target[desc_col] = (
        target[desc_col]
        .astype(str)
        .str.replace("\u200c","")
        .str.strip()
    )

    # -----------------------------
    # Find amount columns
    # -----------------------------
    amount_cols = []

    for c in target.columns:

        c = normalize_text(str(c))

        if "مبلغ فروش" in c:
            amount_cols.append(c)

    # آخرین سه ستون مبلغ فروش همیشه:
    # ماه جاری
    # از ابتدای سال
    # دوره مشابه سال قبل

    if len(amount_cols) < 3:
        raise RuntimeError("Amount columns not found.")

    month_col = amount_cols[-3]
    ytd_col   = amount_cols[-2]
    prev_col  = amount_cols[-1]

    # -----------------------------
    # Find production columns
    # -----------------------------
    production_cols = []

    for c in target.columns:

        c = normalize_text(str(c))

        if (
            "مقدار تولید" in c
            or "تعداد تولید" in c
        ):
            production_cols.append(c)

    if len(production_cols) >= 2:
        production_month_col = production_cols[-3]
        production_ytd_col = production_cols[-2]
        production_prev_col = production_cols[-1]
    else:
        production_month_col = None
        production_ytd_col = None
        production_prev_col = None

    # -----------------------------
    # Find sales quantity columns
    # -----------------------------
    sales_qty_cols = []

    for c in target.columns:

        c = normalize_text(str(c))

        if (
            "مقدار فروش" in c
            or "تعداد فروش" in c
        ):
            sales_qty_cols.append(c)

    if len(sales_qty_cols) >= 2:
        sales_month_col = sales_qty_cols[-3]
        sales_ytd_col = sales_qty_cols[-2]
        sales_prev_col = sales_qty_cols[-1]
    else:
        sales_month_col = None
        sales_ytd_col = None
        sales_prev_col = None

    # -----------------------------
    # Locate section rows
    # -----------------------------
    rows = target[desc_col].tolist()

    domestic_idx = None
    export_idx = None
    total_idx = None

    for i, txt in enumerate(rows):

        txt = normalize_text(str(txt))

        if txt.startswith("فروش داخلی"):
            domestic_idx = i

        elif txt.startswith("فروش صادراتی"):
            export_idx = i

        elif txt == "جمع":
            total_idx = i

    if domestic_idx is None:
        raise RuntimeError("Domestic section not found.")

    if export_idx is None:
        raise RuntimeError("Export section not found.")

    if total_idx is None:
        raise RuntimeError("Total row not found.")

    # -----------------------------
    # Sum rows
    # -----------------------------
    def find_row(keyword):

        for _, row in target.iterrows():

            text = normalize_text(str(row[desc_col]))

            if text == normalize_text(keyword):
                return row

        raise RuntimeError(f"'{keyword}' not found.")


    domestic_row = find_row("جمع فروش داخلی")
    export_row = find_row("جمع فروش صادراتی")

    # در بعضی گزارش‌ها (مثل برخی شرکت‌های دامپروری/کشاورزی)
    # ردیف «جمع» وجود ندارد و بعد از فروش، اقلامی مثل ارزش منصفانه
    # دارایی‌های زیستی هم در «جمع درآمدهای عملیاتی» می‌آیند.
    # برای حفظ معنای parser قبلی، total را از فروش داخلی + صادراتی می‌سازیم.
    try:
        total_row = find_row("جمع")
    except RuntimeError:
        # در بعضی گزارش‌ها (مثل زقیام) به‌جای «جمع»،
        # ردیف «جمع درآمدهای عملیاتی» وجود دارد و باید همان
        # به‌عنوان Total گزارش در نظر گرفته شود.
        try:
            total_row = find_row("جمع درآمدهای عملیاتی")
        except RuntimeError:
            try:
                total_row = find_row("جمع درآمد های عملیاتی")
            except RuntimeError:
                total_row = None

    # -----------------------------
    # Helper
    # -----------------------------
    def value(row, col):

        if col is None:
            return None

        v = row[col]

        if pd.isna(v):
            return None

        s = str(v).replace(",","").strip()

        if s == "":
            return None

        try:
            return int(float(s))
        except:
            return s

    return {
        "domestic_production_month": value(domestic_row, production_month_col),
        "domestic_production_ytd": value(domestic_row, production_ytd_col),
        "domestic_production_prev": value(domestic_row, production_prev_col),

        "domestic_sales_month": value(domestic_row, sales_month_col),
        "domestic_sales_ytd": value(domestic_row, sales_ytd_col),
        "domestic_sales_prev": value(domestic_row, sales_prev_col),

        "domestic_month": value(domestic_row, month_col),
        "domestic_ytd": value(domestic_row, ytd_col),
        "domestic_prev": value(domestic_row, prev_col),

        "export_production_month": value(export_row, production_month_col),
        "export_production_ytd": value(export_row, production_ytd_col),
        "export_production_prev": value(export_row, production_prev_col),

        "export_sales_month": value(export_row, sales_month_col),
        "export_sales_ytd": value(export_row, sales_ytd_col),
        "export_sales_prev": value(export_row, sales_prev_col),

        "export_month": value(export_row, month_col),
        "export_ytd": value(export_row, ytd_col),
        "export_prev": value(export_row, prev_col),

        "total_month": value(total_row, month_col),
        "total_ytd": value(total_row, ytd_col),
        "total_prev": value(total_row, prev_col),
    }


def extract_monthly_activity_from_datasource(file_path):
    """
    استخراج اطلاعات گزارش فعالیت ماهانه از متغیر JavaScript به نام datasource.

    ساختار جدید گزارش‌های N-30 کدال، داده‌ها را داخل:
        var datasource = {...};
    قرار می‌دهد و لزوماً جدول HTML واقعی ندارد.
    """
    html = Path(file_path).read_text(encoding="utf-8", errors="replace")

    match = re.search(r"\b(?:var|let|const)\s+datasource\s*=\s*", html)
    if not match:
        raise RuntimeError("datasource JSON not found.")

    json_text = html[match.end():].lstrip()

    try:
        decoder = json.JSONDecoder()
        datasource, _ = decoder.raw_decode(json_text)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"Invalid datasource JSON: {exc}") from exc

    target_table = None

    for sheet in datasource.get("sheets", []):
        for table in sheet.get("tables", []):
            if str(table.get("code", "")).strip() == "1197":
                target_table = table
                break

            title = normalize_text(table.get("title_Fa", ""))
            if "تولید و فروش" in title:
                target_table = table
                break

        if target_table is not None:
            break

    if target_table is None:
        raise RuntimeError("Monthly activity production/sales table not found.")

    cells = {
        cell.get("address"): cell.get("value")
        for cell in target_table.get("cells", [])
        if cell.get("address")
    }

    def cell_value(address):
        return parse_codal_number(cells.get(address))

    def find_row(label):
        wanted = normalize_text(label)
        for address, value in cells.items():
            if address.startswith("A") and normalize_text(value) == wanted:
                try:
                    return int(address[1:])
                except ValueError:
                    continue
        raise RuntimeError(f"'{label}' not found in datasource table.")

    domestic_row = find_row("جمع فروش داخلی")
    export_row = find_row("جمع فروش صادراتی")

    # ردیف Total بسته به ساختار گزارش ممکن است یکی از این دو باشد:
    # 1) «جمع»
    # 2) «جمع درآمدهای عملیاتی»
    # در بعضی گزارش‌ها (مثل زقیام و زبینا) ردیف «جمع» اصلاً وجود ندارد
    # و باید دقیقاً ردیف «جمع درآمدهای عملیاتی» به عنوان Total خوانده شود.
    total_row = None
    total_row_label = None

    for label in (
        "جمع",
        "جمع درآمدهای عملیاتی",
        "جمع درآمد های عملیاتی",
        "جمع درآمدهاي عملياتي",
    ):
        try:
            total_row = find_row(label)
            total_row_label = label
            break
        except RuntimeError:
            continue

    def row_values(row):
        return {
            "production_month": cell_value(f"N{row}"),
            "sales_month": cell_value(f"O{row}"),
            "amount_month": cell_value(f"Q{row}"),
            "production_ytd": cell_value(f"R{row}"),
            "sales_ytd": cell_value(f"S{row}"),
            "amount_ytd": cell_value(f"U{row}"),
            "production_prev": cell_value(f"V{row}"),
            "sales_prev": cell_value(f"W{row}"),
            "amount_prev": cell_value(f"Y{row}"),
        }

    domestic = row_values(domestic_row)
    export = row_values(export_row)

    if total_row is not None:
        total = row_values(total_row)
    else:
        # فقط به‌عنوان آخرین fallback؛ اگر هیچ ردیف Total شناخته‌شده‌ای
        # در datasource وجود نداشت.
        total = {
            "amount_month": (domestic["amount_month"] or 0) + (export["amount_month"] or 0),
            "amount_ytd": (domestic["amount_ytd"] or 0) + (export["amount_ytd"] or 0),
            "amount_prev": (domestic["amount_prev"] or 0) + (export["amount_prev"] or 0),
        }

    return {
        "domestic_production_month": domestic["production_month"],
        "domestic_production_ytd": domestic["production_ytd"],
        "domestic_production_prev": domestic["production_prev"],
        "domestic_sales_month": domestic["sales_month"],
        "domestic_sales_ytd": domestic["sales_ytd"],
        "domestic_sales_prev": domestic["sales_prev"],
        "domestic_month": domestic["amount_month"],
        "domestic_ytd": domestic["amount_ytd"],
        "domestic_prev": domestic["amount_prev"],
        "export_production_month": export["production_month"],
        "export_production_ytd": export["production_ytd"],
        "export_production_prev": export["production_prev"],
        "export_sales_month": export["sales_month"],
        "export_sales_ytd": export["sales_ytd"],
        "export_sales_prev": export["sales_prev"],
        "export_month": export["amount_month"],
        "export_ytd": export["amount_ytd"],
        "export_prev": export["amount_prev"],
        "total_month": total["amount_month"],
        "total_ytd": total["amount_ytd"],
        "total_prev": total["amount_prev"],
    }


def extract_monthly_activity_from_html(file_path):
    """Parser اصلی: ابتدا datasource جدید، سپس parser قدیمی."""
    try:
        return extract_monthly_activity_from_datasource(file_path)
    except Exception as datasource_error:
        try:
            return extract_monthly_activity_from_html_legacy(file_path)
        except Exception as legacy_error:
            raise RuntimeError(
                "Monthly activity report could not be parsed.\n"
                f"Datasource parser: {datasource_error}\n"
                f"Legacy parser: {legacy_error}"
            ) from datasource_error


# ============================================================
# ابزارهای عمومی
# ============================================================

def safe_filename(value: object) -> str:
    """
    تبدیل نماد/عنوان به نام فایل قابل استفاده در ویندوز.
    """
    text = str(value).strip()

    for char in '<>:"/\\|?*':
        text = text.replace(char, "_")

    return text or "unknown"


def get_excel_engine(file_path: Path) -> str:
    """
    انتخاب engine صحیح pandas بر اساس پسوند فایل.
    """
    suffix = file_path.suffix.lower()

    if suffix == ".xls":
        return "xlrd"

    if suffix in {".xlsx", ".xlsm"}:
        return "openpyxl"

    raise ValueError(f"فرمت فایل پشتیبانی نمی‌شود: {suffix}")


# ============================================================
# دانلود Excel اطلاعیه کدال
# ============================================================

def detect_file_type(content: bytes) -> str:
    """
    خروجی:
      xlsx       فایل Office جدید
      xls        فایل Office قدیمی
      excel_html فایل HTML مخصوص Excel (خروجی رایج کدال)
      html       HTML عادی / خطا
      other      نامشخص
    """

    first_part = content[:5000].lstrip().lower()

    if content[:2] == b"PK":
        return "xlsx"

    if content[:8] == b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1":
        return "xls"

    is_html = (
        first_part.startswith(b"<html")
        or first_part.startswith(b"<!doctype html")
        or b"<html" in first_part
    )

    if is_html:
        # خروجی HTML مخصوص Excel / Codal
        if (
            b"urn:schemas-microsoft-com:office:excel" in first_part
            or b"excel workbook" in first_part
            or b"<x:excelworkbook" in first_part
        ):
            return "excel_html"

        return "html"

    return "other"


import re



class CodalCaptchaRequired(Exception):
    """کدال برای ادامه دانلود، CAPTCHA درخواست کرده است."""
    pass


def is_codal_captcha_page(html: str) -> bool:
    """تشخیص صفحه CAPTCHA کدال قبل از ذخیره به‌عنوان گزارش."""
    markers = (
        "ReportsCaptcha.aspx/GetCaptchaImage",
        "ReportsCaptcha.aspx/VerifyCaptcha",
        "به دلیل مشاهده تعداد زیادی گزارش",
        'id="captchaCode"',
    )
    return sum(marker in html for marker in markers) >= 2


def download_monthly_activity_html(
    report_url: str,
    symbol: str,
    tracing_no: int | str,
    output_dir: Path = DOWNLOAD_DIR,
) -> Path:
    """
    دانلود مستقیم HTML گزارش فعالیت ماهانه از خود صفحه گزارش کدال.
    """

    output_dir.mkdir(parents=True, exist_ok=True)

    if report_url.startswith("/"):
        report_url = CODAL_BASE_URL + report_url

    output_file = output_dir / (
        f"{safe_filename(symbol)}_"
        f"{safe_filename(tracing_no)}.html"
    )

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/125.0.0.0 Safari/537.36"
        ),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "fa-IR,fa;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": CODAL_BASE_URL + "/",
    }

    response = requests.get(
        report_url,
        headers=headers,
        timeout=REQUEST_TIMEOUT,
    )
    response.raise_for_status()

    html = response.text

    # کدال ممکن است به‌جای گزارش، صفحه CAPTCHA برگرداند.
    # در این حالت فایل را ذخیره نمی‌کنیم تا CAPTCHA به‌عنوان گزارش ثبت نشود.
    if is_codal_captcha_page(html):
        raise CodalCaptchaRequired(
            "CAPTCHA کدال فعال شده است و ادامه دانلود گزارش‌ها امکان‌پذیر نیست."
        )

    output_file.write_text(
        html,
        encoding="utf-8",
    )

    return output_file


def inspect_codal_excel(
    file_path: str | Path,
    rows_per_sheet: int = INSPECT_ROWS_PER_SHEET,
) -> None:
    """
    بررسی فایل‌های:
    - .xls
    - .xlsx
    - Excel-HTML کدال
    """

    file_path = Path(file_path)

    print("\n" + "=" * 110)
    print(f"Inspecting file: {file_path.name}")

    # --------------------------------------------------------
    # خروجی HTML اکسل کدال
    # --------------------------------------------------------
    if file_path.suffix.lower() in {".html", ".htm"}:
        try:
            tables = pd.read_html(
                file_path,
                encoding="utf-8",
                displayed_only=False,
                flavor="bs4",
            )
        except ValueError:
            # گاهی pandas خودش encoding را درست تشخیص می‌دهد
            tables = pd.read_html(file_path)
        except Exception as ex:
            print(f"inspect_codal_excel skipped: {ex.__class__.__name__}")
            return

        print(f"Tables found: {len(tables)}")

        return

    # --------------------------------------------------------
    # XLS / XLSX واقعی
    # --------------------------------------------------------
    engine = get_excel_engine(file_path)

    try:
        excel_file = pd.ExcelFile(file_path, engine=engine)
    except Exception as exc:
        print(f"خطا در باز کردن فایل Excel: {exc}")
        return

    print(f"Sheets ({len(excel_file.sheet_names)}): {excel_file.sheet_names}")

    for sheet_name in excel_file.sheet_names:
        print("\n" + "-" * 110)
        print(f"Sheet: {sheet_name}")

        try:
            df = pd.read_excel(
                file_path,
                sheet_name=sheet_name,
                header=None,
                nrows=rows_per_sheet,
                engine=engine,
            )

            if df.empty:
                print("[Empty sheet]")
            else:
                print(df.to_string(index=True, header=False))

        except Exception as exc:
            print(f"خطا در خواندن شیت '{sheet_name}': {exc}")


def get_column_map(ws):
    headers = {}

    for cell in ws[1]:
        if cell.value:
            headers[str(cell.value).strip()] = cell.column

    return headers


def report_exists(ws, tracing_no):

    cols = get_column_map(ws)

    tracing_col = cols.get("TracingNo")

    if tracing_col is None:
        return False

    tracing_no = str(tracing_no).strip()

    # فقط چند هزار ردیف آخر را بررسی کن
    start = max(2, ws.max_row - 3000)

    for row in range(ws.max_row, start - 1, -1):

        value = ws.cell(row=row, column=tracing_col).value

        if value is None:
            continue

        value = str(value).strip()

        # اگر اکسل به صورت float ذخیره کرده باشد
        if value.endswith(".0"):
            value = value[:-2]

        if value == tracing_no:
            return True

    return False


# ============================================================
# دریافت سهم های واچ لیست از شیت Stocks
# ============================================================
def get_watchlist_symbols():
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb["Stocks"]

    cols = get_column_map(ws)

    # print(cols)

    if "Symbol" not in cols:
        raise RuntimeError("ستون Symbol در شیت Stocks پیدا نشد.")

    symbol_col = cols["Symbol"]

    symbols = []

    for row in range(2, ws.max_row + 1):
        value = ws.cell(row=row, column=symbol_col).value

        if value:
            symbol = str(value).strip()

            if symbol:
                symbols.append(symbol)

    wb.close()

    return symbols


def find_monthly_activity_table(file_path):

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        soup = BeautifulSoup(f, "lxml")

    tables = pd.read_html(file_path, header=[0,1])

    target = None

    for df in tables:

        if df.empty:
            continue

        text = " ".join(
            str(x)
            for x in df.astype(str).fillna("").values.flatten()
        )

        if (
            "جمع فروش داخلی" in text
            and "جمع فروش صادراتی" in text
            and "جمع" in text
        ):
            target = df.copy()
            break

    if target is None:
        raise RuntimeError("Monthly activity table not found.")


def monthly_report_exists(ws, tracing_no):

    for row in range(2, ws.max_row + 1):

        if str(ws.cell(row, 1).value) == str(tracing_no):
            return True

    return False


def update_monthly_sheet(
    ws,
    report,
    activity,
):

    if monthly_report_exists(ws, report.tracing_no):
        print("Already exists.")
        return

    domestic_production_growth = calc_growth(
        activity["domestic_production_ytd"],
        activity["domestic_production_prev"]
    )
    
    domestic_growth = calc_growth(
        activity["domestic_ytd"],
        activity["domestic_prev"]
    )

    export_production_growth = calc_growth(
        activity["export_production_ytd"],
        activity["export_production_prev"]
    )

    export_growth = calc_growth(
        activity["export_ytd"],
        activity["export_prev"]
    )

    total_growth = calc_growth(
        activity["total_ytd"],
        activity["total_prev"]
    )

    row = ws.max_row + 1

    ws.cell(row, 1).value = report.symbol
    ws.cell(row, 2).value = report.company_name
    ws.cell(row, 3).value = report.tracing_no
    ws.cell(row, 4).value = normalize_text(report.publish_date)
    ws.cell(row, 5).value = report.title

    # Domestic
    ws.cell(row, 6).value = activity["domestic_production_month"]
    ws.cell(row, 7).value = activity["domestic_production_ytd"]
    ws.cell(row, 8).value = activity["domestic_production_prev"]
    ws.cell(row, 9).value = domestic_production_growth

    ws.cell(row, 10).value = activity["domestic_sales_month"]
    ws.cell(row, 11).value = activity["domestic_sales_ytd"]
    ws.cell(row, 12).value = activity["domestic_sales_prev"]

    ws.cell(row,13).value = activity["domestic_month"]
    ws.cell(row,14).value = activity["domestic_ytd"]
    ws.cell(row,15).value = activity["domestic_prev"]
    ws.cell(row,16).value = domestic_growth

    # Export
    ws.cell(row,17).value = activity["export_production_month"]
    ws.cell(row,18).value = activity["export_production_ytd"]
    ws.cell(row,19).value = activity["export_production_prev"]
    ws.cell(row,20).value = export_production_growth

    ws.cell(row,21).value = activity["export_sales_month"]
    ws.cell(row,22).value = activity["export_sales_ytd"]
    ws.cell(row,23).value = activity["export_sales_prev"]

    ws.cell(row,24).value = activity["export_month"]
    ws.cell(row,25).value = activity["export_ytd"]
    ws.cell(row,26).value = activity["export_prev"]
    ws.cell(row,27).value = export_growth

    # Total
    ws.cell(row,28).value = activity["total_month"]
    ws.cell(row,29).value = activity["total_ytd"]
    ws.cell(row,30).value = activity["total_prev"]
    ws.cell(row,31).value = total_growth


def build_monthly_activity_record(activity):
    """Add the same growth metrics currently written to the MonthlyActivity sheet."""
    result = dict(activity)
    result["domestic_production_growth"] = calc_growth(activity.get("domestic_production_ytd"), activity.get("domestic_production_prev"))
    result["domestic_growth"] = calc_growth(activity.get("domestic_ytd"), activity.get("domestic_prev"))
    result["export_production_growth"] = calc_growth(activity.get("export_production_ytd"), activity.get("export_production_prev"))
    result["export_growth"] = calc_growth(activity.get("export_ytd"), activity.get("export_prev"))
    result["total_growth"] = calc_growth(activity.get("total_ytd"), activity.get("total_prev"))
    return result



def monthly_report_is_in_database(tracing_no):
    with SessionLocal() as session:
        report = session.scalar(
            select(MonthlyActivityReport).where(
                MonthlyActivityReport.tracing_no == str(tracing_no)
            )
        )
        return report is not None and len(report.rows) > 0


def save_monthly_report_to_database(letter, activity, downloaded_file):
    """Save aggregate table rows only when the downloaded Codal HTML exists."""
    if not downloaded_file or not Path(downloaded_file).is_file():
        return False
    metadata = {
        "TracingNo": str(letter.tracing_no),
        "ReportTitle": letter.title,
        "PublishDate": letter.publish_date,
        "ReportUrl": letter.url,
        "DownloadedFilePath": str(downloaded_file),
        "SourceSheet": "MonthlyActivity",
    }
    storage_rows = extract_monthly_activity_table_rows(downloaded_file)

    with SessionLocal() as session:
        try:
            company = upsert_company(
                session,
                symbol=normalize_text(letter.symbol),
                company_name=letter.company_name,
            )
            report = upsert_monthly_activity_report(session, company, metadata)
            store_monthly_activity_rows(report, storage_rows, session)
            session.commit()
            return True
        except Exception:
            session.rollback()
            raise


def calc_growth(current, previous):

    if current is None or previous is None:
        return None

    try:
        current = float(current)
        previous = float(previous)

        if previous == 0:
            return None

        return round(((current - previous) / previous) * 100, 2)

    except:
        return None
    

def load_existing_tracing_numbers(ws):

    existing = set()

    for row in range(2, ws.max_row + 1):

        value = ws.cell(row, 3).value   # ستون TracingNo

        if value is not None:
            existing.add(str(value))

    return existing


from datetime import datetime

def get_latest_monthly_reports(monthly_ws):

    monthly_headers = {
        monthly_ws.cell(1, c).value: c
        for c in range(1, monthly_ws.max_column + 1)
    }

    latest = {}

    for row in range(2, monthly_ws.max_row + 1):

        symbol = monthly_ws.cell(
            row,
            monthly_headers["Symbol"]
        ).value

        publish = monthly_ws.cell(
            row,
            monthly_headers["PublishDate"]
        ).value

        if symbol is None or publish is None:
            continue

        publish = normalize_text(str(publish))

        report_title = monthly_ws.cell(
            row,
            monthly_headers["ReportTitle"]
        ).value

        report_date = get_monthly_report_date(
            report_title
        )

        if (
            symbol not in latest
            or publish > latest[symbol]["publish"]
        ):

            latest[symbol] = {
                "publish": publish,

                "report_date": report_date,

                "domesticProd": monthly_ws.cell(
                    row,
                    monthly_headers["DomesticProductionGrowth"]
                ).value,

                "domestic": monthly_ws.cell(
                    row,
                    monthly_headers["DomesticGrowth"]
                ).value,

                "exportProd": monthly_ws.cell(
                    row,
                    monthly_headers["ExportProductionGrowth"]
                ).value,

                "export": monthly_ws.cell(
                    row,
                    monthly_headers["ExportGrowth"]
                ).value,

                "total": monthly_ws.cell(
                    row,
                    monthly_headers["TotalGrowth"]
                ).value,
            }

    return latest


def update_stock_growth_columns(stocks_ws, latest):

    # -----------------------------
    # پیدا کردن شماره ستون‌ها
    # -----------------------------

    stock_headers = {
        stocks_ws.cell(1, c).value: c
        for c in range(1, stocks_ws.max_column + 1)
    }

    # -----------------------------
    # ثبت در شیت Stocks
    # -----------------------------
    for row in range(2, stocks_ws.max_row + 1):

        symbol = stocks_ws.cell(
            row,
            stock_headers["Symbol"]
        ).value

        if symbol not in latest:
            continue

        stocks_ws.cell(
            row,
            stock_headers["تاریخ گزارش ماهانه"]
        ).value = latest[symbol]["report_date"]

        stocks_ws.cell(
            row,
            stock_headers["رشد تولید داخلی"]
        ).value = latest[symbol]["domesticProd"]

        stocks_ws.cell(
            row,
            stock_headers["رشد درآمد داخلی"]
        ).value = latest[symbol]["domestic"]

        stocks_ws.cell(
            row,
            stock_headers["رشد تولید صادراتی"]
        ).value = latest[symbol]["exportProd"]

        stocks_ws.cell(
            row,
            stock_headers["رشد درآمد صادراتی"]
        ).value = latest[symbol]["export"]

        stocks_ws.cell(
            row,
            stock_headers["رشد درآمد کل"]
        ).value = latest[symbol]["total"]


def update_all_sheet(all_ws, latest):

    # -----------------------------
    # پیدا کردن شماره ستون‌ها
    # -----------------------------

    all_headers = {
        all_ws.cell(1, c).value: c
        for c in range(1, all_ws.max_column + 1)
    }

    # -----------------------------
    # بروزرسانی شیت All
    # -----------------------------
    for row in range(2, all_ws.max_row + 1):

        symbol = all_ws.cell(
            row,
            all_headers["Symbol"]
        ).value

        if symbol not in latest:
            continue

        all_ws.cell(
            row,
            all_headers["تاریخ گزارش ماهانه"]
        ).value = latest[symbol]["report_date"]

        all_ws.cell(
            row,
            all_headers["رشد تولید داخلی"]
        ).value = latest[symbol]["domesticProd"]

        all_ws.cell(
            row,
            all_headers["رشد درآمد داخلی"]
        ).value = latest[symbol]["domestic"]

        all_ws.cell(
            row,
            all_headers["رشد تولید صادراتی"]
        ).value = latest[symbol]["exportProd"]

        all_ws.cell(
            row,
            all_headers["رشد درآمد صادراتی"]
        ).value = latest[symbol]["export"]

        all_ws.cell(
            row,
            all_headers["رشد درآمد کل"]
        ).value = latest[symbol]["total"]


def get_last_publish_date(ws):

    if ws.max_row <= 1:
        return FROM_JDATE

    latest = "1300/01/01"

    for row in range(2, ws.max_row + 1):

        value = ws.cell(row, 4).value      # PublishDate

        if not value:
            continue

        value = normalize_text(str(value))[:10]

        if value > latest:
            latest = value

    return latest


def rebuild_summary_sheets(wb):

    monthly_ws = wb["MonthlyActivity"]

    latest = get_latest_monthly_reports(monthly_ws)

    print(f"Latest reports loaded: {len(latest)}")

    update_all_sheet(
        wb["All"],
        latest,
    )

    update_stock_growth_columns(
        wb["Stocks"],
        latest,
    )


import re

def get_monthly_report_date(report_title):

    if not report_title:
        return None

    report_title = normalize_text(str(report_title))

    match = re.search(
        r"\d{4}/\d{2}/\d{2}",
        report_title
    )

    if match:
        return match.group()

    return None


# ============================================================
# اجرای اصلی
# ============================================================

def main() -> None:
    print("Starting Codal monthly activity reports...")

    # Creates only missing tables; existing financial-statement data is untouched.
    init_db()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    stocks_ws = wb["Stocks"]

    MONTHLY_SHEET = "MonthlyActivity"

    if MONTHLY_SHEET not in wb.sheetnames:
        ws = wb.create_sheet(MONTHLY_SHEET)

        headers = [
            "Symbol",
            "Company",
            "TracingNo",
            "PublishDate",
            "ReportTitle",

            "DomesticProductionMonth",
            "DomesticProductionYTD",
            "DomesticProductionPrev",
            "DomesticProductionGrowth",

            "DomesticSalesQtyMonth",
            "DomesticSalesQtyYTD",
            "DomesticSalesQtyPrev",

            "DomesticAmountMonth",
            "DomesticAmountYTD",
            "DomesticAmountPrev",
            "DomesticGrowth",

            "ExportProductionMonth",
            "ExportProductionYTD",
            "ExportProductionPrev",
            "ExportProductionGrowth",

            "ExportSalesQtyMonth",
            "ExportSalesQtyYTD",
            "ExportSalesQtyPrev",

            "ExportAmountMonth",
            "ExportAmountYTD",
            "ExportAmountPrev",
            "ExportGrowth",

            "TotalAmountMonth",
            "TotalAmountYTD",
            "TotalAmountPrev",
            "TotalGrowth",
        ]

        for c, h in enumerate(headers, start=1):
            ws.cell(row=1, column=c).value = h

        existing_reports = set()

    else:
        ws = wb[MONTHLY_SHEET]
        existing_reports = load_existing_tracing_numbers(ws)

    if REBUILD_ONLY:

        rebuild_summary_sheets(wb)

        wb.save(EXCEL_FILE)
        wb.close()

        print("\nFinished.")
        return

    # تعیین حالت اجرا
    if MANUAL_SYMBOLS:
        symbols = MANUAL_SYMBOLS
        from_date = MANUAL_FROM_DATE
        to_date = MANUAL_TO_DATE

    else:
        # در حالت خودکار از تاریخ انتخاب‌شده در Manager استفاده می‌کنیم،
        # نه تاریخ جدیدترین گزارش موجود در اکسل. به این ترتیب اگر از یک
        # روز تعدادی گزارش جا مانده باشند، اجرای بعدی همان بازه را دوباره
        # می‌خواند و فقط TracingNoهای واقعاً پردازش‌شده را رد می‌کند.
        symbols = None
        from_date = AUTO_FROM_JDATE or FROM_JDATE
        to_date = AUTO_TO_JDATE or TO_JDATE

    print(f"From: {from_date} | To: {to_date}")

    # دریافت لیست گزارش‌ها
    if symbols is None:
        print("Downloading all new monthly reports...")

        reports = get_monthly_activity_reports(
            None,
            from_date,
            to_date,
        )

    else:
        reports = []

        for symbol in symbols:
            reports.extend(
                get_monthly_activity_reports(
                    symbol,
                    from_date,
                    to_date,
                )
            )

    print(f"Reports found: {len(reports)}")

    # پردازش گزارش‌ها
    for letter in reports:

        if (
            monthly_report_is_in_database(letter.tracing_no)
            and str(letter.tracing_no) in existing_reports
        ):
            print(f"Already in database and Excel: {letter.symbol} ({letter.tracing_no})")
            continue

        try:
            print(f"\nDownloading HTML for {letter.symbol} ...")

            downloaded_file = download_monthly_activity_html(
                report_url=letter.url,
                symbol=letter.symbol,
                tracing_no=letter.tracing_no,
            )

            if INSPECT_DOWNLOADED_FILE:
                inspect_codal_excel(downloaded_file)

            activity = extract_monthly_activity_from_html(downloaded_file)

            # Save the complete industry-dependent production/sales table, not only summary metrics.
            # Database commit happens before marking the report as processed in Excel.
            save_monthly_report_to_database(letter, activity, downloaded_file)

            update_monthly_sheet(
                ws,
                letter,
                activity,
            )

            # ذخیره فوری بعد از پردازش هر گزارش؛
            # در صورت قطع ارتباط یا توقف برنامه، گزارش‌های قبلی محفوظ می‌مانند.
            wb.save(EXCEL_FILE)

            # فقط پس از ذخیره موفق، گزارش را پردازش‌شده در نظر می‌گیریم.
            existing_reports.add(str(letter.tracing_no))
            print(f"✅ گزارش {letter.symbol} ({letter.tracing_no}) در دیتابیس و اکسل ذخیره شد.")

            # فاصله کوتاه و تصادفی بین درخواست‌ها برای کاهش احتمال CAPTCHA
            processed_count = len(existing_reports)
            if processed_count > 0 and processed_count % 25 == 0:
                print("\n⏸️ برای کاهش احتمال CAPTCHA، وقفه کوتاه در دانلود...")
                time.sleep(random.uniform(15, 30))
            else:
                time.sleep(random.uniform(2, 4))

        except CodalCaptchaRequired:
            print("\n" + "=" * 70)
            print("⚠️ CAPTCHA کدال فعال شده است.")
            print("به دلیل تعداد زیاد درخواست‌ها، ادامه دانلود گزارش‌ها امکان‌پذیر نیست.")
            print("⛔ عملیات دانلود و پردازش گزارش‌ها متوقف شد.")
            print("لطفاً مدتی بعد دوباره اسکریپت را اجرا کنید.")
            print("=" * 70)
            wb.close()
            return

        except requests.RequestException as exc:
            print(f"خطا در دانلود فایل از کدال: {exc}")

        except Exception as exc:
            print(f"خطای غیرمنتظره در پردازش فایل: {repr(exc)}")

    # به‌روزرسانی شیت‌ها
    rebuild_summary_sheets(wb)

    wb.save(EXCEL_FILE)
    wb.close()

    print("\nFinished.")


if __name__ == "__main__":
    main()