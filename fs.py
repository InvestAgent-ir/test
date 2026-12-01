from __future__ import annotations
import sys
from pathlib import Path
from datetime import datetime
from typing import Optional
from datetime import datetime
import pandas as pd
import requests
import openpyxl
import math
import re
from bs4 import BeautifulSoup
import pandas as pd

from codal_api import get_income_statements, get_new_income_statements
from codal_api import print_result_summary

# ============================================================
# تنظیمات
# ============================================================

# اگر None باشد، همه گزارش‌های جدید بازار بررسی می‌شوند
MANUAL_SYMBOLS = None

# مثال:
# MANUAL_SYMBOLS = ["فجر"]

# فقط وقتی MANUAL_SYMBOLS مقدار دارد استفاده می‌شود
MANUAL_FROM_JDATE = "1404/01/01"
MANUAL_TO_JDATE = "1405/12/29"

REBUILD_SUMMARY = False

# پوشه دانلودها کنار فایل اسکریپت ساخته می‌شود
BASE_DIR = Path(__file__).resolve().parent
DOWNLOAD_DIR = BASE_DIR / "financialStatementReports"
EXCEL_FILE = BASE_DIR / "Stocks.xlsx"

# اگر True باشد، بعد از دانلود ساختار شیت‌ها را چاپ می‌کند
INSPECT_DOWNLOADED_FILE = True

# فقط چند سطر اول هر شیت چاپ شود
INSPECT_ROWS_PER_SHEET = 30

# زمان انتظار دانلود
REQUEST_TIMEOUT = 90

PERSIAN_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹", "0123456789")
ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")

CODAL_BASE_URL = "https://www.codal.ir"


from datetime import datetime

LOG_WIDTH = 80


def log(text=""):
    print(text)


def log_section(title):
    print("\n" + "=" * LOG_WIDTH)
    print(title)
    print("=" * LOG_WIDTH)


def log_step(text):
    print(f"▶ {text}")


def log_success(text):
    print(f"✓ {text}")


def log_warning(text):
    print(f"⚠ {text}")


def log_error(text):
    print(f"✗ {text}")


def log_info(name, value):
    print(f"{name:<18}: {value}")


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


def find_income_statement_table(file_path):

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        soup = BeautifulSoup(f, "lxml")

    # تمام tableها با همان ترتیبی که pd.read_html برمی‌گرداند
    html_tables = soup.find_all("table")
    dataframes = pd.read_html(file_path, header=None)

    for i, table in enumerate(html_tables):

        title = ""

        h3 = table.find_previous("h3")
        if h3:
            title = normalize_text(h3.get_text(" ", strip=True))

        # فقط صورت سود و زیان اصلی
        if (
            title in (
                "صورت سود و زیان",
                "صورت سود و زيان",
            )
        ):
            return i + 1, dataframes[i]

    # اگر گزارش فقط صورت اصلی نداشت
    for i, table in enumerate(html_tables):

        title = ""

        h3 = table.find_previous("h3")
        if h3:
            title = normalize_text(h3.get_text(" ", strip=True))

        if "صورت سود و زیان تلفیقی" in title or "صورت سود و زيان تلفيقي" in title:
            return i + 1, dataframes[i]

    raise RuntimeError("صورت سود و زیان پیدا نشد.")


def find_row_value(df: pd.DataFrame, labels: list[str]):
    """
    مقدار دوره جاری را از جدول صورت مالی استخراج می‌کند.

    فرض ساختار:
    - عنوان آیتم در یکی از سلول‌های ابتدایی ردیف است.
    - مقدار دوره جاری اولین عدد معتبر بعد از عنوان است.
    - فقط سلول‌های بعد از عنوان بررسی می‌شوند؛
      چون بررسی کل ردیف ممکن است عدد مربوط به ستون یا ردیف نامرتبط را برگرداند.
    """

    normalized_labels = [normalize_text(label) for label in labels]

    for _, row in df.iterrows():
        cells = list(row.values)
        normalized_cells = [normalize_text(cell) for cell in cells]

        label_position = None

        for pos, cell in enumerate(normalized_cells):
            if not cell:
                continue

            if any(
                cell == label
                or label in cell
                for label in normalized_labels
            ):
                label_position = pos
                break

        if label_position is None:
            continue

        # فقط مقادیر بعد از عنوان بررسی می‌شوند
        for cell in cells[label_position + 1:]:
            number = parse_codal_number(cell)

            # صفر را فعلاً معتبر در نظر می‌گیریم؛
            # چون بعضی اقلام مالی واقعاً می‌توانند صفر باشند.
            if number is not None:
                return number

    return None


def find_row_change(df, labels):

    normalized_labels = [normalize_text(label) for label in labels]

    for _, row in df.iterrows():

        cells = list(row.values)

        normalized = [normalize_text(c) for c in cells]

        label_found = any(
            any(label == cell or label in cell for label in normalized_labels)
            for cell in normalized
        )

        if not label_found:
            continue

        # آخرین سلول غیرخالی ردیف
        last_cell = None

        for cell in reversed(cells):

            text = normalize_text(cell)

            if text != "":
                last_cell = cell
                break

        if last_cell is None:
            return None

        text = normalize_text(last_cell)

        # اگر مقدار وجود ندارد
        if text in ("--", "-", "—", ""):
            return None

        return parse_codal_number(last_cell)

    return None


def extract_fiscal_year_end_from_file(file_path: str | Path) -> str | None:
    """
    استخراج سال مالی واقعی گزارش از فایل ذخیره‌شده کدال، بدون دانلود مجدد.

    نکته مهم:
    در گزارش‌های 3/6/9 ماهه، «سال مالی منتهی به» که در ستون مقایسه‌ای دیده
    می‌شود معمولاً مربوط به سال قبل است. بنابراین فقط انتخاب بزرگ‌ترین تاریخ
    کافی نیست.

    روش:
    1) از هدرهای گزارش، دوره جاری را پیدا می‌کنیم و هدرهای «برآورد» و
       «تجدید ارائه شده» را کنار می‌گذاریم.
    2) از هدرهای «سال مالی منتهی به» غیرتجدیدشده، ماه و روز پایان سال مالی
       را استخراج می‌کنیم.
    3) سال را بر اساس سال دوره جاری تنظیم می‌کنیم. مثلاً:
          دوره 6 ماهه منتهی به 1405/03/31
          سال مالی منتهی به 1404/09/30   <- سال مقایسه‌ای
       نتیجه:
          1405/09/30
    4) برای گزارش سالانه، اگر خود دوره جاری پایان سال مالی باشد، همان تاریخ
       به عنوان نتیجه استفاده می‌شود.
    """
    file_path = Path(file_path)

    date_pattern = re.compile(
        r"(?<!\d)(\d{4})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})(?!\d)"
    )

    def normalize_date(y, m, d):
        return f"{int(y):04d}/{int(m):02d}/{int(d):02d}"

    def date_key(value):
        return tuple(map(int, value.split("/")))

    def extract_from_html():
        with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
            soup = BeautifulSoup(f, "lxml")

        current_periods = []
        annual_periods = []
        fallback_annual_hints = []

        # هدرهای جدول مهم‌ترین منبع هستند. متن td نیز به عنوان fallback بررسی می‌شود.
        cells = soup.find_all(["th", "td"])

        for cell in cells:
            text = normalize_text(cell.get_text(" ", strip=True))
            if not text:
                continue

            matches = list(date_pattern.finditer(text))
            if not matches:
                continue

            is_amended = (
                "تجدید ارائه شده" in text
                or "تجديد ارائه شده" in text
                or "تجدید ارائه" in text
                or "تجديد ارائه" in text
            )
            is_forecast = (
                "برآورد" in text
                or "پیش بینی" in text
                or "پيش بيني" in text
                or "پیش‌بینی" in text
            )

            # «سال مالی منتهی به» غیرتجدیدشده و غیرپیش‌بینی‌شده.
            if re.search(r"سال\s*(?:مالی|مالي)\s*منتهی\s*به", text):
                for match in matches:
                    date = normalize_date(*match.groups())
                    if not is_amended and not is_forecast:
                        annual_periods.append(date)
                    elif not is_forecast:
                        # برای گزارش‌هایی که فقط در ستون مقایسه‌ای
                        # عبارت «به تاریخ» دارند، به عنوان fallback نگه می‌داریم.
                        fallback_annual_hints.append(date)

            # دوره جاری؛ «برآورد» و «تجدید ارائه شده» نباید دوره جاری تلقی شوند.
            if (
                "دوره" in text
                and re.search(r"منتهی\s*به", text)
                and not is_amended
                and not is_forecast
            ):
                for match in matches:
                    current_periods.append(normalize_date(*match.groups()))

        # گزارش سالانه ممکن است چند بار در جدول‌های مختلف تکرار شده باشد.
        current_periods = sorted(set(current_periods), key=date_key)
        annual_periods = sorted(set(annual_periods), key=date_key)
        fallback_annual_hints = sorted(set(fallback_annual_hints), key=date_key)

        if not current_periods:
            return None

        # بزرگ‌ترین تاریخِ غیرپیش‌بینی‌شده معمولاً دوره جاری گزارش است.
        current_period = current_periods[-1]
        current_year, current_month, current_day = date_key(current_period)

        # بهترین منبع برای ماه/روز پایان سال مالی: «سال مالی منتهی به ...»
        if annual_periods:
            # نزدیک‌ترین سال مالیِ غیرجاری/مقایسه‌ای به سال گزارش را انتخاب می‌کنیم.
            candidates = [d for d in annual_periods if date_key(d)[0] <= current_year]
            annual_reference = max(candidates or annual_periods, key=date_key)
            _, fiscal_month, fiscal_day = date_key(annual_reference)
            return normalize_date(current_year, fiscal_month, fiscal_day)

        # fallback برای ساختارهایی که عبارت سال مالی در جدول استاندارد وجود ندارد.
        if fallback_annual_hints:
            reference = max(
                [d for d in fallback_annual_hints if date_key(d)[0] <= current_year]
                or fallback_annual_hints,
                key=date_key,
            )
            _, fiscal_month, fiscal_day = date_key(reference)
            return normalize_date(current_year, fiscal_month, fiscal_day)

        # اگر هیچ هدر «سال مالی» وجود نداشت، فقط وقتی می‌توانیم با اطمینان
        # نتیجه بدهیم که دوره جاری خودش پایان سال مالی باشد (12 ماهه).
        if current_month == 12 and current_day in {28, 29, 30}:
            return current_period

        return None

    def extract_from_dataframe(df):
        # fallback برای فایل‌های Excel واقعی؛ منطق همان هدرهای HTML است.
        current_periods = []
        annual_periods = []

        for _, row in df.iterrows():
            for value in row.tolist():
                text = normalize_text(value)
                if not text:
                    continue

                matches = list(date_pattern.finditer(text))
                if not matches:
                    continue

                is_amended = "تجدید ارائه" in text or "تجديد ارائه" in text
                is_forecast = "برآورد" in text or "پیش بینی" in text or "پيش بيني" in text

                if re.search(r"سال\s*(?:مالی|مالي)\s*منتهی\s*به", text) and not is_amended and not is_forecast:
                    for match in matches:
                        annual_periods.append(normalize_date(*match.groups()))

                if "دوره" in text and re.search(r"منتهی\s*به", text) and not is_amended and not is_forecast:
                    for match in matches:
                        current_periods.append(normalize_date(*match.groups()))

        if not current_periods:
            return None

        current_period = max(set(current_periods), key=date_key)
        current_year = date_key(current_period)[0]

        if annual_periods:
            reference = max(
                [d for d in set(annual_periods) if date_key(d)[0] <= current_year]
                or set(annual_periods),
                key=date_key,
            )
            _, month, day = date_key(reference)
            return normalize_date(current_year, month, day)

        if date_key(current_period)[1:] in {(12, 28), (12, 29), (12, 30)}:
            return current_period

        return None

    try:
        if file_path.suffix.lower() in {".html", ".htm"}:
            return extract_from_html()

        engine = get_excel_engine(file_path)
        excel_file = pd.ExcelFile(file_path, engine=engine)
        all_current = []
        all_annual = []

        for sheet_name in excel_file.sheet_names:
            df = pd.read_excel(
                file_path,
                sheet_name=sheet_name,
                header=None,
                dtype=object,
                engine=engine,
            )

            result = extract_from_dataframe(df)
            if result:
                all_current.append(result)

        if all_current:
            return max(all_current, key=date_key)

    except Exception as exc:
        log_warning(f"خطا در استخراج سال مالی از {file_path.name}: {exc}")

    return None


def rebuild_fiscal_year_end_from_downloads(codal_ws) -> tuple[int, int]:
    """
    FiscalYearEnd گزارش‌های موجود را از فایل‌های ذخیره‌شده در
    financialStatementReports بازسازی می‌کند؛ بدون هیچ دانلود مجدد.

    خروجی:
        (تعداد فایل‌های بررسی‌شده، تعداد ردیف‌های به‌روزرسانی‌شده)
    """
    if not DOWNLOAD_DIR.exists():
        log_warning(f"پوشه گزارش‌های دانلودشده پیدا نشد: {DOWNLOAD_DIR}")
        return 0, 0

    cols = get_column_map(codal_ws)
    if "TracingNo" not in cols or "FiscalYearEnd" not in cols:
        log_warning("ستون‌های TracingNo یا FiscalYearEnd در FinancialStatement پیدا نشدند.")
        return 0, 0

    tracing_col = cols["TracingNo"]
    fiscal_col = cols["FiscalYearEnd"]

    tracing_rows = {}
    for row in range(2, codal_ws.max_row + 1):
        tracing = normalize_text(codal_ws.cell(row, tracing_col).value)
        if tracing.endswith(".0"):
            tracing = tracing[:-2]
        if tracing:
            tracing_rows.setdefault(tracing, []).append(row)

    files = [
        p for p in DOWNLOAD_DIR.iterdir()
        if p.is_file() and p.suffix.lower() in {".html", ".htm", ".xls", ".xlsx", ".xlsm"}
    ]

    checked = 0
    updated = 0

    log_step(f"بررسی {len(files)} فایل گزارش ذخیره‌شده برای FiscalYearEnd...")

    for file_path in files:
        match = re.search(r"_(\d+)(?:\.[^.]+)$", file_path.name)
        if not match:
            continue

        tracing = match.group(1)
        rows = tracing_rows.get(tracing)
        if not rows:
            continue

        checked += 1
        fiscal_year_end = extract_fiscal_year_end_from_file(file_path)
        if not fiscal_year_end:
            log_warning(f"سال مالی از فایل پیدا نشد: {file_path.name}")
            continue

        for row in rows:
            old_value = normalize_text(codal_ws.cell(row, fiscal_col).value)
            if old_value != fiscal_year_end:
                codal_ws.cell(row, fiscal_col).value = fiscal_year_end
                updated += 1

    log_success(f"FiscalYearEnd: {updated} ردیف از گزارش‌های موجود اصلاح/تکمیل شد.")
    return checked, updated


def extract_income_statement_from_html(file_path: str | Path) -> dict:
    """
    خروجی نمونه:
    {
      'table_number': 1,
      'revenue': ...,
      'gross_profit': ...,
      'operating_profit': ...,
      'net_profit': ...,
      'eps': ...
    }
    """
    file_path = Path(file_path)

    table_number, income_df = find_income_statement_table(file_path)

    result = {
        "table_number": table_number,
        "fiscal_year_end": extract_fiscal_year_end_from_file(file_path),

        "revenue": find_row_value(
            income_df,
            [
                "درآمدهای عملیاتی",
                "درآمدهاي عملياتي",
                "درآمد عملیاتی",
                "جمع درآمدهای عملیاتی",
            ],
        ),

        "revenue_change": find_row_change(
            income_df,
            [
                "درآمدهای عملیاتی",
                "درآمدهاي عملياتي",
                "درآمد عملیاتی",
                "جمع درآمدهای عملیاتی"
            ],
        ),

        "cost_of_revenue": find_row_value(
            income_df,
            [
                "بهای تمام شده درآمدهای عملیاتی",
                "بهای تمام‌شده درآمدهای عملیاتی",
                "بهاى تمام شده درآمدهاي عملياتي",
                "بهای تمام شده",
                "جمع هزینه های عملیاتی"
            ],
        ),

        "cost_of_revenue_change": find_row_change(
            income_df,
            [
                "بهای تمام شده درآمدهای عملیاتی",
                "بهای تمام‌شده درآمدهای عملیاتی",
                "بهاى تمام شده درآمدهاي عملياتي",
                "بهای تمام شده",
                "جمع هزینه های عملیاتی"
            ],
        ),

        "gross_profit": find_row_value(
            income_df,
            [
                "سود(زیان) ناخالص",
                "سود (زیان) ناخالص",
                "سود ناخالص",
            ],
        ),

        "gross_profit_change": find_row_change(
            income_df,
            [
                "سود(زیان) ناخالص",
                "سود (زیان) ناخالص",
                "سود ناخالص",
            ],
        ),

        "operating_profit": find_row_value(
            income_df,
            [
                "سود(زیان) عملیاتی",
                "سود (زیان) عملیاتی",
                "سود(زيان) عملياتى",
                "سود (زيان) عملياتى",
                "سود (زیان) فعالیت‌های عملیاتی",
                "سود (زیان) فعاليت هاي عملياتي",
                "سود عملیاتی",
                "سود عملياتي",
            ],
        ),

        "operating_profit_change": find_row_change(
            income_df,
            [
                "سود(زیان) عملیاتی",
                "سود (زیان) عملیاتی",
                "سود(زيان) عملياتى",
                "سود (زيان) عملياتى",
                "سود (زیان) فعالیت‌های عملیاتی",
                "سود (زیان) فعاليت هاي عملياتي",
                "سود عملیاتی",
                "سود عملياتي",
            ],
        ),

        "non_operating_income": find_row_value(
            income_df,
            [
                "ساير درآمدها و هزينه هاى غيرعملياتى",
                "ساير درآمدها و هزينه هاي غيرعملياتي",
                "سایر درآمدها و هزینه های غیرعملیاتی",
                "سایر درآمدها و هزینه‌های غیرعملیاتی",
                "ساير درآمدها و هزينه هاي غير عملياتي",
                "ساير درآمدها و هزينه ‏هاى غيرعملياتى",
            ],
        ),

        "non_operating_income_change": find_row_change(
            income_df,
            [
                "ساير درآمدها و هزينه هاى غيرعملياتى",
                "ساير درآمدها و هزينه هاي غيرعملياتي",
                "سایر درآمدها و هزینه های غیرعملیاتی",
                "سایر درآمدها و هزینه‌های غیرعملیاتی",
                "ساير درآمدها و هزينه هاي غير عملياتي",
                "ساير درآمدها و هزينه ‏هاى غيرعملياتى",
            ],
        ),

        "net_profit": find_row_value(
            income_df,
            [
                "سود(زیان) خالص",
                "سود (زیان) خالص",
                "سود خالص",
                "سود(زیان)خالص"
            ],
        ),

        "net_profit_change": find_row_change(
            income_df,
            [
                "سود(زیان) خالص",
                "سود (زیان) خالص",
                "سود خالص",
                "سود(زیان)خالص"
            ],
        ),

        "eps": find_row_value(
            income_df,
            [
                "سود خالص هر سهم",
                "سود (زیان) خالص هر سهم",
                "سود(زیان) خالص هر سهم",
                "سود (زيان) خالص هر سهم– ريال",
                "سود (زيان) خالص هر سهم – ريال",
                "سود (زیان) خالص هر سهم (ریال)"
            ],
        ),

        "eps_change": find_row_change(
            income_df,
            [
                "سود خالص هر سهم",
                "سود (زیان) خالص هر سهم",
                "سود(زیان) خالص هر سهم",
                "سود (زيان) خالص هر سهم– ريال",
                "سود (زيان) خالص هر سهم – ريال",
                "سود (زیان) خالص هر سهم (ریال)"
            ],
        ),

        "capital": find_row_value(
            income_df,
            [
                "سرمايه",
                "سرمایه",
                "سرمايه - ميليون ريال",
                "سرمایه - میلیون ریال",
            ],
        ),
    }

    return result


def calculate_profit_margins(financials: dict) -> dict:
    revenue = financials.get("revenue")

    if not revenue:
        return {
            "gross_margin": None,
            "operating_margin": None,
            "net_margin": None,
        }

    def percent(value):
        if value is None:
            return None
        return round((value / revenue) * 100, 2)

    return {
        "gross_margin": percent(financials.get("gross_profit")),
        "operating_margin": percent(financials.get("operating_profit")),
        "net_margin": percent(financials.get("net_profit")),
    }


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


def detect_excel_extension(content: bytes, content_type: str = "") -> str:
    """
    تشخیص واقعی فرمت فایل اکسل از روی امضای فایل.

    xlsx / xlsm:
        فایل ZIP است و معمولاً با PK شروع می‌شود.

    xls قدیمی:
        فایل OLE Compound است و با D0 CF 11 E0 A1 B1 1A E1 شروع می‌شود.
    """

    # xlsx / xlsm / zip
    if content[:2] == b"PK":
        return ".xlsx"

    # xls قدیمی
    if content[:8] == b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1":
        return ".xls"

    content_type = (content_type or "").lower()

    if "spreadsheetml" in content_type:
        return ".xlsx"

    if "ms-excel" in content_type or "excel" in content_type:
        return ".xls"

    # در صورت نامشخص بودن، برای خروجی‌های Excel کدال xls محتمل‌تر است
    return ".xls"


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

def extract_report_info(letter):

    title = normalize_text(letter.title or "")

    # دوره مالی
    period = None

    m = re.search(r"(\d+)\s*ماهه", title)
    if m:
        period = normalize_text(f"{m.group(1)} ماهه")
    elif "سال مالی" in title or "12 ماهه" in title:
        period = normalize_text("12 ماهه")

    # تلفیقی
    consolidated = (
        "تلفیقی" in title
        and "غیرتلفیقی" not in title
    )

    # حسابرسی شده
    audited = "حسابرسی شده" in title

    # اصلاحیه
    amendment = "اصلاح" in title

    return {
        "TracingNo": letter.tracing_no,
        "Period": period,
        "Consolidated": consolidated,
        "Audited": audited,
        "Amendment": amendment,
    }


def download_codal_excel(
    excel_url: str,
    symbol: str,
    tracing_no: int | str,
    report_url: str | None = None,
    output_dir: Path = DOWNLOAD_DIR,
) -> Path:
    """
    دانلود فایل Excel از کدال با Session.
    اگر پاسخ HTML باشد، آن را جدا ذخیره می‌کند و خطای قابل‌فهم می‌دهد.
    """

    output_dir.mkdir(parents=True, exist_ok=True)

    if report_url and report_url.startswith("/"):
        report_url = CODAL_BASE_URL + report_url

    if excel_url.startswith("/"):
        excel_url = CODAL_BASE_URL + excel_url

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/125.0.0.0 Safari/537.36"
        ),
        "Accept": (
            "application/vnd.ms-excel,"
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet,"
            "application/octet-stream,"
            "*/*"
        ),
        "Accept-Language": "fa-IR,fa;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": report_url or "https://www.codal.ir/",
    }

    session = requests.Session()
    session.headers.update(headers)

    # اول صفحه گزارش را باز می‌کنیم تا کوکی احتمالی کدال ایجاد شود
    if report_url:
        try:
            warmup = session.get(report_url, timeout=REQUEST_TIMEOUT)
            print(f"Report page warm-up status: {warmup.status_code}")
        except requests.RequestException as exc:
            print(f"Warning: report-page warm-up failed: {exc}")

    response = session.get(
        excel_url,
        timeout=REQUEST_TIMEOUT,
        allow_redirects=True,
    )
    response.raise_for_status()

    file_type = detect_file_type(response.content)

    base_name = (
        f"{safe_filename(symbol)}_"
        f"{safe_filename(tracing_no)}"
    )

    if file_type == "excel_html":

        output_file = output_dir / f"{base_name}.html"

        # if not output_file.exists():
        output_file.write_bytes(response.content)

        return output_file

    if file_type == "html":
        html_file = output_dir / f"{base_name}_response.html"

        # if not html_file.exists():
        html_file.write_bytes(response.content)

        # preview = response.content[:500].decode("utf-8", errors="replace")

        raise RuntimeError(
            "کدال به‌جای فایل مالی، یک HTML معمولی یا صفحه خطا برگرداند."
        )

    if file_type not in {"xls", "xlsx"}:

        unknown_file = output_dir / f"{base_name}_unknown.bin"

        if not unknown_file.exists():
            unknown_file.write_bytes(response.content)

        raise RuntimeError(
            "نوع فایل دانلودشده قابل تشخیص نیست. "
            f"برای بررسی ذخیره شد: {unknown_file.resolve()}"
        )

    extension = ".xls" if file_type == "xls" else ".xlsx"
    output_file = output_dir / f"{base_name}{extension}"

    # if not output_file.exists():
    output_file.write_bytes(response.content)

    return output_file


# ============================================================
# بررسی ساختار فایل Excel
# ============================================================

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

    # print("\n" + "=" * 110)
    # print(f"Inspecting file: {file_path.name}")

    # --------------------------------------------------------
    # خروجی HTML اکسل کدال
    # --------------------------------------------------------
    if file_path.suffix.lower() in {".html", ".htm"}:
        try:
            tables = pd.read_html(file_path, encoding="utf-8")
        except ValueError:
            # گاهی pandas خودش encoding را درست تشخیص می‌دهد
            tables = pd.read_html(file_path)

        # print(f"Tables found: {len(tables)}")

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


def update_codal_sheet(ws, financials, report):

    cols = get_column_map(ws)

    row = ws.max_row + 1

    def write(col_name, value):
        if col_name in cols:
            ws.cell(row=row, column=cols[col_name]).value = value

    write("Symbol", report.symbol)
    write("Company", report.company_name)
    write("ReportDate", normalize_text(report.publish_date))

    write("TracingNo", financials.get("TracingNo"))
    write("Period", financials.get("Period"))
    write("FiscalYearEnd", financials.get("fiscal_year_end"))
    write("Consolidated", financials.get("Consolidated"))
    write("Audited", financials.get("Audited"))
    write("Amendment", financials.get("Amendment"))

    # آیتم های صورت سود و زیان
    write("Revenue", financials.get("revenue"))
    write("RevenueChange", financials.get("revenue_change"))

    write("CostOfRevenue", financials.get("cost_of_revenue"))
    write("CostOfRevenueChange", financials.get("cost_of_revenue_change"))

    write("GrossProfit", financials.get("gross_profit"))
    write("GrossProfitChange", financials.get("gross_profit_change"))

    write("OperatingProfit", financials.get("operating_profit"))
    write("OperatingProfitChange", financials.get("operating_profit_change"))

    write("NonOperatingIncome", financials.get("non_operating_income"))
    write("NonOperatingIncomeChange", financials.get("non_operating_income_change"))

    write("NetProfit", financials.get("net_profit"))
    write("NetProfitChange", financials.get("net_profit_change"))

    write("EPS", financials.get("eps"))
    write("EPSChange", financials.get("eps_change"))

    write("Capital", financials.get("capital"))

    # حاشیه سود ها
    write("GrossMargin", financials.get("gross_margin"))
    write("OperatingMargin", financials.get("operating_margin"))
    write("NetMargin", financials.get("net_margin"))

    write("Shares", financials.get("shares"))
    write("DPS", financials.get("dps"))

    write("LastUpdate", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))


# ============================================================
# دریافت سهم های واچ لیست از شیت Stocks
# ============================================================
def get_watchlist_symbols():
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb["Stocks"]

    cols = get_column_map(ws)

    print(cols)

    if "Symbol" not in cols:
        raise RuntimeError("ستون Symbol در شیت Stocks پیدا نشد.")

    symbol_col = cols["Symbol"]

    symbols = []

    for row in range(1, ws.max_row + 1):
        value = ws.cell(row=row, column=symbol_col).value

        if value:
            symbol = str(value).strip()

            if symbol:
                symbols.append(symbol)

    wb.close()

    return symbols


# ============================================================
# ذخیره رشد سود دوره در شیت Stocks
# ============================================================
from copy import copy



def refresh_summary_sheet(target_ws, codal_ws, symbol):
    target_cols = get_column_map(target_ws)
    codal_cols = get_column_map(codal_ws)

    # پیدا کردن ردیف نماد در شیت مقصد
    symbol_target_col = target_cols.get("Symbol")
    if symbol_target_col is None:
        return

    target_row = None

    for row in range(2, target_ws.max_row + 1):
        value = normalize_text(
            target_ws.cell(row, symbol_target_col).value
        )
        if value == normalize_text(symbol):
            target_row = row
            break

    if target_row is None:
        return

    # نگاشت دوره به ستون‌های مقصد
    period_map = {
        "3": ("رشد سود 3 ماهه", "حاشیه سود 3 ماهه"),
        "6": ("رشد سود 6 ماهه", "حاشیه سود 6 ماهه"),
        "9": ("رشد سود 9 ماهه", "حاشیه سود 9 ماهه"),
        "12": ("رشد سود 12 ماهه", "حاشیه سود 12 ماهه"),
    }

    # ستون‌های ضروری در شیت FinancialStatement
    required_cols = [
        "Symbol",
        "Period",
        "TracingNo",
        "NetProfitChange",
        "NetMargin",
    ]

    if any(name not in codal_cols for name in required_cols):
        log_warning(
            "به‌روزرسانی خلاصه انجام نشد؛ "
            "ستون‌های ضروری در شیت FinancialStatement پیدا نشدند."
        )
        return

    symbol_col = codal_cols["Symbol"]
    period_col = codal_cols["Period"]
    tracing_col = codal_cols["TracingNo"]
    growth_col = codal_cols["NetProfitChange"]
    margin_col = codal_cols["NetMargin"]

    # این ستون‌ها ممکن است در فایل‌های قدیمی وجود نداشته باشند.
    consolidated_col = codal_cols.get("Consolidated")
    audited_col = codal_cols.get("Audited")
    amendment_col = codal_cols.get("Amendment")

    def canonical_period(value):
        """تبدیل دوره‌های مختلف به 3، 6، 9 یا 12."""
        text = normalize_text(value)
        match = re.search(r"(?<!\d)(3|6|9|12)\s*ماهه?", text)

        if match:
            return match.group(1)

        # پشتیبانی از مقادیری که فقط عدد دوره را دارند.
        if text.strip() in period_map:
            return text.strip()

        if "سال مالی" in text:
            return "12"

        return None

    def to_bool(value):
        """تبدیل مقادیر متنی و عددی به مقدار منطقی."""
        if isinstance(value, bool):
            return value

        text = normalize_text(value).lower()

        return text in {
            "true", "1", "yes", "بله", "دارد"
        }

    def to_tracing(value):
        """تبدیل TracingNo به عدد قابل مقایسه."""
        try:
            text = normalize_text(value).replace(",", "")
            return int(float(text))
        except (TypeError, ValueError):
            return -1

    latest_by_period = {}
    latest_overall = None
    normalized_symbol = normalize_text(symbol)

    for row in range(2, codal_ws.max_row + 1):
        row_symbol = normalize_text(
            codal_ws.cell(row, symbol_col).value
        )

        if row_symbol != normalized_symbol:
            continue

        period = canonical_period(
            codal_ws.cell(row, period_col).value
        )

        if period not in period_map:
            continue

        tracing = to_tracing(
            codal_ws.cell(row, tracing_col).value
        )

        if tracing < 0:
            continue

        consolidated = (
            to_bool(codal_ws.cell(row, consolidated_col).value)
            if consolidated_col else False
        )

        audited = (
            to_bool(codal_ws.cell(row, audited_col).value)
            if audited_col else False
        )

        amendment = (
            to_bool(codal_ws.cell(row, amendment_col).value)
            if amendment_col else False
        )

        # شماره پیگیری معیار اصلی است.
        # ویژگی‌های گزارش فقط در صورت برابر بودن شماره پیگیری
        # برای ترجیح گزارش مناسب‌تر استفاده می‌شوند.
        quality = (
            int(consolidated),
            int(audited) if period == "12" else 0,
            int(amendment),
        )

        info = {
            "row": row,
            "tracing": tracing,
            "quality": quality,
            "growth": codal_ws.cell(row, growth_col).value,
            "margin": codal_ws.cell(row, margin_col).value,
        }

        current = latest_by_period.get(period)

        if (
            current is None
            or (tracing, quality) >
               (current["tracing"], current["quality"])
        ):
            latest_by_period[period] = info

        # جدیدترین دوره کل نماد نیز بر اساس TracingNo مشخص می‌شود.
        if (
            latest_overall is None
            or (tracing, quality) >
               (latest_overall["tracing"], latest_overall["quality"])
        ):
            latest_overall = {
                **info,
                "period": period,
            }

    # به‌روزرسانی مقادیر هر دوره
    for period, info in latest_by_period.items():
        growth_name, margin_name = period_map[period]

        if growth_name in target_cols:
            target_ws.cell(
                row=target_row,
                column=target_cols[growth_name],
            ).value = info["growth"]

        if margin_name in target_cols:
            target_ws.cell(
                row=target_row,
                column=target_cols[margin_name],
            ).value = info["margin"]

    # ابتدا قالب Bold قبلی را از ستون‌های رشد و حاشیه سود حذف می‌کنیم.
    summary_columns = []

    for growth_name, margin_name in period_map.values():
        summary_columns.extend([growth_name, margin_name])

    for col_name in summary_columns:
        if col_name not in target_cols:
            continue

        cell = target_ws.cell(
            row=target_row,
            column=target_cols[col_name],
        )

        font = copy(cell.font)
        font.bold = False
        cell.font = font

    # جدیدترین دوره کل نماد را برجسته می‌کنیم.
    if latest_overall:
        growth_name, margin_name = period_map[
            latest_overall["period"]
        ]

        for col_name in (growth_name, margin_name):
            if col_name not in target_cols:
                continue

            cell = target_ws.cell(
                row=target_row,
                column=target_cols[col_name],
            )

            font = copy(cell.font)
            font.bold = True
            cell.font = font



def refresh_stock_summary(stocks_ws, codal_ws, symbol):
    refresh_summary_sheet(
        stocks_ws,
        codal_ws,
        symbol
    )


def refresh_all_summary(all_ws, codal_ws, symbol):
    refresh_summary_sheet(
        all_ws,
        codal_ws,
        symbol
    )


def update_fiscal_year_columns(all_ws, stocks_ws, codal_ws):
    """
    مقدار FiscalYear را در All و Stocks بر اساس آخرین گزارش هر نماد در
    FinancialStatement به‌روزرسانی می‌کند.

    این تابع مستقل از گزارش‌های همین اجرای برنامه است و بنابراین گزارش‌های
    قدیمی که در rebuild تکمیل شده‌اند نیز در All و Stocks اعمال می‌شوند.
    """
    codal_cols = get_column_map(codal_ws)

    required_codal = {"Symbol", "TracingNo", "FiscalYearEnd"}
    if not required_codal.issubset(codal_cols):
        log_warning(
            "ستون‌های لازم برای FiscalYear در FinancialStatement پیدا نشدند: "
            + ", ".join(sorted(required_codal - set(codal_cols)))
        )
        return 0

    latest_by_symbol = {}
    symbol_col = codal_cols["Symbol"]
    tracing_col = codal_cols["TracingNo"]
    fiscal_col = codal_cols["FiscalYearEnd"]

    for row in range(2, codal_ws.max_row + 1):
        symbol = normalize_text(codal_ws.cell(row, symbol_col).value)
        fiscal_year = normalize_text(codal_ws.cell(row, fiscal_col).value)

        if not symbol or not fiscal_year:
            continue

        try:
            tracing = int(float(codal_ws.cell(row, tracing_col).value))
        except (TypeError, ValueError):
            tracing = 0

        previous = latest_by_symbol.get(symbol)
        if previous is None or tracing > previous["tracing"]:
            latest_by_symbol[symbol] = {
                "tracing": tracing,
                "fiscal_year": fiscal_year,
            }

    updated = 0

    for target_ws in (all_ws, stocks_ws):
        target_cols = get_column_map(target_ws)

        if "Symbol" not in target_cols:
            log_warning(f"ستون Symbol در شیت '{target_ws.title}' پیدا نشد.")
            continue

        fiscal_target_col = (
            target_cols.get("FiscalYear")
            or target_cols.get("سال مالی")
        )

        if fiscal_target_col is None:
            log_warning(
                f"ستون FiscalYear/سال مالی در شیت '{target_ws.title}' پیدا نشد."
            )
            continue

        for row in range(2, target_ws.max_row + 1):
            symbol = normalize_text(target_ws.cell(row, target_cols["Symbol"]).value)
            if not symbol:
                continue

            info = latest_by_symbol.get(symbol)
            if not info:
                continue

            cell = target_ws.cell(row, fiscal_target_col)
            if normalize_text(cell.value) != info["fiscal_year"]:
                cell.value = info["fiscal_year"]
                updated += 1

    log_success(f"FiscalYear در All و Stocks: {updated} ردیف به‌روزرسانی شد.")
    return updated


def get_last_download_date(codal_ws):

    cols = get_column_map(codal_ws)

    tracing_col = cols["TracingNo"]
    report_col = cols["ReportDate"]

    max_tracing = -1
    last_date = None

    for row in range(2, codal_ws.max_row + 1):

        try:
            tracing = int(float(codal_ws.cell(row, tracing_col).value))
        except:
            continue

        if tracing > max_tracing:
            max_tracing = tracing
            last_date = codal_ws.cell(row, report_col).value

    return normalize_text(str(last_date))[:10]
    # return last_date


def rebuild_summary_sheets(
    financial_ws,
    stocks_ws,
    all_ws,
):

    cols = get_column_map(financial_ws)

    symbol_col = cols["Symbol"]

    symbols = set()

    for row in range(2, financial_ws.max_row + 1):

        symbol = str(
            financial_ws.cell(row, symbol_col).value or ""
        ).strip()

        if symbol:
            symbols.add(symbol)

    log_step(f"Rebuilding summaries for {len(symbols)} symbols...")

    for symbol in sorted(symbols):

        refresh_stock_summary(
            stocks_ws,
            financial_ws,
            symbol
        )

        refresh_all_summary(
            all_ws,
            financial_ws,
            symbol
        )


# ============================================================
# اجرای اصلی
# ============================================================

def main() -> None:

    log_section("CODAL FINANCIAL STATEMENTS UPDATER")

    wb = openpyxl.load_workbook(EXCEL_FILE)
    codal_ws = wb["FinancialStatement"]
    stocks_ws = wb["Stocks"]
    all_ws = wb["All"]

    all_cols = get_column_map(all_ws)

    if REBUILD_SUMMARY:

        # تکمیل FiscalYearEnd از گزارش‌های دانلودشده قبلی، بدون دانلود مجدد
        # rebuild_fiscal_year_end_from_downloads(codal_ws)

        rebuild_summary_sheets(
            codal_ws,
            stocks_ws,
            all_ws,
        )

        update_fiscal_year_columns(
            all_ws,
            stocks_ws,
            codal_ws,
        )

        wb.save(EXCEL_FILE)
        wb.close()

        log_section("REBUILD FINISHED")
        return

    valid_symbols = {
        normalize_text(
            str(all_ws.cell(row, all_cols["Symbol"]).value).strip()
        )
        for row in range(2, all_ws.max_row + 1)
        if all_ws.cell(row, all_cols["Symbol"]).value
    }

    if MANUAL_SYMBOLS:

        log_info("Mode", "Manual")
        log_info("Symbols", len(MANUAL_SYMBOLS))
        log_info("Date Range", f"{MANUAL_FROM_JDATE} -> {MANUAL_TO_JDATE}")

        reports = []
        for symbol in MANUAL_SYMBOLS:
            reports.extend(
                get_income_statements(
                    symbol=symbol,
                    from_jdate=MANUAL_FROM_JDATE,
                    to_jdate=MANUAL_TO_JDATE,
                )
            )

    else:
        last_date = get_last_download_date(codal_ws)
        log_info("Mode", "Automatic")
        log_info("Last Download", last_date)
        reports = get_new_income_statements(
            from_date=last_date
        )
        
    log_section(f"{len(reports)} REPORTS FOUND")

    for letter in reports:

        log_section(letter.symbol)
        log_info("Tracing", letter.tracing_no)
        log_info("Period", extract_report_info(letter)["Period"])
        log_info("Published", letter.publish_date)

        if not letter.excel_url:
            log_warning("There is no Excel link for report. Excel did not downloaded")
            continue

        if report_exists(codal_ws, letter.tracing_no):
            log_success("Already processed")
            continue

        letter_symbol = normalize_text(
            str(letter.symbol).strip()
        )

        if letter_symbol not in valid_symbols:
            log_warning(f"Skipped unsupported symbol: {letter.symbol} - {letter.company_name}")
            continue

        excel_url = letter.excel_url

        try:
            log_step("Downloading Excel...")

            downloaded_file = download_codal_excel(
                excel_url=excel_url,
                symbol=letter.symbol,
                tracing_no=letter.tracing_no,
                report_url=letter.url,
            )

            log_success("Excel downloaded")

            if INSPECT_DOWNLOADED_FILE:
                inspect_codal_excel(downloaded_file)

            financials = extract_income_statement_from_html(downloaded_file)

            financials.update(extract_report_info(letter))

            financials["Symbol"] = letter.symbol

            financials.setdefault("fiscal_year_end", None)
            financials.setdefault("shares", None)
            financials.setdefault("dps", None)

            log_step("Extracting financial data...")

            margins = calculate_profit_margins(financials)

            financials.update(margins)

            log_success("Financial data extracted")

            update_codal_sheet(
                codal_ws,
                financials,
                letter
            )

            log_success("FinancialStatement updated")

            refresh_all_summary(
                all_ws,
                codal_ws,
                financials["Symbol"]
            )

            log_success("All updated")

            refresh_stock_summary(
                stocks_ws,
                codal_ws,
                financials["Symbol"]
            )

            log_success("Stocks updated")

        except requests.RequestException as exc:
            log_error(f"Download failed: {exc}")

        except Exception as exc:
            log_error(repr(exc))


    update_fiscal_year_columns(
        all_ws,
        stocks_ws,
        codal_ws,
    )

    wb.save(EXCEL_FILE)
    wb.close()

    log_section("FINISHED")


if __name__ == "__main__":
    main()
