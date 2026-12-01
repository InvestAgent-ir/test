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

from codal_api import get_dividend_reports, get_new_dividend_reports

# ============================================================
# تنظیمات
# ============================================================

# اگر None باشد، همه گزارش‌های جدید بازار بررسی می‌شوند
MANUAL_SYMBOLS = None

# مثال:
# MANUAL_SYMBOLS = ["فجر","بوعلی","وبملت","زقیام","توسن"]

# فقط وقتی MANUAL_SYMBOLS مقدار دارد استفاده می‌شود
MANUAL_FROM_JDATE = "1404/01/01"
MANUAL_TO_JDATE = "1405/12/29"

SYNC_FROM_DIVIDEND_ONLY = False

# پوشه دانلودها کنار فایل اسکریپت ساخته می‌شود
BASE_DIR = Path(__file__).resolve().parent
DOWNLOAD_DIR = BASE_DIR / "dividendReports"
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


def find_dividend_table(file_path):

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        soup = BeautifulSoup(f, "lxml")

    html_tables = soup.find_all("table")
    dataframes = pd.read_html(file_path, header=None)

    for i, table in enumerate(html_tables):

        text = normalize_text(
            table.get_text(" ", strip=True)
        )

        if (
            "میزان سود قابل تخصیص" in text
            and "نحوه تخصیص سود" in text
        ):
            return i + 1, dataframes[i]

    raise RuntimeError("جدول تصمیمات مجمع پیدا نشد.")


def extract_dps(df):

    for _, row in df.iterrows():

        title = normalize_text(str(row.iloc[0]))

        if "سود نقدی هر سهم" in title:

            value = row.iloc[1]

            if pd.isna(value):
                return None

            value = str(value).replace(",", "").strip()

            try:
                return int(float(value))
            except:
                return value

    return None


def extract_dividend_report_from_html(file_path):

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        soup = BeautifulSoup(f, "lxml")

    data = {}

    rows = soup.select(
        "#ucAssemblyPRetainedEarning_grdAssemblyProportionedRetainedEarning tr"
    )

    for row in rows:

        property_cell = row.select_one("td.PropertyName")

        if property_cell is None:
            continue

        property_name = property_cell.get_text(strip=True)

        if not property_name:
            continue

        value_input = row.select_one(
            "input.CurrentPeriod"
        )

        if value_input is None:
            continue

        value = value_input.get("value")

        value = parse_codal_number(value)

        data[property_name] = value

    eps = data.get("EarningsPerShareAfterTax")
    dps = data.get("DividendPerShare")

    if (
        eps is not None
        and dps is not None
        and eps != 0
    ):
        data["PayoutRatio"] = round(
            dps / eps * 100,
            2
        )
    else:
        data["PayoutRatio"] = None

    return data


def update_dividend_sheet(
    wb,
    report,
    dividend_data,
):

    SHEET_NAME = "Dividend"

    if SHEET_NAME not in wb.sheetnames:

        ws = wb.create_sheet(SHEET_NAME)

        headers = [
            "Symbol",
            "Company",
            "TracingNo",
            "PublishDate",
            "Title",

            "NetIncomeLoss",
            "BeginingRetainedEarnings",
            "AnnualAdjustment",
            "AdjustedBeginingRetainedEarnings",
            "PreYearDevidedRetainedEarning",
            "UnallocatedRetainedEarningsAtTheBeginningOfPeriod",
            "ProportionableRetainedEarnings",
            "EndingRetainedEarnings",
            "DividedRetainedEarning",
            "TotalEndingRetainedEarnings",
            "EarningsPerShareAfterTax",
            "DividendPerShare",
            "ListedCapital",

            "PayoutRatio",
            "LastUpdate",
        ]

        for col, header in enumerate(headers, start=1):
            ws.cell(row=1, column=col).value = header

    else:
        ws = wb[SHEET_NAME]

    cols = get_column_map(ws)

    existing = {}

    for row in range(2, ws.max_row + 1):

        tracing = ws.cell(
            row=row,
            column=cols["TracingNo"]
        ).value

        if tracing is None:
            continue

        try:
            tracing = int(float(tracing))
        except:
            continue

        existing[tracing] = row

    if report.tracing_no in existing:
        row = existing[report.tracing_no]
    else:
        row = ws.max_row + 1

    fields = [
        "NetIncomeLoss",
        "BeginingRetainedEarnings",
        "AnnualAdjustment",
        "AdjustedBeginingRetainedEarnings",
        "PreYearDevidedRetainedEarning",
        "UnallocatedRetainedEarningsAtTheBeginningOfPeriod",
        "ProportionableRetainedEarnings",
        "EndingRetainedEarnings",
        "DividedRetainedEarning",
        "TotalEndingRetainedEarnings",
        "EarningsPerShareAfterTax",
        "DividendPerShare",
        "ListedCapital",
    ]

    ws.cell(row, cols["Symbol"]).value = report.symbol
    ws.cell(row, cols["Company"]).value = report.company_name
    ws.cell(row, cols["TracingNo"]).value = report.tracing_no
    ws.cell(row, cols["PublishDate"]).value =normalize_text(report.publish_date)
    ws.cell(row, cols["Title"]).value = report.title

    for field in fields:
        ws.cell(
            row=row,
            column=cols[field]
        ).value = dividend_data.get(field)

    ws.cell(
        row=row,
        column=cols["PayoutRatio"]
    ).value = dividend_data.get("PayoutRatio")

    ws.cell(
        row=row,
        column=cols["LastUpdate"]
    ).value = datetime.now().strftime("%Y-%m-%d %H:%M:%S")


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


def download_dividend_report_html(
    report_url: str,
    symbol: str,
    tracing_no: int | str,
    output_dir: Path = DOWNLOAD_DIR,
) -> Path:

    output_dir.mkdir(parents=True, exist_ok=True)

    if report_url.startswith("/"):
        report_url = CODAL_BASE_URL + report_url

    output_file = output_dir / (
        f"{safe_filename(symbol)}_"
        f"{safe_filename(tracing_no)}.html"
    )

    if output_file.exists():
        return output_file

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/125.0.0.0 Safari/537.36"
        ),
        "Accept": "text/html,*/*",
        "Accept-Language": "fa-IR,fa;q=0.9,en-US;q=0.8,en;q=0.7",
    }

    response = requests.get(
        report_url,
        headers=headers,
        timeout=REQUEST_TIMEOUT,
    )

    response.raise_for_status()

    # timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    output_file = output_dir / (
        f"{safe_filename(symbol)}_"
        f"{safe_filename(tracing_no)}.html"
    )

    output_file.write_text(
        response.text,
        encoding="utf-8"
    )

    return output_file


# ============================================================
# بررسی ساختار فایل Excel
# ============================================================

def get_column_map(ws):
    headers = {}

    for cell in ws[1]:
        if cell.value:
            headers[str(cell.value).strip()] = cell.column

    return headers


def get_last_dividend_date(wb):

    sheet_name = "Dividend"

    if sheet_name not in wb.sheetnames:
        return "1404/01/01"

    ws = wb[sheet_name]

    cols = get_column_map(ws)

    if "PublishDate" not in cols:
        return "1404/01/01"

    last_date = "1404/01/01"

    for row in range(2, ws.max_row + 1):

        value = ws.cell(
            row=row,
            column=cols["PublishDate"]
        ).value

        if value and value > last_date:
            last_date = value

    return normalize_text(str(last_date))[:10]
    # return last_date


# def update_stock_dividend_info(
#     wb,
#     symbol,
#     dps,
#     payout_ratio,
# ):

#     for sheet_name in ["Stocks", "All"]:

#         if sheet_name not in wb.sheetnames:
#             continue

#         ws = wb[sheet_name]

#         cols = get_column_map(ws)

#         required = ["Symbol", "DPS", "PayoutRatio"]

#         if not all(col in cols for col in required):
#             continue

#         for row in range(2, ws.max_row + 1):

#             cell_symbol = ws.cell(
#                 row=row,
#                 column=cols["Symbol"]
#             ).value

#             if cell_symbol is None:
#                 continue

#             if str(cell_symbol).strip() != symbol:
#                 continue

#             ws.cell(
#                 row=row,
#                 column=cols["DPS"]
#             ).value = dps

#             ws.cell(
#                 row=row,
#                 column=cols["PayoutRatio"]
#             ).value = payout_ratio

#             break


def get_existing_tracing_numbers(wb):

    sheet_name = "Dividend"

    if sheet_name not in wb.sheetnames:
        return set()

    ws = wb[sheet_name]

    cols = get_column_map(ws)

    if "TracingNo" not in cols:
        return set()

    result = set()

    for row in range(2, ws.max_row + 1):

        value = ws.cell(
            row=row,
            column=cols["TracingNo"]
        ).value

        if value is None:
            continue

        try:
            result.add(int(value))
        except:
            pass

    return result


def sync_dividend_to_stock_sheets(wb):
    """
    آخرین اطلاعات DPS و PayoutRatio هر نماد را از شیت Dividend
    به شیت‌های Stocks و All منتقل می‌کند.

    منبع اصلی اطلاعات:
        Dividend

    شیت‌های مقصد:
        Stocks
        All
    """

    dividend_sheet_name = "Dividend"
    target_sheets = ["Stocks", "All"]

    if dividend_sheet_name not in wb.sheetnames:
        print("Dividend sheet not found. Sync skipped.")
        return

    dividend_ws = wb[dividend_sheet_name]

    dividend_cols = get_column_map(dividend_ws)

    required_dividend_columns = [
        "Symbol",
        "TracingNo",
        "DividendPerShare",
        "PayoutRatio",
    ]

    missing_columns = [
        column
        for column in required_dividend_columns
        if column not in dividend_cols
    ]

    if missing_columns:
        print(
            "Dividend sheet is missing columns: "
            + ", ".join(missing_columns)
        )
        return

    # ------------------------------------------------------------
    # پیدا کردن آخرین گزارش هر نماد
    # ------------------------------------------------------------

    latest_by_symbol = {}

    for row in range(2, dividend_ws.max_row + 1):

        symbol = dividend_ws.cell(
            row=row,
            column=dividend_cols["Symbol"]
        ).value

        tracing_no = dividend_ws.cell(
            row=row,
            column=dividend_cols["TracingNo"]
        ).value

        if symbol is None or tracing_no is None:
            continue

        symbol = str(symbol).strip()

        if not symbol:
            continue

        try:
            tracing_no = int(float(tracing_no))
        except (ValueError, TypeError):
            continue

        current = latest_by_symbol.get(symbol)

        if (
            current is None
            or tracing_no > current["TracingNo"]
        ):
            latest_by_symbol[symbol] = {
                "TracingNo": tracing_no,
                "DPS": dividend_ws.cell(
                    row=row,
                    column=dividend_cols["DividendPerShare"]
                ).value,
                "PayoutRatio": dividend_ws.cell(
                    row=row,
                    column=dividend_cols["PayoutRatio"]
                ).value,
            }

    print(
        f"Latest dividend data found for "
        f"{len(latest_by_symbol)} symbols."
    )

    # ------------------------------------------------------------
    # به‌روزرسانی Stocks و All
    # ------------------------------------------------------------

    total_updated = 0

    for sheet_name in target_sheets:

        if sheet_name not in wb.sheetnames:
            print(
                f"Sheet '{sheet_name}' not found. Skipping."
            )
            continue

        ws = wb[sheet_name]
        cols = get_column_map(ws)

        required_target_columns = [
            "Symbol",
            "DPS",
            "PayoutRatio",
        ]

        missing_target_columns = [
            column
            for column in required_target_columns
            if column not in cols
        ]

        if missing_target_columns:
            print(
                f"Sheet '{sheet_name}' is missing columns: "
                + ", ".join(missing_target_columns)
            )
            continue

        updated = 0

        for row in range(2, ws.max_row + 1):

            symbol = ws.cell(
                row=row,
                column=cols["Symbol"]
            ).value

            if symbol is None:
                continue

            symbol = str(symbol).strip()

            if not symbol:
                continue

            dividend_info = latest_by_symbol.get(symbol)

            if dividend_info is None:
                continue

            ws.cell(
                row=row,
                column=cols["DPS"]
            ).value = dividend_info["DPS"]

            ws.cell(
                row=row,
                column=cols["PayoutRatio"]
            ).value = dividend_info["PayoutRatio"]

            updated += 1

        print(
            f"{sheet_name}: {updated} symbols updated."
        )

        total_updated += updated

    print(
        f"Dividend sync completed. "
        f"Total rows updated: {total_updated}"
    )


# ============================================================
# اجرای اصلی
# ============================================================

def main():

    print("=" * 80)
    print("Dividend Reports Updater")
    print("=" * 80)

    wb = openpyxl.load_workbook(EXCEL_FILE)

    try:

        if SYNC_FROM_DIVIDEND_ONLY:

            sync_dividend_to_stock_sheets(wb)

            wb.save(EXCEL_FILE)

            print("Sync completed.")
            return

        existing_reports = get_existing_tracing_numbers(wb)

        # ------------------------------------------------------------------
        # دریافت لیست گزارش‌ها
        # ------------------------------------------------------------------

        if MANUAL_SYMBOLS is None:

            last_date = get_last_dividend_date(wb)

            reports = get_new_dividend_reports(last_date)

        else:

            reports = []

            for symbol in MANUAL_SYMBOLS:

                reports.extend(
                    get_dividend_reports(
                        symbol=symbol,
                        from_jdate=MANUAL_FROM_JDATE,
                        to_jdate=MANUAL_TO_JDATE,
                    )
                )

        # ------------------------------------------------------------------
        # حذف گزارش‌های تکراری API
        # ------------------------------------------------------------------

        unique_reports = {}

        for report in reports:
            unique_reports[report.tracing_no] = report

        reports = list(unique_reports.values())

        # ------------------------------------------------------------------
        # حذف گزارش‌هایی که قبلاً ثبت شده‌اند
        # ------------------------------------------------------------------

        reports = [
            report
            for report in reports
            if report.tracing_no not in existing_reports
        ]

        # ------------------------------------------------------------------
        # فقط آخرین گزارش هر نماد (در حالت خودکار)
        # ------------------------------------------------------------------

        if MANUAL_SYMBOLS is None:

            latest_reports = {}

            for report in reports:

                current = latest_reports.get(report.symbol)

                if (
                    current is None
                    or report.tracing_no > current.tracing_no
                ):
                    latest_reports[report.symbol] = report

            reports = list(latest_reports.values())

        # ------------------------------------------------------------------
        # مرتب‌سازی نهایی
        # ------------------------------------------------------------------

        reports.sort(key=lambda x: x.tracing_no)

        print(f"{len(reports)} reports will be processed.")

        downloaded = 0
        inserted = 0

        # ------------------------------------------------------------------
        # پردازش گزارش‌ها
        # ------------------------------------------------------------------

        for index, report in enumerate(reports, start=1):

            print(
                f"[{index}/{len(reports)}] "
                f"{report.symbol} "
                f"{report.publish_date}"
            )

            try:

                html_file = download_dividend_report_html(
                    report_url=report.url,
                    symbol=report.symbol,
                    tracing_no=report.tracing_no,
                )

                downloaded += 1

                dividend_data = extract_dividend_report_from_html(
                    html_file
                )

                if dividend_data is None:
                    print("No dividend data found.")
                    continue

                update_dividend_sheet(
                    wb,
                    report,
                    dividend_data,
                )

                # update_stock_dividend_info(
                #     wb,
                #     report.symbol,
                #     dividend_data.get("DividendPerShare"),
                #     dividend_data.get("PayoutRatio"),
                # )

                inserted += 1

            except Exception as ex:

                print(
                    f"{report.symbol} : {ex}"
                )

        sync_dividend_to_stock_sheets(wb)

        wb.save(EXCEL_FILE)

        print()
        print("=" * 80)
        print(f"Reports to process : {len(reports)}")
        print(f"Downloaded         : {downloaded}")
        print(f"Saved              : {inserted}")
        print("Finished.")
        print("=" * 80)

    finally:
        wb.close()


if __name__ == "__main__":
    main()