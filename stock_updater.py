from pathlib import Path
from datetime import datetime
import shutil
import sys
import time
import re

import requests
from openpyxl import load_workbook


# =========================================================
# تنظیمات
# =========================================================

# فایل اکسل در همان پوشه‌ای باشد که اسکریپت در آن قرار دارد
BASE_DIR = Path(__file__).resolve().parent

EXCEL_FILE_NAME = "Stocks.xlsx"
EXCEL_FILE_PATH = BASE_DIR / EXCEL_FILE_NAME

# بکاپ‌ها در پوشه backups کنار اسکریپت ذخیره می‌شوند
BACKUP_DIR = BASE_DIR / "backups"

# نام شیت‌ها
STOCKS_SHEET_NAME = "Stocks"
ALL_SHEET_NAME = "All"

# ردیف عنوان ستون‌ها در هر شیت
STOCKS_HEADER_ROW = 1
ALL_HEADER_ROW = 1

# API
API_KEY = "Free6PgqYNuBguYFABTqHsujZiI3ddVO"

TSE_URL = "https://Api.BrsApi.ir/Tsetmc/AllSymbols.php"

REQUEST_TIMEOUT = 30
REQUEST_RETRIES = 3
RETRY_DELAY_SECONDS = 2


# =========================================================
# ابزارهای کمکی
# =========================================================

def clean(value):
    """
    تبدیل مقدار به متن تمیز برای مقایسه Symbolها.
    فاصله‌های ابتدا/انتها حذف می‌شوند.
    """
    if value is None:
        return ""

    return str(value).strip()


def normalize_header(value):
    """
    نرمال‌سازی عنوان ستون‌ها برای پیدا کردن بدون حساسیت
    به فاصله و بزرگی/کوچکی حروف.

    مثال:
    ' MarketValue ' -> 'MARKETVALUE'
    'P/E' -> 'P/E'
    """
    if value is None:
        return ""

    return str(value).strip().upper().replace(" ", "")


def to_number(value):
    """
    تبدیل مقدار API به عدد.
    اگر مقدار معتبر نباشد None برمی‌گرداند.
    """
    if value is None:
        return None

    if isinstance(value, (int, float)):
        return value

    text = str(value).strip()

    if text == "":
        return None

    text = text.replace(",", "")

    try:
        return float(text)
    except ValueError:
        return None


def create_backup():
    """
    قبل از تغییر فایل Excel یک بکاپ با تاریخ و ساعت می‌سازد.
    """
    if not EXCEL_FILE_PATH.exists():
        raise FileNotFoundError(
            f"فایل Excel پیدا نشد:\n{EXCEL_FILE_PATH}"
        )

    BACKUP_DIR.mkdir(exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    backup_file_name = (
        f"{EXCEL_FILE_PATH.stem}_{timestamp}{EXCEL_FILE_PATH.suffix}"
    )

    backup_path = BACKUP_DIR / backup_file_name

    shutil.copy2(EXCEL_FILE_PATH, backup_path)

    print(f"Backup created: {backup_path}")


def request_json(url, params=None):
    """
    ارسال درخواست GET با Retry.
    در صورت خطا، متن پاسخ را هم چاپ می‌کند تا دیباگ راحت‌تر شود.
    """
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 6.1; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36 OPR/106.0.0.0",
        "Accept": "application/json, text/plain, */*"
    }

    last_error = None

    for attempt in range(1, REQUEST_RETRIES + 1):
        try:
            response = requests.get(
                url,
                params=params,
                headers=headers,
                timeout=REQUEST_TIMEOUT,
            )

            print(f"HTTP Status: {response.status_code}")
            print(f"Final URL: {response.url}")

            if response.status_code != 200:
                print("Response preview:")
                print(response.text[:1000])

            response.raise_for_status()

            return response.json()

        except requests.RequestException as error:
            last_error = error

            print(
                f"Request failed - attempt "
                f"{attempt}/{REQUEST_RETRIES}: {error}"
            )

            if attempt < REQUEST_RETRIES:
                time.sleep(RETRY_DELAY_SECONDS)

    raise last_error


def get_column_map(ws, header_row):
    """
    نقشه عنوان ستون‌ها به شماره ستون را برمی‌گرداند.

    نمونه خروجی:
    {
        'SYMBOL': 1,
        'GROUP': 2,
        'MARKETVALUE': 3,
        'PRICE': 4,
        'EPS': 5,
        'P/E': 6
    }

    نکته:
    header_row باید هنگام فراخوانی مشخص شود.
    بنابراین دیگر وابسته به HEADER_ROW قدیمی نیست.
    """
    column_map = {}

    for col in range(1, ws.max_column + 1):
        cell_value = ws.cell(row=header_row, column=col).value
        header = normalize_header(cell_value)

        if header:
            column_map[header] = col

    return column_map


def require_columns(column_map, required_columns, sheet_name):
    """
    بررسی می‌کند همه ستون‌های لازم در شیت وجود داشته باشند.
    """
    missing = [
        column_name
        for column_name in required_columns
        if column_name not in column_map
    ]

    if missing:
        raise ValueError(
            f"ستون‌های زیر در شیت '{sheet_name}' پیدا نشدند:\n"
            + ", ".join(missing)
        )


# =========================================================
# دریافت داده از API بورس
# =========================================================

def get_tse_data():
    """
    دریافت همه نمادهای بورس از BRS API.

    خروجی:
    {
        'وسپه': {
            'symbol_original': 'وسپه',
            'group': 'سرمایه‌گذاری‌ها',
            'market_value': 204592000000000,
            'price': 6700,
            'eps': 1825,
            'pe': 3.7
        }
    }
    """
    print("Getting TSE prices...")

    data = request_json(
        TSE_URL,
        params={
            "key": API_KEY,
            "type": "1",
        },
    )

    if not isinstance(data, list):
        raise ValueError(
            "فرمت پاسخ API بورس غیرمنتظره است.\n"
            f"نوع داده: {type(data)}\n"
            f"نمونه پاسخ: {str(data)[:1000]}"
        )

    stocks = {}

    for item in data:
        if not isinstance(item, dict):
            continue

        symbol_original = item.get("l18")
        symbol = clean(symbol_original)

        if not symbol:
            continue

        # قیمت آخرین معامله pl
        # اگر موجود نبود، قیمت پایانی pc
        raw_price = item.get("pl")

        if raw_price is None:
            raw_price = item.get("pc")

        stocks[symbol] = {
            "symbol_original": symbol_original,
            "group": item.get("cs"),
            "market_value": to_number(item.get("mv")),
            "price": to_number(raw_price),
            "eps": to_number(item.get("eps")),
            "pe": to_number(item.get("pe")),
        }

    print(f"TSE symbols received: {len(stocks)}")

    return stocks


# =========================================================
# آپدیت شیت Stocks
# =========================================================

def update_stocks_sheet(wb, tse_data):
    """
    فقط نمادهای موجود در شیت Stocks را آپدیت می‌کند.

    عنوان‌ها باید در ردیف 2 باشند.

    ستون‌های لازم:
    Symbol | MarketValue | Price | EPS | P/E
    """
    if STOCKS_SHEET_NAME not in wb.sheetnames:
        raise ValueError(
            f"شیت '{STOCKS_SHEET_NAME}' پیدا نشد.\n"
            f"شیت‌های موجود: {', '.join(wb.sheetnames)}"
        )

    ws = wb[STOCKS_SHEET_NAME]

    column_map = get_column_map(ws, STOCKS_HEADER_ROW)

    require_columns(
        column_map=column_map,
        required_columns=[
            "SYMBOL",
            "GROUP",
            "MARKETVALUE",
            "PRICE",
            "EPS",
            "P/E",
        ],
        sheet_name=STOCKS_SHEET_NAME,
    )

    symbol_col = column_map["SYMBOL"]
    group_col = column_map["GROUP"]
    market_value_col = column_map["MARKETVALUE"]
    price_col = column_map["PRICE"]
    eps_col = column_map["EPS"]
    pe_col = column_map["P/E"]

    updated_count = 0
    not_found_count = 0

    for row in range(STOCKS_HEADER_ROW + 1, ws.max_row + 1):
        excel_symbol = clean(
            ws.cell(row=row, column=symbol_col).value
        )

        if not excel_symbol:
            continue

        stock = tse_data.get(excel_symbol)

        if stock is None:
            not_found_count += 1
            print(f"Not found in API: {excel_symbol}")
            continue

        # Group
        ws.cell(
            row=row,
            column=group_col
        ).value = stock["group"]

        # MarketValue بر حسب هزار میلیارد ریال
        if stock["market_value"] is not None:
            cell = ws.cell(row=row, column=market_value_col)
            cell.value = stock["market_value"] / 1_000_000_000_000
            cell.number_format = "0.00"

        # Price
        if stock["price"] is not None:
            ws.cell(
                row=row,
                column=price_col
            ).value = stock["price"]

        # EPS
        if stock["eps"] is not None:
            ws.cell(
                row=row,
                column=eps_col
            ).value = stock["eps"]

        # P/E
        if stock["pe"] is not None:
            ws.cell(
                row=row,
                column=pe_col
            ).value = stock["pe"]

        updated_count += 1

    print(f"Stocks sheet - updated rows: {updated_count}")
    print(f"Stocks sheet - symbols not found: {not_found_count}")


# =========================================================
# آپدیت شیت All
# =========================================================

def update_all_sheet(wb, tse_data):
    """
    همه نمادهای API را در شیت All نگه می‌دارد.

    اگر Symbol از قبل وجود داشته باشد:
        همان ردیف آپدیت می‌شود.

    اگر Symbol وجود نداشته باشد:
        ردیف جدید اضافه می‌شود.

    عنوان‌ها باید در ردیف 1 باشند.

    ستون‌های لازم:
    Symbol | Group | MarketValue | Price | EPS | P/E
    """
    if ALL_SHEET_NAME not in wb.sheetnames:
        raise ValueError(
            f"شیت '{ALL_SHEET_NAME}' پیدا نشد.\n"
            f"شیت‌های موجود: {', '.join(wb.sheetnames)}"
        )

    ws = wb[ALL_SHEET_NAME]

    column_map = get_column_map(ws, ALL_HEADER_ROW)

    require_columns(
        column_map=column_map,
        required_columns=[
            "SYMBOL",
            "GROUP",
            "MARKETVALUE",
            "PRICE",
            "EPS",
            "P/E",
        ],
        sheet_name=ALL_SHEET_NAME,
    )

    symbol_col = column_map["SYMBOL"]
    group_col = column_map["GROUP"]
    market_value_col = column_map["MARKETVALUE"]
    price_col = column_map["PRICE"]
    eps_col = column_map["EPS"]
    pe_col = column_map["P/E"]

    # نمادهای موجود در شیت All
    existing_symbols = {}

    for row in range(ALL_HEADER_ROW + 1, ws.max_row + 1):
        excel_symbol = clean(
            ws.cell(row=row, column=symbol_col).value
        )

        if excel_symbol:
            existing_symbols[excel_symbol] = row

    updated_count = 0
    added_count = 0

    # مرتب‌سازی برای اینکه نمادهای جدید به ترتیب الفبایی وارد شوند
    for symbol in sorted(tse_data.keys()):

        stock = tse_data[symbol]

        # رد کردن نمادهای غیرمجاز
        if not is_valid_stock(stock):
            continue

        if symbol in existing_symbols:
            row = existing_symbols[symbol]
            updated_count += 1
        else:
            row = ws.max_row + 1

            ws.cell(
                row=row,
                column=symbol_col
            ).value = stock["symbol_original"]

            existing_symbols[symbol] = row
            added_count += 1

        # Group
        ws.cell(
            row=row,
            column=group_col
        ).value = stock["group"]

        # MarketValue بر حسب هزار میلیارد ریال
        if stock["market_value"] is not None:
            cell = ws.cell(row=row, column=market_value_col)
            cell.value = stock["market_value"] / 1_000_000_000_000
            cell.number_format = "0.00"

        # Price
        if stock["price"] is not None:
            ws.cell(
                row=row,
                column=price_col
            ).value = stock["price"]

        # EPS
        if stock["eps"] is not None:
            ws.cell(
                row=row,
                column=eps_col
            ).value = stock["eps"]

        # P/E
        if stock["pe"] is not None:
            ws.cell(
                row=row,
                column=pe_col
            ).value = stock["pe"]

    print(f"All sheet - updated rows: {updated_count}")
    print(f"All sheet - added rows: {added_count}")


INVALID_SUFFIXES = (
    "ح",   # حق تقدم
    "ض",   # اختیار خرید
    "ط",   # اختیار فروش
)

def is_valid_stock(stock):
    symbol = stock["symbol_original"]
    group = stock["group"]
    
    # حذف نمادهای دارای عدد در انتها (فملی2، تاپیکو3 و ...)
    if re.search(r"\d+$", symbol):
        return False

    # پسوندهای غیرسهامی
    if symbol.endswith(INVALID_SUFFIXES):
        return False
    
    # حذف صندوق‌های ETF
    if group == "صندوق سرمایه‌گذاری قابل معامله":
        return False

    return True


# =========================================================
# اجرای اصلی
# =========================================================

def main():
    try:
        print("==========================================")
        print("Stock Excel Updater started")
        print("==========================================")

        create_backup()

        print(f"Opening Excel file: {EXCEL_FILE_PATH}")

        wb = load_workbook(EXCEL_FILE_PATH)

        tse_data = get_tse_data()

        print("Updating Stocks sheet...")
        update_stocks_sheet(wb, tse_data)

        print("Updating All sheet...")
        update_all_sheet(wb, tse_data)

        wb.save(EXCEL_FILE_PATH)

        print("==========================================")
        print("Excel file updated successfully.")
        print("==========================================")

    except Exception as error:
        print("==========================================")
        print("ERROR")
        print("==========================================")
        print(error)

        sys.exit(1)


if __name__ == "__main__":
    main()