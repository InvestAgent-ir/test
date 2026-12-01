# -*- coding: utf-8 -*-

"""
محاسبه EPS Forward و P/E Forward

سه روش:
1) سالانه‌سازی سود دوره جاری
2) استفاده از الگوی سود سال قبل
3) فروش و حاشیه سود

نتایج در شیت «EPS Forecast» و فقط P/E Forward نهایی
در شیت‌های Stocks و All ذخیره می‌شوند.
"""

from pathlib import Path
from datetime import datetime
import math
import re
import shutil

from openpyxl import load_workbook


# ============================================================
# تنظیمات
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
EXCEL_FILE = BASE_DIR / "Stocks.xlsx"

FINANCIAL_SHEET = "FinancialStatement"
MONTHLY_SHEET = "MonthlyActivity"
STOCKS_SHEET = "Stocks"
ALL_SHEET = "All"
FORECAST_SHEET = "EPS Forecast"

EPS_FORWARD_1 = "EPS Forward - Annualized"
EPS_FORWARD_2 = "EPS Forward - Prior Year Pattern"
EPS_FORWARD_3 = "EPS Forward - Sales & Margin"
EPS_FORWARD = "EPS Forward"
PE_FORWARD_1 = "P/E Forward - Annualized"
PE_FORWARD_2 = "P/E Forward - Prior Year Pattern"
PE_FORWARD_3 = "P/E Forward - Sales & Margin"
PE_FORWARD = "P/E Forward"

PERIOD_MONTHS = {
    "3": 3,
    "3 ماهه": 3,
    "6": 6,
    "6 ماهه": 6,
    "9": 9,
    "9 ماهه": 9,
    "12": 12,
    "12 ماهه": 12,
}

# روش انتخاب EPS Forward نهایی:
# برای گزارش‌های غیرسالانه، روش 3 اولویت دارد؛
# در صورت نبود داده لازم، روش 2 و سپس روش 1 استفاده می‌شود.
FINAL_METHOD_3 = "فروش و حاشیه سود"
FINAL_METHOD_2 = "الگوی سود سال قبل"
FINAL_METHOD_1 = "سالانه‌سازی سود دوره جاری"


# ============================================================
# ابزارها
# ============================================================

PERSIAN_DIGITS = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩",
    "01234567890123456789",
)


def clean(value):
    if value is None:
        return ""
    return str(value).strip()


def normalize_text(value):
    text = clean(value).translate(PERSIAN_DIGITS)

    return (
        text.replace("ي", "ی")
        .replace("ى", "ی")
        .replace("ك", "ک")
        .replace("ۀ", "ه")
        .replace("ة", "ه")
        .replace("\u200c", " ")
        .replace("\u200d", "")
        .replace("\ufeff", "")
    ).strip()


def normalize_symbol(value):
    return re.sub(r"\s+", " ", normalize_text(value))


def to_number(value):
    if value is None:
        return None

    if isinstance(value, (int, float)):
        if isinstance(value, float) and (
            math.isnan(value) or math.isinf(value)
        ):
            return None
        return float(value)

    text = normalize_text(value)
    text = (
        text.replace(",", "")
        .replace("،", "")
        .replace("٬", "")
        .replace(" ", "")
    )

    if text in {"", "-", "—", "–", "nan", "None"}:
        return None

    negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()")

    try:
        number = float(text)
        return -number if negative else number
    except ValueError:
        return None


def normalize_period(value):
    text = normalize_text(value)

    if text in PERIOD_MONTHS:
        months = PERIOD_MONTHS[text]
        return f"{months} ماهه"

    match = re.search(r"(\d+)\s*ماهه", text)
    if match:
        months = int(match.group(1))
        if months in (3, 6, 9, 12):
            return f"{months} ماهه"

    return None


def parse_jdate(value):
    text = normalize_text(value)
    match = re.search(r"(\d{4})/(\d{1,2})/(\d{1,2})", text)

    if not match:
        return None

    return tuple(map(int, match.groups()))


def get_year(value):
    date = parse_jdate(value)
    return date[0] if date else None


def jdate_key(value):
    date = parse_jdate(value)
    return date if date else (0, 0, 0)


def header_map(ws, header_row=1):
    result = {}

    for col in range(1, ws.max_column + 1):
        value = normalize_text(ws.cell(header_row, col).value)
        if value:
            result[value] = col

    return result


def ensure_column(ws, header_row, name):
    columns = header_map(ws, header_row)

    if name in columns:
        return columns[name]

    col = ws.max_column + 1
    ws.cell(header_row, col).value = name
    return col


def make_backup():
    if not EXCEL_FILE.exists():
        raise FileNotFoundError(
            f"فایل Excel پیدا نشد:\n{EXCEL_FILE}"
        )

    backup_dir = BASE_DIR / "backups"
    backup_dir.mkdir(exist_ok=True)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = backup_dir / f"{EXCEL_FILE.stem}_{stamp}{EXCEL_FILE.suffix}"

    shutil.copy2(EXCEL_FILE, backup)

    print(f"Backup: {backup.name}")


# ============================================================
# FinancialStatement
# ============================================================

def load_financial_data(ws):
    cols = header_map(ws)

    required = [
        "Symbol",
        "ReportDate",
        "TracingNo",
        "Period",
        "Revenue",
        "NetProfit",
        "EPS",
        "Capital",
    ]

    missing = [x for x in required if x not in cols]

    if missing:
        raise ValueError(
            "ستون‌های زیر در FinancialStatement پیدا نشدند:\n"
            + ", ".join(missing)
        )

    reports = []

    for row in range(2, ws.max_row + 1):
        symbol = normalize_symbol(ws.cell(row, cols["Symbol"]).value)
        period = normalize_period(ws.cell(row, cols["Period"]).value)
        report_date = normalize_text(ws.cell(row, cols["ReportDate"]).value)

        if not symbol or not period or not report_date:
            continue

        report = {
            "symbol": symbol,
            "company": ws.cell(row, cols.get("Company", 0)).value
            if cols.get("Company")
            else None,
            "report_date": report_date,
            "date_key": jdate_key(report_date),
            "tracing": to_number(ws.cell(row, cols["TracingNo"]).value) or 0,
            "period": period,
            "year": get_year(report_date),
            "revenue": to_number(ws.cell(row, cols["Revenue"]).value),
            "net_profit": to_number(ws.cell(row, cols["NetProfit"]).value),
            "eps": to_number(ws.cell(row, cols["EPS"]).value),
            "capital": to_number(ws.cell(row, cols["Capital"]).value),
            "consolidated": normalize_text(
                ws.cell(row, cols["Consolidated"]).value
            ) if "Consolidated" in cols else "",
            "audited": normalize_text(
                ws.cell(row, cols["Audited"]).value
            ) if "Audited" in cols else "",
            "amendment": normalize_text(
                ws.cell(row, cols["Amendment"]).value
            ) if "Amendment" in cols else "",
        }

        reports.append(report)

    return reports


def report_sort_key(report):
    return (
        report["date_key"],
        report["tracing"],
    )


def latest_report(reports, symbol, period=None, before=None):
    candidates = [
        r for r in reports
        if r["symbol"] == symbol
        and (period is None or r["period"] == period)
        and (before is None or r["date_key"] < before)
    ]

    if not candidates:
        return None

    return max(candidates, key=report_sort_key)


def latest_report_per_symbol(reports):
    result = {}

    for report in reports:
        previous = result.get(report["symbol"])

        if previous is None:
            result[report["symbol"]] = report
            continue

        if report_sort_key(report) > report_sort_key(previous):
            result[report["symbol"]] = report

    return result


def estimate_shares(report):
    """
    EPS در صورت مالی بر اساس سود خالص و تعداد سهام گزارش‌شده ساخته شده است.
    در فایل فعلی NetProfit با واحد منبع ذخیره شده و EPS ریال است؛
    بنابراین همان تبدیل موجود در ساختار فعلی استفاده می‌شود.
    """

    net_profit = report["net_profit"]
    eps = report["eps"]

    if net_profit is not None and eps not in (None, 0):
        shares = net_profit * 1000 / eps

        if shares > 0:
            return shares

    capital = report["capital"]

    if capital is not None and capital > 0:
        return capital

    return None


# ============================================================
# MonthlyActivity
# ============================================================

def load_monthly_data(ws):
    cols = header_map(ws)

    required = [
        "Symbol",
        "PublishDate",
        "ReportTitle",
        "TotalAmountYTD",
        "TotalAmountPrev",
    ]

    missing = [x for x in required if x not in cols]

    if missing:
        print(
            "هشدار: ستون‌های لازم MonthlyActivity برای روش فروش وجود ندارد: "
            + ", ".join(missing)
        )
        return []

    rows = []

    for row in range(2, ws.max_row + 1):
        symbol = normalize_symbol(ws.cell(row, cols["Symbol"]).value)
        publish_date = normalize_text(
            ws.cell(row, cols["PublishDate"]).value
        )
        title = normalize_text(
            ws.cell(row, cols["ReportTitle"]).value
        )

        if not symbol or not title:
            continue

        ytd = to_number(
            ws.cell(row, cols["TotalAmountYTD"]).value
        )
        prev = to_number(
            ws.cell(row, cols["TotalAmountPrev"]).value
        )

        if ytd is None or prev in (None, 0):
            continue

        # تاریخ پایان دوره از عنوان گزارش ماهانه
        dates = re.findall(
            r"(\d{4}/\d{1,2}/\d{1,2})",
            title,
        )

        end_date = dates[-1] if dates else publish_date

        rows.append({
            "symbol": symbol,
            "publish_date": publish_date,
            "end_date": end_date,
            "date_key": jdate_key(end_date),
            "year": get_year(end_date),
            "ytd": ytd,
            "prev_ytd": prev,
        })

    return rows


def latest_monthly_before(monthly_rows, symbol, before_date=None):
    candidates = [
        r for r in monthly_rows
        if r["symbol"] == symbol
        and (
            before_date is None
            or r["date_key"] <= before_date
        )
    ]

    if not candidates:
        return None

    return max(candidates, key=lambda x: x["date_key"])


# ============================================================
# سه روش Forward
# ============================================================

def method_1_annualized(report):
    months = PERIOD_MONTHS[report["period"]]
    net_profit = report["net_profit"]
    shares = estimate_shares(report)

    if net_profit is None or shares is None or shares == 0:
        return None

    forecast_profit = net_profit * 12 / months
    return forecast_profit * 1000 / shares


def method_2_prior_year_pattern(report, reports):
    months = PERIOD_MONTHS[report["period"]]
    current_profit = report["net_profit"]

    if current_profit is None:
        return None

    # برای گزارش 12 ماهه، رشد سود سالانه قبلی اعمال می‌شود.
    if months == 12:
        previous_annual = latest_report(
            reports,
            report["symbol"],
            "12 ماهه",
            before=report["date_key"],
        )

        if (
            previous_annual is None
            or previous_annual["net_profit"] in (None, 0)
        ):
            return None

        growth = current_profit / previous_annual["net_profit"]

        forecast_profit = current_profit * growth

    else:
        previous_same = latest_report(
            reports,
            report["symbol"],
            report["period"],
            before=report["date_key"],
        )

        previous_annual = latest_report(
            reports,
            report["symbol"],
            "12 ماهه",
            before=report["date_key"],
        )

        if (
            previous_same is None
            or previous_annual is None
            or previous_same["net_profit"] in (None, 0)
        ):
            return None

        # سهم دوره جاری از سود سال قبل
        seasonality = (
            previous_annual["net_profit"]
            / previous_same["net_profit"]
        )

        forecast_profit = current_profit * seasonality

    shares = estimate_shares(report)

    if shares is None or shares == 0:
        return None

    return forecast_profit * 1000 / shares


def method_3_sales_margin(
    report,
    reports,
    monthly_rows,
):
    current_revenue = report["revenue"]
    current_profit = report["net_profit"]

    if current_revenue in (None, 0) or current_profit is None:
        return None

    current_margin = current_profit / current_revenue

    months = PERIOD_MONTHS[report["period"]]

    # برای گزارش 3/6/9 ماهه:
    # رشد فروش YTD جاری نسبت به YTD سال قبل را روی فروش سالانه قبلی اعمال می‌کنیم.
    if months < 12:
        previous_annual = latest_report(
            reports,
            report["symbol"],
            "12 ماهه",
            before=report["date_key"],
        )

        monthly = latest_monthly_before(
            monthly_rows,
            report["symbol"],
            report["date_key"],
        )

        if previous_annual is None or monthly is None:
            return None

        previous_annual_revenue = previous_annual["revenue"]

        if previous_annual_revenue is None:
            return None

        sales_growth = (
            monthly["ytd"] / monthly["prev_ytd"]
        )

        forecast_revenue = (
            previous_annual_revenue * sales_growth
        )

        # فروش پیش‌بینی‌شده نباید کمتر از فروش محقق‌شده فعلی باشد.
        forecast_revenue = max(
            forecast_revenue,
            current_revenue,
        )

    else:
        # برای آخرین گزارش سالانه، رشد فروش سالانه اخیر
        # به عنوان رشد سال بعد استفاده می‌شود.
        previous_annual = latest_report(
            reports,
            report["symbol"],
            "12 ماهه",
            before=report["date_key"],
        )

        if (
            previous_annual is None
            or previous_annual["revenue"] in (None, 0)
        ):
            return None

        sales_growth = (
            current_revenue / previous_annual["revenue"]
        )

        forecast_revenue = current_revenue * sales_growth

    forecast_profit = forecast_revenue * current_margin

    shares = estimate_shares(report)

    if shares is None or shares == 0:
        return None

    return forecast_profit * 1000 / shares


# ============================================================
# ساخت نتایج
# ============================================================

def get_price_map(ws):
    cols = header_map(ws)

    if "Symbol" not in cols or "Price" not in cols:
        raise ValueError(
            f"ستون Symbol یا Price در شیت {ws.title} پیدا نشد."
        )

    result = {}

    for row in range(2, ws.max_row + 1):
        symbol = normalize_symbol(ws.cell(row, cols["Symbol"]).value)

        if symbol:
            result[symbol] = to_number(
                ws.cell(row, cols["Price"]).value
            )

    return result


def get_market_map(ws):
    cols = header_map(ws)

    required = ["Symbol", "EPS", "P/E"]
    missing = [x for x in required if x not in cols]

    if missing:
        raise ValueError(
            f"ستون‌های {', '.join(missing)} در شیت {ws.title} پیدا نشدند."
        )

    result = {}

    for row in range(2, ws.max_row + 1):
        symbol = normalize_symbol(ws.cell(row, cols["Symbol"]).value)
        if symbol:
            result[symbol] = {
                "eps_ttm": to_number(ws.cell(row, cols["EPS"]).value),
                "pe_ttm": to_number(ws.cell(row, cols["P/E"]).value),
            }

    return result


def choose_final(eps1, eps2, eps3):
    if eps3 is not None:
        return eps3, FINAL_METHOD_3

    if eps2 is not None:
        return eps2, FINAL_METHOD_2

    if eps1 is not None:
        return eps1, FINAL_METHOD_1

    return None, None


def build_forecasts(reports, monthly_rows, price_map, market_map):
    latest = latest_report_per_symbol(reports)

    results = {}

    for symbol, report in latest.items():
        eps1 = method_1_annualized(report)
        eps2 = method_2_prior_year_pattern(report, reports)
        eps3 = method_3_sales_margin(
            report,
            reports,
            monthly_rows,
        )

        eps_final, method = choose_final(
            eps1,
            eps2,
            eps3,
        )

        price = price_map.get(symbol)
        market = market_map.get(symbol, {})
        eps_ttm = market.get("eps_ttm")
        pe_ttm = market.get("pe_ttm")

        pe1 = (
            price / eps1
            if price is not None
            and eps1 not in (None, 0)
            else None
        )

        pe2 = (
            price / eps2
            if price is not None
            and eps2 not in (None, 0)
            else None
        )

        pe3 = (
            price / eps3
            if price is not None
            and eps3 not in (None, 0)
            else None
        )

        pe_final = (
            price / eps_final
            if price is not None
            and eps_final not in (None, 0)
            else None
        )

        results[symbol] = {
            "symbol": symbol,
            "price": price,
            "eps_ttm": eps_ttm,
            "pe_ttm": pe_ttm,
            "latest_report_date": report["report_date"],
            "latest_period": report["period"],
            "eps1": eps1,
            "pe1": pe1,
            "eps2": eps2,
            "pe2": pe2,
            "eps3": eps3,
            "pe3": pe3,
            "eps_final": eps_final,
            "pe_final": pe_final,
            "method": method,
        }

    return results


# ============================================================
# Forecast Sheet
# ============================================================

FORECAST_HEADERS = [
    "Symbol",
    "Latest Report Date",
    "Latest Period",
    "Price",
    "EPS TTM",
    "P/E TTM",
    EPS_FORWARD_1,
    PE_FORWARD_1,
    EPS_FORWARD_2,
    PE_FORWARD_2,
    EPS_FORWARD_3,
    PE_FORWARD_3,
    EPS_FORWARD,
    PE_FORWARD,
    "Forward Method",
]


def update_forecast_sheet(wb, results):
    if FORECAST_SHEET in wb.sheetnames:
        ws = wb[FORECAST_SHEET]
    else:
        ws = wb.create_sheet(FORECAST_SHEET)

    # ساخت/اصلاح Header
    for col, name in enumerate(FORECAST_HEADERS, start=1):
        ws.cell(1, col).value = name

    columns = header_map(ws)

    # نمادهای موجود؛ هر نماد فقط یک ردیف دارد.
    existing = {}

    for row in range(2, ws.max_row + 1):
        symbol = normalize_symbol(
            ws.cell(row, columns["Symbol"]).value
        )

        if symbol:
            existing[symbol] = row

    updated = 0
    added = 0

    for symbol, result in sorted(results.items()):
        if symbol in existing:
            row = existing[symbol]
            updated += 1
        else:
            row = ws.max_row + 1
            existing[symbol] = row
            added += 1

        values = [
            result["symbol"],
            result["latest_report_date"],
            result["latest_period"],
            result["price"],
            result["eps_ttm"],
            result["pe_ttm"],
            result["eps1"],
            result["pe1"],
            result["eps2"],
            result["pe2"],
            result["eps3"],
            result["pe3"],
            result["eps_final"],
            result["pe_final"],
            result["method"],
        ]

        for col, value in enumerate(values, start=1):
            ws.cell(row, col).value = value

        for col in range(5, 15):
            ws.cell(row, col).number_format = "0.00"

    print(
        f"{FORECAST_SHEET}: {updated} ردیف به‌روزرسانی شد؛ "
        f"{added} ردیف جدید اضافه شد."
    )


# ============================================================
# Stocks / All
# ============================================================

def update_pe_forward_columns(ws, results, header_row=1):
    columns = header_map(ws, header_row)

    if "Symbol" not in columns:
        raise ValueError(
            f"ستون Symbol در شیت {ws.title} پیدا نشد."
        )

    pe1_col = ensure_column(ws, header_row, PE_FORWARD_1)
    pe2_col = ensure_column(ws, header_row, PE_FORWARD_2)
    pe3_col = ensure_column(ws, header_row, PE_FORWARD_3)

    symbol_col = columns["Symbol"]
    updated = 0

    for row in range(header_row + 1, ws.max_row + 1):
        symbol = normalize_symbol(ws.cell(row, symbol_col).value)
        if not symbol:
            continue

        result = results.get(symbol)
        if result is None:
            ws.cell(row, pe1_col).value = None
            ws.cell(row, pe2_col).value = None
            ws.cell(row, pe3_col).value = None
            continue

        ws.cell(row, pe1_col).value = result["pe1"]
        ws.cell(row, pe2_col).value = result["pe2"]
        ws.cell(row, pe3_col).value = result["pe3"]

        for col in (pe1_col, pe2_col, pe3_col):
            ws.cell(row, col).number_format = "0.00"

        updated += 1

    print(
        f"{ws.title}: سه ستون P/E Forward برای "
        f"{updated} نماد به‌روزرسانی شد."
    )

# ============================================================
# Main
# ============================================================

def main():
    print("=" * 80)
    print("EPS FORWARD / P/E FORWARD CALCULATOR")
    print("=" * 80)

    if not EXCEL_FILE.exists():
        raise FileNotFoundError(
            f"فایل Excel پیدا نشد:\n{EXCEL_FILE}"
        )

    make_backup()

    wb = load_workbook(EXCEL_FILE)

    for sheet in (
        FINANCIAL_SHEET,
        MONTHLY_SHEET,
        STOCKS_SHEET,
        ALL_SHEET,
    ):
        if sheet not in wb.sheetnames:
            raise ValueError(
                f"شیت '{sheet}' در فایل Excel پیدا نشد."
            )

    print("خواندن FinancialStatement...")
    financial_rows = load_financial_data(
        wb[FINANCIAL_SHEET]
    )

    print(
        f"گزارش‌های مالی معتبر خوانده شد: "
        f"{len(financial_rows):,}"
    )

    print("خواندن MonthlyActivity...")
    monthly_rows = load_monthly_data(
        wb[MONTHLY_SHEET]
    )

    print(
        f"گزارش‌های ماهانه قابل استفاده: "
        f"{len(monthly_rows):,}"
    )

    # قیمت، EPS TTM و P/E TTM از شیت All گرفته می‌شوند
    # تا همه نمادهای موجود در All در پیش‌بینی‌ها پوشش داده شوند.
    price_map = get_price_map(
        wb[ALL_SHEET]
    )
    market_map = get_market_map(
        wb[ALL_SHEET]
    )

    print("محاسبه سه روش Forward...")
    results = build_forecasts(
        financial_rows,
        monthly_rows,
        price_map,
        market_map,
    )

    print(
        f"تعداد نمادهای دارای گزارش مالی: "
        f"{len(results):,}"
    )

    update_forecast_sheet(
        wb,
        results,
    )

    # Stocks: Header در ردیف 1
    update_pe_forward_columns(
        wb[STOCKS_SHEET],
        results,
        1,
    )

    # All: Header در ردیف 1
    update_pe_forward_columns(
        wb[ALL_SHEET],
        results,
        1,
    )

    wb.save(EXCEL_FILE)

    print()
    print("=" * 80)
    print("محاسبه EPS Forward و P/E Forward تمام شد.")
    print("=" * 80)


if __name__ == "__main__":
    main()
