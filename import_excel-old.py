"""Import Stocks.xlsx and rebuild full income-statement rows from existing Codal files.

This script does not download reports. It imports summary metadata from the workbook,
then parses each matching file in financialStatementReports and stores the complete
table returned by fs.find_income_statement_table().

Usage:
    python import_excel.py
    python import_excel.py --excel "D:/CodalManager/Stocks.xlsx"
    python import_excel.py --init-db
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl

# This script is stored in tse_market_db_v1, while Stocks.xlsx, fs.py and
# the report folders are in the project root.
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.append(str(PROJECT_ROOT))

from db import (
    SessionLocal,
    init_db,
    upsert_company,
    upsert_financial_report,
    store_income_statement_rows,
    upsert_monthly_activity_report,
    store_monthly_activity_rows,
)
from fs import find_income_statement_table, normalize_text
import json
import pandas as pd

BASE_DIR = SCRIPT_DIR
DEFAULT_EXCEL = PROJECT_ROOT / "Stocks.xlsx"
DEFAULT_REPORT_DIR = PROJECT_ROOT / "financialStatementReports"
DEFAULT_MONTHLY_REPORT_DIR = PROJECT_ROOT / "monthlyActivityReports"
SUPPORTED_EXTENSIONS = {".html", ".htm"}


def header_map(ws) -> dict[str, int]:
    result: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(1, col).value
        if value is not None:
            result[str(value).strip()] = col
    return result


def row_as_dict(ws, row_number: int, columns: dict[str, int]) -> dict[str, Any]:
    return {name: ws.cell(row_number, col).value for name, col in columns.items()}


def _key_token(text: Any) -> str:
    return re.sub(r"[^0-9a-zآ-ی]", "", str(text or "").lower())


def value(row: dict[str, Any], *keys: str) -> Any:
    # Match headers despite spaces, underscores, punctuation, or letter casing.
    normalized = {_key_token(k): v for k, v in row.items()}
    for key in keys:
        if key in row and row[key] is not None:
            return row[key]
        candidate = normalized.get(_key_token(key))
        if candidate is not None:
            return candidate
    return None


def normalize_tracing(value_: Any) -> str | None:
    if value_ is None:
        return None
    text = normalize_text(value_).replace(",", "").strip()
    if not text:
        return None
    # Excel may expose an integer identifier as a float/string ending in .0.
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]
    if not text.isdigit():
        return None
    return text


def safe_filename_part(value_: Any) -> str:
    text = str(value_ or "").strip()
    for char in '<>:"/\\|?*':
        text = text.replace(char, "_")
    return text


def find_report_file(report_dir: Path, symbol: str, tracing_no: str) -> Path | None:
    """Match both symbol_tracingNo and legacy symbol_tracingNo_datetime names."""
    if not report_dir.exists():
        return None

    prefix = f"{safe_filename_part(symbol)}_{tracing_no}"
    candidates: list[Path] = []
    for path in report_dir.iterdir():
        if not path.is_file() or path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            continue
        if not path.name.startswith(prefix):
            continue

        remainder = path.name[len(prefix):]
        # Avoid matching a tracing number that is merely a prefix of another one.
        if remainder and not remainder.startswith("_") and not remainder.startswith("."):
            continue
        if remainder.startswith("_response") or remainder.startswith("_unknown"):
            continue
        candidates.append(path)

    if not candidates:
        return None

    # Prefer the exact modern filename; otherwise use the most recently modified
    # legacy variant (usually the datetime-suffixed name).
    exact = [p for p in candidates if p.stem == prefix]
    if exact:
        return exact[0]
    return max(candidates, key=lambda p: (p.stat().st_mtime, p.name))


def _safe_row_number(source_index: Any, fallback: int) -> int:
    try:
        return int(source_index) + 1
    except (TypeError, ValueError):
        return fallback


def dataframe_to_storage_rows(df) -> list[dict[str, Any]]:
    """Preserve every non-empty source row and every cell, including table headers."""
    result: list[dict[str, Any]] = []

    dataframe_headers = [
        str(header).strip() if header is not None else f"Column {i}"
        for i, header in enumerate(df.columns, start=1)
    ]

    for source_index, series in df.iterrows():
        cells = list(series.tolist())

        def is_empty(item: Any) -> bool:
            if item is None:
                return True
            try:
                if item != item:  # NaN
                    return True
            except Exception:
                pass
            return str(item).strip() == ""

        if all(is_empty(item) for item in cells):
            continue

        label = next(
            (str(item).strip() for item in cells if not is_empty(item) and isinstance(item, str)),
            None,
        )
        # Store all columns as a list of {header, value}; this keeps the original
        # cell positions and does not assume a fixed Codal table layout.
        values = [
            {
                "header": dataframe_headers[column_index - 1]
                if column_index <= len(dataframe_headers) else f"Column {column_index}",
                "value": None if is_empty(item) else str(item).strip(),
            }
            for column_index, item in enumerate(cells, start=1)
        ]
        result.append(
            {
                "row_number": _safe_row_number(source_index, len(result) + 1),
                "item_label": label,
                "normalized_label": normalize_text(label) if label else None,
                "values": values,
            }
        )

    return result


def _excel_col_number(address: str) -> tuple[int, int] | None:
    match = re.fullmatch(r"([A-Z]+)(\d+)", str(address or "").upper())
    if not match:
        return None
    col = 0
    for char in match.group(1):
        col = col * 26 + ord(char) - 64
    return int(match.group(2)), col


def monthly_table_to_storage_rows(file_path: Path) -> list[dict[str, Any]]:
    """Read the complete production/sales table (all industries/columns)."""
    html = file_path.read_text(encoding="utf-8", errors="replace")
    match = re.search(r"\b(?:var|let|const)\s+datasource\s*=\s*", html)
    if match:
        decoder = json.JSONDecoder()
        datasource, _ = decoder.raw_decode(html[match.end():].lstrip())
        selected = None
        for sheet in datasource.get("sheets", []):
            for table in sheet.get("tables", []):
                title = normalize_text(table.get("title_Fa", ""))
                if str(table.get("code", "")).strip() == "1197" or "تولید و فروش" in title:
                    selected = table
                    break
            if selected:
                break
        if selected is None:
            raise ValueError("جدول تولید و فروش در datasource پیدا نشد.")
        grid: dict[int, dict[int, Any]] = {}
        max_col = 0
        for cell in selected.get("cells", []):
            pos = _excel_col_number(cell.get("address"))
            if not pos:
                continue
            row_no, col_no = pos
            grid.setdefault(row_no, {})[col_no] = cell.get("value")
            max_col = max(max_col, col_no)
        if not grid:
            raise ValueError("سلولی در جدول تولید و فروش وجود ندارد.")
        header_rows = sorted(grid)[:1]
        headers = []
        for col in range(1, max_col + 1):
            parts = []
            for row_no in header_rows:
                val = grid.get(row_no, {}).get(col)
                if val is not None and str(val).strip() and str(val).strip() not in parts:
                    parts.append(str(val).strip())
            headers.append(" / ".join(parts) or f"Column {col}")
        result = []
        for row_no in sorted(grid):
            vals = [grid[row_no].get(col) for col in range(1, max_col + 1)]
            if not any(v is not None and str(v).strip() for v in vals):
                continue
            label = next((str(v).strip() for v in vals if v is not None and str(v).strip()), None)
            result.append({
                "row_number": row_no,
                "item_label": label,
                "normalized_label": normalize_text(label) if label else None,
                "values": [{"header": headers[i], "value": None if v is None else str(v).strip()} for i, v in
                           enumerate(vals)],
            })
        return result

    # Legacy Codal HTML tables: identify the production/sales table without
    # assuming a particular industry-specific set of columns.
    tables = pd.read_html(file_path, header=[0, 1])
    for df in tables:
        text = normalize_text(" ".join(str(x) for x in df.fillna("").to_numpy().flatten()))
        if "تولید" in text and "فروش" in text:
            df = df.copy()
            headers = [" / ".join(str(x) for x in c if str(x) != "nan") if isinstance(c, tuple) else str(c) for c in
                       df.columns]
            rows = []
            for idx, series in df.iterrows():
                vals = list(series.tolist())
                if not any(v is not None and str(v).strip() and str(v).lower() != "nan" for v in vals):
                    continue
                label = next((str(v).strip() for v in vals if isinstance(v, str) and v.strip()), None)
                rows.append({"row_number": int(idx) + 1 if str(idx).isdigit() else len(rows) + 1,
                             "item_label": label, "normalized_label": normalize_text(label) if label else None,
                             "values": [{"header": headers[i] if i < len(headers) else f"Column {i + 1}",
                                         "value": None if pd.isna(v) else str(v).strip()} for i, v in enumerate(vals)]})
            if rows:
                return rows
    raise ValueError("جدول تولید و فروش در فایل گزارش پیدا نشد.")


def find_monthly_report_file(report_dir: Path, symbol: str, tracing_no: str) -> Path | None:
    """Match both current symbol_tracingNo and older timestamp-suffixed files."""
    if not report_dir.exists():
        return None
    prefix = f"{safe_filename_part(symbol)}_{tracing_no}"
    candidates = []
    for path in report_dir.iterdir():
        if not path.is_file() or path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            continue
        if not path.name.startswith(prefix):
            continue
        remainder = path.name[len(prefix):]
        if remainder and not remainder.startswith("_") and not remainder.startswith("."):
            continue
        candidates.append(path)
    if not candidates:
        return None
    exact = [path for path in candidates if path.stem == prefix]
    return exact[0] if exact else max(candidates, key=lambda path: (path.stat().st_mtime, path.name))


def monthly_excel_summary_to_storage_rows(row: dict[str, Any]) -> list[dict[str, Any]]:
    """
    Fallback for old MonthlyActivity rows whose original HTML is unavailable.
    This stores all fields retained in Excel, but cannot recreate the original
    industry-specific Codal table.
    """
    values = []
    for header, cell_value in row.items():
        if cell_value is None:
            continue
        values.append({
            "header": str(header),
            "value": str(cell_value).strip(),
        })
    if not values:
        return []
    return [{
        "row_number": 1,
        "item_label": "Excel summary (original Codal table unavailable)",
        "normalized_label": "Excel summary",
        "values": values,
    }]


def import_workbook(
        excel_path: Path,
        report_dir: Path,
        initialize: bool = False,
        monthly_report_dir: Path = DEFAULT_MONTHLY_REPORT_DIR,
) -> dict[str, int]:
    if not excel_path.exists():
        raise FileNotFoundError(f"Excel file not found: {excel_path}")

    # create_all is idempotent: ensure schemas/tables exist on every import run.
    init_db()

    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    stats = {
        "companies": 0,
        "reports": 0,
        "files_found": 0,
        "matrices_saved": 0,
        "missing_files": 0,
        "parse_failures": 0,
        "already_populated": 0,
        "monthly_reports": 0,
        "monthly_files_found": 0,
        "monthly_tables_saved": 0,
        "monthly_missing_files": 0,
        "monthly_parse_failures": 0,
        "monthly_already_populated": 0,
    }

    try:
        if "All" not in wb.sheetnames or "FinancialStatement" not in wb.sheetnames:
            raise ValueError("Workbook must contain 'All' and 'FinancialStatement' sheets")

        all_ws = wb["All"]
        all_cols = header_map(all_ws)
        if "Symbol" not in all_cols:
            raise ValueError("Column 'Symbol' not found in sheet 'All'")

        # company_info: dict[str, dict[str, Any]] = {}
        # with SessionLocal() as session:
        #     try:
        #         for row_num in range(2, all_ws.max_row + 1):
        #             print(row_num)
        #             row = row_as_dict(all_ws, row_num, all_cols)
        #             symbol_value = value(row, "Symbol")
        #             if symbol_value is None or not str(symbol_value).strip():
        #                 continue
        #             symbol = normalize_text(symbol_value)
        #             company_name = value(row, "Company", "CompanyName", "نام شرکت")
        #             industry_group = value(row, "Group", "IndustryGroup", "گروه")
        #             company_info[symbol] = {
        #                 "company_name": str(company_name).strip() if company_name else None,
        #                 "industry_group": str(industry_group).strip() if industry_group else None,
        #             }
        #             upsert_company(
        #                 session,
        #                 symbol=symbol,
        #                 company_name=company_info[symbol]["company_name"],
        #                 industry_group=company_info[symbol]["industry_group"],
        #             )
        #             stats["companies"] += 1
        #         session.commit()
        #     except Exception:
        #         session.rollback()
        #         raise

        company_info: dict[str, dict[str, Any]] = {}

        # خواندن ترتیبی اطلاعات شیت به‌جای دسترسی مکرر با ws.cell()
        with SessionLocal() as session:
            try:
                for row_num, row_values in enumerate(
                        all_ws.iter_rows(min_row=2, values_only=True),
                        start=2
                ):
                    row = {
                        name: row_values[col - 1] if col - 1 < len(row_values) else None
                        for name, col in all_cols.items()
                    }

                    symbol_value = value(row, "Symbol")
                    if symbol_value is None or not str(symbol_value).strip():
                        continue

                    symbol = normalize_text(symbol_value)

                    company_name = value(row, "Company", "CompanyName", "نام شرکت")
                    industry_group = value(row, "Group", "IndustryGroup", "گروه")
                    isin = value(row, "ISIN", "Isin", "InternationalSecurityIdentificationNumber",
                                 "شناسه بین المللی", "کد ISIN")

                    company_info[symbol] = {
                        "company_name": str(company_name).strip() if company_name else None,
                        "industry_group": str(industry_group).strip() if industry_group else None,
                        "isin": str(isin).strip() if isin else None,
                    }

                    upsert_company(
                        session,
                        symbol=symbol,
                        company_name=company_info[symbol]["company_name"],
                        industry_group=company_info[symbol]["industry_group"],
                        isin=company_info[symbol]["isin"],
                    )

                    stats["companies"] += 1

                session.commit()

            except Exception:
                session.rollback()
                raise

        fs_ws = wb["FinancialStatement"]
        fs_cols = header_map(fs_ws)
        if "Symbol" not in fs_cols or "TracingNo" not in fs_cols:
            raise ValueError("Sheet 'FinancialStatement' must include Symbol and TracingNo columns")

        processed_tracings: set[str] = set()
        for row_num, row_values in enumerate(
                fs_ws.iter_rows(min_row=2, values_only=True),
                start=2
        ):
            print(f"fs: {row_num}")

            row = {
                name: row_values[col - 1] if col - 1 < len(row_values) else None
                for name, col in fs_cols.items()
            }

            symbol_value = value(row, "Symbol")
            tracing_no = normalize_tracing(value(row, "TracingNo"))
            if symbol_value is None or not tracing_no:
                continue

            symbol = normalize_text(symbol_value)
            if tracing_no in processed_tracings:
                continue
            processed_tracings.add(tracing_no)

            company_data = company_info.get(symbol, {})
            company_name = value(row, "Company", "CompanyName") or company_data.get("company_name")
            industry_group = value(row, "Group", "IndustryGroup", "گروه") or company_data.get("industry_group")
            isin = value(row, "ISIN", "Isin", "InternationalSecurityIdentificationNumber",
                         "شناسه بین المللی", "کد ISIN") or company_data.get("isin")

            file_path = find_report_file(report_dir, symbol, tracing_no)
            if file_path:
                stats["files_found"] += 1
            else:
                stats["missing_files"] += 1

            metadata = {
                "TracingNo": tracing_no,
                "ReportTitle": value(row, "Title", "ReportTitle", "Company"),
                "ReportDate": value(row, "ReportDate", "PublishDate", "Date", "تاریخ انتشار"),
                "Period": value(row, "Period", "PeriodMonths", "مدت"),
                "FiscalYearEnd": value(row, "FiscalYearEnd", "YearEnd", "سال مالی"),
                "PeriodEnd": value(row, "PeriodEnd", "PeriodEndDate", "EndDate", "FiscalYearEnd", "YearEnd"),
                "Consolidated": value(row, "Consolidated"),
                "Audited": value(row, "Audited"),
                "Amendment": value(row, "Amendment"),
                "ReportUrl": value(row, "ReportUrl", "ReportURL", "URL", "Url", "Link", "ReportLink", "لینک گزارش"),
                "DownloadedFilePath": str(file_path) if file_path else None,
                "SourceSheet": "FinancialStatement",
            }

            with SessionLocal() as session:
                try:
                    company = upsert_company(
                        session,
                        symbol=symbol,
                        company_name=str(company_name).strip() if company_name else None,
                        industry_group=str(industry_group).strip() if industry_group else None,
                        isin=str(isin).strip() if isin else None,
                    )
                    report = upsert_financial_report(session, company, metadata)

                    if file_path is not None:
                        storage_rows = None
                        try:
                            if report.income_statement_rows:
                                stats["already_populated"] += 1

                            # Keep HTML parsing errors separate from database errors.
                            _, income_df = find_income_statement_table(file_path)
                            storage_rows = dataframe_to_storage_rows(income_df)
                            if not storage_rows:
                                raise ValueError("جدول صورت سود و زیان خالی است.")
                        except Exception as exc:
                            stats["parse_failures"] += 1
                            print(f"[PARSE ERROR] {symbol} / {tracing_no}: {file_path.name} -> {exc}")

                        # Database errors must reach the outer handler so it can
                        # rollback and report the real failure (not PendingRollbackError).
                        if storage_rows is not None:
                            store_income_statement_rows(report, storage_rows, session)
                            stats["matrices_saved"] += 1

                    stats["reports"] += 1
                    session.commit()
                except Exception as exc:
                    session.rollback()
                    print(f"[DB ERROR] {symbol} / {tracing_no}: {exc}")
                    raise

        # Import every historical monthly report listed in Stocks.xlsx.
        if "MonthlyActivity" in wb.sheetnames:
            monthly_ws = wb["MonthlyActivity"]
            monthly_cols = header_map(monthly_ws)
            if "Symbol" not in monthly_cols or "TracingNo" not in monthly_cols:
                raise ValueError("Sheet 'MonthlyActivity' must include Symbol and TracingNo")
            processed_monthly: set[str] = set()
            for row_num, row_values in enumerate(monthly_ws.iter_rows(min_row=2, values_only=True), start=2):
                print(f"ma: {row_num}")
                row = {name: row_values[col - 1] if col - 1 < len(row_values) else None
                       for name, col in monthly_cols.items()}
                symbol_value = value(row, "Symbol")
                tracing_no = normalize_tracing(value(row, "TracingNo"))
                if symbol_value is None or not tracing_no or tracing_no in processed_monthly:
                    continue
                processed_monthly.add(tracing_no)
                symbol = normalize_text(symbol_value)
                company_data = company_info.get(symbol, {})
                company_name = value(row, "Company", "CompanyName") or company_data.get("company_name")
                industry_group = company_data.get("industry_group")
                file_path = find_monthly_report_file(monthly_report_dir, symbol, tracing_no)
                if file_path:
                    stats["monthly_files_found"] += 1
                else:
                    stats["monthly_missing_files"] += 1
                metadata = {
                    "TracingNo": tracing_no,
                    "ReportTitle": value(row, "ReportTitle", "Title"),
                    "PublishDate": value(row, "PublishDate", "ReportDate"),
                    "ReportUrl": value(row, "ReportUrl", "URL", "Link"),
                    "DownloadedFilePath": str(file_path) if file_path else None,
                    "SourceSheet": "MonthlyActivity",
                }
                with SessionLocal() as session:
                    try:
                        company = upsert_company(session, symbol,
                                                 company_name=str(company_name).strip() if company_name else None,
                                                 industry_group=industry_group)
                        monthly_report = upsert_monthly_activity_report(session, company, metadata)
                        if file_path:
                            try:
                                storage_rows = monthly_table_to_storage_rows(file_path)
                                store_monthly_activity_rows(monthly_report, storage_rows, session)
                                stats["monthly_tables_saved"] += 1
                            except Exception as exc:
                                stats["monthly_parse_failures"] += 1
                                print(f"[MONTHLY PARSE ERROR] {symbol} / {tracing_no}: {file_path.name} -> {exc}")
                        elif monthly_report.rows:
                            stats["monthly_already_populated"] += 1
                        else:
                            # Stocks.xlsx only keeps the extracted summary metrics.
                            # Store them as a fallback instead of losing old reports;
                            # the full Codal table is imported whenever its HTML exists.
                            fallback_rows = monthly_excel_summary_to_storage_rows(row)
                            if fallback_rows:
                                store_monthly_activity_rows(monthly_report, fallback_rows, session)
                                stats["monthly_tables_saved"] += 1
                        stats["monthly_reports"] += 1
                        session.commit()
                    except Exception as exc:
                        session.rollback()
                        print(f"[MONTHLY DB ERROR] {symbol} / {tracing_no}: {exc}")
                        raise
    finally:
        wb.close()

    return stats


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Import Codal summaries and existing full income-statement tables into SQL Server/PostgreSQL"
    )
    parser.add_argument("--excel", type=Path, default=DEFAULT_EXCEL, help="Path to Stocks.xlsx")

    parser.add_argument("--reports-dir", type=Path, default=DEFAULT_REPORT_DIR,
                        help="Folder containing downloaded Codal files")

    parser.add_argument("--init-db", action="store_true", help="Create schemas and tables before importing")

    parser.add_argument("--monthly-reports-dir", type=Path, default=DEFAULT_MONTHLY_REPORT_DIR,
                        help="Folder containing downloaded monthly Codal HTML files")

    args = parser.parse_args()

    stats = import_workbook(args.excel, args.reports_dir, initialize=args.init_db,
                            monthly_report_dir=args.monthly_reports_dir)

    print("\n========== IMPORT SUMMARY ==========")
    print(f"Company rows processed : {stats['companies']}")
    print(f"Report rows processed  : {stats['reports']}")
    print(f"Matching files found   : {stats['files_found']}")
    print(f"Full tables saved      : {stats['matrices_saved']}")
    print(f"Files missing          : {stats['missing_files']}")
    print(f"Parse failures         : {stats['parse_failures']}")
    print(f"Already populated      : {stats['already_populated']}")
    print(f"Monthly reports        : {stats['monthly_reports']}")
    print(f"Monthly files found    : {stats['monthly_files_found']}")
    print(f"Monthly tables saved   : {stats['monthly_tables_saved']}")
    print(f"Monthly files missing  : {stats['monthly_missing_files']}")
    print(f"Monthly parse failures : {stats['monthly_parse_failures']}")
    print("No Codal downloads were started.")


if __name__ == "__main__":
    main()
