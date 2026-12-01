"""Portable SQLAlchemy models for SQL Server and PostgreSQL."""
from __future__ import annotations
import os
import re
from datetime import datetime
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable, Mapping
from dotenv import load_dotenv
from sqlalchemy import Boolean, DateTime, ForeignKey, Index, Integer, Numeric, String, Text, UniqueConstraint, create_engine, select, text, Unicode, UnicodeText
from sqlalchemy.engine import Engine
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, relationship, sessionmaker

load_dotenv()
def get_database_url() -> str:
    url = os.getenv("DATABASE_URL", "").strip()
    if not url:
        raise RuntimeError("DATABASE_URL is missing; copy .env.example to .env and configure it.")
    return url

def make_engine(url: str | None = None, echo: bool = False) -> Engine:
    return create_engine(url or get_database_url(), echo=echo, pool_pre_ping=True)

engine = make_engine()
SessionLocal = sessionmaker(bind=engine, expire_on_commit=False)
class Base(DeclarativeBase): pass

class Market(Base):
    __tablename__ = "market"
    __table_args__ = {"schema": "core"}
    market_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    market_code: Mapped[str] = mapped_column(String(30), unique=True, nullable=False)
    market_name: Mapped[str] = mapped_column(Unicode(150), nullable=False)
    market_type: Mapped[str] = mapped_column(String(40), nullable=False)
    country_code: Mapped[str | None] = mapped_column(String(3))
    currency_code: Mapped[str | None] = mapped_column(String(10))
    description: Mapped[str | None] = mapped_column(UnicodeText)
    is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, nullable=False)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    companies: Mapped[list["Company"]] = relationship(back_populates="market")

class Company(Base):
    __tablename__ = "company"
    __table_args__ = (UniqueConstraint("market_id", "symbol", name="uq_tse_company_market_symbol"), Index("ix_tse_company_symbol", "symbol"), {"schema": "tse"})
    company_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    market_id: Mapped[int] = mapped_column(ForeignKey("core.market.market_id"), nullable=False)
    symbol: Mapped[str] = mapped_column(Unicode(80), nullable=False)
    company_name: Mapped[str | None] = mapped_column(Unicode(300))
    industry_group: Mapped[str | None] = mapped_column(Unicode(200))
    isin: Mapped[str | None] = mapped_column(String(30))
    instrument_type: Mapped[str] = mapped_column(String(40), default="stock", nullable=False)
    is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, nullable=False)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    market: Mapped[Market] = relationship(back_populates="companies")
    reports: Mapped[list["FinancialReport"]] = relationship(back_populates="company")

class FinancialReport(Base):
    __tablename__ = "financial_report"
    __table_args__ = (UniqueConstraint("tracing_no", name="uq_tse_financial_report_tracing_no"), Index("ix_tse_report_company_period", "company_id", "period_end"), {"schema": "tse"})
    report_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    company_id: Mapped[int] = mapped_column(ForeignKey("tse.company.company_id"), nullable=False)
    tracing_no: Mapped[str] = mapped_column(String(80), nullable=False)
    report_type: Mapped[str] = mapped_column(String(60), default="income_statement", nullable=False)
    report_title: Mapped[str | None] = mapped_column(Unicode(500))
    report_date: Mapped[datetime | None] = mapped_column(DateTime)
    report_date_text: Mapped[str | None] = mapped_column(Unicode(80))
    period_end: Mapped[datetime | None] = mapped_column(DateTime)
    period_months: Mapped[int | None] = mapped_column(Integer)
    fiscal_year_end: Mapped[str | None] = mapped_column(Unicode(30))
    consolidated: Mapped[bool | None] = mapped_column(Boolean)
    audited: Mapped[bool | None] = mapped_column(Boolean)
    amendment: Mapped[bool | None] = mapped_column(Boolean)
    report_url: Mapped[str | None] = mapped_column(UnicodeText)
    downloaded_file_path: Mapped[str | None] = mapped_column(UnicodeText)
    source_sheet: Mapped[str | None] = mapped_column(String(80))
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, nullable=False)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    company: Mapped[Company] = relationship(back_populates="reports")
    income_statement_rows: Mapped[list["IncomeStatementRow"]] = relationship(back_populates="report", cascade="all, delete-orphan")

class IncomeStatementRow(Base):
    __tablename__ = "income_statement_row"
    __table_args__ = (UniqueConstraint("report_id", "row_number", name="uq_tse_income_statement_row_number"), Index("ix_tse_income_statement_row_label", "normalized_label"), {"schema": "tse"})
    row_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    report_id: Mapped[int] = mapped_column(ForeignKey("tse.financial_report.report_id"), nullable=False)
    row_number: Mapped[int] = mapped_column(Integer, nullable=False)
    item_label: Mapped[str | None] = mapped_column(Unicode(500))
    normalized_label: Mapped[str | None] = mapped_column(Unicode(500))
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, nullable=False)
    report: Mapped[FinancialReport] = relationship(back_populates="income_statement_rows")
    cells: Mapped[list["IncomeStatementCell"]] = relationship(back_populates="row", cascade="all, delete-orphan")

class IncomeStatementCell(Base):
    __tablename__ = "income_statement_cell"
    __table_args__ = (UniqueConstraint("row_id", "column_index", name="uq_tse_income_statement_cell_col"), Index("ix_tse_income_statement_cell_header", "column_header"), {"schema": "tse"})
    cell_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    row_id: Mapped[int] = mapped_column(ForeignKey("tse.income_statement_row.row_id"), nullable=False)
    column_index: Mapped[int] = mapped_column(Integer, nullable=False)
    column_header: Mapped[str | None] = mapped_column(Unicode(500))
    raw_value: Mapped[str | None] = mapped_column(UnicodeText)
    numeric_value: Mapped[Decimal | None] = mapped_column(Numeric(38, 8))
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, nullable=False)
    row: Mapped[IncomeStatementRow] = relationship(back_populates="cells")


class MonthlyActivityReport(Base):
    """Monthly Codal report metadata, stored separately from financial statements."""
    __tablename__ = "monthly_activity_report"
    __table_args__ = (UniqueConstraint("tracing_no", name="uq_tse_monthly_activity_tracing_no"), Index("ix_tse_monthly_company_date", "company_id", "publish_date"), {"schema": "tse"})
    monthly_report_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    company_id: Mapped[int] = mapped_column(ForeignKey("tse.company.company_id"), nullable=False)
    tracing_no: Mapped[str] = mapped_column(String(80), nullable=False)
    report_title: Mapped[str | None] = mapped_column(Unicode(500))
    publish_date: Mapped[datetime | None] = mapped_column(DateTime)
    publish_date_text: Mapped[str | None] = mapped_column(Unicode(80))
    report_url: Mapped[str | None] = mapped_column(UnicodeText)
    downloaded_file_path: Mapped[str | None] = mapped_column(UnicodeText)
    source_sheet: Mapped[str | None] = mapped_column(String(80), default="MonthlyActivity")
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, nullable=False)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    rows: Mapped[list["MonthlyActivityRow"]] = relationship(back_populates="report", cascade="all, delete-orphan")

class MonthlyActivityRow(Base):
    __tablename__ = "monthly_activity_row"
    __table_args__ = (UniqueConstraint("monthly_report_id", "row_number", name="uq_tse_monthly_activity_row_no"), Index("ix_tse_monthly_activity_row_label", "normalized_label"), {"schema": "tse"})
    row_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    monthly_report_id: Mapped[int] = mapped_column(ForeignKey("tse.monthly_activity_report.monthly_report_id"), nullable=False)
    row_number: Mapped[int] = mapped_column(Integer, nullable=False)
    item_label: Mapped[str | None] = mapped_column(Unicode(500))
    normalized_label: Mapped[str | None] = mapped_column(Unicode(500))
    row_key: Mapped[str | None] = mapped_column(String(120), index=True)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, nullable=False)
    report: Mapped[MonthlyActivityReport] = relationship(back_populates="rows")
    cells: Mapped[list["MonthlyActivityCell"]] = relationship(back_populates="row", cascade="all, delete-orphan")

class MonthlyActivityCell(Base):
    __tablename__ = "monthly_activity_cell"
    __table_args__ = (UniqueConstraint("row_id", "column_index", name="uq_tse_monthly_activity_cell_col"), Index("ix_tse_monthly_activity_cell_header", "column_header"), {"schema": "tse"})
    cell_id: Mapped[int] = mapped_column(Integer, primary_key=True)
    row_id: Mapped[int] = mapped_column(ForeignKey("tse.monthly_activity_row.row_id"), nullable=False)
    column_index: Mapped[int] = mapped_column(Integer, nullable=False)
    column_header: Mapped[str | None] = mapped_column(Unicode(500))
    cell_key: Mapped[str | None] = mapped_column(String(120), index=True)
    raw_value: Mapped[str | None] = mapped_column(UnicodeText)
    numeric_value: Mapped[Decimal | None] = mapped_column(Numeric(38, 8))
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, nullable=False)
    row: Mapped[MonthlyActivityRow] = relationship(back_populates="cells")


def init_db(db_engine: Engine | None = None) -> None:
    """Create required schemas and all missing tables; existing data is untouched."""
    target = db_engine or engine
    dialect = target.dialect.name
    if dialect == "postgresql":
        with target.begin() as conn:
            conn.execute(text("CREATE SCHEMA IF NOT EXISTS core"))
            conn.execute(text("CREATE SCHEMA IF NOT EXISTS tse"))
    elif dialect == "mssql":
        with target.begin() as conn:
            conn.execute(text("IF SCHEMA_ID(N'core') IS NULL EXEC(N'CREATE SCHEMA core')"))
            conn.execute(text("IF SCHEMA_ID(N'tse') IS NULL EXEC(N'CREATE SCHEMA tse')"))
    else:
        raise RuntimeError(f"Unsupported database dialect: {dialect}; use SQL Server or PostgreSQL.")
    Base.metadata.create_all(target)
    # Additive migration for databases created by the previous script version.
    from sqlalchemy import inspect
    inspector = inspect(target)
    additions = {"monthly_activity_row": "row_key", "monthly_activity_cell": "cell_key"}
    with target.begin() as conn:
        for table_name, column_name in additions.items():
            existing = {c["name"].lower() for c in inspector.get_columns(table_name, schema="tse")}
            if column_name not in existing:
                if dialect == "mssql":
                    conn.execute(text(f"ALTER TABLE tse.{table_name} ADD {column_name} VARCHAR(120) NULL"))
                else:
                    conn.execute(text(f"ALTER TABLE tse.{table_name} ADD COLUMN {column_name} VARCHAR(120) NULL"))

def clean_text(value: Any) -> str | None:
    if value is None:
        return None
    try:
        if value != value:  # NaN
            return None
    except Exception:
        pass
    s = str(value).replace("\u200c", " ").replace("\u200f", "").replace("\u200e", "").strip()
    return s or None


_DIGIT_TRANSLATION = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩",
    "01234567890123456789",
)


def to_decimal(value: Any) -> Decimal | None:
    """Parse numeric values from Codal, including Persian digits and accounting negatives."""
    if value is None:
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, bool):
        return Decimal(int(value))
    if isinstance(value, (int, float)):
        try:
            return Decimal(str(value))
        except InvalidOperation:
            return None

    s = str(value).strip()
    if not s or s.lower() in {"nan", "none", "null", "-", "—", "–"}:
        return None

    s = s.translate(_DIGIT_TRANSLATION)
    s = (s.replace(",", "")
           .replace("٬", "")
           .replace("٫", ".")
           .replace("\u00a0", "")
           .replace(" ", "")
           .replace("−", "-")
           .replace("﹣", "-")
           .replace("－", "-")
           .replace("٪", "")
           .replace("%", ""))

    negative_by_parentheses = s.startswith("(") and s.endswith(")")
    if negative_by_parentheses:
        s = s[1:-1]

    # Codal may use a trailing minus in some exports.
    if s.endswith("-") and not s.startswith("-"):
        s = "-" + s[:-1]

    try:
        number = Decimal(s)
        return -abs(number) if negative_by_parentheses else number
    except (InvalidOperation, ValueError):
        return None


def parse_codal_datetime(value: Any) -> datetime | None:
    """Parse Gregorian dates and Jalali dates (e.g. 1405/04/30 15:48:42)."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value
    from datetime import date
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())

    s = clean_text(value)
    if not s:
        return None
    s = s.translate(_DIGIT_TRANSLATION).replace("-", "/")
    match = re.search(
        r"(?P<y>\d{4})/(?P<m>\d{1,2})/(?P<d>\d{1,2})"
        r"(?:[ T]+(?P<h>\d{1,2}):(?P<mi>\d{1,2})(?::(?P<se>\d{1,2}))?)?",
        s,
    )
    if not match:
        return None

    y, m, d = (int(match.group(k)) for k in ("y", "m", "d"))
    h = int(match.group("h") or 0)
    mi = int(match.group("mi") or 0)
    sec = int(match.group("se") or 0)

    if 1300 <= y <= 1600:
        # Jalali to Gregorian conversion; no third-party package required.
        jy = y + 1595
        days = -355668 + 365 * jy + (jy // 33) * 8 + ((jy % 33 + 3) // 4) + d
        days += (m - 1) * 31 if m <= 6 else (m - 7) * 30 + 186
        gy = 400 * (days // 146097)
        days %= 146097
        if days > 36524:
            gy += 100 * ((days - 1) // 36524)
            days = (days - 1) % 36524
            if days >= 365:
                days += 1
        gy += 4 * (days // 1461)
        days %= 1461
        if days > 365:
            gy += (days - 1) // 365
            days = (days - 1) % 365
        gd = days + 1
        month_days = [31, 29 if (gy % 4 == 0 and (gy % 100 != 0 or gy % 400 == 0)) else 28,
                      31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
        gm = 1
        while gm <= 12 and gd > month_days[gm - 1]:
            gd -= month_days[gm - 1]
            gm += 1
        y, m, d = gy, gm, gd

    try:
        return datetime(y, m, d, h, mi, sec)
    except ValueError:
        return None

def ensure_tse_market(session) -> Market:
    market = session.scalar(select(Market).where(Market.market_code == "TSE"))
    if market is None:
        market = Market(market_code="TSE", market_name="بورس اوراق بهادار تهران", market_type="stock_exchange", country_code="IRN", currency_code="IRR", description="بازار سهام ایران؛ پایلوت داده‌های کدال")
        session.add(market); session.flush()
    return market

def upsert_company(session, symbol: str, company_name: str | None = None, industry_group: str | None = None, isin: str | None = None) -> Company:
    symbol = (symbol or "").strip()
    if not symbol: raise ValueError("symbol cannot be empty")
    market = ensure_tse_market(session)
    company = session.scalar(select(Company).where(Company.market_id == market.market_id, Company.symbol == symbol))
    if company is None:
        company = Company(market_id=market.market_id, symbol=symbol); session.add(company)
    if company_name: company.company_name = company_name
    if industry_group: company.industry_group = industry_group
    if isin: company.isin = isin
    company.is_active = True
    session.flush()
    return company

def upsert_financial_report(session, company: Company, metadata: Mapping[str, Any], report_type: str = "income_statement") -> FinancialReport:
    tracing = clean_text(metadata.get("TracingNo") or metadata.get("tracing_no"))
    if not tracing: raise ValueError("TracingNo is required")
    report = session.scalar(select(FinancialReport).where(FinancialReport.tracing_no == tracing))
    if report is None:
        report = FinancialReport(company_id=company.company_id, tracing_no=tracing); session.add(report)
    report.company_id = company.company_id
    report.report_type = report_type
    report.report_title = clean_text(metadata.get("ReportTitle") or metadata.get("Company"))
    report.report_date_text = clean_text(metadata.get("ReportDate"))
    report.report_date = parse_codal_datetime(metadata.get("ReportDate"))
    period_end_value = metadata.get("PeriodEnd") or metadata.get("FiscalYearEnd")
    report.period_end = parse_codal_datetime(period_end_value)
    period_value = clean_text(metadata.get("Period")) or ""
    period_digits = "".join(ch for ch in period_value.translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")) if ch.isdigit())
    report.period_months = int(period_digits) if period_digits else None
    report.fiscal_year_end = clean_text(metadata.get("FiscalYearEnd"))
    for attr, key in (("consolidated", "Consolidated"), ("audited", "Audited"), ("amendment", "Amendment")):
        val = metadata.get(key)
        setattr(report, attr, val if isinstance(val, bool) else None)
    report.report_url = clean_text(metadata.get("ReportUrl"))
    report.downloaded_file_path = clean_text(metadata.get("DownloadedFilePath"))
    report.source_sheet = clean_text(metadata.get("SourceSheet"))
    session.flush()
    return report

def store_income_statement_rows(report: FinancialReport, rows: Iterable[Mapping[str, Any]], session) -> None:
    """Reliably replace statement rows using SQL Server-friendly sequential inserts."""
    items = list(rows)
    if not items:
        raise ValueError("Cannot replace an income statement with an empty dataset.")

    # Delete old rows only after a complete, non-empty replacement has been parsed.
    report.income_statement_rows.clear()
    session.flush()

    for pos, item in enumerate(items, 1):
        label = clean_text(item.get("item_label") or item.get("label"))
        row = IncomeStatementRow(
            report_id=report.report_id,
            row_number=int(item.get("row_number") or pos),
            item_label=label,
            normalized_label=clean_text(item.get("normalized_label")) or label,
        )
        session.add(row)
        # Obtain row_id before inserting its cells. This avoids SQL Server batch
        # INSERT/OUTPUT behavior that can vary by SQLAlchemy/pyodbc versions.
        session.flush()

        values = item.get("values") or {}
        pairs = (
            list(values.items())
            if isinstance(values, Mapping)
            else [
                ((v.get("header") or f"Column {i}"), v.get("value"))
                if isinstance(v, Mapping)
                else (f"Column {i}", v)
                for i, v in enumerate(values, 1)
            ]
        )

        for col_idx, (header, cell_value) in enumerate(pairs, 1):
            session.add(
                IncomeStatementCell(
                    row_id=row.row_id,
                    column_index=col_idx,
                    column_header=clean_text(header),
                    raw_value=clean_text(cell_value),
                    numeric_value=to_decimal(cell_value),
                )
            )

    # Flush all cell inserts together; rows have already been inserted safely.
    session.flush()


def upsert_monthly_activity_report(session, company: Company, metadata: Mapping[str, Any]) -> MonthlyActivityReport:
    tracing = clean_text(metadata.get("TracingNo") or metadata.get("tracing_no"))
    if not tracing:
        raise ValueError("TracingNo is required for monthly activity report")
    report = session.scalar(select(MonthlyActivityReport).where(MonthlyActivityReport.tracing_no == tracing))
    if report is None:
        report = MonthlyActivityReport(company_id=company.company_id, tracing_no=tracing)
        session.add(report)
    report.company_id = company.company_id
    report.report_title = clean_text(metadata.get("ReportTitle") or metadata.get("Title"))
    report.publish_date_text = clean_text(metadata.get("PublishDate") or metadata.get("ReportDate"))
    report.publish_date = parse_codal_datetime(report.publish_date_text)
    report.report_url = clean_text(metadata.get("ReportUrl") or metadata.get("URL"))
    report.downloaded_file_path = clean_text(metadata.get("DownloadedFilePath"))
    report.source_sheet = clean_text(metadata.get("SourceSheet")) or "MonthlyActivity"
    session.flush()
    return report


def monthly_row_key(label: Any) -> str | None:
    """Return a stable English key for aggregate rows; omit product/detail rows."""
    text_value = clean_text(label)
    if not text_value:
        return None
    compact = re.sub(r"\s+", "", text_value.replace("ي", "ی").replace("ك", "ک").replace("‌", " "))
    if not any(token in compact for token in ("جمع", "مجموع", "کل")):
        return None
    if "فروشداخلی" in compact: return "DomesticSalesTotal"
    if "فروشصادراتی" in compact: return "ExportSalesTotal"
    if "ارائهخدمات" in compact: return "ServiceRevenueTotal"
    if "برگشتازفروش" in compact: return "SalesReturnsTotal"
    if compact in {"جمع", "جمعکل", "مجموع", "مجموعکل", "کل"} or compact.endswith("جمعکل"): return "Total"
    if "تولید" in compact: return "ProductionTotal"
    if "فروش" in compact: return "SalesTotal"
    if "درآمد" in compact: return "RevenueTotal"
    return "Total"


def monthly_cell_key(header: Any) -> str | None:
    """Map Persian multi-level/date-varying headers to stable English metric keys."""
    value = clean_text(header)
    if not value: return None
    normalized = value.replace("ي", "ی").replace("ك", "ک").replace("‌", " ")
    normalized = re.sub(r"\d{4}[/\-]\d{1,2}[/\-]\d{1,2}", " ", normalized)
    compact = re.sub(r"[^آ-یa-zA-Z0-9]", "", normalized).lower()
    if any(x in compact for x in ("ازابتدایسال", "سالمالی")): period = "YearToDate"
    elif any(x in compact for x in ("سالقبل", "دورهقبل")): period = "PriorPeriod"
    else: period = "PreviousMonth"
    metric_map = [
        (("مبلغتولید",), "ProductionAmount"),
        (("تعدادتولید", "مقدارتولید", "تولید"), "ProductionQuantity"),
        (("تعدادفروش", "مقدارفروش"), "SalesQuantity"),
        (("مبلغفروش", "فروشریالی", "درآمدفروش"), "SalesAmount"),
        (("نرخفروش", "نرخ"), "SalesRate"),
        (("تعداد",), "Quantity"), (("مبلغ", "درآمد"), "Amount"),
    ]
    metric = next((key for tokens, key in metric_map if any(token in compact for token in tokens)), None)
    return f"{period}{metric}" if metric else None


def store_monthly_activity_rows(report: MonthlyActivityReport, rows: Iterable[Mapping[str, Any]], session) -> None:
    """Persist aggregate rows only, preserving original labels and English canonical keys."""
    items = []
    for item in rows:
        label = item.get("item_label") or item.get("label")
        key = monthly_row_key(label)
        if key:
            items.append((item, key))
    if not items:
        raise ValueError("No aggregate rows (e.g. جمع فروش داخلی/جمع فروش صادراتی/جمع کل) found in monthly report")
    report.rows.clear()
    session.flush()
    for pos, (item, key) in enumerate(items, 1):
        row = MonthlyActivityRow(
            monthly_report_id=report.monthly_report_id,
            row_number=int(item.get("row_number") or pos),
            item_label=clean_text(item.get("item_label") or item.get("label")),
            normalized_label=clean_text(item.get("normalized_label") or item.get("item_label") or item.get("label")),
            row_key=key,
        )
        session.add(row)
        session.flush()
        values = item.get("values") or []
        pairs = list(values.items()) if isinstance(values, Mapping) else [
            ((v.get("header") or f"Column {i}"), v.get("value")) if isinstance(v, Mapping) else (f"Column {i}", v)
            for i, v in enumerate(values, 1)
        ]
        for col_idx, (header, cell_value) in enumerate(pairs, 1):
            session.add(MonthlyActivityCell(
                row_id=row.row_id, column_index=col_idx,
                column_header=clean_text(header), cell_key=monthly_cell_key(header),
                raw_value=clean_text(cell_value), numeric_value=to_decimal(cell_value),
            ))
    session.flush()
