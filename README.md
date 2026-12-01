# TSE market database – initial pilot

## Contents
- `core.market`: shared directory of markets; seeds TSE (`TSE`).
- `tse.company`: listed companies/symbols. Unique key is market + symbol.
- `tse.financial_report`: Codal report metadata, keyed by `TracingNo`.
- `tse.income_statement_row`: flexible number of rows per report.
- `tse.income_statement_cell`: flexible number of columns per row, with raw and best-effort numeric values.
- `init_db.py`: creates schemas and missing tables, then seeds TSE.
- `import_excel.py`: imports symbols from `All`/`Stocks` and report metadata from `FinancialStatement`.

## SQL Server setup
1. Create an empty database (e.g. `MarketDashboard`) in SQL Server.
2. Install Microsoft ODBC Driver 18 for SQL Server.
3. Run `py -m venv .venv`, activate it, then `pip install -r requirements.txt`.
4. Copy `.env.example` to `.env` and set `DATABASE_URL` for your server/authentication.
5. Put `Stocks.xlsx` in this folder, or set `EXCEL_FILE` to its path.
6. Run `python init_db.py`, then `python import_excel.py`.

Example Windows integrated-auth URL:
`mssql+pyodbc://@localhost/MarketDashboard?driver=ODBC+Driver+18+for+SQL+Server&trusted_connection=yes&TrustServerCertificate=yes`

## PostgreSQL later
Set `DATABASE_URL=postgresql+psycopg://USER:PASSWORD@localhost:5432/market_dashboard` and run `python init_db.py`. This creates the schema in PostgreSQL; it does not migrate existing SQL Server data. A separate data migration is required.

## Full income-statement rows
`FinancialStatement` in the workbook contains selected summary fields, not every original row/cell. The importer does not fabricate missing rows. To store a parsed statement, call `store_income_statement_rows(report, rows, session)` from `db.py` after parsing the downloaded Codal report. Each row should look like:

```python
{
  "row_number": 1,
  "item_label": "درآمدهای عملیاتی",
  "values": {"دوره جاری": "1000000", "دوره قبل": "850000"}
}
```

Call it within `with SessionLocal.begin() as session:` after `upsert_company` and `upsert_financial_report`. It replaces all previously stored rows for that report, so only pass a complete parse. Integration with the existing `fs.py` parser is a separate next step; the current scripts do not yet alter `fs.py`.

## Notes
- `TracingNo` is assumed globally unique; verify this assumption against Codal before production.
- `Group` from Excel is imported as `industry_group`, not as a market.
- The schema initializer creates missing objects but does not migrate/alter existing table definitions. Use a migration tool such as Alembic for future schema changes.
- The schema design is database-neutral at the model level, but this first version targets SQL Server and PostgreSQL (not SQLite).
