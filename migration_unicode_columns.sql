-- Run this once on the existing SQL Server database InvestAgent.
-- These columns may contain Persian text/paths and must be Unicode.
ALTER TABLE tse.financial_report ALTER COLUMN report_date_text NVARCHAR(80) NULL;
ALTER TABLE tse.financial_report ALTER COLUMN fiscal_year_end NVARCHAR(30) NULL;
ALTER TABLE tse.financial_report ALTER COLUMN report_url NVARCHAR(MAX) NULL;
ALTER TABLE tse.financial_report ALTER COLUMN downloaded_file_path NVARCHAR(MAX) NULL;
