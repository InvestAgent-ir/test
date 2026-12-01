"""Create missing Codal database schemas and tables (safe to rerun)."""
from db import SessionLocal, ensure_tse_market, init_db

def main():
    init_db()
    with SessionLocal.begin() as session:
        market = ensure_tse_market(session)
        print(f"Market ready: {market.market_code} - {market.market_name}")
    print("Schemas and financial/monthly report tables are ready.")

if __name__ == "__main__":
    main()
