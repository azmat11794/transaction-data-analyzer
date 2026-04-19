"""
Transaction Data Analyzer — Main Entry Point
=============================================
End-to-end pipeline: generate → ingest → SQL transform → Excel report
"""
import sys
from pathlib import Path

# Allow imports from src/
sys.path.insert(0, str(Path(__file__).parent))

from scripts.generate_data import generate_transactions
from src.pipeline import (
    load_to_db, run_query,
    REVENUE_BY_MONTH, REVENUE_BY_CATEGORY, REVENUE_BY_REGION,
    PAYMENT_METHOD_BREAKDOWN, TOP_CUSTOMERS, DISCREPANCY_REPORT,
)
from src.report_generator import generate_excel_report


def main():
    print("=" * 60)
    print("  Transaction Data Analyzer")
    print("=" * 60)

    # ── Step 1: Generate / load sample data ───────────────────
    print("\n[1/4] Generating sample transaction data...")
    df = generate_transactions(1000)
    Path("data").mkdir(exist_ok=True)
    df.to_csv("data/transactions.csv", index=False)
    print(f"      ✓ {len(df):,} transactions saved to data/transactions.csv")

    # ── Step 2: Load into SQLite ───────────────────────────────
    print("\n[2/4] Loading data into SQLite database...")
    n = load_to_db("data/transactions.csv")
    print(f"      ✓ {n:,} records loaded into data/transactions.db")

    # ── Step 3: Run SQL analytics queries ─────────────────────
    print("\n[3/4] Running SQL analytics queries...")
    monthly_df      = run_query(REVENUE_BY_MONTH)
    category_df     = run_query(REVENUE_BY_CATEGORY)
    region_df       = run_query(REVENUE_BY_REGION)
    payment_df      = run_query(PAYMENT_METHOD_BREAKDOWN)
    customers_df    = run_query(TOP_CUSTOMERS)
    discrepancy_df  = run_query(DISCREPANCY_REPORT)

    total_revenue = monthly_df["revenue"].sum()
    total_txn     = monthly_df["transaction_count"].sum()
    status_counts = run_query("SELECT status, COUNT(*) as cnt FROM transactions GROUP BY status")
    status_map    = dict(zip(status_counts["status"], status_counts["cnt"]))

    summary = {
        "total_txn":       int(total_txn),
        "total_revenue":   round(float(total_revenue), 2),
        "avg_order":       round(float(category_df["avg_value"].mean()), 2),
        "completion_rate": status_map.get("Completed", 0) / int(total_txn),
        "refund_rate":     status_map.get("Refunded",  0) / int(total_txn),
        "failed_rate":     status_map.get("Failed",    0) / int(total_txn),
        "unique_customers": int(run_query("SELECT COUNT(DISTINCT customer_id) as c FROM transactions WHERE customer_id IS NOT NULL")["c"][0]),
        "discrepancies":   int(discrepancy_df["count"].sum()),
    }

    print(f"      ✓ Monthly trends: {len(monthly_df)} months")
    print(f"      ✓ Categories: {len(category_df)}")
    print(f"      ✓ Regions: {len(region_df)}")
    print(f"      ✓ Discrepancies found: {summary['discrepancies']}")

    # ── Step 4: Generate Excel report ─────────────────────────
    print("\n[4/4] Generating Excel report...")
    report_path = generate_excel_report(
        summary, monthly_df, category_df, region_df,
        payment_df, customers_df, discrepancy_df,
    )
    print(f"      ✓ Report saved → {report_path}")

    print("\n" + "=" * 60)
    print(f"  ✅ Done!  Total Revenue: ${summary['total_revenue']:,.2f}")
    print(f"            Transactions:  {summary['total_txn']:,}")
    print(f"            Report:        {report_path}")
    print("=" * 60)


if __name__ == "__main__":
    main()
