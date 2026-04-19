"""SQL-based data pipeline using SQLite + Pandas."""
import sqlite3
import pandas as pd
from pathlib import Path


DB_PATH = "data/transactions.db"


def load_to_db(csv_path: str = "data/transactions.csv") -> int:
    """Ingest CSV → SQLite database."""
    df = pd.read_csv(csv_path, parse_dates=["date"])
    Path(DB_PATH).parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    df.to_sql("transactions", conn, if_exists="replace", index=False)
    conn.close()
    return len(df)


def run_query(sql: str) -> pd.DataFrame:
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql_query(sql, conn)
    conn.close()
    return df


# ── SQL Queries ────────────────────────────────────────────────────────────────

REVENUE_BY_MONTH = """
SELECT
    strftime('%Y-%m', date) AS month,
    COUNT(*) AS transaction_count,
    ROUND(SUM(CASE WHEN status='Completed' THEN net_amount ELSE 0 END), 2) AS revenue,
    ROUND(AVG(CASE WHEN status='Completed' THEN net_amount END), 2) AS avg_order_value,
    SUM(CASE WHEN status='Refunded' THEN 1 ELSE 0 END) AS refunds,
    SUM(CASE WHEN status='Failed' THEN 1 ELSE 0 END) AS failed
FROM transactions
GROUP BY month
ORDER BY month
"""

REVENUE_BY_CATEGORY = """
SELECT
    category,
    COUNT(*) AS transactions,
    ROUND(SUM(CASE WHEN status='Completed' THEN net_amount ELSE 0 END), 2) AS revenue,
    ROUND(AVG(CASE WHEN status='Completed' THEN net_amount END), 2) AS avg_value,
    ROUND(100.0 * SUM(CASE WHEN status='Completed' THEN 1 ELSE 0 END) / COUNT(*), 1) AS completion_rate_pct
FROM transactions
GROUP BY category
ORDER BY revenue DESC
"""

REVENUE_BY_REGION = """
SELECT
    region,
    COUNT(*) AS transactions,
    ROUND(SUM(CASE WHEN status='Completed' THEN net_amount ELSE 0 END), 2) AS revenue,
    ROUND(AVG(discount_pct), 2) AS avg_discount_pct
FROM transactions
GROUP BY region
ORDER BY revenue DESC
"""

PAYMENT_METHOD_BREAKDOWN = """
SELECT
    payment_method,
    COUNT(*) AS usage_count,
    ROUND(100.0 * COUNT(*) / (SELECT COUNT(*) FROM transactions), 1) AS usage_pct,
    ROUND(SUM(CASE WHEN status='Completed' THEN net_amount ELSE 0 END), 2) AS revenue
FROM transactions
GROUP BY payment_method
ORDER BY revenue DESC
"""

TOP_CUSTOMERS = """
SELECT
    customer_id,
    COUNT(*) AS orders,
    ROUND(SUM(net_amount), 2) AS lifetime_value,
    ROUND(AVG(net_amount), 2) AS avg_order
FROM transactions
WHERE status='Completed' AND customer_id IS NOT NULL
GROUP BY customer_id
ORDER BY lifetime_value DESC
LIMIT 20
"""

DISCREPANCY_REPORT = """
SELECT
    'Duplicate Transaction IDs' AS issue_type,
    COUNT(*) AS count,
    'Same transaction_id appears more than once' AS description
FROM (
    SELECT transaction_id FROM transactions
    GROUP BY transaction_id HAVING COUNT(*) > 1
)
UNION ALL
SELECT
    'Negative Amount',
    COUNT(*),
    'Transactions with amount < 0'
FROM transactions WHERE amount < 0
UNION ALL
SELECT
    'Missing Customer ID',
    COUNT(*),
    'Transactions with NULL customer_id'
FROM transactions WHERE customer_id IS NULL
UNION ALL
SELECT
    'Zero Amount Completed',
    COUNT(*),
    'Completed transactions with zero net_amount'
FROM transactions WHERE status='Completed' AND net_amount = 0
UNION ALL
SELECT
    'Excessive Discount (>50%)',
    COUNT(*),
    'Transactions where discount exceeds 50%'
FROM transactions WHERE discount_pct > 50
"""
