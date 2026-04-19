"""Generate professional Excel reports from analyzed transaction data."""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from datetime import datetime
from pathlib import Path


# ── Color Palette ──────────────────────────────────────────────────────────────
DARK_BLUE   = "1F3864"
MED_BLUE    = "2F5496"
LIGHT_BLUE  = "BDD7EE"
ACCENT      = "ED7D31"
SUCCESS     = "70AD47"
WARNING     = "FFC000"
DANGER      = "FF0000"
WHITE       = "FFFFFF"
LIGHT_GRAY  = "F2F2F2"
DARK_GRAY   = "595959"


def _border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)


def _header_cell(ws, row, col, value, bg=DARK_BLUE, fg=WHITE, bold=True, size=11, wrap=False):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(bold=bold, color=fg, size=size, name="Arial")
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
    cell.border = _border()
    return cell


def _data_cell(ws, row, col, value, fmt=None, bold=False, bg=None, align="right"):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name="Arial", size=10, bold=bold)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.border = _border("thin")
    if fmt:
        cell.number_format = fmt
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    return cell


def _set_col_widths(ws, widths: dict):
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width


def _title_block(ws, title: str, subtitle: str = ""):
    ws.merge_cells("A1:J1")
    cell = ws["A1"]
    cell.value = title
    cell.font = Font(bold=True, size=16, color=WHITE, name="Arial")
    cell.fill = PatternFill("solid", fgColor=DARK_BLUE)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36
    if subtitle:
        ws.merge_cells("A2:J2")
        sub = ws["A2"]
        sub.value = subtitle
        sub.font = Font(italic=True, size=10, color=DARK_GRAY, name="Arial")
        sub.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        sub.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20


# ── Sheet Builders ─────────────────────────────────────────────────────────────

def build_summary_sheet(ws, summary: dict):
    _title_block(ws, "📊 Executive Summary", f"Generated: {datetime.now().strftime('%B %d, %Y %H:%M')}")

    kpis = [
        ("Total Transactions",    summary["total_txn"],       "#,##0",         DARK_BLUE),
        ("Total Revenue (USD)",   summary["total_revenue"],   '"$"#,##0.00',   SUCCESS),
        ("Avg Order Value",       summary["avg_order"],       '"$"#,##0.00',   MED_BLUE),
        ("Completion Rate",       summary["completion_rate"], '0.0%',          SUCCESS),
        ("Refund Rate",           summary["refund_rate"],     '0.0%',          WARNING),
        ("Failed Rate",           summary["failed_rate"],     '0.0%',          DANGER),
        ("Unique Customers",      summary["unique_customers"], "#,##0",         MED_BLUE),
        ("Discrepancies Found",   summary["discrepancies"],   "#,##0",         WARNING),
    ]

    ws.merge_cells("A4:B4")
    ws["A4"].value = "KEY PERFORMANCE INDICATORS"
    ws["A4"].font = Font(bold=True, size=11, color=WHITE, name="Arial")
    ws["A4"].fill = PatternFill("solid", fgColor=MED_BLUE)
    ws["A4"].alignment = Alignment(horizontal="center")

    for i, (label, value, fmt, color) in enumerate(kpis, start=5):
        row = i
        lbl = ws.cell(row=row, column=1, value=label)
        lbl.font = Font(bold=True, name="Arial", size=10)
        lbl.fill = PatternFill("solid", fgColor=LIGHT_GRAY)
        lbl.border = _border()
        lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        val = ws.cell(row=row, column=2, value=value)
        val.number_format = fmt
        val.font = Font(bold=True, name="Arial", size=11, color=color)
        val.fill = PatternFill("solid", fgColor="FAFAFA")
        val.border = _border()
        val.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[row].height = 22

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 20

    # Notes
    note_row = 15
    ws.merge_cells(f"A{note_row}:B{note_row}")
    note = ws.cell(row=note_row, column=1, value="ℹ️  See individual sheets for detailed breakdowns and charts.")
    note.font = Font(italic=True, size=9, color=DARK_GRAY, name="Arial")
    note.alignment = Alignment(horizontal="center")


def build_monthly_sheet(ws, df: pd.DataFrame):
    _title_block(ws, "📈 Monthly Revenue Trends", "Revenue, transaction count & order value by month")
    headers = ["Month", "Transactions", "Revenue (USD)", "Avg Order Value", "Refunds", "Failed", "MoM Growth"]
    for col, h in enumerate(headers, 1):
        _header_cell(ws, 4, col, h, wrap=True)
    ws.row_dimensions[4].height = 30

    df = df.copy()
    for r, row in enumerate(df.itertuples(index=False), start=5):
        bg = LIGHT_GRAY if (r % 2 == 0) else WHITE
        _data_cell(ws, r, 1, row.month,             align="center", bg=bg)
        _data_cell(ws, r, 2, row.transaction_count, fmt="#,##0",          bg=bg)
        _data_cell(ws, r, 3, row.revenue,            fmt='"$"#,##0.00',   bg=bg)
        _data_cell(ws, r, 4, row.avg_order_value,    fmt='"$"#,##0.00',   bg=bg)
        _data_cell(ws, r, 5, row.refunds,            fmt="#,##0",          bg=bg)
        _data_cell(ws, r, 6, row.failed,             fmt="#,##0",          bg=bg)
        # MoM growth formula
        if r > 5:
            cell = ws.cell(row=r, column=7, value=f"=(C{r}-C{r-1})/C{r-1}")
            cell.number_format = "0.0%"
            cell.font = Font(name="Arial", size=10)
            cell.border = _border()
            cell.fill = PatternFill("solid", fgColor=bg)
        else:
            _data_cell(ws, r, 7, "—", align="center", bg=bg)

    _set_col_widths(ws, {"A": 14, "B": 16, "C": 18, "D": 18, "E": 12, "F": 12, "G": 14})

    # Line chart
    last_row = 4 + len(df)
    chart = LineChart()
    chart.title = "Monthly Revenue Trend"
    chart.style = 10
    chart.y_axis.title = "Revenue (USD)"
    chart.x_axis.title = "Month"
    chart.width = 20
    chart.height = 12

    rev_data = Reference(ws, min_col=3, min_row=4, max_row=last_row)
    months = Reference(ws, min_col=1, min_row=5, max_row=last_row)
    chart.add_data(rev_data, titles_from_data=True)
    chart.set_categories(months)
    chart.series[0].graphicalProperties.line.solidFill = ACCENT
    chart.series[0].graphicalProperties.line.width = 25000
    ws.add_chart(chart, f"I4")


def build_category_sheet(ws, df: pd.DataFrame):
    _title_block(ws, "🏷️ Revenue by Category", "Performance breakdown across product/service categories")
    headers = ["Category", "Transactions", "Revenue (USD)", "Avg Value", "Completion Rate"]
    for col, h in enumerate(headers, 1):
        _header_cell(ws, 4, col, h, wrap=True)

    total_rev = df["revenue"].sum()
    for r, row in enumerate(df.itertuples(index=False), start=5):
        bg = LIGHT_GRAY if (r % 2 == 0) else WHITE
        _data_cell(ws, r, 1, row.category,           align="left",  bg=bg)
        _data_cell(ws, r, 2, row.transactions,        fmt="#,##0",          bg=bg)
        _data_cell(ws, r, 3, row.revenue,             fmt='"$"#,##0.00',   bg=bg)
        _data_cell(ws, r, 4, row.avg_value,           fmt='"$"#,##0.00',   bg=bg)
        _data_cell(ws, r, 5, row.completion_rate_pct / 100, fmt="0.0%", bg=bg)

    # Totals row
    tr = 5 + len(df)
    _header_cell(ws, tr, 1, "TOTAL", bg=DARK_BLUE)
    _header_cell(ws, tr, 2, f"=SUM(B5:B{tr-1})", bg=DARK_BLUE)
    _header_cell(ws, tr, 3, f"=SUM(C5:C{tr-1})", bg=DARK_BLUE)
    _header_cell(ws, tr, 4, f"=AVERAGE(D5:D{tr-1})", bg=DARK_BLUE)
    ws.cell(row=tr, column=3).number_format = '"$"#,##0.00'
    ws.cell(row=tr, column=4).number_format = '"$"#,##0.00'
    ws.cell(row=tr, column=2).number_format = "#,##0"

    _set_col_widths(ws, {"A": 22, "B": 16, "C": 18, "D": 16, "E": 18})

    # Bar chart
    last_data = 4 + len(df)
    chart = BarChart()
    chart.type = "col"
    chart.title = "Revenue by Category"
    chart.style = 10
    chart.y_axis.title = "Revenue (USD)"
    chart.width = 18
    chart.height = 12
    data = Reference(ws, min_col=3, min_row=4, max_row=last_data)
    cats = Reference(ws, min_col=1, min_row=5, max_row=last_data)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "G4")


def build_region_sheet(ws, df: pd.DataFrame):
    _title_block(ws, "🌍 Revenue by Region", "Geographic distribution of transactions and revenue")
    headers = ["Region", "Transactions", "Revenue (USD)", "Avg Discount %"]
    for col, h in enumerate(headers, 1):
        _header_cell(ws, 4, col, h)

    for r, row in enumerate(df.itertuples(index=False), start=5):
        bg = LIGHT_GRAY if (r % 2 == 0) else WHITE
        _data_cell(ws, r, 1, row.region,            align="left", bg=bg)
        _data_cell(ws, r, 2, row.transactions,       fmt="#,##0",         bg=bg)
        _data_cell(ws, r, 3, row.revenue,            fmt='"$"#,##0.00',  bg=bg)
        _data_cell(ws, r, 4, row.avg_discount_pct / 100, fmt="0.0%",     bg=bg)

    _set_col_widths(ws, {"A": 16, "B": 16, "C": 18, "D": 18})

    # Pie chart
    last_data = 4 + len(df)
    pie = PieChart()
    pie.title = "Revenue Share by Region"
    pie.style = 10
    pie.width = 16
    pie.height = 12
    data = Reference(ws, min_col=3, min_row=4, max_row=last_data)
    labels = Reference(ws, min_col=1, min_row=5, max_row=last_data)
    pie.add_data(data, titles_from_data=True)
    pie.dataLabels = None
    pie.set_categories(labels)
    ws.add_chart(pie, "F4")


def build_payment_sheet(ws, df: pd.DataFrame):
    _title_block(ws, "💳 Payment Method Analysis", "Usage and revenue by payment method")
    headers = ["Payment Method", "Usage Count", "Usage %", "Revenue (USD)"]
    for col, h in enumerate(headers, 1):
        _header_cell(ws, 4, col, h)

    for r, row in enumerate(df.itertuples(index=False), start=5):
        bg = LIGHT_GRAY if (r % 2 == 0) else WHITE
        _data_cell(ws, r, 1, row.payment_method, align="left", bg=bg)
        _data_cell(ws, r, 2, row.usage_count,     fmt="#,##0",          bg=bg)
        _data_cell(ws, r, 3, row.usage_pct / 100, fmt="0.0%",           bg=bg)
        _data_cell(ws, r, 4, row.revenue,          fmt='"$"#,##0.00',   bg=bg)

    _set_col_widths(ws, {"A": 20, "B": 16, "C": 14, "D": 18})


def build_customers_sheet(ws, df: pd.DataFrame):
    _title_block(ws, "👤 Top 20 Customers", "Ranked by lifetime value — completed transactions only")
    headers = ["Rank", "Customer ID", "Orders", "Lifetime Value (USD)", "Avg Order Value"]
    for col, h in enumerate(headers, 1):
        _header_cell(ws, 4, col, h)

    for r, row in enumerate(df.itertuples(index=False), start=5):
        rank = r - 4
        bg = "FFF2CC" if rank <= 3 else (LIGHT_GRAY if (r % 2 == 0) else WHITE)
        bold = rank <= 3
        _data_cell(ws, r, 1, rank,                fmt="#,##0", bold=bold, bg=bg, align="center")
        _data_cell(ws, r, 2, row.customer_id,      align="center", bold=bold, bg=bg)
        _data_cell(ws, r, 3, row.orders,           fmt="#,##0", bold=bold, bg=bg)
        _data_cell(ws, r, 4, row.lifetime_value,   fmt='"$"#,##0.00', bold=bold, bg=bg)
        _data_cell(ws, r, 5, row.avg_order,        fmt='"$"#,##0.00', bold=bold, bg=bg)

    _set_col_widths(ws, {"A": 8, "B": 18, "C": 12, "D": 22, "E": 20})


def build_discrepancy_sheet(ws, df: pd.DataFrame):
    _title_block(ws, "⚠️ Data Quality & Discrepancies", "Automated detection of anomalies and data issues")
    headers = ["Issue Type", "Count", "Description", "Severity"]
    for col, h in enumerate(headers, 1):
        _header_cell(ws, 4, col, h, bg="8B0000")

    severity_map = {
        "Duplicate Transaction IDs": ("HIGH",   DANGER),
        "Negative Amount":           ("HIGH",   DANGER),
        "Missing Customer ID":       ("MEDIUM", WARNING),
        "Zero Amount Completed":     ("MEDIUM", WARNING),
        "Excessive Discount (>50%)": ("LOW",    SUCCESS),
    }

    for r, row in enumerate(df.itertuples(index=False), start=5):
        severity, color = severity_map.get(row.issue_type, ("INFO", LIGHT_BLUE))
        bg = LIGHT_GRAY if (r % 2 == 0) else WHITE
        _data_cell(ws, r, 1, row.issue_type,   align="left", bg=bg, bold=True)
        _data_cell(ws, r, 2, row.count,        fmt="#,##0",  bg=bg)
        _data_cell(ws, r, 3, row.description,  align="left", bg=bg)
        sev_cell = _data_cell(ws, r, 4, severity, align="center", bg=bg)
        sev_cell.font = Font(bold=True, color=color, name="Arial", size=10)

    # Summary note
    last = 4 + len(df) + 2
    ws.merge_cells(f"A{last}:D{last}")
    note = ws.cell(row=last, column=1, value="🔍 All discrepancies should be reviewed and resolved before financial reporting.")
    note.font = Font(italic=True, size=9, color="8B0000", name="Arial")
    note.alignment = Alignment(horizontal="center")

    _set_col_widths(ws, {"A": 30, "B": 10, "C": 45, "D": 12})


# ── Main Export Function ───────────────────────────────────────────────────────

def generate_excel_report(
    summary: dict,
    monthly_df: pd.DataFrame,
    category_df: pd.DataFrame,
    region_df: pd.DataFrame,
    payment_df: pd.DataFrame,
    customers_df: pd.DataFrame,
    discrepancy_df: pd.DataFrame,
    output_path: str = "reports/transaction_analysis_report.xlsx",
):
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)

    sheets = [
        ("📊 Summary",        lambda ws: build_summary_sheet(ws, summary)),
        ("📈 Monthly Trends", lambda ws: build_monthly_sheet(ws, monthly_df)),
        ("🏷️ By Category",    lambda ws: build_category_sheet(ws, category_df)),
        ("🌍 By Region",      lambda ws: build_region_sheet(ws, region_df)),
        ("💳 Payments",       lambda ws: build_payment_sheet(ws, payment_df)),
        ("👤 Top Customers",  lambda ws: build_customers_sheet(ws, customers_df)),
        ("⚠️ Discrepancies",  lambda ws: build_discrepancy_sheet(ws, discrepancy_df)),
    ]

    for name, builder in sheets:
        ws = wb.create_sheet(title=name)
        ws.sheet_view.showGridLines = False
        builder(ws)

    wb.save(output_path)
    return output_path
