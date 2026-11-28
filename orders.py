from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def style_table(ws, df, start_row, start_col, currency_cols=(), int_cols=(), add_total=True):
    """Writes a DataFrame with headers, borders, zebra striping, number formats, and a Totals row."""
    header_fill = PatternFill("solid", fgColor="1F4E79")
    zebra_fill = PatternFill("solid", fgColor="F5F8FC")
    total_fill = PatternFill("solid", fgColor="E9EDF4")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, color="111111")
    total_font = Font(name="Calibri", size=11, bold=True, color="111111")

    thin_gray = Side(style="thin", color="D9D9D9")
    top_thin = Side(style="thin", color="1F4E79")
    double_bottom = Side(style="double", color="1F4E79")

    cell_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    total_border = Border(top=top_thin, bottom=double_bottom, left=thin_gray, right=thin_gray)

    headers = list(df.columns)
    for c_idx, h in enumerate(headers, start=start_col):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(
            horizontal="center" if c_idx > start_col else "left",
            vertical="center",
            wrap_text=True,
        )
        cell.border = cell_border
    ws.row_dimensions[start_row].height = 24

    for r_offset, row_vals in enumerate(df.itertuples(index=False), start=1):
        r_idx = start_row + r_offset
        ws.row_dimensions[r_idx].height = 20
        use_zebra = r_offset % 2 == 0

        for c_offset, val in enumerate(row_vals):
            c_idx = start_col + c_offset
            col_name = headers[c_offset]
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = body_font
            if use_zebra:
                cell.fill = zebra_fill
            cell.border = cell_border

            if col_name in currency_cols or col_name in int_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    end_data_row = start_row + len(df)
    if add_total:
        tot_row = end_data_row + 1
        ws.row_dimensions[tot_row].height = 22
        for c_offset, col_name in enumerate(headers):
            c_idx = start_col + c_offset
            col_letter = get_column_letter(c_idx)
            cell = ws.cell(row=tot_row, column=c_idx)
            cell.font = total_font
            cell.fill = total_fill
            cell.border = total_border

            if c_offset == 0:
                cell.value = "Total / Overall"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif "avg" in col_name.lower():
                cell.value = f"=AVERAGE({col_letter}{start_row + 1}:{col_letter}{end_data_row})"
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in currency_cols or col_name in int_cols:
                cell.value = f"=SUM({col_letter}{start_row + 1}:{col_letter}{end_data_row})"
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    return end_data_row


def autofit_columns(ws, min_width=12, max_width=28):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.row <= 2:  # Skip title banner rows
                continue
            val = str(cell.value or "")
            if val.startswith("="):
                val = "100,000,000"  # Estimate formatted display width for formulas
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, min_width), max_width)


def build_report():
    workbook_path = Path(__file__).with_name("orders_by_county 2.xlsx")
    xls = pd.ExcelFile(workbook_path)
    print("Sheets found:", xls.sheet_names)

    # Read All Orders; note that individual county tabs start their headers on row 5 (header=4)
    all_orders = pd.read_excel(xls, sheet_name="All Orders")
    all_orders["Date"] = pd.to_datetime(all_orders["Date"])
    all_orders["Month"] = all_orders["Date"].dt.to_period("M").astype(str)

    county_sheets = {
        name: pd.read_excel(xls, sheet_name=name, header=4)
        for name in xls.sheet_names
        if name != "All Orders"
    }
    for name, df in county_sheets.items():
        print(f"{name}: {len(df)} order rows")
    print(f"All Orders: {len(all_orders)} order rows\n")

    completed = all_orders[all_orders["Status"] == "completed"]

    # 1. Regional Summary (sorted by completed revenue)
    completed_rev_map = completed.groupby("County")["Revenue (KES)"].sum()
    regional_summary = (
        all_orders.groupby("County")
        .agg(
            total_orders=("Order ID", "count"),
            completed_orders=("Status", lambda s: (s == "completed").sum()),
            gross_revenue=("Gross (KES)", "sum"),
            completed_revenue=("County", lambda c: completed_rev_map.get(c.iloc[0], 0)),
            avg_order_value=("Revenue (KES)", "mean"),
        )
        .sort_values("completed_revenue", ascending=False)
        .reset_index()
        .rename(
            columns={
                "total_orders": "Total Orders",
                "completed_orders": "Completed Orders",
                "gross_revenue": "Gross Revenue (KES)",
                "completed_revenue": "Completed Revenue (KES)",
                "avg_order_value": "Avg Order Value (KES)",
            }
        )
    )

    # 2. Order Status Summary
    status_summary = (
        all_orders.groupby("Status")
        .agg(order_count=("Order ID", "count"), revenue_impact=("Revenue (KES)", "sum"))
        .sort_values("order_count", ascending=False)
        .reset_index()
        .rename(
            columns={
                "Status": "Order Status",
                "order_count": "Order Count",
                "revenue_impact": "Revenue Value (KES)",
            }
        )
    )

    # 3. Product Performance Summary (Completed Orders)
    product_summary = (
        completed.groupby("Product")
        .agg(
            units_sold=("Quantity", "sum"),
            completed_orders=("Order ID", "count"),
            completed_revenue=("Revenue (KES)", "sum"),
            avg_order_value=("Revenue (KES)", "mean"),
        )
        .sort_values("completed_revenue", ascending=False)
        .reset_index()
        .rename(
            columns={
                "Product": "Product Category",
                "units_sold": "Units Sold",
                "completed_orders": "Completed Orders",
                "completed_revenue": "Completed Revenue (KES)",
                "avg_order_value": "Avg Order Value (KES)",
            }
        )
    )

    # 4. Monthly Revenue Trend (Completed Orders)
    monthly_trend = (
        completed.groupby("Month")
        .agg(
            completed_orders=("Order ID", "count"),
            completed_revenue=("Revenue (KES)", "sum"),
        )
        .reset_index()
        .rename(
            columns={
                "completed_orders": "Completed Orders",
                "completed_revenue": "Completed Revenue (KES)",
            }
        )
    )

    # Build Excel Workbook
    wb = Workbook()
    title_font = Font(name="Calibri", size=14, bold=True, color="1F4E79")
    subtitle_font = Font(name="Calibri", size=10, italic=True, color="595959")

    # =========================================================================
    # SHEET 1: Executive Dashboard (Regional & Status Breakdown + 3 Charts)
    # =========================================================================
    ws_exec = wb.active
    ws_exec.title = "Executive Dashboard"
    ws_exec["A1"] = "Sales & Regional Performance Report (May – Oct 2026)"
    ws_exec["A1"].font = title_font
    ws_exec["A2"] = f"Generated {datetime.now():%Y-%m-%d} | Source: All Orders ({len(all_orders):,} records)"
    ws_exec["A2"].font = subtitle_font

    reg_end = style_table(
        ws_exec,
        regional_summary,
        start_row=4,
        start_col=1,
        currency_cols=("Gross Revenue (KES)", "Completed Revenue (KES)", "Avg Order Value (KES)"),
        int_cols=("Total Orders", "Completed Orders"),
    )

    stat_start = reg_end + 4
    stat_end = style_table(
        ws_exec,
        status_summary,
        start_row=stat_start,
        start_col=1,
        currency_cols=("Revenue Value (KES)",),
        int_cols=("Order Count",),
    )

    # Chart 1: Completed Revenue by County (Placed at H4, safely right of Col F)
    chart_rev = BarChart()
    chart_rev.type = "col"
    chart_rev.style = 10
    chart_rev.title = "Completed Revenue by County (KES)"
    chart_rev.y_axis.title = "Revenue (KES)"
    chart_rev.x_axis.title = "County"
    chart_rev.legend = None
    chart_rev.width = 16
    chart_rev.height = 10
    chart_rev.add_data(Reference(ws_exec, min_col=5, min_row=4, max_row=reg_end), titles_from_data=True)
    chart_rev.set_categories(Reference(ws_exec, min_col=1, min_row=5, max_row=reg_end))
    ws_exec.add_chart(chart_rev, "H4")

    # Chart 2: Clustered Order Volume (Total vs Completed) at Q4
    chart_ord = BarChart()
    chart_ord.type = "col"
    chart_ord.grouping = "clustered"
    chart_ord.style = 11
    chart_ord.title = "Order Volume by County"
    chart_ord.y_axis.title = "Orders"
    chart_ord.x_axis.title = "County"
    chart_ord.width = 16
    chart_ord.height = 10
    chart_ord.add_data(Reference(ws_exec, min_col=2, max_col=3, min_row=4, max_row=reg_end), titles_from_data=True)
    chart_ord.set_categories(Reference(ws_exec, min_col=1, min_row=5, max_row=reg_end))
    ws_exec.add_chart(chart_ord, "Q4")

    # Chart 3: Order Status Pie Chart at H24 (below Chart 1)
    chart_pie = PieChart()
    chart_pie.title = "Order Status Distribution"
    chart_pie.style = 10
    chart_pie.width = 16
    chart_pie.height = 10
    chart_pie.add_data(Reference(ws_exec, min_col=2, min_row=stat_start, max_row=stat_end), titles_from_data=True)
    chart_pie.set_categories(Reference(ws_exec, min_col=1, min_row=stat_start + 1, max_row=stat_end))
    ws_exec.add_chart(chart_pie, "H24")

    autofit_columns(ws_exec)
    ws_exec.freeze_panes = "A5"

    # =========================================================================
    # SHEET 2: Products & Monthly Trends (2 Tables + 2 Charts)
    # =========================================================================
    ws_trends = wb.create_sheet("Products & Monthly Trends")
    ws_trends["A1"] = "Product Performance & Monthly Revenue Trend (Completed Orders)"
    ws_trends["A1"].font = title_font
    ws_trends["A2"] = "Filtered to Status = 'completed' to reflect realized sales"
    ws_trends["A2"].font = subtitle_font

    prod_end = style_table(
        ws_trends,
        product_summary,
        start_row=4,
        start_col=1,
        currency_cols=("Completed Revenue (KES)", "Avg Order Value (KES)"),
        int_cols=("Units Sold", "Completed Orders"),
    )

    month_start = prod_end + 4
    month_end = style_table(
        ws_trends,
        monthly_trend,
        start_row=month_start,
        start_col=1,
        currency_cols=("Completed Revenue (KES)",),
        int_cols=("Completed Orders",),
    )

    # Chart 4: Horizontal Bar Chart for Product Revenue at G4
    chart_prod = BarChart()
    chart_prod.type = "bar"
    chart_prod.style = 12
    chart_prod.title = "Completed Revenue by Product (KES)"
    chart_prod.x_axis.title = "Revenue (KES)"
    chart_prod.y_axis.title = "Product"
    chart_prod.legend = None
    chart_prod.width = 17
    chart_prod.height = 10
    chart_prod.add_data(Reference(ws_trends, min_col=4, min_row=4, max_row=prod_end), titles_from_data=True)
    chart_prod.set_categories(Reference(ws_trends, min_col=1, min_row=5, max_row=prod_end))
    ws_trends.add_chart(chart_prod, "G4")

    # Chart 5: Monthly Revenue Line Chart at G24
    chart_line = LineChart()
    chart_line.style = 10
    chart_line.title = "Monthly Completed Revenue Trend (KES)"
    chart_line.y_axis.title = "Revenue (KES)"
    chart_line.x_axis.title = "Month"
    chart_line.legend = None
    chart_line.width = 17
    chart_line.height = 10
    chart_line.add_data(Reference(ws_trends, min_col=3, min_row=month_start, max_row=month_end), titles_from_data=True)
    chart_line.set_categories(Reference(ws_trends, min_col=1, min_row=month_start + 1, max_row=month_end))
    chart_line.series[0].marker.symbol = "circle"
    chart_line.series[0].marker.size = 7
    ws_trends.add_chart(chart_line, "G24")

    autofit_columns(ws_trends)
    ws_trends.freeze_panes = "A5"

    # Save workbook with fallback if open in Excel
    output_dir = Path(__file__).parent / "output"
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / "openpyxl_report.xlsx"

    try:
        wb.save(output_path)
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = output_path.with_name(f"{output_path.stem}_{timestamp}{output_path.suffix}")
        wb.save(output_path)
        print(f"Original report is locked; saved a new copy to {output_path}")
    else:
        print(f"Excel report with 5 charts saved to {output_path}")


if __name__ == "__main__":
    build_report()