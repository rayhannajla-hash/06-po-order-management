"""
generate_dashboard.py
Generate Excel dashboard PO Management dari data CSV.

Penggunaan:
  python generate_dashboard.py
  python generate_dashboard.py --input orders.csv --output dashboard.xlsx
"""

import xlsxwriter
import csv
import os
import sys
from datetime import datetime, date

# ─── KONFIGURASI ──────────────────────────────────────────────────────────────
INPUT_FILE  = "data/orders_raw.csv"
OUTPUT_FILE = "PO_Management.xlsx"
COMPANY     = "PT. [Nama Perusahaan]"
REPORT_DATE = datetime.now().strftime("%Y-%m-%d")
# ─────────────────────────────────────────────────────────────────────────────

# Status color mapping
STATUS_COLORS = {
    "Open":        {"bg": "#DEEAF1", "font": "#1F4E79"},
    "In Progress": {"bg": "#FFF2CC", "font": "#7D6608"},
    "Closed":      {"bg": "#E2EFDA", "font": "#1E4620"},
    "Overdue":     {"bg": "#FCE4D6", "font": "#922B21"},
}

COLUMNS = [
    ("PO Number",    15, "text"),
    ("Supplier",     20, "text"),
    ("Part Number",  15, "text"),
    ("Description",  25, "text"),
    ("Qty Ordered",  12, "number"),
    ("Qty Received", 13, "number"),
    ("Unit Price",   12, "number"),
    ("Total Value",  14, "formula"),
    ("Order Date",   12, "date"),
    ("Due Date",     12, "date"),
    ("Status",       13, "status"),
    ("Lead Time",    11, "formula"),
    ("Aging",        10, "formula"),
    ("Remarks",      20, "text"),
]


def read_csv(filepath):
    """Baca data dari CSV. Return list of dict."""
    if not os.path.exists(filepath):
        print(f"⚠️  File tidak ada: {filepath}")
        print("   Menggunakan sample data...")
        return generate_sample_data(10)
    rows = []
    with open(filepath, encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append(row)
    print(f"✅ Berhasil baca {len(rows)} baris dari {filepath}")
    return rows


def generate_sample_data(n=10):
    """Generate sample data untuk demo."""
    import random
    suppliers = ["Murata MFG", "TDK Corp", "Alps Alpine", "Panasonic", "Kyocera"]
    statuses  = ["Open", "In Progress", "Closed", "Overdue"]
    data = []
    for i in range(1, n + 1):
        data.append({
            "PO Number":    f"PO-2024-{i:04d}",
            "Supplier":     random.choice(suppliers),
            "Part Number":  f"PN-{random.randint(10000, 99999)}",
            "Description":  f"Component Type {chr(65 + (i % 26))}",
            "Qty Ordered":  str(random.randint(100, 10000)),
            "Qty Received": str(random.randint(0, 500)),
            "Unit Price":   str(round(random.uniform(10, 500), 2)),
            "Order Date":   "2024-01-15",
            "Due Date":     "2024-03-15",
            "Status":       random.choice(statuses),
            "Remarks":      "",
        })
    return data


def create_dashboard(data, output_file):
    """Buat Excel dashboard dari data."""
    wb = xlsxwriter.Workbook(output_file)

    # ── Format definitions ────────────────────────────────────────────────────
    fmt_title   = wb.add_format({"bold": True, "font_size": 16, "font_color": "#1F4E79"})
    fmt_sub     = wb.add_format({"font_size": 10, "font_color": "#666666"})
    fmt_header  = wb.add_format({
        "bold": True, "bg_color": "#1F4E79", "font_color": "white",
        "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True
    })
    fmt_cell    = wb.add_format({"border": 1, "valign": "vcenter"})
    fmt_number  = wb.add_format({"border": 1, "num_format": "#,##0"})
    fmt_currency = wb.add_format({"border": 1, "num_format": "¥#,##0.00"})
    fmt_date    = wb.add_format({"border": 1, "num_format": "YYYY-MM-DD"})
    fmt_center  = wb.add_format({"border": 1, "align": "center"})

    # Status formats
    fmt_status = {}
    for status, colors in STATUS_COLORS.items():
        fmt_status[status] = wb.add_format({
            "border": 1, "align": "center", "bold": True,
            "bg_color": colors["bg"], "font_color": colors["font"]
        })

    # ── Sheet 1: Orders ───────────────────────────────────────────────────────
    ws_orders = wb.add_worksheet("📦 Orders")
    ws_orders.freeze_panes(3, 0)
    ws_orders.autofilter(2, 0, 2 + len(data), len(COLUMNS) - 1)

    # Title
    ws_orders.merge_range("A1:N1", f"{COMPANY} — PO Management Dashboard", fmt_title)
    ws_orders.write("A2", f"Generated: {REPORT_DATE} | Total Orders: {len(data)}", fmt_sub)

    # Headers
    for col_idx, (col_name, col_width, _) in enumerate(COLUMNS):
        ws_orders.write(2, col_idx, col_name, fmt_header)
        ws_orders.set_column(col_idx, col_idx, col_width)
    ws_orders.set_row(2, 30)

    # Data rows
    status_count = {s: 0 for s in STATUS_COLORS}
    total_value_sum = 0

    for row_idx, row in enumerate(data, start=3):
        status = row.get("Status", "Open")
        if status not in status_count:
            status = "Open"
        status_count[status] = status_count.get(status, 0) + 1

        excel_row = row_idx

        ws_orders.write(excel_row, 0,  row.get("PO Number", ""),    fmt_cell)
        ws_orders.write(excel_row, 1,  row.get("Supplier", ""),     fmt_cell)
        ws_orders.write(excel_row, 2,  row.get("Part Number", ""),  fmt_cell)
        ws_orders.write(excel_row, 3,  row.get("Description", ""),  fmt_cell)
        ws_orders.write(excel_row, 4,  _safe_int(row.get("Qty Ordered", 0)),    fmt_number)
        ws_orders.write(excel_row, 5,  _safe_int(row.get("Qty Received", 0)),   fmt_number)
        ws_orders.write(excel_row, 6,  _safe_float(row.get("Unit Price", 0)),   fmt_currency)
        # Total Value = Qty Ordered × Unit Price
        ws_orders.write_formula(excel_row, 7, f"=E{excel_row+1}*G{excel_row+1}", fmt_currency)
        ws_orders.write(excel_row, 8,  row.get("Order Date", ""),   fmt_date)
        ws_orders.write(excel_row, 9,  row.get("Due Date", ""),     fmt_date)
        ws_orders.write(excel_row, 10, status,                       fmt_status.get(status, fmt_center))
        # Lead Time = Due Date - Order Date
        ws_orders.write_formula(excel_row, 11, f"=IFERROR(J{excel_row+1}-I{excel_row+1},\"\")", fmt_number)
        # Aging = Today - Order Date
        ws_orders.write_formula(excel_row, 12, f"=IFERROR(TODAY()-I{excel_row+1},\"\")", fmt_number)
        ws_orders.write(excel_row, 13, row.get("Remarks", ""),      fmt_cell)

    # ── Sheet 2: Summary ──────────────────────────────────────────────────────
    ws_sum = wb.add_worksheet("📊 Summary")
    ws_sum.merge_range("A1:D1", "PO Status Summary", fmt_title)
    ws_sum.write("A3", "Status",  fmt_header)
    ws_sum.write("B3", "Count",   fmt_header)
    ws_sum.write("C3", "% Total", fmt_header)
    total = len(data)
    for i, (status, count) in enumerate(status_count.items(), start=3):
        ws_sum.write(i, 0, status, fmt_status.get(status, fmt_cell))
        ws_sum.write(i, 1, count, fmt_number)
        pct = f"=B{i+1}/{total}" if total > 0 else 0
        ws_sum.write_formula(i, 2, f"=IFERROR(B{i+1}/{total},0)",
                             wb.add_format({"border": 1, "num_format": "0.0%"}))
    ws_sum.write(3 + len(status_count), 0, "TOTAL",
                 wb.add_format({"bold": True, "border": 1}))
    ws_sum.write(3 + len(status_count), 1, total,
                 wb.add_format({"bold": True, "border": 1, "num_format": "#,##0"}))
    ws_sum.set_column("A:A", 15)
    ws_sum.set_column("B:C", 12)

    wb.close()
    print(f"✅ Dashboard berhasil dibuat: {output_file}")
    print(f"   Total orders: {len(data)}")
    print(f"   Status: {status_count}")


def _safe_int(val):
    try: return int(str(val).replace(",", ""))
    except: return 0

def _safe_float(val):
    try: return float(str(val).replace(",", ""))
    except: return 0.0


if __name__ == "__main__":
    # Parse args sederhana
    args = sys.argv[1:]
    input_file  = INPUT_FILE
    output_file = OUTPUT_FILE
    for i, arg in enumerate(args):
        if arg == "--input"  and i + 1 < len(args): input_file  = args[i + 1]
        if arg == "--output" and i + 1 < len(args): output_file = args[i + 1]

    print(f"Input : {input_file}")
    print(f"Output: {output_file}")

    data = read_csv(input_file)
    create_dashboard(data, output_file)
