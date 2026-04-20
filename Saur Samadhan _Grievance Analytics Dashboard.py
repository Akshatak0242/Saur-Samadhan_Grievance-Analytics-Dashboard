"""
Saur Samadhan Grievance Dashboard Generator
============================================
Enhanced version with:
  - Dynamic "today" (no hardcoded date)
  - CLI fallback for headless environments
  - Handles "Not Closed Yet" string in Close Date
  - Status normalization (InProgress / In Progress)
  - Quadratic precompute capped to 15-day window to keep HTML lean
  - New panels: Severity, Complaint Medium, SI Performance,
    Resolution Time, Fault Category, Forwarding Status
  - District pie → horizontal bar chart
  - Geo map via Leaflet.js
  - Excel export with formatting (openpyxl)
"""

import sys
import os
import json
import logging
import colorsys
import re
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")

# ─────────────────────────────────────────
# 1. FILE SELECTION
# ─────────────────────────────────────────
def pick_file_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")]
        )
        root.destroy()
        return path
    except Exception:
        return None

def load_from_jupyter():
    """
    Jupyter upload using observe() so the kernel is not blocked.
    Returns a DataFrame, or raises RuntimeError if not in Jupyter.

    In a notebook, call this in one cell and it will display the
    upload widget. Run the next cell only after the file appears —
    the widget footer shows "1 file" when ready.

    If you want a fully automatic single-cell flow, use the
    on_upload() callback pattern below instead.
    """
    import io
    import ipywidgets as widgets
    from IPython.display import display

    # Detect ipywidgets major version (7 vs 8+)
    import ipywidgets as _iw
    _iw_major = int(_iw.__version__.split('.')[0])

    result = {'df': None, 'error': None}

    def on_upload(change):
        try:
            val = change['new']
            # ipywidgets v8+: val is a tuple of dicts with 'content' bytes
            # ipywidgets v7 : val is a dict  keyed by filename
            if _iw_major >= 8:
                raw = val[0]['content']          # bytes
            else:
                raw = list(val.values())[0]['content']  # bytes
            result['df'] = pd.read_excel(io.BytesIO(bytes(raw)))
            print("✅ File loaded successfully!")
        except Exception as e:
            result['error'] = str(e)
            print(f"❌ Upload processing failed: {e}")

    upload = widgets.FileUpload(accept='.xlsx,.xls', multiple=False)
    upload.observe(on_upload, names='value')
    display(upload)

    # Return result dict so caller can poll result['df'] after upload
    return result

# ─────────────────────────────────────────
# 1. FILE SELECTION (CLI → Jupyter → GUI fallback)
# ─────────────────────────────────────────
df = None

# Case 1: CLI argument (production / scheduled use)
if len(sys.argv) > 1 and os.path.exists(sys.argv[1]):
    file_path = sys.argv[1]
    logging.info(f"Using file from CLI: {file_path}")
    df = pd.read_excel(file_path)

# Case 2: Jupyter notebook upload (non-blocking widget)
if df is None:
    try:
        from IPython import get_ipython
        _ipy = get_ipython()
        if _ipy is not None:                      # we're inside a notebook
            print("📂 Please upload your Excel file using the widget below.")
            print("   Run the next cell once the widget shows '1 file uploaded'.")
            _upload_result = load_from_jupyter()
            # Give the user a helper to retrieve the df after upload:
            # >>> df = _upload_result['df']
            # The rest of the script is designed to continue from df below.
            # If running interactively, stop here and resume after upload.
            import time, sys as _sys
            _deadline = time.time() + 120        # wait up to 2 minutes
            while _upload_result['df'] is None and _upload_result['error'] is None:
                if time.time() > _deadline:
                    print("⏰ Upload timed out after 2 minutes.")
                    break
                time.sleep(0.5)                  # short sleep — kernel stays responsive
            df = _upload_result['df']
        else:
            raise RuntimeError("Not in Jupyter")
    except Exception:
        pass                                     # fall through to GUI

# Case 3: GUI file picker (desktop / IDE use)
if df is None:
    print("⚠️  No CLI file and not in Jupyter — opening file picker...")
    file_path = pick_file_gui()
    if not file_path or not os.path.exists(file_path):
        print("❌ No valid file selected. Usage: python grievance_dashboard.py <file.xlsx>")
        sys.exit(1)
    df = pd.read_excel(file_path)

if df is None:
    print("❌ Could not load any file. Exiting.")
    sys.exit(1)

logging.info(f"Loaded {len(df):,} rows × {len(df.columns)} columns.")

# ─────────────────────────────────────────
# 2. PREPROCESS
# ─────────────────────────────────────────
REQUIRED = ['Grievance Id', 'Grievance Status', 'District Name', 'Complaint Date', 'Close Date']
missing = [c for c in REQUIRED if c not in df.columns]
if missing:
    print(f"⚠️  Missing required columns: {missing}")

logging.info("Preprocessing...")

# --- Complaint Date ---
df['Complaint Date'] = pd.to_datetime(df['Complaint Date'], errors='coerce', format='%d/%m/%Y')

# --- Close Date: handle "Not Closed Yet" string + real dates ---
def parse_close_date(val):
    if pd.isna(val):
        return pd.NaT
    s = str(val).strip()
    if re.search(r'not closed|pending', s, re.IGNORECASE):
        return pd.NaT
    try:
        return pd.to_datetime(s, format='%d/%m/%Y', errors='coerce')
    except Exception:
        return pd.NaT

df['Close Date'] = df['Close Date'].apply(parse_close_date)

# --- Verify Date ---
if 'Verify Date' in df.columns:
    df['Verify Date'] = pd.to_datetime(df['Verify Date'], errors='coerce', format='%d/%m/%Y')

# --- Geo Tag ---
def parse_geo(geo_str):
    try:
        if pd.isna(geo_str):
            return pd.Series([None, None])
        parts = str(geo_str).split(',')
        if len(parts) == 2:
            return pd.Series([float(parts[0].strip()), float(parts[1].strip())])
    except Exception:
        pass
    return pd.Series([None, None])

if 'Geo Tag' in df.columns:
    df[['Latitude', 'Longitude']] = df['Geo Tag'].apply(parse_geo)

# --- Grievance Status: normalize whitespace & casing variants ---
df['Grievance Status'] = (
    df['Grievance Status']
    .astype(str).str.strip()
    .str.replace(r'\s+', '', regex=True)  # remove all spaces
    .str.title()
    .replace({'Nan': 'Unknown', 'None': 'Unknown', '': 'Unknown',
              'Inprogress': 'InProgress'})
)

# --- Cross-validation: Close Date ↔ Status ---
df['Is_Closed'] = df['Close Date'].notna()

mismatch_has_date = df['Is_Closed'] & (df['Grievance Status'] != 'Closed')
if mismatch_has_date.any():
    print(f"⚠️  {mismatch_has_date.sum()} records have Close Date but status != Closed → forcing to Closed.")
df.loc[df['Is_Closed'], 'Grievance Status'] = 'Closed'

mismatch_no_date = (df['Grievance Status'] == 'Closed') & (~df['Is_Closed'])
if mismatch_no_date.any():
    print(f"ℹ️  {mismatch_no_date.sum()} records marked Closed but no Close Date.")

# --- Resolution time ---
df['Resolution_Days'] = (df['Close Date'] - df['Complaint Date']).dt.days

# --- Fault category: simple keyword normalizer ---
FAULT_MAP = {
    r'motor|motar|moter':       'Motor Fault',
    r'controller|controler':    'Controller Fault',
    r'pump':                    'Pump Fault',
    r'panel|solar panel':       'Solar Panel Fault',
    r'wire|wiring|cable':       'Wiring/Cable Fault',
    r'battery|batter':          'Battery Fault',
    r'pipe|piping':             'Pipe Fault',
    r'switch|mcb|breaker':      'Switch/MCB Fault',
}

def categorize_fault(text):
    if pd.isna(text):
        return 'Other'
    t = str(text).lower()
    for pattern, label in FAULT_MAP.items():
        if re.search(pattern, t):
            return label
    return 'Other'

if 'Fault Remark' in df.columns:
    df['Fault Category'] = df['Fault Remark'].apply(categorize_fault)

# ─────────────────────────────────────────
# 3. KEY VARIABLES
# ─────────────────────────────────────────
today        = pd.Timestamp(datetime.now()).normalize()
today_str    = today.strftime('%Y-%m-%d')
last_30      = today - pd.Timedelta(days=30)
# Cap precompute window to 15 days to avoid huge HTML
PRECOMPUTE_DAYS = 15
precompute_start = today - pd.Timedelta(days=PRECOMPUTE_DAYS)

districts = sorted(df['District Name'].dropna().unique()) if 'District Name' in df.columns else []
if len(districts) != 33:
    print(f"⚠️  Found {len(districts)} districts (expected 33): {districts}")

# ─────────────────────────────────────────
# 4. COLOR UTILITIES
# ─────────────────────────────────────────
def gen_colors(n):
    return [
        '#%02x%02x%02x' % tuple(int(255 * c) for c in colorsys.hsv_to_rgb(x / n, 0.65, 0.80))
        for x in range(n)
    ]

STATUS_COLORS = {
    'Closed':     '#36A2EB',
    'InProgress': '#FFCE56',
    'Verified':   '#4BC0C0',
    'Open':       '#FF6384',
    'Unknown':    '#999999',
}

district_colors = dict(zip(districts, gen_colors(len(districts))))

# ─────────────────────────────────────────
# 5. CHART CONFIGS
# ─────────────────────────────────────────
status_counts   = df['Grievance Status'].value_counts().to_dict()
district_counts = df['District Name'].value_counts().to_dict() if 'District Name' in df.columns else {}

# Daily activity (last 30 days)
daily_new    = df.groupby(df['Complaint Date'].dt.date).size()
daily_closed = df[df['Is_Closed']].groupby(df['Close Date'].dt.date).size()
daily_index  = pd.date_range(last_30, today, freq='D')
daily_df     = pd.DataFrame(index=daily_index)
daily_df['Received'] = daily_new.reindex(daily_index.date,    fill_value=0).values
daily_df['Closed']   = daily_closed.reindex(daily_index.date, fill_value=0).values

# Severity
severity_counts = df['Severity'].fillna('Unknown').value_counts().to_dict() if 'Severity' in df.columns else {}

# Complaint Medium
medium_counts = df['Complaint Medium'].fillna('Unknown').value_counts().to_dict() if 'Complaint Medium' in df.columns else {}

# Fault Category
fault_counts = df['Fault Category'].value_counts().to_dict() if 'Fault Category' in df.columns else {}

# Forwarding Status
fwd_counts = df['Forwarding Status'].value_counts().to_dict() if 'Forwarding Status' in df.columns else {}

# SI Performance (top 15)
si_perf = {}
if 'SI Name' in df.columns:
    si_group = df.groupby('SI Name')
    si_df = pd.DataFrame({
        'Total':    si_group.size(),
        'Closed':   si_group['Is_Closed'].sum(),
    })
    si_df['Pending']    = si_df['Total'] - si_df['Closed']
    si_df['Close_Rate'] = (si_df['Closed'] / si_df['Total'] * 100).round(1)
    si_top = si_df.sort_values('Total', ascending=False).head(15)
    si_perf = {
        'labels':   si_top.index.tolist(),
        'total':    si_top['Total'].tolist(),
        'closed':   si_top['Closed'].tolist(),
        'pending':  si_top['Pending'].tolist(),
    }

# Resolution time histogram buckets
res_buckets = {'0-7': 0, '8-15': 0, '16-30': 0, '31-60': 0, '61-90': 0, '90+': 0}
if 'Resolution_Days' in df.columns:
    for d in df.loc[df['Is_Closed'], 'Resolution_Days'].dropna():
        if d <= 7:       res_buckets['0-7']   += 1
        elif d <= 15:    res_buckets['8-15']  += 1
        elif d <= 30:    res_buckets['16-30'] += 1
        elif d <= 60:    res_buckets['31-60'] += 1
        elif d <= 90:    res_buckets['61-90'] += 1
        else:            res_buckets['90+']   += 1

# Monthly trend
monthly = df.groupby(df['Complaint Date'].dt.to_period('M')).size()
monthly_closed = df[df['Is_Closed']].groupby(df['Close Date'].dt.to_period('M')).size()
all_months = sorted(set(monthly.index) | set(monthly_closed.index))
monthly_labels  = [str(m) for m in all_months]
monthly_recv    = [int(monthly.get(m, 0))        for m in all_months]
monthly_cls     = [int(monthly_closed.get(m, 0)) for m in all_months]

# ─────────────────────────────────────────
# 6. DISTRICT SUMMARY (precomputed for date picker)
# ─────────────────────────────────────────
logging.info("Computing district summaries...")
district_summary_data = {'single': {}, 'range': {}}

if 'District Name' in df.columns and 'Complaint Date' in df.columns:
    grouped = df.groupby('District Name')

    def compute_row(dist, recv_mask, close_mask, as_of_date):
        g = grouped.get_group(dist) if dist in grouped.groups else pd.DataFrame()
        total_recv   = g[g['Complaint Date'].dt.date <= as_of_date].shape[0]
        range_recv   = g[recv_mask(g)].shape[0]
        range_cls    = g[g['Is_Closed'] & close_mask(g)].shape[0]
        total_cls    = g[g['Is_Closed'] & (g['Close Date'].dt.date <= as_of_date)].shape[0]
        recv_30      = g[g['Complaint Date'] >= last_30].shape[0]
        cls_30       = g[g['Is_Closed'] & (g['Close Date'] >= last_30)].shape[0]
        return [total_recv, range_recv, range_cls, total_cls,
                total_recv - total_cls, recv_30, cls_30, recv_30 - cls_30]

    # Single date
    for date_ts in pd.date_range(precompute_start, today):
        d = date_ts.date()
        ds = date_ts.strftime('%Y-%m-%d')
        rows = []
        for i, dist in enumerate(districts, 1):
            r = compute_row(
                dist,
                recv_mask  = lambda g, d=d: g['Complaint Date'].dt.date == d,
                close_mask = lambda g, d=d: g['Close Date'].dt.date == d,
                as_of_date = d
            )
            rows.append([i, dist] + r)
        district_summary_data['single'][ds] = rows

    # Date range (cap: PRECOMPUTE_DAYS × PRECOMPUTE_DAYS combinations)
    for rs in pd.date_range(precompute_start, today):
        rs_d = rs.date()
        rs_s = rs.strftime('%Y-%m-%d')
        district_summary_data['range'][rs_s] = {}
        for re_ in pd.date_range(rs, today):
            re_d = re_.date()
            re_s = re_.strftime('%Y-%m-%d')
            rows = []
            for i, dist in enumerate(districts, 1):
                r = compute_row(
                    dist,
                    recv_mask  = lambda g, s=rs_d, e=re_d: (g['Complaint Date'].dt.date >= s) & (g['Complaint Date'].dt.date <= e),
                    close_mask = lambda g, s=rs_d, e=re_d: (g['Close Date'].dt.date >= s) & (g['Close Date'].dt.date <= e),
                    as_of_date = re_d
                )
                rows.append([i, dist] + r)
            district_summary_data['range'][rs_s][re_s] = rows

# Default table (today)
def build_default_district_table():
    rows = []
    if 'District Name' not in df.columns:
        return rows
    grouped = df.groupby('District Name')
    for i, dist in enumerate(districts, 1):
        g = grouped.get_group(dist) if dist in grouped.groups else pd.DataFrame()
        t_recv  = len(g)
        d_recv  = g[g['Complaint Date'].dt.date == today.date()].shape[0]
        d_cls   = g[g['Is_Closed'] & (g['Close Date'].dt.date == today.date())].shape[0]
        t_cls   = g[g['Is_Closed']].shape[0]
        r30     = g[g['Complaint Date'] >= last_30].shape[0]
        c30     = g[g['Is_Closed'] & (g['Close Date'] >= last_30)].shape[0]
        rows.append([i, dist, d_recv, t_recv, d_cls, t_cls, t_recv - t_cls, r30, c30, r30 - c30])
    return rows

default_district_rows = district_summary_data['single'].get(today_str) or build_default_district_table()

# ─────────────────────────────────────────
# 7. DAILY SUMMARY TABLE
# ─────────────────────────────────────────
logging.info("Computing daily summary...")
daily_summary_rows = []
if 'Complaint Date' in df.columns:
    start_d = max(df['Complaint Date'].min().date(), last_30.date())
    for i, ts in enumerate(pd.date_range(start_d, today), 1):
        d = ts.date()
        r_today  = df[df['Complaint Date'].dt.date == d].shape[0]
        c_today  = df[df['Is_Closed'] & (df['Close Date'].dt.date == d)].shape[0]
        t_recv   = df[df['Complaint Date'].dt.date <= d].shape[0]
        t_cls    = df[df['Is_Closed'] & (df['Close Date'].dt.date <= d)].shape[0]
        daily_summary_rows.append([i, d.strftime('%d/%m/%Y'), r_today, t_recv, c_today, t_cls, t_recv - t_cls])

# ─────────────────────────────────────────
# 8. GEO DATA FOR MAP
# ─────────────────────────────────────────
geo_points = []
if 'Latitude' in df.columns:
    geo_df = df[df['Latitude'].notna() & df['Longitude'].notna()].copy()
    for _, row in geo_df.iterrows():
        geo_points.append({
            'lat':      row['Latitude'],
            'lng':      row['Longitude'],
            'district': row.get('District Name', ''),
            'status':   row.get('Grievance Status', ''),
            'id':       str(row.get('Grievance Id', '')),
        })

# ─────────────────────────────────────────
# 9. EXCEL EXPORT (openpyxl, formatted)
# ─────────────────────────────────────────
logging.info("Writing Excel file...")

HEADER_FILL  = PatternFill('solid', start_color='1F4E79')
HEADER_FONT  = Font(bold=True, color='FFFFFF', size=10)
TOTAL_FILL   = PatternFill('solid', start_color='D6E4F0')
TOTAL_FONT   = Font(bold=True, size=10)
ALT_FILL     = PatternFill('solid', start_color='EBF5FB')
BODY_FONT    = Font(size=10)
CENTER       = Alignment(horizontal='center', vertical='center')
THIN_BORDER  = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'),  bottom=Side(style='thin')
)

def style_header(ws, row, widths):
    for col, w in enumerate(widths, 1):
        c = ws.cell(row=row, column=col)
        c.fill   = HEADER_FILL
        c.font   = HEADER_FONT
        c.alignment = CENTER
        c.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col)].width = w

def style_data_rows(ws, start_row, end_row, total_row=None):
    for r in range(start_row, end_row + 1):
        is_total = (r == total_row)
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            cell.font   = TOTAL_FONT if is_total else BODY_FONT
            cell.fill   = TOTAL_FILL if is_total else (ALT_FILL if r % 2 == 0 else PatternFill())
            cell.alignment = CENTER
            cell.border = THIN_BORDER

excel_output = f"grievance_summary_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
wb = Workbook()
wb.remove(wb.active)

# Sheet 1: District Summary
ws1 = wb.create_sheet("District Summary")
col_headers = [
    "S.No", "District",
    f"Received on {today_str}", "Total Complaints",
    f"Closed on {today_str}", "Total Closed", "Balance",
    "Received (Last 30 Days)", "Closed (Last 30 Days)", "Balance (Last 30 Days)"
]
ws1.append(col_headers)
widths1 = [6, 28, 16, 16, 14, 12, 10, 20, 20, 20]
style_header(ws1, 1, widths1)

totals = [0] * 8
for row in default_district_rows:
    ws1.append(row)
    for j in range(2, 10):
        totals[j-2] += row[j]

total_excel_row = ["", "TOTAL"] + totals
ws1.append(total_excel_row)
style_data_rows(ws1, 2, len(default_district_rows) + 1)
style_data_rows(ws1, len(default_district_rows) + 2, len(default_district_rows) + 2,
                total_row=len(default_district_rows) + 2)
ws1.freeze_panes = 'C2'

# Sheet 2: Daily Summary
ws2 = wb.create_sheet("Daily Summary")
ws2.append(["S.No", "Date", "Received Today", "Total Complaints",
            "Closed Today", "Total Closed", "Balance"])
style_header(ws2, 1, [6, 14, 16, 18, 14, 14, 10])
for row in daily_summary_rows:
    ws2.append(row)
style_data_rows(ws2, 2, len(daily_summary_rows) + 1)
ws2.freeze_panes = 'C2'

# Sheet 3: SI Performance
if si_perf:
    ws3 = wb.create_sheet("SI Performance")
    ws3.append(["SI Name", "Total", "Closed", "Pending", "Close Rate (%)"])
    style_header(ws3, 1, [40, 10, 10, 10, 16])
    for j, name in enumerate(si_perf['labels']):
        ws3.append([name, si_perf['total'][j], si_perf['closed'][j],
                    si_perf['pending'][j], f"{si_perf['closed'][j]/si_perf['total'][j]*100:.1f}%"])
    style_data_rows(ws3, 2, len(si_perf['labels']) + 1)
    ws3.freeze_panes = 'B2'

# Sheet 4: Raw Data
ws4 = wb.create_sheet("Raw Data")
raw_cols = df.columns.tolist()
ws4.append(raw_cols)
style_header(ws4, 1, [max(12, len(str(c)) + 2) for c in raw_cols])
for _, row in df.iterrows():
    ws4.append([str(v) if pd.isna(v) else v for v in row])
ws4.freeze_panes = 'B2'
ws4.auto_filter.ref = f"A1:{get_column_letter(len(raw_cols))}1"

wb.save(excel_output)
logging.info(f"Excel saved → {excel_output}")

# ─────────────────────────────────────────
# 10. HTML DASHBOARD
# ─────────────────────────────────────────
logging.info("Building HTML dashboard...")

def make_chart(cfg):
    return json.dumps(cfg)

status_chart = {
    "type": "bar",
    "data": {
        "labels": list(status_counts.keys()),
        "datasets": [{"label": "Grievances", "data": list(status_counts.values()),
                      "backgroundColor": [STATUS_COLORS.get(s, '#888') for s in status_counts]}]
    },
    "options": {"plugins": {"legend": {"display": False}},
                "scales": {"y": {"beginAtZero": True}}}
}

district_bar_chart = {
    "type": "bar",
    "data": {
        "labels": list(district_counts.keys()),
        "datasets": [{"label": "Complaints", "data": list(district_counts.values()),
                      "backgroundColor": [district_colors.get(d, '#888') for d in district_counts]}]
    },
    "options": {
        "indexAxis": "y",
        "plugins": {"legend": {"display": False}},
        "scales": {"x": {"beginAtZero": True}}
    }
}

activity_chart = {
    "type": "line",
    "data": {
        "labels": [d.strftime('%Y-%m-%d') for d in daily_df.index],
        "datasets": [
            {"label": "Received", "data": daily_df["Received"].tolist(),
             "borderColor": "#36A2EB", "backgroundColor": "rgba(54,162,235,0.1)", "fill": True, "tension": 0.3},
            {"label": "Closed",   "data": daily_df["Closed"].tolist(),
             "borderColor": "#4CAF50", "backgroundColor": "rgba(76,175,80,0.1)",  "fill": True, "tension": 0.3}
        ]
    }
}

monthly_chart = {
    "type": "line",
    "data": {
        "labels": monthly_labels,
        "datasets": [
            {"label": "Received", "data": monthly_recv, "borderColor": "#36A2EB", "tension": 0.3},
            {"label": "Closed",   "data": monthly_cls,  "borderColor": "#4CAF50", "tension": 0.3}
        ]
    }
}

severity_chart = {
    "type": "doughnut",
    "data": {
        "labels": list(severity_counts.keys()),
        "datasets": [{"data": list(severity_counts.values()),
                      "backgroundColor": ["#FF6384", "#36A2EB", "#FFCE56"]}]
    }
}

medium_chart = {
    "type": "doughnut",
    "data": {
        "labels": list(medium_counts.keys()),
        "datasets": [{"data": list(medium_counts.values()),
                      "backgroundColor": ["#4BC0C0", "#FF9F40", "#9966FF"]}]
    }
}

fault_chart = {
    "type": "bar",
    "data": {
        "labels": list(fault_counts.keys()),
        "datasets": [{"label": "Count", "data": list(fault_counts.values()),
                      "backgroundColor": "#FF6384"}]
    },
    "options": {"indexAxis": "y", "plugins": {"legend": {"display": False}},
                "scales": {"x": {"beginAtZero": True}}}
}

resolution_chart = {
    "type": "bar",
    "data": {
        "labels": list(res_buckets.keys()),
        "datasets": [{"label": "Grievances", "data": list(res_buckets.values()),
                      "backgroundColor": "#9966FF"}]
    },
    "options": {"plugins": {"legend": {"display": False}},
                "scales": {"y": {"beginAtZero": True}}}
}

si_chart = {
    "type": "bar",
    "data": {
        "labels": si_perf.get('labels', []),
        "datasets": [
            {"label": "Closed",  "data": si_perf.get('closed', []),  "backgroundColor": "#4CAF50"},
            {"label": "Pending", "data": si_perf.get('pending', []), "backgroundColor": "#FF6384"}
        ]
    },
    "options": {
        "indexAxis": "y",
        "scales": {"x": {"stacked": True, "beginAtZero": True}, "y": {"stacked": True}}
    }
}

fwd_chart = {
    "type": "bar",
    "data": {
        "labels": list(fwd_counts.keys()),
        "datasets": [{"label": "Count", "data": list(fwd_counts.values()),
                      "backgroundColor": "#FFCE56"}]
    },
    "options": {"indexAxis": "y", "plugins": {"legend": {"display": False}},
                "scales": {"x": {"beginAtZero": True}}}
}

# KPI summary
total_complaints  = len(df)
total_closed      = df['Is_Closed'].sum()
total_open        = total_complaints - total_closed
avg_resolution    = df.loc[df['Is_Closed'], 'Resolution_Days'].mean()
avg_res_str       = f"{avg_resolution:.1f}" if not pd.isna(avg_resolution) else "N/A"
closure_rate      = total_closed / total_complaints * 100 if total_complaints else 0
recv_today        = df[df['Complaint Date'].dt.date == today.date()].shape[0]
cls_today         = df[df['Is_Closed'] & (df['Close Date'].dt.date == today.date())].shape[0]

district_summary_json = json.dumps(district_summary_data)
geo_json              = json.dumps(geo_points)
precompute_start_str  = precompute_start.strftime('%Y-%m-%d')

html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Saur Samadhan Grievance Dashboard</title>
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/jquery@3.6.0/dist/jquery.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/datatables.net@1.13.6/js/jquery.dataTables.min.js"></script>
  <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/datatables.net@1.13.6/css/jquery.dataTables.min.css">
  <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css">
  <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
  <style>
    * {{ box-sizing: border-box; margin: 0; padding: 0; }}
    body {{ font-family: 'Segoe UI', Arial, sans-serif; background: #f0f4f8; color: #222; }}

    header {{ background: linear-gradient(135deg, #1a3c6e, #2a6bac); color: #fff; padding: 18px 30px;
              display: flex; justify-content: space-between; align-items: center; }}
    header h1 {{ font-size: 1.5rem; }}
    header .meta {{ font-size: 0.85rem; opacity: 0.85; text-align: right; }}

    .container {{ max-width: 1400px; margin: auto; padding: 20px; }}

    /* KPI Cards */
    .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 14px; margin-bottom: 22px; }}
    .kpi-card {{ background: #fff; border-radius: 10px; padding: 18px 14px; text-align: center;
                 box-shadow: 0 2px 8px rgba(0,0,0,0.08); border-top: 4px solid #2a6bac; }}
    .kpi-card .val {{ font-size: 2rem; font-weight: 700; color: #1a3c6e; }}
    .kpi-card .lbl {{ font-size: 0.78rem; color: #666; margin-top: 4px; }}
    .kpi-card.green  {{ border-top-color: #4CAF50; }} .kpi-card.green .val  {{ color: #2e7d32; }}
    .kpi-card.red    {{ border-top-color: #FF6384; }} .kpi-card.red .val    {{ color: #c62828; }}
    .kpi-card.orange {{ border-top-color: #FF9F40; }} .kpi-card.orange .val {{ color: #e65100; }}
    .kpi-card.purple {{ border-top-color: #9966FF; }} .kpi-card.purple .val {{ color: #4527a0; }}

    /* Charts */
    .section-title {{ font-size: 1.05rem; font-weight: 700; color: #1a3c6e; margin: 22px 0 12px;
                      padding-bottom: 6px; border-bottom: 2px solid #2a6bac; }}
    .chart-grid   {{ display: grid; gap: 16px; }}
    .chart-grid.cols-2 {{ grid-template-columns: 1fr 1fr; }}
    .chart-grid.cols-3 {{ grid-template-columns: 1fr 1fr 1fr; }}
    .chart-grid.cols-4 {{ grid-template-columns: 1fr 1fr 1fr 1fr; }}
    .chart-card {{ background: #fff; border-radius: 10px; padding: 16px;
                   box-shadow: 0 2px 8px rgba(0,0,0,0.07); }}
    .chart-card h3 {{ font-size: 0.88rem; color: #444; margin-bottom: 10px; text-align: center; font-weight: 600; }}
    .chart-card.tall {{ min-height: 400px; }}
    .chart-card canvas {{ max-height: 300px; }}

    /* Map */
    #map {{ height: 420px; border-radius: 10px; }}

    /* Tables */
    .table-section {{ background: #fff; border-radius: 10px; padding: 18px;
                      box-shadow: 0 2px 8px rgba(0,0,0,0.07); margin-bottom: 20px; }}
    .table-controls {{ display: flex; flex-wrap: wrap; gap: 14px; align-items: center; margin-bottom: 14px; }}
    .table-controls label {{ font-size: 0.88rem; color: #444; }}
    .table-controls input[type=date] {{ padding: 6px 10px; border: 1px solid #ccc; border-radius: 6px; font-size: 0.88rem; }}
    .table-controls input[type=radio] {{ margin-right: 4px; }}
    .filter-group {{ display: flex; gap: 14px; flex-wrap: wrap; align-items: center; }}

    table.dataTable {{ width: 100% !important; font-size: 0.82rem; }}
    table.dataTable thead th {{ background: #1a3c6e; color: #fff; padding: 8px; }}
    table.dataTable tbody tr:nth-child(even) {{ background: #f0f7ff; }}
    table.dataTable tbody tr:hover {{ background: #d0eaff; }}
    table.dataTable td {{ padding: 6px 10px; }}
    table.dataTable tfoot tr {{ font-weight: 700; background: #d6e4f0; }}

    .dl-btn {{ display: inline-block; background: #2a6bac; color: #fff; padding: 9px 20px;
               border-radius: 6px; text-decoration: none; font-size: 0.88rem; font-weight: 600;
               border: none; cursor: pointer; }}
    .dl-btn:hover {{ background: #1a3c6e; }}

    @media (max-width: 768px) {{
      .chart-grid.cols-2, .chart-grid.cols-3, .chart-grid.cols-4 {{ grid-template-columns: 1fr; }}
    }}
  </style>
</head>
<body>

<header>
  <h1>🌞 Saur Samadhan Grievance Dashboard</h1>
  <div class="meta">
    Generated: {today.strftime('%d %B %Y')}<br>
    Total Records: {total_complaints:,}
  </div>
</header>

<div class="container">

  <!-- KPI Cards -->
  <div class="kpi-grid" style="margin-top:18px;">
    <div class="kpi-card"><div class="val">{total_complaints:,}</div><div class="lbl">Total Complaints</div></div>
    <div class="kpi-card green"><div class="val">{total_closed:,}</div><div class="lbl">Total Closed</div></div>
    <div class="kpi-card red"><div class="val">{total_open:,}</div><div class="lbl">Total Pending</div></div>
    <div class="kpi-card"><div class="val">{closure_rate:.1f}%</div><div class="lbl">Closure Rate</div></div>
    <div class="kpi-card purple"><div class="val">{avg_res_str}</div><div class="lbl">Avg. Resolution (days)</div></div>
    <div class="kpi-card orange"><div class="val">{recv_today}</div><div class="lbl">Received Today</div></div>
    <div class="kpi-card green"><div class="val">{cls_today}</div><div class="lbl">Closed Today</div></div>
    <div class="kpi-card"><div class="val">{len(districts)}</div><div class="lbl">Districts</div></div>
  </div>

  <!-- Row 1: Status + Severity + Medium + Resolution -->
  <div class="section-title">📊 Overview Charts</div>
  <div class="chart-grid cols-4">
    <div class="chart-card"><h3>Grievance Status</h3><canvas id="statusChart"></canvas></div>
    <div class="chart-card"><h3>Severity Distribution</h3><canvas id="severityChart"></canvas></div>
    <div class="chart-card"><h3>Complaint Medium</h3><canvas id="mediumChart"></canvas></div>
    <div class="chart-card"><h3>Resolution Time (days)</h3><canvas id="resolutionChart"></canvas></div>
  </div>

  <!-- Row 2: Daily & Monthly trend -->
  <div class="section-title">📈 Trends</div>
  <div class="chart-grid cols-2">
    <div class="chart-card"><h3>Daily Activity (Last 30 Days)</h3><canvas id="activityChart"></canvas></div>
    <div class="chart-card"><h3>Monthly Trend (All Time)</h3><canvas id="monthlyChart"></canvas></div>
  </div>

  <!-- Row 3: District bar (tall) + Fault category -->
  <div class="section-title">🗺️ District & Fault Analysis</div>
  <div class="chart-grid cols-2">
    <div class="chart-card tall"><h3>Complaints by District</h3><canvas id="districtChart" style="max-height:500px;"></canvas></div>
    <div class="chart-card"><h3>Fault Category Breakdown</h3><canvas id="faultChart"></canvas></div>
  </div>

  <!-- Row 4: SI Performance + Forwarding Status -->
  <div class="section-title">🏢 Agency & Escalation</div>
  <div class="chart-grid cols-2">
    <div class="chart-card tall"><h3>Top 15 SI Performance (Closed vs Pending)</h3><canvas id="siChart" style="max-height:500px;"></canvas></div>
    <div class="chart-card"><h3>Forwarding / Escalation Status</h3><canvas id="fwdChart"></canvas></div>
  </div>

  <!-- Map -->
  <div class="section-title">📍 Geo Map of Grievances</div>
  <div class="chart-card">
    <div id="map"></div>
    <p style="font-size:0.75rem;color:#888;margin-top:6px;">Showing {len(geo_points):,} geo-tagged grievances.
    Green = Closed, Orange = InProgress, Red = Open, Teal = Verified.</p>
  </div>

  <!-- District Summary Table -->
  <div class="section-title">📋 District-wise Summary</div>
  <div class="table-section">
    <div class="table-controls">
      <div class="filter-group">
        <label><input type="radio" name="dft" value="single" checked onchange="togglePickers()"> Single Date</label>
        <label><input type="radio" name="dft" value="range"  onchange="togglePickers()"> Date Range</label>
      </div>
      <div id="singlePicker">
        <label>Date: <input type="date" id="singleDate" value="{today_str}"
          min="{precompute_start_str}" max="{today_str}" onchange="refreshDistrictTable()"></label>
      </div>
      <div id="rangePicker" style="display:none;">
        <label>From: <input type="date" id="startDate" value="{precompute_start_str}"
          min="{precompute_start_str}" max="{today_str}" onchange="refreshDistrictTable()"></label>
        <label>To: <input type="date" id="endDate"   value="{today_str}"
          min="{precompute_start_str}" max="{today_str}" onchange="refreshDistrictTable()"></label>
      </div>
      <a href="{excel_output}" download class="dl-btn">⬇ Download Excel</a>
    </div>
    <table id="districtTable" class="display" style="width:100%">
      <thead><tr>
        <th>S.No</th><th>District</th>
        <th id="col-recv">Received</th><th>Total Recv</th>
        <th id="col-cls">Closed</th><th>Total Closed</th><th>Balance</th>
        <th>Recv (30d)</th><th>Closed (30d)</th><th>Bal (30d)</th>
      </tr></thead>
      <tfoot><tr><th colspan="2">Total</th>
        <th id="ft0"></th><th id="ft1"></th><th id="ft2"></th>
        <th id="ft3"></th><th id="ft4"></th><th id="ft5"></th>
        <th id="ft6"></th><th id="ft7"></th>
      </tr></tfoot>
    </table>
  </div>

  <!-- Daily Summary Table -->
  <div class="section-title">📅 Daily Complaints Summary (Last 30 Days)</div>
  <div class="table-section">
    <table id="dailyTable" class="display" style="width:100%">
      <thead><tr>
        <th>S.No</th><th>Date</th><th>Received Today</th><th>Total Received</th>
        <th>Closed Today</th><th>Total Closed</th><th>Balance</th>
      </tr></thead>
    </table>
  </div>

</div><!-- /container -->

<script>
// ── Data from Python ──────────────────────────
const districtData = {district_summary_json};
const geoPoints    = {geo_json};
const dailyRows    = {json.dumps(daily_summary_rows)};

// ── Charts ────────────────────────────────────
new Chart(document.getElementById('statusChart'),     {make_chart(status_chart)});
new Chart(document.getElementById('severityChart'),   {make_chart(severity_chart)});
new Chart(document.getElementById('mediumChart'),     {make_chart(medium_chart)});
new Chart(document.getElementById('resolutionChart'), {make_chart(resolution_chart)});
new Chart(document.getElementById('activityChart'),   {make_chart(activity_chart)});
new Chart(document.getElementById('monthlyChart'),    {make_chart(monthly_chart)});
new Chart(document.getElementById('faultChart'),      {make_chart(fault_chart)});
new Chart(document.getElementById('siChart'),         {make_chart(si_chart)});
new Chart(document.getElementById('fwdChart'),        {make_chart(fwd_chart)});
new Chart(document.getElementById('districtChart'),   {make_chart(district_bar_chart)});

// ── Geo Map ───────────────────────────────────
const map = L.map('map').setView([21.3, 82.0], 7);
L.tileLayer('https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{
  attribution: '© OpenStreetMap contributors'
}}).addTo(map);

const statusColorMap = {{
  'Closed':'#36A2EB', 'InProgress':'#FF9F40', 'Open':'#FF6384', 'Verified':'#4BC0C0'
}};

geoPoints.forEach(p => {{
  const color = statusColorMap[p.status] || '#999';
  L.circleMarker([p.lat, p.lng], {{ radius: 6, color: color, fillColor: color, fillOpacity: 0.8 }})
   .bindPopup(`<b>ID:</b> ${{p.id}}<br><b>District:</b> ${{p.district}}<br><b>Status:</b> ${{p.status}}`)
   .addTo(map);
}});

// ── District DataTable ────────────────────────
let districtDT = null;

function togglePickers() {{
  const mode = $('input[name="dft"]:checked').val();
  $('#singlePicker').toggle(mode === 'single');
  $('#rangePicker').toggle(mode === 'range');
  refreshDistrictTable();
}}

function refreshDistrictTable() {{
  const mode  = $('input[name="dft"]:checked').val();
  let rows = [], hRecv = 'Received', hCls = 'Closed';

  if (mode === 'single') {{
    const d = $('#singleDate').val();
    rows  = districtData.single[d] || [];
    hRecv = 'Received on ' + d;
    hCls  = 'Closed on ' + d;
  }} else {{
    const s = $('#startDate').val(), e = $('#endDate').val();
    rows  = (districtData.range[s] && districtData.range[s][e]) || [];
    hRecv = 'Received ' + s + '→' + e;
    hCls  = 'Closed '  + s + '→' + e;
  }}

  $('#col-recv').text(hRecv);
  $('#col-cls').text(hCls);

  if (districtDT) {{ districtDT.destroy(); }}

  districtDT = $('#districtTable').DataTable({{
    data: rows,
    columns: [
      {{data:0}},{{data:1}},{{data:2}},{{data:3}},{{data:4}},
      {{data:5}},{{data:6}},{{data:7}},{{data:8}},{{data:9}}
    ],
    pageLength: -1,
    lengthMenu: [[25, 50, -1],[25, 50, "All"]],
    ordering: true, searching: false, info: false,
    order: [[3, 'desc']]
  }});

  // Footer totals
  const cols = [2,3,4,5,6,7,8,9];
  cols.forEach((ci, fi) => {{
    const sum = rows.reduce((acc, r) => acc + (r[ci] || 0), 0);
    $('#ft' + fi).text(sum);
  }});
}}

// ── Daily DataTable ───────────────────────────
$(document).ready(function() {{
  $('#dailyTable').DataTable({{
    data: dailyRows,
    columns: [
      {{data:0}},{{data:1}},{{data:2}},{{data:3}},{{data:4}},{{data:5}},{{data:6}}
    ],
    pageLength: 30,
    lengthMenu: [[30, 50, -1],[30, 50, "All"]],
    ordering: true, searching: false,
    order: [[0, 'desc']]
  }});

  refreshDistrictTable();
}});
</script>
</body>
</html>"""

output_html = f"grievance_dashboard_{datetime.now().strftime('%Y%m%d_%H%M')}.html"
with open(output_html, 'w', encoding='utf-8') as f:
    f.write(html)

print(f"\n✅ HTML Dashboard → {output_html}")
print(f"✅ Excel Summary  → {excel_output}")
print(f"\n📊 Summary:")
print(f"   Total Complaints : {total_complaints:,}")
print(f"   Closed           : {total_closed:,} ({closure_rate:.1f}%)")
print(f"   Pending          : {total_open:,}")
print(f"   Avg Resolution   : {avg_res_str} days")
print(f"   Districts        : {len(districts)}")
print(f"   Geo-tagged       : {len(geo_points):,}")
