from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for
import pandas as pd
import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference, PieChart
from openpyxl.chart.series import DataPoint
import os, io, json
from datetime import datetime, timedelta
import calendar
import re
import warnings
warnings.filterwarnings('ignore')

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['REPORT_FOLDER'] = 'reports'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024
TRAINING_DATA_PATH = 'data/final_dataset_.xlsx'

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['REPORT_FOLDER'], exist_ok=True)


# ─── Data Engine ─────────────────────────────────────────────────────────────

class DataEngine:
    def __init__(self, df: pd.DataFrame):
        self.df = self._prepare(df)

    def _prepare(self, df: pd.DataFrame) -> pd.DataFrame:
        date_cols = ['Received_Date', 'Forward_Date', 'Return_Date', 'NSN_Allotment_Date']
        for c in date_cols:
            if c in df.columns:
                df[c] = pd.to_datetime(df[c], dayfirst=True, errors='coerce')
        return df

    # ── Filtering ──
    def filter(self, start, end, col='Received_Date'):
        m = (self.df[col] >= pd.Timestamp(start)) & (self.df[col] <= pd.Timestamp(end))
        return self.df[m]

    # ── Monthly period helper ──
    @staticmethod
    def monthly_ranges(year, month):
        first = datetime(year, month, 1)
        last  = datetime(year, month, calendar.monthrange(year, month)[1])
        return first, last

    # ── Quarterly ──
    @staticmethod
    def quarterly_ranges(year, quarter):
        starts = {1:(1,1), 2:(4,1), 3:(7,1), 4:(10,1)}
        ends   = {1:(3,31),2:(6,30),3:(9,30),4:(12,31)}
        s = starts[quarter]; e = ends[quarter]
        return datetime(year, s[0], s[1]), datetime(year, e[0], e[1])

    # ── Half-Yearly ──
    @staticmethod
    def half_yearly_ranges(year, half):
        if half == 1:
            return datetime(year, 1, 1), datetime(year, 6, 30)
        return datetime(year, 7, 1), datetime(year, 12, 31)

    # ── Annual ──
    @staticmethod
    def annual_ranges(year):
        return datetime(year, 1, 1), datetime(year, 12, 31)

    # ── Summary Stats ──
    def summary(self, filtered_df):
        total     = len(filtered_df)
        fwd       = filtered_df['Forward_Date'].notna().sum()
        nsn       = filtered_df['NSN_Allotment_Date'].notna().sum()
        returned  = filtered_df['Return_Date'].notna().sum()
        pending   = total - returned
        accuracy  = round((nsn / total * 100), 2) if total else 0
        by_dpsu   = filtered_df.groupby('DPSU').size().to_dict() if 'DPSU' in filtered_df.columns else {}
        by_ncb    = filtered_df.groupby('NCB').size().to_dict()  if 'NCB'  in filtered_df.columns else {}
        by_equip  = filtered_df.groupby('Equipment_Name').size().nlargest(10).to_dict() if 'Equipment_Name' in filtered_df.columns else {}

        # MRC stats
        avg_mrc   = round(filtered_df['MRC'].mean(), 2) if 'MRC' in filtered_df.columns and total else 0

        # Processing time
        if 'Received_Date' in filtered_df.columns and 'Forward_Date' in filtered_df.columns:
            proc = (filtered_df['Forward_Date'] - filtered_df['Received_Date']).dt.days.dropna()
            avg_proc = round(proc.mean(), 1) if len(proc) else 0
        else:
            avg_proc = 0

        return {
            'total': int(total),
            'forwarded': int(fwd),
            'nsn_allotted': int(nsn),
            'returned': int(returned),
            'pending': int(pending),
            'accuracy': float(accuracy),
            'by_dpsu': {k: int(v) for k, v in by_dpsu.items()},
            'by_ncb': {k: int(v) for k, v in by_ncb.items()},
            'by_equipment': {k: int(v) for k, v in by_equip.items()},
            'avg_mrc': float(avg_mrc),
            'avg_processing_days': float(avg_proc),
        }

    def group_for_report(self, filtered_df):
        """Group data by DPSU + Equipment for the codification-style report."""
        rows = []
        if filtered_df.empty:
            return rows
        grp = filtered_df.groupby(['DPSU', 'Equipment_Name'])
        for (dpsu, equip), sub in grp:
            rows.append({
                'dpsu': dpsu,
                'equipment': equip,
                'total_items': len(sub),
                'forwarded': int(sub['Forward_Date'].notna().sum()),
                'nsn_allotted': int(sub['NSN_Allotment_Date'].notna().sum()),
                'returned': int(sub['Return_Date'].notna().sum()),
                'pending': len(sub) - int(sub['Return_Date'].notna().sum()),
                'avg_mrc': round(sub['MRC'].mean(), 1) if 'MRC' in sub.columns else 0,
            })
        return rows


# ─── Excel Report Builder ────────────────────────────────────────────────────

COLOURS = {
    'header_bg': '1B3A6B',   # deep navy
    'header_fg': 'FFFFFF',
    'sub_bg':    '2E6DA4',
    'sub_fg':    'FFFFFF',
    'alt1':      'EBF2FA',
    'alt2':      'FFFFFF',
    'total_bg':  '0D2240',
    'total_fg':  'FFFFFF',
    'accent':    'FFD700',   # gold
    'green':     '1A7A4A',
    'red':       'C0392B',
}

def thin_border():
    s = Side(style='thin', color='BBBBBB')
    return Border(left=s, right=s, top=s, bottom=s)

def thick_border():
    s = Side(style='medium', color='1B3A6B')
    return Border(left=s, right=s, top=s, bottom=s)

def hdr_fill(color=None):
    return PatternFill('solid', fgColor=color or COLOURS['header_bg'])

def cell_style(ws, cell, value, bold=False, color=None, bg=None, size=10,
               align='left', border=True, wrap=False, num_fmt=None):
    c = ws[cell]
    c.value = value
    c.font  = Font(bold=bold, color=color or '000000', size=size,
                   name='Calibri')
    if bg:
        c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical='center',
                            wrap_text=wrap)
    if border:
        c.border = thin_border()
    if num_fmt:
        c.number_format = num_fmt
    return c


def build_monthly_report(engine: DataEngine, year: int, month: int) -> str:
    start, end = DataEngine.monthly_ranges(year, month)
    filt = engine.filter(start, end)
    stats = engine.summary(filt)
    rows  = engine.group_for_report(filt)
    month_name = start.strftime('%B %Y').upper()
    return _build_report(stats, rows, f'CODIFICATION SUMMARY FOR THE MONTH OF {month_name}',
                         f'monthly_{year}_{month:02d}', 'MONTHLY')


def build_quarterly_report(engine: DataEngine, year: int, quarter: int) -> str:
    start, end = DataEngine.quarterly_ranges(year, quarter)
    filt = engine.filter(start, end)
    stats = engine.summary(filt)
    rows  = engine.group_for_report(filt)
    label = f'Q{quarter} {year}'
    return _build_report(stats, rows, f'CODIFICATION SUMMARY FOR {label}',
                         f'quarterly_{year}_Q{quarter}', 'QUARTERLY')


def build_half_yearly_report(engine: DataEngine, year: int, half: int) -> str:
    start, end = DataEngine.half_yearly_ranges(year, half)
    filt = engine.filter(start, end)
    stats = engine.summary(filt)
    rows  = engine.group_for_report(filt)
    h_label = f'H{half} {year}'
    return _build_report(stats, rows, f'CODIFICATION SUMMARY FOR {h_label}',
                         f'halfyearly_{year}_H{half}', 'HALF-YEARLY')


def build_annual_report(engine: DataEngine, year: int) -> str:
    start, end = DataEngine.annual_ranges(year)
    filt = engine.filter(start, end)
    stats = engine.summary(filt)
    rows  = engine.group_for_report(filt)
    return _build_report(stats, rows, f'CODIFICATION SUMMARY FOR YEAR {year}',
                         f'annual_{year}', 'ANNUAL')


def _build_report(stats, rows, title, filename_base, report_type):
    wb = Workbook()

    # ── Sheet 1: Summary ──────────────────────────────────────────────────────
    ws = wb.active
    ws.title = 'Codification Summary'
    ws.sheet_view.showGridLines = False

    # Column widths
    widths = [6, 20, 40, 18, 20, 18, 12, 12, 12, 16, 20, 14, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Row heights
    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 50
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 35
    ws.row_dimensions[5].height = 50

    # ── HEADER BANNER ──
    ws.merge_cells('A1:M1')
    c = ws['A1']
    c.value = 'DEFENCE STANDARDISATION, BENGALURU'
    c.font  = Font(bold=True, color=COLOURS['accent'], size=16, name='Calibri')
    c.fill  = hdr_fill(COLOURS['header_bg'])
    c.alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('A2:M2')
    c = ws['A2']
    c.value = title
    c.font  = Font(bold=True, color='FFFFFF', size=14, name='Calibri')
    c.fill  = hdr_fill(COLOURS['sub_bg'])
    c.alignment = Alignment(horizontal='center', vertical='center')

    # ── Meta info row ──
    ws.merge_cells('A3:D3')
    ws['A3'].value = f'Report Type: {report_type}'
    ws['A3'].font  = Font(bold=True, size=9, color='555555', name='Calibri')
    ws['A3'].alignment = Alignment(horizontal='left', vertical='center')

    ws.merge_cells('E3:I3')
    ws['E3'].value = f'Generated: {datetime.now().strftime("%d-%b-%Y %H:%M")}'
    ws['E3'].font  = Font(size=9, color='555555', name='Calibri')
    ws['E3'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('J3:M3')
    ws['J3'].value = f'Accuracy: {stats["accuracy"]}%'
    ws['J3'].font  = Font(bold=True, size=9,
                          color=COLOURS['green'] if stats['accuracy'] >= 80 else COLOURS['red'],
                          name='Calibri')
    ws['J3'].alignment = Alignment(horizontal='right', vertical='center')

    # ── KPI boxes row 4 ──
    kpis = [
        ('Total Items', stats['total'], 'A4:C4'),
        ('Forwarded to DCA', stats['forwarded'], 'D4:F4'),
        ('NSN Allotted', stats['nsn_allotted'], 'G4:I4'),
        ('Returned', stats['returned'], 'J4:L4'),
    ]
    for label, val, merge in kpis:
        ws.merge_cells(merge)
        start_cell = merge.split(':')[0]
        c = ws[start_cell]
        c.value = f'{label}\n{val}'
        c.font  = Font(bold=True, color='FFFFFF', size=11, name='Calibri')
        c.fill  = hdr_fill('1B3A6B')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = thick_border()

    ws.merge_cells('M4:M4')
    ws['M4'].value = f'Pending\n{stats["pending"]}'
    ws['M4'].font  = Font(bold=True, color='FFFFFF', size=11, name='Calibri')
    ws['M4'].fill  = hdr_fill('C0392B')
    ws['M4'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws['M4'].border = thick_border()

    # ── Column Headers ──
    headers = ['S.No', 'AsHSP/DPSU', 'NAME OF EQPT', 'TOTAL ITEMS',
               'As per DPSU/AsHSP MRLS', 'TOTAL CODIFIED', 'FWD TO DCA',
               'NSN ALLOTED', 'RETURNED', 'PENDING', 'MRC (Avg)', 'ACCURACY %', 'REMARKS']
    for col, h in enumerate(headers, 1):
        c2 = ws.cell(row=5, column=col)
        c2.value = h
        c2.font  = Font(bold=True, color='FFFFFF', size=9, name='Calibri')
        c2.fill  = hdr_fill('0D2240')
        c2.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c2.border = thick_border()
    ws.row_dimensions[5].height = 40

    # ── Data Rows ──
    current_row = 6
    sno         = 1
    prev_dpsu   = None
    dpsu_start  = 6

    dpsu_groups = {}
    for r in rows:
        dpsu_groups.setdefault(r['dpsu'], []).append(r)

    for dpsu_idx, (dpsu, items) in enumerate(dpsu_groups.items(), 1):
        dpsu_start = current_row
        for item_idx, item in enumerate(items):
            bg = COLOURS['alt1'] if current_row % 2 == 0 else COLOURS['alt2']
            acc = round(item['nsn_allotted'] / item['total_items'] * 100, 1) if item['total_items'] else 0

            # S.No — only on first item of DPSU
            ws.cell(row=current_row, column=1).value  = dpsu_idx if item_idx == 0 else ''
            ws.cell(row=current_row, column=1).font   = Font(bold=True, size=9, name='Calibri')
            ws.cell(row=current_row, column=1).fill   = PatternFill('solid', fgColor=bg)
            ws.cell(row=current_row, column=1).alignment = Alignment(horizontal='center', vertical='center')
            ws.cell(row=current_row, column=1).border = thin_border()

            # DPSU — only on first item
            ws.cell(row=current_row, column=2).value  = dpsu if item_idx == 0 else ''
            ws.cell(row=current_row, column=2).font   = Font(bold=(item_idx==0), size=9,
                                                              color=COLOURS['sub_bg'] if item_idx==0 else '000000',
                                                              name='Calibri')
            ws.cell(row=current_row, column=2).fill   = PatternFill('solid', fgColor=bg)
            ws.cell(row=current_row, column=2).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            ws.cell(row=current_row, column=2).border = thin_border()

            data_vals = [item['equipment'], item['total_items'], '',
                         item['total_items'], item['forwarded'],
                         item['nsn_allotted'], item['returned'],
                         item['pending'], round(item['avg_mrc'], 1),
                         f'{acc}%', '']
            for col_off, val in enumerate(data_vals, 3):
                c3 = ws.cell(row=current_row, column=col_off)
                c3.value = val
                c3.font  = Font(size=9, name='Calibri')
                c3.fill  = PatternFill('solid', fgColor=bg)
                c3.alignment = Alignment(horizontal='center' if col_off > 3 else 'left',
                                         vertical='center', wrap_text=(col_off==3))
                c3.border = thin_border()

            ws.row_dimensions[current_row].height = 20
            current_row += 1

    # ── TOTAL Row ──
    ws.merge_cells(f'A{current_row}:B{current_row}')
    c = ws[f'A{current_row}']
    c.value = 'TOTAL'
    c.font  = Font(bold=True, color='FFFFFF', size=10, name='Calibri')
    c.fill  = hdr_fill(COLOURS['total_bg'])
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = thick_border()

    total_vals = ['', stats['total'], '', stats['total'],
                  stats['forwarded'], stats['nsn_allotted'],
                  stats['returned'], stats['pending'],
                  stats['avg_mrc'],
                  f"{stats['accuracy']}%", '']
    for col_off, val in enumerate(total_vals, 3):
        c4 = ws.cell(row=current_row, column=col_off)
        c4.value = val
        c4.font  = Font(bold=True, color='FFFFFF', size=9, name='Calibri')
        c4.fill  = hdr_fill(COLOURS['total_bg'])
        c4.alignment = Alignment(horizontal='center', vertical='center')
        c4.border = thick_border()
    ws.row_dimensions[current_row].height = 22

    # ── Footer ──
    footer_row = current_row + 2
    ws.merge_cells(f'A{footer_row}:M{footer_row}')
    c = ws[f'A{footer_row}']
    c.value = 'Developed by: Cobra Tech, ABVGIET Shimla'
    c.font  = Font(italic=True, size=8, color='888888', name='Calibri')
    c.alignment = Alignment(horizontal='right', vertical='center')

    # ── Sheet 2: DPSU Breakdown ───────────────────────────────────────────────
    ws2 = wb.create_sheet('DPSU Analysis')
    ws2.sheet_view.showGridLines = False
    ws2.column_dimensions['A'].width = 22
    ws2.column_dimensions['B'].width = 14
    ws2.column_dimensions['C'].width = 14
    ws2.column_dimensions['D'].width = 14
    ws2.column_dimensions['E'].width = 16

    ws2.merge_cells('A1:E1')
    c = ws2['A1']
    c.value = 'DPSU-WISE BREAKDOWN'
    c.font  = Font(bold=True, color='FFFFFF', size=13, name='Calibri')
    c.fill  = hdr_fill()
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws2.row_dimensions[1].height = 30

    h2 = ['DPSU', 'Total Items', 'NSN Allotted', 'Returned', 'Accuracy %']
    for col, h in enumerate(h2, 1):
        c2 = ws2.cell(row=2, column=col)
        c2.value = h
        c2.font  = Font(bold=True, color='FFFFFF', size=9, name='Calibri')
        c2.fill  = hdr_fill('0D2240')
        c2.alignment = Alignment(horizontal='center', vertical='center')
        c2.border = thin_border()
    ws2.row_dimensions[2].height = 22

    for r_idx, (dpsu, cnt) in enumerate(stats['by_dpsu'].items(), 3):
        bg = COLOURS['alt1'] if r_idx % 2 == 0 else COLOURS['alt2']
        dpsu_rows = [x for x in rows if x['dpsu'] == dpsu]
        tot_nsn   = sum(x['nsn_allotted'] for x in dpsu_rows)
        tot_ret   = sum(x['returned']     for x in dpsu_rows)
        acc_d     = round(tot_nsn / cnt * 100, 1) if cnt else 0
        for col, val in enumerate([dpsu, cnt, tot_nsn, tot_ret, f'{acc_d}%'], 1):
            c3 = ws2.cell(row=r_idx, column=col)
            c3.value = val
            c3.font  = Font(size=9, name='Calibri')
            c3.fill  = PatternFill('solid', fgColor=bg)
            c3.alignment = Alignment(horizontal='center' if col > 1 else 'left', vertical='center')
            c3.border = thin_border()
        ws2.row_dimensions[r_idx].height = 18

    # ── Sheet 3: Service-Wise ─────────────────────────────────────────────────
    ws3 = wb.create_sheet('Service Breakdown')
    ws3.sheet_view.showGridLines = False
    ws3.column_dimensions['A'].width = 18
    ws3.column_dimensions['B'].width = 14

    ws3.merge_cells('A1:B1')
    c = ws3['A1']
    c.value = 'SERVICE-WISE DISTRIBUTION'
    c.font  = Font(bold=True, color='FFFFFF', size=13, name='Calibri')
    c.fill  = hdr_fill()
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws3.row_dimensions[1].height = 30

    for col, h in enumerate(['Service', 'Total Items'], 1):
        c2 = ws3.cell(row=2, column=col)
        c2.value = h
        c2.font  = Font(bold=True, color='FFFFFF', size=9, name='Calibri')
        c2.fill  = hdr_fill('0D2240')
        c2.alignment = Alignment(horizontal='center', vertical='center')
        c2.border = thin_border()
    ws3.row_dimensions[2].height = 22

    for r_idx, (svc, cnt) in enumerate(stats['by_ncb'].items(), 3):
        bg = COLOURS['alt1'] if r_idx % 2 == 0 else COLOURS['alt2']
        for col, val in enumerate([svc, cnt], 1):
            c3 = ws3.cell(row=r_idx, column=col)
            c3.value = val
            c3.font  = Font(size=9, name='Calibri')
            c3.fill  = PatternFill('solid', fgColor=bg)
            c3.alignment = Alignment(horizontal='center' if col > 1 else 'left', vertical='center')
            c3.border = thin_border()
        ws3.row_dimensions[r_idx].height = 18

    # ── Save ──────────────────────────────────────────────────────────────────
    out_path = os.path.join('reports', f'{filename_base}.xlsx')
    wb.save(out_path)
    return out_path


# ─── Routes ──────────────────────────────────────────────────────────────────

@app.route('/')
def home():
    return render_template('index.html')

@app.route('/dashboard')
def dashboard():
    return render_template('dashboard.html')

@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400
    f = request.files['file']
    if not f.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'error': 'Only Excel files supported'}), 400

    path = os.path.join(app.config['UPLOAD_FOLDER'], f.filename)
    f.save(path)

    try:
        df = pd.read_excel(path)
        cols = list(df.columns)
        rows = len(df)
        preview = df.head(5).fillna('').to_dict(orient='records')
        return jsonify({'success': True, 'columns': cols, 'rows': rows,
                        'preview': preview, 'filename': f.filename})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/analyze', methods=['POST'])
def analyze():
    data = request.json
    filename = data.get('filename')
    path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    if not os.path.exists(path):
        path = TRAINING_DATA_PATH

    df = pd.read_excel(path)
    engine = DataEngine(df)

    # Return quick stats on full dataset
    stats = engine.summary(df)
    # date range
    if 'Received_Date' in df.columns:
        dates = pd.to_datetime(df['Received_Date'], dayfirst=True, errors='coerce').dropna()
        stats['date_min'] = dates.min().strftime('%d-%b-%Y') if len(dates) else 'N/A'
        stats['date_max'] = dates.max().strftime('%d-%b-%Y') if len(dates) else 'N/A'
    else:
        stats['date_min'] = stats['date_max'] = 'N/A'

    return jsonify(stats)


@app.route('/generate', methods=['POST'])
def generate():
    data = request.json
    report_type = data.get('report_type')   # monthly | quarterly | halfyearly | annual
    year        = int(data.get('year', datetime.now().year))
    filename    = data.get('filename')

    path = os.path.join(app.config['UPLOAD_FOLDER'], filename) if filename else TRAINING_DATA_PATH
    if not os.path.exists(path):
        path = TRAINING_DATA_PATH

    df = pd.read_excel(path)
    engine = DataEngine(df)

    try:
        if report_type == 'monthly':
            month   = int(data.get('month', 1))
            out = build_monthly_report(engine, year, month)
        elif report_type == 'quarterly':
            quarter = int(data.get('quarter', 1))
            out = build_quarterly_report(engine, year, quarter)
        elif report_type == 'halfyearly':
            half = int(data.get('half', 1))
            out = build_half_yearly_report(engine, year, half)
        elif report_type == 'annual':
            out = build_annual_report(engine, year)
        else:
            return jsonify({'error': 'Unknown report type'}), 400

        # Quick accuracy stats for response
        start_map = {
            'monthly': DataEngine.monthly_ranges(year, int(data.get('month',1))),
            'quarterly': DataEngine.quarterly_ranges(year, int(data.get('quarter',1))),
            'halfyearly': DataEngine.half_yearly_ranges(year, int(data.get('half',1))),
            'annual': DataEngine.annual_ranges(year),
        }
        s, e = start_map[report_type]
        filt = engine.filter(s, e)
        stats = engine.summary(filt)

        return jsonify({'success': True, 'file': out, 'stats': stats,
                        'filename': os.path.basename(out)})
    except Exception as ex:
        import traceback
        return jsonify({'error': str(ex), 'trace': traceback.format_exc()}), 500


@app.route('/download/<filename>')
def download(filename):
    path = os.path.join(app.config['REPORT_FOLDER'], filename)
    if not os.path.exists(path):
        return "File not found", 404
    return send_file(os.path.abspath(path), as_attachment=True,
                     download_name=filename,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/training_stats')
def training_stats():
    df = pd.read_excel(TRAINING_DATA_PATH)
    engine = DataEngine(df)
    stats = engine.summary(df)
    dpsu_list = sorted(df['DPSU'].dropna().unique().tolist()) if 'DPSU' in df.columns else []
    stats['dpsu_list'] = dpsu_list
    stats['total_rows'] = len(df)
    return jsonify(stats)


if __name__ == '__main__':
    app.run(debug=True, port=5000)