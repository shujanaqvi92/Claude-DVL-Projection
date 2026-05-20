"""Build Q2 2026 Weekly Variance Report v2.
v2 changes:
  - Single-visit trial handling (S+R combined for sites with randomization goal = 0)
  - Per-protocol BIRC detail tab with goals + pace
  - Fix San Antonio goal (was 0/0/0, should be 6/0/9)
"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from datetime import date

REPORT_DATE = date(2026, 5, 19)
Q2_START = date(2026, 4, 1)
Q2_END = date(2026, 6, 30)
DAYS_IN_Q2 = (Q2_END - Q2_START).days + 1
DAYS_ELAPSED = (REPORT_DATE - Q2_START).days + 1
PCT_ELAPSED = DAYS_ELAPSED / DAYS_IN_Q2

# Q2 2026 goals from Cortney's Projections.xlsx (corrected SAT to 6/0/9)
SITE_GOALS = {
    'BIRC':                    {'screening': 154, 'randomization': 27, 'total': 257, 'single_visit': False},
    'HRAS':                    {'screening': 4,   'randomization': 1,  'total': 23,  'single_visit': False},
    'TARA':                    {'screening': 6,   'randomization': 7,  'total': 27,  'single_visit': False},
    'Kingsland Pediatrics':    {'screening': 50,  'randomization': 0,  'total': 50,  'single_visit': True},
    'RC':                      {'screening': 110, 'randomization': 23, 'total': 459, 'single_visit': False},
    'McAllen':                 {'screening': 159, 'randomization': 27, 'total': 275, 'single_visit': False},
    'Angiocardiac Care of TX': {'screening': 41,  'randomization': 9,  'total': 93,  'single_visit': False},
    'Nova Oncology':           {'screening': 2,   'randomization': 2,  'total': 8,   'single_visit': False},
    'San Antonio':             {'screening': 6,   'randomization': 0,  'total': 9,   'single_visit': True},
    'Alabama':                 {'screening': 10,  'randomization': 0,  'total': 12,  'single_visit': True},
    'Louisiana':               {'screening': 0,   'randomization': 0,  'total': 0,   'single_visit': False},
    'Dallas Heart & Vascular': {'screening': 43,  'randomization': 7,  'total': 132, 'single_visit': False},
    'Mercy Family Clinic':     {'screening': 19,  'randomization': 2,  'total': 70,  'single_visit': False},
    'Los Angeles':             {'screening': 10,  'randomization': 4,  'total': 27,  'single_visit': False},
    'RPN':                     {'screening': 261, 'randomization': 32, 'total': 526, 'single_visit': False},
    'Redding':                 {'screening': 44,  'randomization': 14, 'total': 153, 'single_visit': False},
}

COM_ASSIGN = {
    'BIRC': 'Cindy Ortega', 'HRAS': 'Cindy Ortega', 'TARA': 'Cindy Ortega',
    'Kingsland Pediatrics': 'Cindy Ortega', 'RC': 'Cindy Ortega',
    'McAllen': 'Adriana Lagos', 'Angiocardiac Care of TX': 'Adriana Lagos',
    'Nova Oncology': 'Adriana Lagos', 'Alabama': 'Adriana Lagos',
    'Louisiana': 'Adriana Lagos', 'San Antonio': 'Adriana Lagos',
    'Mercy Family Clinic': 'Arman Hossain', 'Dallas Heart & Vascular': 'Arman Hossain',
    'Los Angeles': 'Arman Hossain', 'Redding': 'Arman Hossain',
    'RPN': 'Abid Ahsan',
}

# BIRC per-protocol Q2 goals from projections file
# Mapping: DVL_protocol_name -> {'screening_goal', 'randomization_goal'}
# (PS + main rows from projections collapsed since DVL doesn't distinguish)
BIRC_PROTO_GOALS = {
    '(MALO) N1T-MC-MALO':         {'screen_goal': 80, 'rand_goal': 4,  'note': 'PS + main screen rows combined'},
    '(GZPT) J2A-MC-GZPT':         {'screen_goal': 33, 'rand_goal': 6,  'note': 'PS + main screen rows combined'},
    '(Astrazeneca) D6973C00001':  {'screen_goal': 6,  'rand_goal': 3,  'note': ''},
    '(Boehringer) 1404-0044':     {'screen_goal': 14, 'rand_goal': 4,  'note': 'PS + main screen rows combined'},
    '(GZPR) J2A-MC-GZPR':         {'screen_goal': 5,  'rand_goal': 1,  'note': ''},
    '(GB) GB-0895-301':           {'screen_goal': 3,  'rand_goal': 2,  'note': ''},
    '(Astrazeneca) D5989C00001':  {'screen_goal': 2,  'rand_goal': 1,  'note': ''},
    '(Corvus) CPI-818-006':       {'screen_goal': 3,  'rand_goal': 1,  'note': ''},
    # Protocols with a goal but no DVL activity yet:
    '1404-0064':                  {'screen_goal': 2,  'rand_goal': 1,  'note': 'Cirrhosis — no DVL activity'},
    '(Pfizer) C5041047':          {'screen_goal': 1,  'rand_goal': 1,  'note': 'UC — no DVL activity'},
    '(Amgen) 20230227':           {'screen_goal': 2,  'rand_goal': 1,  'note': 'Obesity/HF — no DVL activity'},
    'ANT-010':                    {'screen_goal': 1,  'rand_goal': 1,  'note': 'AF — no DVL activity'},
    '222714':                     {'screen_goal': 2,  'rand_goal': 1,  'note': 'COPD/T2I — no DVL activity'},
}
# Follow-Up-Only protocols listed in projections (no screening/rand goal but tracked):
BIRC_FOLLOWUP_ONLY = [
    'ABX464-107 (UC, FU only)',
    'NN9931-4553 (NASH, FU only)',
    'I8F-MC-GPIJ (Obesity, FU only)',
    'EX6018-4758 (CVD/CKD, FU only)',
    'D6972C00003 (CKD, FU only)',
    'J1I-MC-GZBO (CV outcomes, FU only)',
    'J2T-MC-KGCE (AtD, FU only)',
]

with open('/sessions/beautiful-serene-thompson/mnt/outputs/q2_counts.json') as f:
    COUNTS = json.load(f)

# Styles
FONT_HEADER = Font(name='Arial', bold=True, color='FFFFFF', size=11)
FONT_TITLE = Font(name='Arial', bold=True, size=14)
FILL_HEADER = PatternFill('solid', start_color='1F4E78')
FILL_TOTAL = PatternFill('solid', start_color='D9E1F2')
FILL_NA = PatternFill('solid', start_color='F2F2F2')
FILL_SINGLE = PatternFill('solid', start_color='FFF2CC')

BORDER_THIN = Border(
    left=Side(style='thin', color='BFBFBF'),
    right=Side(style='thin', color='BFBFBF'),
    top=Side(style='thin', color='BFBFBF'),
    bottom=Side(style='thin', color='BFBFBF'),
)
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT = Alignment(horizontal='left', vertical='center')
ALIGN_RIGHT = Alignment(horizontal='right', vertical='center')

red_fill = PatternFill('solid', start_color='F8CBAD')
yellow_fill = PatternFill('solid', start_color='FFEB9C')
green_fill = PatternFill('solid', start_color='C6EFCE')


def fmt_header(c):
    c.font = FONT_HEADER
    c.fill = FILL_HEADER
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    c.border = BORDER_THIN


def fmt_body(c, align=ALIGN_LEFT):
    c.font = Font(name='Arial', size=10)
    c.alignment = align
    c.border = BORDER_THIN


def fmt_total(c, align=ALIGN_RIGHT):
    c.font = Font(name='Arial', bold=True, size=10)
    c.fill = FILL_TOTAL
    c.alignment = align
    c.border = BORDER_THIN


wb = Workbook()

# =================================================================
# SHEET 1: SUMMARY
# =================================================================
ws = wb.active
ws.title = 'Summary'

ws['A1'] = 'Q2 2026 Site Performance — Weekly Variance Report (v2)'
ws['A1'].font = FONT_TITLE
ws.merge_cells('A1:M1')

ws['A2'] = (f'Report date: {REPORT_DATE.strftime("%B %d, %Y")}    |    '
            f'Q2 elapsed: {DAYS_ELAPSED} of {DAYS_IN_Q2} days ({PCT_ELAPSED:.0%})    |    '
            f'Yellow shading = single-visit trial site (Scr = Rand)')
ws['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
ws.merge_cells('A2:M2')

ws.row_dimensions[4].height = 32
headers = [
    'Site', 'COM',
    'Screening Goal', 'Screening Actual', 'Screening Variance', 'Screening % to Goal', 'Screening Pace',
    'Randomization Goal', 'Randomization Actual', 'Randomization Variance', 'Randomization % to Goal', 'Randomization Pace',
    'Total Q2 Visits',
]
for col, h in enumerate(headers, start=1):
    fmt_header(ws.cell(row=4, column=col, value=h))

SITE_ORDER = [
    'BIRC', 'HRAS', 'TARA', 'Kingsland Pediatrics', 'RC', 'McAllen',
    'Angiocardiac Care of TX', 'Nova Oncology', 'Alabama', 'Louisiana',
    'Dallas Heart & Vascular', 'Mercy Family Clinic', 'Los Angeles',
    'RPN', 'Redding', 'San Antonio',
]

r = 5
for site in SITE_ORDER:
    goals = SITE_GOALS.get(site, {})
    counts = COUNTS.get(site, {})
    scr_raw = counts.get('q2_screenings_total', 0)
    rand_raw = counts.get('q2_randomizations_total', 0)
    total_visits = counts.get('q2_total_visits', 0)
    is_single = goals.get('single_visit', False)

    # For single-visit sites: combine S+R for screening count, mirror to randomization
    if is_single:
        scr_actual = scr_raw + rand_raw
        rand_actual = scr_raw + rand_raw  # same combined value
    else:
        scr_actual = scr_raw
        rand_actual = rand_raw

    ws.cell(row=r, column=1, value=site)
    ws.cell(row=r, column=2, value=COM_ASSIGN.get(site, ''))
    ws.cell(row=r, column=3, value=goals.get('screening', 0))
    ws.cell(row=r, column=4, value=scr_actual)
    ws.cell(row=r, column=5, value=f'=D{r}-C{r}')
    ws.cell(row=r, column=6, value=f'=IFERROR(D{r}/C{r},"")')
    ws.cell(row=r, column=7, value=f'=IFERROR(D{r}/(C{r}*{PCT_ELAPSED:.4f}),"")')
    ws.cell(row=r, column=8, value=goals.get('randomization', 0))
    ws.cell(row=r, column=9, value=rand_actual if not is_single else None)
    if is_single:
        # Show N/A indicator for randomization columns on single-visit sites
        ws.cell(row=r, column=9, value='(see scr)')
        ws.cell(row=r, column=10, value=None)
        ws.cell(row=r, column=11, value=None)
        ws.cell(row=r, column=12, value=None)
    else:
        ws.cell(row=r, column=10, value=f'=I{r}-H{r}')
        ws.cell(row=r, column=11, value=f'=IFERROR(I{r}/H{r},"")')
        ws.cell(row=r, column=12, value=f'=IFERROR(I{r}/(H{r}*{PCT_ELAPSED:.4f}),"")')
    ws.cell(row=r, column=13, value=total_visits)

    # Format
    fmt_body(ws.cell(row=r, column=1))
    fmt_body(ws.cell(row=r, column=2))
    for col in [3, 4, 5, 8, 13]:
        fmt_body(ws.cell(row=r, column=col), ALIGN_RIGHT)
        ws.cell(row=r, column=col).number_format = '#,##0;(#,##0);-'
    for col in [9, 10]:
        fmt_body(ws.cell(row=r, column=col), ALIGN_RIGHT)
        if not is_single:
            ws.cell(row=r, column=col).number_format = '#,##0;(#,##0);-'
    for col in [6, 7, 11, 12]:
        fmt_body(ws.cell(row=r, column=col), ALIGN_RIGHT)
        if not is_single or col in [6, 7]:
            ws.cell(row=r, column=col).number_format = '0.0%;(0.0%);-'

    if goals.get('total', 0) == 0:
        for col in range(1, 14):
            ws.cell(row=r, column=col).fill = FILL_NA
    elif is_single:
        for col in range(1, 14):
            ws.cell(row=r, column=col).fill = FILL_SINGLE
    r += 1

# Total row
TOTAL_ROW = r
ws.cell(row=r, column=1, value='TOTAL')
for col in [3, 4, 5, 8, 13]:
    col_l = get_column_letter(col)
    ws.cell(row=r, column=col, value=f'=SUM({col_l}5:{col_l}{r-1})')
# I,J columns: sum numeric only (single-visit cells have text so SUM skips them)
ws.cell(row=r, column=9, value=f'=SUM(I5:I{r-1})')
ws.cell(row=r, column=10, value=f'=I{r}-H{r}')
ws.cell(row=r, column=6, value=f'=IFERROR(D{r}/C{r},"")')
ws.cell(row=r, column=7, value=f'=IFERROR(D{r}/(C{r}*{PCT_ELAPSED:.4f}),"")')
ws.cell(row=r, column=11, value=f'=IFERROR(I{r}/H{r},"")')
ws.cell(row=r, column=12, value=f'=IFERROR(I{r}/(H{r}*{PCT_ELAPSED:.4f}),"")')
for col in range(1, 14):
    fmt_total(ws.cell(row=r, column=col))
    if col in [3, 4, 5, 8, 9, 10, 13]:
        ws.cell(row=r, column=col).number_format = '#,##0;(#,##0);-'
    elif col in [6, 7, 11, 12]:
        ws.cell(row=r, column=col).number_format = '0.0%;(0.0%);-'

# Conditional formatting on Pace columns G and L
for col_l in ['G', 'L']:
    rng = f'{col_l}5:{col_l}{TOTAL_ROW-1}'
    ws.conditional_formatting.add(rng, CellIsRule(operator='lessThan', formula=['0.8'], fill=red_fill))
    ws.conditional_formatting.add(rng, CellIsRule(operator='between', formula=['0.8', '0.9999'], fill=yellow_fill))
    ws.conditional_formatting.add(rng, CellIsRule(operator='greaterThanOrEqual', formula=['1.0'], fill=green_fill))

widths = [26, 16, 13, 13, 12, 14, 13, 16, 16, 16, 16, 16, 14]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = 'C5'

# =================================================================
# SHEET 2: BIRC PROTOCOL DETAIL
# =================================================================
ws_birc = wb.create_sheet('BIRC Detail')

ws_birc['A1'] = 'BIRC — Per-Protocol Q2 2026 Pace'
ws_birc['A1'].font = FONT_TITLE
ws_birc.merge_cells('A1:I1')

ws_birc['A2'] = (f'DVL actuals vs. projection goals. Pace = Actual / (Goal × {PCT_ELAPSED:.0%}).  '
                 f'PS + main screen rows are summed (the DVL does not distinguish).')
ws_birc['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
ws_birc.merge_cells('A2:I2')

ws_birc.row_dimensions[4].height = 32
birc_headers = ['Protocol', 'Scr Goal', 'Scr Actual (DVL)', 'Scr Variance', 'Scr Pace',
                'Rand Goal', 'Rand Actual (DVL)', 'Rand Variance', 'Rand Pace', 'Notes']
for col, h in enumerate(birc_headers, start=1):
    fmt_header(ws_birc.cell(row=4, column=col, value=h))

# BIRC DVL counts
birc = COUNTS.get('BIRC', {})
scr_by_p = birc.get('screenings_by_protocol', {})
rand_by_p = birc.get('randomizations_by_protocol', {})

# Build rows: every protocol that has either a goal or a DVL count
all_protos = set(BIRC_PROTO_GOALS.keys()) | set(scr_by_p.keys()) | set(rand_by_p.keys())
rows_data = []
for proto in all_protos:
    g = BIRC_PROTO_GOALS.get(proto, {'screen_goal': 0, 'rand_goal': 0, 'note': 'No goal in projections'})
    sa = scr_by_p.get(proto, 0)
    ra = rand_by_p.get(proto, 0)
    rows_data.append({
        'proto': proto,
        'scr_goal': g['screen_goal'],
        'scr_actual': sa,
        'rand_goal': g['rand_goal'],
        'rand_actual': ra,
        'note': g.get('note', ''),
    })

# Sort: behind-pace first (lowest screening pace), then by goal size
def sort_key(d):
    if d['scr_goal'] > 0:
        pace = d['scr_actual'] / (d['scr_goal'] * PCT_ELAPSED)
    else:
        pace = 99
    return (pace, -d['scr_goal'])
rows_data.sort(key=sort_key)

r = 5
for d in rows_data:
    ws_birc.cell(row=r, column=1, value=d['proto'])
    ws_birc.cell(row=r, column=2, value=d['scr_goal'])
    ws_birc.cell(row=r, column=3, value=d['scr_actual'])
    ws_birc.cell(row=r, column=4, value=f'=C{r}-B{r}')
    ws_birc.cell(row=r, column=5, value=f'=IFERROR(C{r}/(B{r}*{PCT_ELAPSED:.4f}),"")')
    ws_birc.cell(row=r, column=6, value=d['rand_goal'])
    ws_birc.cell(row=r, column=7, value=d['rand_actual'])
    ws_birc.cell(row=r, column=8, value=f'=G{r}-F{r}')
    ws_birc.cell(row=r, column=9, value=f'=IFERROR(G{r}/(F{r}*{PCT_ELAPSED:.4f}),"")')
    ws_birc.cell(row=r, column=10, value=d['note'])
    fmt_body(ws_birc.cell(row=r, column=1))
    for col in [2, 3, 4, 6, 7, 8]:
        fmt_body(ws_birc.cell(row=r, column=col), ALIGN_RIGHT)
        ws_birc.cell(row=r, column=col).number_format = '#,##0;(#,##0);-'
    for col in [5, 9]:
        fmt_body(ws_birc.cell(row=r, column=col), ALIGN_RIGHT)
        ws_birc.cell(row=r, column=col).number_format = '0.0%;(0.0%);-'
    fmt_body(ws_birc.cell(row=r, column=10))
    ws_birc.cell(row=r, column=10).font = Font(name='Arial', italic=True, size=9, color='666666')
    r += 1

# Total row
TOTAL_BIRC = r
ws_birc.cell(row=r, column=1, value='TOTAL')
for col in [2, 3, 4, 6, 7, 8]:
    col_l = get_column_letter(col)
    ws_birc.cell(row=r, column=col, value=f'=SUM({col_l}5:{col_l}{r-1})')
ws_birc.cell(row=r, column=5, value=f'=IFERROR(C{r}/(B{r}*{PCT_ELAPSED:.4f}),"")')
ws_birc.cell(row=r, column=9, value=f'=IFERROR(G{r}/(F{r}*{PCT_ELAPSED:.4f}),"")')
for col in range(1, 11):
    fmt_total(ws_birc.cell(row=r, column=col))
    if col in [2, 3, 4, 6, 7, 8]:
        ws_birc.cell(row=r, column=col).number_format = '#,##0;(#,##0);-'
    elif col in [5, 9]:
        ws_birc.cell(row=r, column=col).number_format = '0.0%;(0.0%);-'

# Follow-Up-Only section
r += 2
ws_birc.cell(row=r, column=1, value='Follow-Up Visits Only (no screening/randomization goal)')
ws_birc.cell(row=r, column=1).font = Font(name='Arial', bold=True, size=10, color='666666')
r += 1
for proto in BIRC_FOLLOWUP_ONLY:
    ws_birc.cell(row=r, column=1, value=f'  • {proto}')
    ws_birc.cell(row=r, column=1).font = Font(name='Arial', size=9, color='666666')
    r += 1

# Conditional formatting on pace columns
for col_l in ['E', 'I']:
    ws_birc.conditional_formatting.add(f'{col_l}5:{col_l}{TOTAL_BIRC-1}',
        CellIsRule(operator='lessThan', formula=['0.8'], fill=red_fill))
    ws_birc.conditional_formatting.add(f'{col_l}5:{col_l}{TOTAL_BIRC-1}',
        CellIsRule(operator='between', formula=['0.8', '0.9999'], fill=yellow_fill))
    ws_birc.conditional_formatting.add(f'{col_l}5:{col_l}{TOTAL_BIRC-1}',
        CellIsRule(operator='greaterThanOrEqual', formula=['1.0'], fill=green_fill))

widths_birc = [38, 10, 14, 12, 11, 10, 14, 12, 11, 38]
for i, w in enumerate(widths_birc, start=1):
    ws_birc.column_dimensions[get_column_letter(i)].width = w
ws_birc.freeze_panes = 'B5'

# =================================================================
# SHEET 3: NETWORK PROTOCOL DETAIL
# =================================================================
ws2 = wb.create_sheet('All Sites Protocol Detail')
ws2['A1'] = 'Q2 2026 — Per-Protocol DVL Counts (All Sites)'
ws2['A1'].font = FONT_TITLE
ws2.merge_cells('A1:F1')
ws2['A2'] = ('From each site\'s 2026 DVL/WVL. Pre-screenings shown for reference. '
             'For single-visit-trial sites (Kingsland, Alabama, San Antonio) the screening row already counts both.')
ws2['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
ws2.merge_cells('A2:F2')

for col, h in enumerate(['Site', 'COM', 'Protocol', 'Q2 Screenings', 'Q2 Randomizations', 'Q2 Pre-Screenings'], start=1):
    fmt_header(ws2.cell(row=4, column=col, value=h))

r = 5
for site in SITE_ORDER:
    counts = COUNTS.get(site, {})
    scr_by_p = counts.get('screenings_by_protocol', {})
    rand_by_p = counts.get('randomizations_by_protocol', {})
    pre_by_p = counts.get('pre_screenings_by_protocol', {})
    protos = sorted(set(scr_by_p) | set(rand_by_p) | set(pre_by_p))
    if not protos:
        ws2.cell(row=r, column=1, value=site)
        ws2.cell(row=r, column=2, value=COM_ASSIGN.get(site, ''))
        ws2.cell(row=r, column=3, value='(no Q2 screening/rand/pre-screen activity)')
        for col in range(1, 7):
            fmt_body(ws2.cell(row=r, column=col))
        ws2.cell(row=r, column=3).font = Font(name='Arial', italic=True, size=10, color='999999')
        r += 1
        continue
    for proto in protos:
        ws2.cell(row=r, column=1, value=site)
        ws2.cell(row=r, column=2, value=COM_ASSIGN.get(site, ''))
        ws2.cell(row=r, column=3, value=proto)
        ws2.cell(row=r, column=4, value=scr_by_p.get(proto, 0))
        ws2.cell(row=r, column=5, value=rand_by_p.get(proto, 0))
        ws2.cell(row=r, column=6, value=pre_by_p.get(proto, 0))
        for col in [1, 2, 3]:
            fmt_body(ws2.cell(row=r, column=col))
        for col in [4, 5, 6]:
            fmt_body(ws2.cell(row=r, column=col), ALIGN_RIGHT)
            ws2.cell(row=r, column=col).number_format = '#,##0;-;-'
        r += 1

for i, w in enumerate([26, 16, 45, 16, 18, 18], start=1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.freeze_panes = 'D5'

# =================================================================
# SHEET 4: BEHIND TARGET
# =================================================================
ws3 = wb.create_sheet('Behind Target')
ws3['A1'] = 'Sites Behind Q2 Target (Pace < 80%)'
ws3['A1'].font = FONT_TITLE
ws3.merge_cells('A1:G1')
ws3['A2'] = f'Pace = Actual / (Goal × {PCT_ELAPSED:.0%}). Single-visit-trial sites use combined Scr+Rand count.'
ws3['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
ws3.merge_cells('A2:G2')

for col, h in enumerate(['Site', 'COM', 'Metric', 'Goal', 'Actual', 'Expected by Today', 'Pace'], start=1):
    fmt_header(ws3.cell(row=4, column=col, value=h))

flagged = []
for site in SITE_ORDER:
    goals = SITE_GOALS.get(site, {})
    counts = COUNTS.get(site, {})
    scr_raw = counts.get('q2_screenings_total', 0)
    rand_raw = counts.get('q2_randomizations_total', 0)
    is_single = goals.get('single_visit', False)

    # Screening metric
    scr_goal = goals.get('screening', 0)
    if scr_goal > 0:
        scr_actual = (scr_raw + rand_raw) if is_single else scr_raw
        expected = scr_goal * PCT_ELAPSED
        pace = scr_actual / expected if expected > 0 else 0
        metric_label = 'Screening (S+R combined)' if is_single else 'Screening'
        if pace < 0.8:
            flagged.append((site, COM_ASSIGN.get(site, ''), metric_label, scr_goal, scr_actual, expected, pace))

    # Randomization metric (skip for single-visit sites)
    if not is_single:
        rand_goal = goals.get('randomization', 0)
        if rand_goal > 0:
            expected = rand_goal * PCT_ELAPSED
            pace = rand_raw / expected if expected > 0 else 0
            if pace < 0.8:
                flagged.append((site, COM_ASSIGN.get(site, ''), 'Randomization', rand_goal, rand_raw, expected, pace))

flagged.sort(key=lambda x: x[6])

r = 5
for site, com, metric, goal, actual, expected, pace in flagged:
    ws3.cell(row=r, column=1, value=site)
    ws3.cell(row=r, column=2, value=com)
    ws3.cell(row=r, column=3, value=metric)
    ws3.cell(row=r, column=4, value=goal)
    ws3.cell(row=r, column=5, value=actual)
    ws3.cell(row=r, column=6, value=round(expected, 1))
    ws3.cell(row=r, column=7, value=pace)
    for col in [1, 2, 3]:
        fmt_body(ws3.cell(row=r, column=col))
    for col in [4, 5, 6]:
        fmt_body(ws3.cell(row=r, column=col), ALIGN_RIGHT)
        ws3.cell(row=r, column=col).number_format = '#,##0.0;(#,##0.0);-'
    fmt_body(ws3.cell(row=r, column=7), ALIGN_RIGHT)
    ws3.cell(row=r, column=7).number_format = '0.0%;(0.0%);-'
    r += 1

if flagged:
    ws3.conditional_formatting.add(f'G5:G{r-1}',
        CellIsRule(operator='lessThan', formula=['0.5'], fill=red_fill))
    ws3.conditional_formatting.add(f'G5:G{r-1}',
        CellIsRule(operator='between', formula=['0.5', '0.7999'], fill=yellow_fill))

for i, w in enumerate([26, 16, 24, 10, 10, 18, 12], start=1):
    ws3.column_dimensions[get_column_letter(i)].width = w
ws3.freeze_panes = 'A5'

# =================================================================
# SHEET 5: NOTES
# =================================================================
ws4 = wb.create_sheet('Notes')
notes = [
    ('Q2 2026 Site Performance Report — Notes & Methodology', True),
    ('', False),
    (f'Report generated: {REPORT_DATE.strftime("%B %d, %Y")}', False),
    ('', False),
    ('DATA SOURCES', True),
    ('  • Site DVL/WVL: each site\'s "2026 - DVL" or "2026 - WVL" tab pulled via Google Drive connector.', False),
    ('  • Q2 site-level goals: from Cortney Ortega\'s Projections.xlsx (SharePoint, Q2 2026 column).', False),
    ('  • BIRC per-protocol goals: from the BIRC tab of the same projections workbook.', False),
    ('', False),
    ('SCREENING DEFINITION', True),
    ('  Multi-visit trials: rows where Visit Type = "Screening" or "Re-Screening" in the DVL.', False),
    ('  Single-visit trials (Kingsland, Alabama, San Antonio): combined count of "Screening" + "Randomization" rows.', False),
    ('  This handles the fact that single-visit trials may be logged as either type in different sites\' DVLs.', False),
    ('', False),
    ('RANDOMIZATION DEFINITION', True),
    ('  Multi-visit trials: rows where Visit Type = "Randomization".', False),
    ('  Single-visit trials: not tracked separately (folded into Screening count, since Scr = Rand for these).', False),
    ('', False),
    ('PACE METRIC', True),
    ('  Pace = Actual ÷ (Goal × % of Q2 elapsed).', False),
    (f'  As of {REPORT_DATE.strftime("%b %d")}, Q2 is {PCT_ELAPSED:.0%} elapsed (day {DAYS_ELAPSED} of {DAYS_IN_Q2}).', False),
    ('  Pace >= 100% on track (green) / 80–99% monitor (yellow) / <80% behind target (red).', False),
    ('', False),
    ('VISUAL CONVENTIONS', True),
    ('  • Yellow row background on Summary = single-visit trial site.', False),
    ('  • Gray row background = site has Q2 goal = 0 (not enrolling; e.g. Louisiana).', False),
    ('', False),
    ('FOLLOW-UPS NEEDED', True),
    ('  • HRAS and TARA both logged only 1 screening each in Q2 — mostly treatment/follow-up activity. Confirm with COM.', False),
    ('  • San Antonio shows 0 DVL activity all quarter against a 6-screening goal. Confirm activation status.', False),
    ('  • RPN: 54+ protocols; consider deeper PI-level breakdown in v3.', False),
    ('', False),
    ('LIMITATIONS', True),
    ('  • Per-protocol goals are only built out for BIRC in this version. Other sites: site-level goals only.', False),
    ('  • DVL counts depend on Visit Type field. Visit type variants not in {Screening, Re-Screening, Randomization} are excluded.', False),
]

for i, (text, bold) in enumerate(notes, start=1):
    c = ws4.cell(row=i, column=1, value=text)
    if bold:
        c.font = Font(name='Arial', bold=True, size=11, color='1F4E78')
    else:
        c.font = Font(name='Arial', size=10)

ws4.column_dimensions['A'].width = 130

out_path = '/sessions/beautiful-serene-thompson/mnt/outputs/Q2_2026_Weekly_Variance_Report.xlsx'
wb.save(out_path)
print(f'Saved: {out_path}')
print(f'Sheets: {wb.sheetnames}')
print(f'Behind-target items: {len(flagged)}')
