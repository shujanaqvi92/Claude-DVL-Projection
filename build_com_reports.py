"""Build per-COM + recruitment-manager Q2 2026 variance reports.

Supersedes build_report_v2.py for the weekly digest. From a single q2_counts.json
it produces, into OUT_DIR:

  1. Q2_2026_Variance_Report_RECRUITMENT_MGR_<date>.xlsx
       The full all-16-site report (Summary, COM Rollup, BIRC Detail,
       All Sites Protocol Detail, Behind Target, Notes) for the recruitment manager.
  2. Q2_2026_Variance_<ComSlug>_<date>.xlsx   (one per COM)
       Same layout filtered to that COM's sites only (+ BIRC Detail if BIRC is theirs).
  3. body_recruitment_mgr.html  and  body_<ComSlug>.html
       HTML email digest bodies (network/COM table, colored pace cells, behind-target
       callouts) used to populate Gmail drafts.
  4. report_manifest.json
       Machine-readable index of every file produced + network/COM headline numbers,
       so the calling automation can wire up the Gmail drafts without re-parsing.

REPORT_DATE: set REPORT_DATE_OVERRIDE=YYYY-MM-DD in the environment to pin the date
(used when regenerating a past week's report so pace % reconciles to the master that
was already sent). Otherwise defaults to today.
"""
import json
import os
import re
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = BASE_DIR

# ---- Report date / Q2 window --------------------------------------------------
_override = os.environ.get('REPORT_DATE_OVERRIDE')
if _override:
    REPORT_DATE = date.fromisoformat(_override)
else:
    REPORT_DATE = date.today()
Q2_START = date(2026, 4, 1)
Q2_END = date(2026, 6, 30)
DAYS_IN_Q2 = (Q2_END - Q2_START).days + 1
DAYS_ELAPSED = (REPORT_DATE - Q2_START).days + 1
PCT_ELAPSED = DAYS_ELAPSED / DAYS_IN_Q2

# ---- Goals / assignments (carried over from build_report_v2.py) ---------------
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

BIRC_PROTO_GOALS = {
    '(MALO) N1T-MC-MALO':         {'screen_goal': 80, 'rand_goal': 4,  'note': 'PS + main screen rows combined'},
    '(GZPT) J2A-MC-GZPT':         {'screen_goal': 33, 'rand_goal': 6,  'note': 'PS + main screen rows combined'},
    '(Astrazeneca) D6973C00001':  {'screen_goal': 6,  'rand_goal': 3,  'note': ''},
    '(Boehringer) 1404-0044':     {'screen_goal': 14, 'rand_goal': 4,  'note': 'PS + main screen rows combined'},
    '(GZPR) J2A-MC-GZPR':         {'screen_goal': 5,  'rand_goal': 1,  'note': ''},
    '(GB) GB-0895-301':           {'screen_goal': 3,  'rand_goal': 2,  'note': ''},
    '(Astrazeneca) D5989C00001':  {'screen_goal': 2,  'rand_goal': 1,  'note': ''},
    '(Corvus) CPI-818-006':       {'screen_goal': 3,  'rand_goal': 1,  'note': ''},
    '1404-0064':                  {'screen_goal': 2,  'rand_goal': 1,  'note': 'Cirrhosis - no DVL activity'},
    '(Pfizer) C5041047':          {'screen_goal': 1,  'rand_goal': 1,  'note': 'UC - no DVL activity'},
    '(Amgen) 20230227':           {'screen_goal': 2,  'rand_goal': 1,  'note': 'Obesity/HF - no DVL activity'},
    'ANT-010':                    {'screen_goal': 1,  'rand_goal': 1,  'note': 'AF - no DVL activity'},
    '222714':                     {'screen_goal': 2,  'rand_goal': 1,  'note': 'COPD/T2I - no DVL activity'},
}
BIRC_FOLLOWUP_ONLY = [
    'ABX464-107 (UC, FU only)', 'NN9931-4553 (NASH, FU only)',
    'I8F-MC-GPIJ (Obesity, FU only)', 'EX6018-4758 (CVD/CKD, FU only)',
    'D6972C00003 (CKD, FU only)', 'J1I-MC-GZBO (CV outcomes, FU only)',
    'J2T-MC-KGCE (AtD, FU only)',
]

SITE_ORDER = [
    'BIRC', 'HRAS', 'TARA', 'Kingsland Pediatrics', 'RC', 'McAllen',
    'Angiocardiac Care of TX', 'Nova Oncology', 'Alabama', 'Louisiana',
    'Dallas Heart & Vascular', 'Mercy Family Clinic', 'Los Angeles',
    'RPN', 'Redding', 'San Antonio',
]

# COM display order (most sites first); recruitment manager is the all-network view.
COM_ORDER = ['Cindy Ortega', 'Adriana Lagos', 'Arman Hossain', 'Abid Ahsan']


def com_sites(com):
    return [s for s in SITE_ORDER if COM_ASSIGN.get(s) == com]


def slug(name):
    return re.sub(r'[^A-Za-z0-9]+', '_', name).strip('_')


with open(os.path.join(BASE_DIR, 'q2_counts.json')) as f:
    COUNTS = json.load(f)

# ---- Styles -------------------------------------------------------------------
FONT_HEADER = Font(name='Arial', bold=True, color='FFFFFF', size=11)
FONT_TITLE = Font(name='Arial', bold=True, size=14)
FILL_HEADER = PatternFill('solid', start_color='1F4E78')
FILL_TOTAL = PatternFill('solid', start_color='D9E1F2')
FILL_NA = PatternFill('solid', start_color='F2F2F2')
FILL_SINGLE = PatternFill('solid', start_color='FFF2CC')
FILL_ROLLUP = PatternFill('solid', start_color='E2EFDA')
BORDER_THIN = Border(left=Side(style='thin', color='BFBFBF'), right=Side(style='thin', color='BFBFBF'),
                     top=Side(style='thin', color='BFBFBF'), bottom=Side(style='thin', color='BFBFBF'))
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT = Alignment(horizontal='left', vertical='center')
ALIGN_RIGHT = Alignment(horizontal='right', vertical='center')
red_fill = PatternFill('solid', start_color='F8CBAD')
yellow_fill = PatternFill('solid', start_color='FFEB9C')
green_fill = PatternFill('solid', start_color='C6EFCE')


def fmt_header(c):
    c.font = FONT_HEADER; c.fill = FILL_HEADER
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = BORDER_THIN


def fmt_body(c, align=ALIGN_LEFT):
    c.font = Font(name='Arial', size=10); c.alignment = align; c.border = BORDER_THIN


def fmt_total(c, align=ALIGN_RIGHT, fill=FILL_TOTAL):
    c.font = Font(name='Arial', bold=True, size=10); c.fill = fill; c.alignment = align; c.border = BORDER_THIN


# ---- Shared metric computation (single source of truth) -----------------------
def site_metrics(site):
    """Computed metrics for a site, applying single-visit-trial combination."""
    g = SITE_GOALS.get(site, {})
    c = COUNTS.get(site, {})
    scr_raw = c.get('q2_screenings_total', 0)
    rand_raw = c.get('q2_randomizations_total', 0)
    is_single = g.get('single_visit', False)
    scr_actual = (scr_raw + rand_raw) if is_single else scr_raw
    scr_goal = g.get('screening', 0)
    rand_goal = g.get('randomization', 0)
    scr_pace = (scr_actual / (scr_goal * PCT_ELAPSED)) if scr_goal > 0 else None
    rand_pace = None if is_single else ((rand_raw / (rand_goal * PCT_ELAPSED)) if rand_goal > 0 else None)
    return {
        'site': site, 'com': COM_ASSIGN.get(site, ''), 'is_single': is_single,
        'goal_zero': g.get('total', 0) == 0,
        'scr_goal': scr_goal, 'scr_actual': scr_actual, 'scr_pace': scr_pace,
        'rand_goal': rand_goal, 'rand_actual': (None if is_single else rand_raw), 'rand_pace': rand_pace,
        'total_visits': c.get('q2_total_visits', 0),
    }


def behind_target_items(sites):
    """List of (site, com, metric_label, goal, actual, expected, pace) with pace < 0.8."""
    flagged = []
    for site in sites:
        m = site_metrics(site)
        if m['scr_goal'] > 0:
            expected = m['scr_goal'] * PCT_ELAPSED
            pace = m['scr_actual'] / expected if expected else 0
            label = 'Screening (S+R combined)' if m['is_single'] else 'Screening'
            if pace < 0.8:
                flagged.append((site, m['com'], label, m['scr_goal'], m['scr_actual'], expected, pace))
        if not m['is_single'] and m['rand_goal'] > 0:
            expected = m['rand_goal'] * PCT_ELAPSED
            pace = m['rand_actual'] / expected if expected else 0
            if pace < 0.8:
                flagged.append((site, m['com'], 'Randomization', m['rand_goal'], m['rand_actual'], expected, pace))
    flagged.sort(key=lambda x: x[6])
    return flagged


def birc_proto_callouts():
    """BIRC protocols behind 80% screening pace, for the digest text."""
    birc = COUNTS.get('BIRC', {})
    scr_by_p = birc.get('screenings_by_protocol', {})
    out = []
    for proto, g in BIRC_PROTO_GOALS.items():
        sg = g['screen_goal']
        if sg <= 0:
            continue
        actual = scr_by_p.get(proto, 0)
        pace = actual / (sg * PCT_ELAPSED) if sg else 0
        if pace < 0.8:
            out.append((proto, sg, actual, pace))
    out.sort(key=lambda x: x[3])
    return out


# =============================================================================
# XLSX SHEET BUILDERS  (parameterized by site list so they serve master + per-COM)
# =============================================================================
def build_summary_sheet(wb, sites, title_text, subtitle_extra='', total_label='TOTAL'):
    # build_summary_sheet is always the first sheet built on a fresh workbook,
    # so reuse the default active sheet and rename it.
    ws = wb.active
    ws.title = 'Summary'
    ws['A1'] = title_text
    ws['A1'].font = FONT_TITLE
    ws.merge_cells('A1:M1')
    ws['A2'] = (f'Report date: {REPORT_DATE.strftime("%B %d, %Y")}    |    '
                f'Q2 elapsed: {DAYS_ELAPSED} of {DAYS_IN_Q2} days ({PCT_ELAPSED:.0%})    |    '
                f'Yellow shading = single-visit trial site (Scr = Rand){subtitle_extra}')
    ws['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
    ws.merge_cells('A2:M2')
    ws.row_dimensions[4].height = 32
    headers = ['Site', 'COM', 'Screening Goal', 'Screening Actual', 'Screening Variance',
               'Screening % to Goal', 'Screening Pace', 'Randomization Goal', 'Randomization Actual',
               'Randomization Variance', 'Randomization % to Goal', 'Randomization Pace', 'Total Q2 Visits']
    for col, h in enumerate(headers, start=1):
        fmt_header(ws.cell(row=4, column=col, value=h))
    r = 5
    for site in sites:
        g = SITE_GOALS.get(site, {})
        m = site_metrics(site)
        is_single = m['is_single']
        ws.cell(row=r, column=1, value=site)
        ws.cell(row=r, column=2, value=m['com'])
        ws.cell(row=r, column=3, value=g.get('screening', 0))
        ws.cell(row=r, column=4, value=m['scr_actual'])
        ws.cell(row=r, column=5, value=f'=D{r}-C{r}')
        ws.cell(row=r, column=6, value=f'=IFERROR(D{r}/C{r},"")')
        ws.cell(row=r, column=7, value=f'=IFERROR(D{r}/(C{r}*{PCT_ELAPSED:.4f}),"")')
        ws.cell(row=r, column=8, value=g.get('randomization', 0))
        if is_single:
            ws.cell(row=r, column=9, value='(see scr)')
        else:
            ws.cell(row=r, column=9, value=m['rand_actual'])
            ws.cell(row=r, column=10, value=f'=I{r}-H{r}')
            ws.cell(row=r, column=11, value=f'=IFERROR(I{r}/H{r},"")')
            ws.cell(row=r, column=12, value=f'=IFERROR(I{r}/(H{r}*{PCT_ELAPSED:.4f}),"")')
        ws.cell(row=r, column=13, value=m['total_visits'])
        fmt_body(ws.cell(row=r, column=1)); fmt_body(ws.cell(row=r, column=2))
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
        if m['goal_zero']:
            for col in range(1, 14):
                ws.cell(row=r, column=col).fill = FILL_NA
        elif is_single:
            for col in range(1, 14):
                ws.cell(row=r, column=col).fill = FILL_SINGLE
        r += 1
    # subtotal/total row
    total_row = r
    ws.cell(row=r, column=1, value=total_label)
    for col in [3, 4, 5, 8, 13]:
        cl = get_column_letter(col)
        ws.cell(row=r, column=col, value=f'=SUM({cl}5:{cl}{r-1})')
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
    for cl in ['G', 'L']:
        rng = f'{cl}5:{cl}{total_row-1}'
        ws.conditional_formatting.add(rng, CellIsRule(operator='lessThan', formula=['0.8'], fill=red_fill))
        ws.conditional_formatting.add(rng, CellIsRule(operator='between', formula=['0.8', '0.9999'], fill=yellow_fill))
        ws.conditional_formatting.add(rng, CellIsRule(operator='greaterThanOrEqual', formula=['1.0'], fill=green_fill))
    for i, w in enumerate([26, 16, 13, 13, 12, 14, 13, 16, 16, 16, 16, 16, 14], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'C5'
    return ws


def ws_is_blank(ws):
    return ws.cell(row=1, column=1).value is None


def build_com_rollup_sheet(wb):
    ws = wb.create_sheet('COM Rollup')
    ws['A1'] = 'Q2 2026 Performance by Clinical Operations Manager'
    ws['A1'].font = FONT_TITLE
    ws.merge_cells('A1:J1')
    ws['A2'] = (f'Aggregated across each COM\'s assigned sites. Pace = Actual / (Goal x {PCT_ELAPSED:.0%}). '
                f'Single-visit sites contribute their combined Scr+Rand count to Screening Actual.')
    ws['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
    ws.merge_cells('A2:J2')
    ws.row_dimensions[4].height = 32
    headers = ['COM', '# Sites', 'Screening Goal', 'Screening Actual', 'Screening Pace',
               'Randomization Goal', 'Randomization Actual', 'Randomization Pace',
               'Total Q2 Visits', '# Metrics Behind Target']
    for col, h in enumerate(headers, start=1):
        fmt_header(ws.cell(row=4, column=col, value=h))
    r = 5
    net = dict(sites=0, sg=0, sa=0, rg=0, ra=0, tv=0, bt=0)
    for com in COM_ORDER:
        sites = com_sites(com)
        sg = sa = rg = ra = tv = 0
        for site in sites:
            m = site_metrics(site)
            sg += m['scr_goal']; sa += m['scr_actual']; tv += m['total_visits']
            rg += m['rand_goal']
            if not m['is_single']:
                ra += (m['rand_actual'] or 0)
        bt = len(behind_target_items(sites))
        sp = (sa / (sg * PCT_ELAPSED)) if sg > 0 else None
        rp = (ra / (rg * PCT_ELAPSED)) if rg > 0 else None
        ws.cell(row=r, column=1, value=com)
        ws.cell(row=r, column=2, value=len(sites))
        ws.cell(row=r, column=3, value=sg)
        ws.cell(row=r, column=4, value=sa)
        ws.cell(row=r, column=5, value=sp)
        ws.cell(row=r, column=6, value=rg)
        ws.cell(row=r, column=7, value=ra)
        ws.cell(row=r, column=8, value=rp)
        ws.cell(row=r, column=9, value=tv)
        ws.cell(row=r, column=10, value=bt)
        fmt_body(ws.cell(row=r, column=1))
        for col in [2, 3, 4, 6, 7, 9, 10]:
            fmt_body(ws.cell(row=r, column=col), ALIGN_RIGHT)
            ws.cell(row=r, column=col).number_format = '#,##0;(#,##0);-'
        for col in [5, 8]:
            fmt_body(ws.cell(row=r, column=col), ALIGN_RIGHT)
            ws.cell(row=r, column=col).number_format = '0.0%;(0.0%);-'
        net['sites'] += len(sites); net['sg'] += sg; net['sa'] += sa
        net['rg'] += rg; net['ra'] += ra; net['tv'] += tv; net['bt'] += bt
        r += 1
    # network total row
    ws.cell(row=r, column=1, value='NETWORK')
    ws.cell(row=r, column=2, value=net['sites'])
    ws.cell(row=r, column=3, value=net['sg'])
    ws.cell(row=r, column=4, value=net['sa'])
    ws.cell(row=r, column=5, value=(net['sa'] / (net['sg'] * PCT_ELAPSED)) if net['sg'] else None)
    ws.cell(row=r, column=6, value=net['rg'])
    ws.cell(row=r, column=7, value=net['ra'])
    ws.cell(row=r, column=8, value=(net['ra'] / (net['rg'] * PCT_ELAPSED)) if net['rg'] else None)
    ws.cell(row=r, column=9, value=net['tv'])
    ws.cell(row=r, column=10, value=net['bt'])
    for col in range(1, 11):
        fmt_total(ws.cell(row=r, column=col), fill=FILL_ROLLUP)
        if col in [2, 3, 4, 6, 7, 9, 10]:
            ws.cell(row=r, column=col).number_format = '#,##0;(#,##0);-'
        elif col in [5, 8]:
            ws.cell(row=r, column=col).number_format = '0.0%;(0.0%);-'
    for cl in ['E', 'H']:
        rng = f'{cl}5:{cl}{r-1}'
        ws.conditional_formatting.add(rng, CellIsRule(operator='lessThan', formula=['0.8'], fill=red_fill))
        ws.conditional_formatting.add(rng, CellIsRule(operator='between', formula=['0.8', '0.9999'], fill=yellow_fill))
        ws.conditional_formatting.add(rng, CellIsRule(operator='greaterThanOrEqual', formula=['1.0'], fill=green_fill))
    for i, w in enumerate([18, 9, 14, 14, 12, 16, 18, 14, 14, 20], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'B5'
    return ws


def build_birc_detail_sheet(wb):
    ws_birc = wb.create_sheet('BIRC Detail')
    ws_birc['A1'] = 'BIRC - Per-Protocol Q2 2026 Pace'
    ws_birc['A1'].font = FONT_TITLE
    ws_birc.merge_cells('A1:I1')
    ws_birc['A2'] = (f'DVL actuals vs. projection goals. Pace = Actual / (Goal x {PCT_ELAPSED:.0%}).  '
                     f'PS + main screen rows are summed (the DVL does not distinguish).')
    ws_birc['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
    ws_birc.merge_cells('A2:I2')
    ws_birc.row_dimensions[4].height = 32
    for col, h in enumerate(['Protocol', 'Scr Goal', 'Scr Actual (DVL)', 'Scr Variance', 'Scr Pace',
                             'Rand Goal', 'Rand Actual (DVL)', 'Rand Variance', 'Rand Pace', 'Notes'], start=1):
        fmt_header(ws_birc.cell(row=4, column=col, value=h))
    birc = COUNTS.get('BIRC', {})
    scr_by_p = birc.get('screenings_by_protocol', {})
    rand_by_p = birc.get('randomizations_by_protocol', {})
    all_protos = set(BIRC_PROTO_GOALS) | set(scr_by_p) | set(rand_by_p)
    rows_data = []
    for proto in all_protos:
        g = BIRC_PROTO_GOALS.get(proto, {'screen_goal': 0, 'rand_goal': 0, 'note': 'No goal in projections'})
        rows_data.append({'proto': proto, 'scr_goal': g['screen_goal'], 'scr_actual': scr_by_p.get(proto, 0),
                          'rand_goal': g['rand_goal'], 'rand_actual': rand_by_p.get(proto, 0), 'note': g.get('note', '')})

    def sort_key(d):
        pace = d['scr_actual'] / (d['scr_goal'] * PCT_ELAPSED) if d['scr_goal'] > 0 else 99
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
    total_birc = r
    ws_birc.cell(row=r, column=1, value='TOTAL')
    for col in [2, 3, 4, 6, 7, 8]:
        cl = get_column_letter(col)
        ws_birc.cell(row=r, column=col, value=f'=SUM({cl}5:{cl}{r-1})')
    ws_birc.cell(row=r, column=5, value=f'=IFERROR(C{r}/(B{r}*{PCT_ELAPSED:.4f}),"")')
    ws_birc.cell(row=r, column=9, value=f'=IFERROR(G{r}/(F{r}*{PCT_ELAPSED:.4f}),"")')
    for col in range(1, 11):
        fmt_total(ws_birc.cell(row=r, column=col))
        if col in [2, 3, 4, 6, 7, 8]:
            ws_birc.cell(row=r, column=col).number_format = '#,##0;(#,##0);-'
        elif col in [5, 9]:
            ws_birc.cell(row=r, column=col).number_format = '0.0%;(0.0%);-'
    r += 2
    ws_birc.cell(row=r, column=1, value='Follow-Up Visits Only (no screening/randomization goal)')
    ws_birc.cell(row=r, column=1).font = Font(name='Arial', bold=True, size=10, color='666666')
    r += 1
    for proto in BIRC_FOLLOWUP_ONLY:
        ws_birc.cell(row=r, column=1, value=f'  - {proto}')
        ws_birc.cell(row=r, column=1).font = Font(name='Arial', size=9, color='666666')
        r += 1
    for cl in ['E', 'I']:
        ws_birc.conditional_formatting.add(f'{cl}5:{cl}{total_birc-1}', CellIsRule(operator='lessThan', formula=['0.8'], fill=red_fill))
        ws_birc.conditional_formatting.add(f'{cl}5:{cl}{total_birc-1}', CellIsRule(operator='between', formula=['0.8', '0.9999'], fill=yellow_fill))
        ws_birc.conditional_formatting.add(f'{cl}5:{cl}{total_birc-1}', CellIsRule(operator='greaterThanOrEqual', formula=['1.0'], fill=green_fill))
    for i, w in enumerate([38, 10, 14, 12, 11, 10, 14, 12, 11, 38], start=1):
        ws_birc.column_dimensions[get_column_letter(i)].width = w
    ws_birc.freeze_panes = 'B5'
    return ws_birc


def build_protocol_detail_sheet(wb, sites):
    ws2 = wb.create_sheet('Protocol Detail')
    ws2['A1'] = 'Q2 2026 - Per-Protocol DVL Counts'
    ws2['A1'].font = FONT_TITLE
    ws2.merge_cells('A1:F1')
    ws2['A2'] = ('From each site\'s 2026 DVL/WVL. Pre-screenings shown for reference. '
                 'For single-visit-trial sites the screening row already counts both.')
    ws2['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
    ws2.merge_cells('A2:F2')
    for col, h in enumerate(['Site', 'COM', 'Protocol', 'Q2 Screenings', 'Q2 Randomizations', 'Q2 Pre-Screenings'], start=1):
        fmt_header(ws2.cell(row=4, column=col, value=h))
    r = 5
    for site in sites:
        c = COUNTS.get(site, {})
        scr_by_p = c.get('screenings_by_protocol', {})
        rand_by_p = c.get('randomizations_by_protocol', {})
        pre_by_p = c.get('pre_screenings_by_protocol', {})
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
    return ws2


def build_behind_target_sheet(wb, sites):
    ws3 = wb.create_sheet('Behind Target')
    ws3['A1'] = 'Sites Behind Q2 Target (Pace < 80%)'
    ws3['A1'].font = FONT_TITLE
    ws3.merge_cells('A1:G1')
    ws3['A2'] = f'Pace = Actual / (Goal x {PCT_ELAPSED:.0%}). Single-visit-trial sites use combined Scr+Rand count.'
    ws3['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
    ws3.merge_cells('A2:G2')
    for col, h in enumerate(['Site', 'COM', 'Metric', 'Goal', 'Actual', 'Expected by Today', 'Pace'], start=1):
        fmt_header(ws3.cell(row=4, column=col, value=h))
    flagged = behind_target_items(sites)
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
    if not flagged:
        ws3.cell(row=5, column=1, value='No metrics below 80% pace for this group. ')
        ws3.cell(row=5, column=1).font = Font(name='Arial', italic=True, size=10, color='4F8A4F')
    else:
        ws3.conditional_formatting.add(f'G5:G{r-1}', CellIsRule(operator='lessThan', formula=['0.5'], fill=red_fill))
        ws3.conditional_formatting.add(f'G5:G{r-1}', CellIsRule(operator='between', formula=['0.5', '0.7999'], fill=yellow_fill))
    for i, w in enumerate([26, 16, 24, 10, 10, 18, 12], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.freeze_panes = 'A5'
    return ws3


def build_notes_sheet(wb, scope_label):
    ws4 = wb.create_sheet('Notes')
    notes = [
        (f'Q2 2026 Site Performance Report ({scope_label}) - Notes & Methodology', True),
        ('', False),
        (f'Report generated: {REPORT_DATE.strftime("%B %d, %Y")}', False),
        ('', False),
        ('DATA SOURCES', True),
        ('  - Site DVL/WVL: each site\'s "2026 - DVL" or "2026 - WVL" tab pulled via Google Drive connector.', False),
        ('  - Q2 site-level goals: from Cortney Ortega\'s Projections.xlsx (SharePoint, Q2 2026 column).', False),
        ('  - BIRC per-protocol goals: from the BIRC tab of the same projections workbook.', False),
        ('', False),
        ('SCREENING DEFINITION', True),
        ('  Multi-visit trials: rows where Visit Type = "Screening" or "Re-Screening" in the DVL.', False),
        ('  Single-visit trials (Kingsland, Alabama, San Antonio): combined "Screening" + "Randomization" rows.', False),
        ('', False),
        ('PACE METRIC', True),
        ('  Pace = Actual / (Goal x % of Q2 elapsed).', False),
        (f'  As of {REPORT_DATE.strftime("%b %d")}, Q2 is {PCT_ELAPSED:.0%} elapsed (day {DAYS_ELAPSED} of {DAYS_IN_Q2}).', False),
        ('  Pace >= 100% on track (green) / 80-99% monitor (yellow) / <80% behind target (red).', False),
        ('', False),
        ('VISUAL CONVENTIONS', True),
        ('  - Yellow row background on Summary = single-visit trial site.', False),
        ('  - Gray row background = site has Q2 goal = 0 (not enrolling; e.g. Louisiana).', False),
        ('', False),
        ('REPORT DISTRIBUTION', True),
        ('  - Recruitment manager receives the full all-16-site report plus the COM Rollup tab.', False),
        ('  - Each COM receives a copy filtered to only their assigned sites.', False),
    ]
    for i, (text, bold) in enumerate(notes, start=1):
        c = ws4.cell(row=i, column=1, value=text)
        c.font = Font(name='Arial', bold=True, size=11, color='1F4E78') if bold else Font(name='Arial', size=10)
    ws4.column_dimensions['A'].width = 130
    return ws4


# =============================================================================
# HTML DIGEST BODY
# =============================================================================
def pace_bg(pace):
    if pace is None:
        return ''
    if pace < 0.8:
        return 'background:#F8CBAD;'
    if pace < 1.0:
        return 'background:#FFEB9C;'
    return 'background:#C6EFCE;'


def pct(x):
    return '-' if x is None else f'{x*100:.0f}%'


def build_summary_table_html(sites):
    rows = []
    for site in sites:
        m = site_metrics(site)
        row_bg = ' style="background:#FFF2CC;"' if (m['is_single'] and not m['goal_zero']) else (' style="background:#F2F2F2;"' if m['goal_zero'] else '')
        scr_actual_disp = f'{m["scr_actual"]}' + (' <span style="color:#888;">(S+R)</span>' if m['is_single'] else '')
        rand_actual_disp = '(see scr)' if m['is_single'] else f'{m["rand_actual"]}'
        td = 'padding:5px 8px;border:1px solid #d0d0d0;font-size:13px;'
        tdr = td + 'text-align:right;'
        rows.append(
            f'<tr{row_bg}>'
            f'<td style="{td}">{site}</td>'
            f'<td style="{td}">{m["com"]}</td>'
            f'<td style="{tdr}">{m["scr_goal"]}</td>'
            f'<td style="{tdr}">{scr_actual_disp}</td>'
            f'<td style="{tdr}{pace_bg(m["scr_pace"])}">{pct(m["scr_pace"])}</td>'
            f'<td style="{tdr}">{m["rand_goal"]}</td>'
            f'<td style="{tdr}">{rand_actual_disp}</td>'
            f'<td style="{tdr}{pace_bg(m["rand_pace"])}">{pct(m["rand_pace"])}</td>'
            f'<td style="{tdr}">{m["total_visits"]}</td>'
            f'</tr>'
        )
    th = 'padding:6px 8px;border:1px solid #1F4E78;background:#1F4E78;color:#fff;font-size:12px;text-align:center;'
    header = (f'<tr>'
              f'<th style="{th}">Site</th><th style="{th}">COM</th>'
              f'<th style="{th}">Scr Goal</th><th style="{th}">Scr Actual</th><th style="{th}">Scr Pace</th>'
              f'<th style="{th}">Rand Goal</th><th style="{th}">Rand Actual</th><th style="{th}">Rand Pace</th>'
              f'<th style="{th}">Total Q2 Visits</th>'
              f'</tr>')
    return f'<table style="border-collapse:collapse;border:1px solid #1F4E78;">{header}{"".join(rows)}</table>'


def build_com_rollup_table_html():
    th = 'padding:6px 8px;border:1px solid #1F4E78;background:#1F4E78;color:#fff;font-size:12px;text-align:center;'
    td = 'padding:5px 8px;border:1px solid #d0d0d0;font-size:13px;'
    tdr = td + 'text-align:right;'
    header = (f'<tr><th style="{th}">COM</th><th style="{th}"># Sites</th>'
              f'<th style="{th}">Scr Goal</th><th style="{th}">Scr Actual</th><th style="{th}">Scr Pace</th>'
              f'<th style="{th}">Rand Goal</th><th style="{th}">Rand Actual</th><th style="{th}">Rand Pace</th>'
              f'<th style="{th}">Total Visits</th><th style="{th}">Behind Target</th></tr>')
    rows = []
    for com in COM_ORDER:
        sites = com_sites(com)
        sg = sa = rg = ra = tv = 0
        for site in sites:
            m = site_metrics(site)
            sg += m['scr_goal']; sa += m['scr_actual']; tv += m['total_visits']; rg += m['rand_goal']
            if not m['is_single']:
                ra += (m['rand_actual'] or 0)
        bt = len(behind_target_items(sites))
        sp = (sa / (sg * PCT_ELAPSED)) if sg > 0 else None
        rp = (ra / (rg * PCT_ELAPSED)) if rg > 0 else None
        rows.append(
            f'<tr><td style="{td}">{com}</td><td style="{tdr}">{len(sites)}</td>'
            f'<td style="{tdr}">{sg}</td><td style="{tdr}">{sa}</td>'
            f'<td style="{tdr}{pace_bg(sp)}">{pct(sp)}</td>'
            f'<td style="{tdr}">{rg}</td><td style="{tdr}">{ra}</td>'
            f'<td style="{tdr}{pace_bg(rp)}">{pct(rp)}</td>'
            f'<td style="{tdr}">{tv}</td><td style="{tdr}">{bt}</td></tr>'
        )
    return f'<table style="border-collapse:collapse;border:1px solid #1F4E78;">{header}{"".join(rows)}</table>'


def build_behind_target_html(sites):
    flagged = behind_target_items(sites)
    if not flagged:
        return '<p style="color:#2e7d32;font-size:14px;">No sites below 80% pace in this group.</p>'
    items = []
    for site, com, metric, goal, actual, expected, pace in flagged:
        items.append(f'<li style="margin-bottom:4px;font-size:14px;"><b>{site}</b> '
                     f'({metric}): {actual} vs ~{expected:.0f} expected &mdash; '
                     f'<span style="color:#b00020;font-weight:bold;">{pace*100:.0f}% pace</span></li>')
    return f'<ul style="margin-top:6px;">{"".join(items)}</ul>'


def build_html_body(scope, sites, com_name=None):
    """scope: 'recruitment' or 'com'."""
    H = []
    H.append('<div style="font-family:Arial,Helvetica,sans-serif;color:#222;max-width:900px;">')
    if scope == 'recruitment':
        H.append('<h2 style="color:#1F4E78;margin-bottom:2px;">Q2 2026 Weekly Variance Report &mdash; Network (Recruitment Manager)</h2>')
        attach = 'Q2_2026_Variance_Report_RECRUITMENT_MGR_' + REPORT_DATE.isoformat() + '.xlsx'
    else:
        H.append(f'<h2 style="color:#1F4E78;margin-bottom:2px;">Q2 2026 Weekly Variance Report &mdash; {com_name}\'s Sites</h2>')
        attach = 'Q2_2026_Variance_' + slug(com_name) + '_' + REPORT_DATE.isoformat() + '.xlsx'
    H.append(f'<p style="font-size:13px;color:#555;margin-top:0;">Week ending {REPORT_DATE.strftime("%B %d, %Y")} '
             f'&middot; Q2 is {PCT_ELAPSED:.0%} elapsed (day {DAYS_ELAPSED} of {DAYS_IN_Q2}).</p>')
    if scope == 'com':
        net_sites = SITE_ORDER
        n_scr = sum(site_metrics(s)['scr_actual'] for s in sites)
        H.append(f'<p style="font-size:14px;">This report covers your {len(sites)} assigned '
                 f'site{"s" if len(sites)!=1 else ""}: {", ".join(sites)}.</p>')
    H.append(f'<p style="font-size:13px;color:#555;">The full breakdown is attached as '
             f'<b>{attach}</b> (also saved to the workspace folder). '
             f'Please attach that file from the workspace folder before sending.</p>')

    if scope == 'recruitment':
        H.append('<h3 style="color:#1F4E78;margin-bottom:4px;">Performance by COM</h3>')
        H.append(build_com_rollup_table_html())
        H.append('<h3 style="color:#1F4E78;margin-bottom:4px;margin-top:18px;">All Sites</h3>')
    else:
        H.append('<h3 style="color:#1F4E78;margin-bottom:4px;">Your Sites</h3>')
    H.append(build_summary_table_html(sites))
    H.append('<p style="font-size:12px;color:#888;margin-top:4px;">'
             'Pace cells: red &lt;80% &middot; yellow 80-99% &middot; green &ge;100%. '
             'Yellow rows = single-visit trial sites (Scr = Rand). Gray rows = not enrolling (goal 0).</p>')

    H.append('<h3 style="color:#1F4E78;margin-bottom:4px;margin-top:18px;">Behind Target (Pace &lt; 80%)</h3>')
    H.append(build_behind_target_html(sites))

    if 'BIRC' in sites:
        callouts = birc_proto_callouts()
        if callouts:
            H.append('<h3 style="color:#1F4E78;margin-bottom:4px;margin-top:14px;">BIRC &mdash; Protocols Behind Pace</h3>')
            lis = []
            for proto, sg, actual, pace in callouts:
                lis.append(f'<li style="font-size:13px;margin-bottom:3px;">{proto}: {actual} screened vs '
                           f'~{sg*PCT_ELAPSED:.0f} expected &mdash; '
                           f'<span style="color:#b00020;">{pace*100:.0f}% pace</span></li>')
            H.append(f'<ul>{"".join(lis)}</ul>')

    H.append('<p style="font-size:11px;color:#aaa;margin-top:20px;">'
             'Auto-generated from the 16-site DVL network. Counts exclude rows marked X '
             '(No-Visit / Holiday / Telephone / Procedure). Questions: reply to this email.</p>')
    H.append('</div>')
    return '\n'.join(H)


# =============================================================================
# DRIVER
# =============================================================================
def new_wb():
    wb = Workbook()
    return wb


def save(wb, fname):
    path = os.path.join(OUT_DIR, fname)
    wb.save(path)
    return path


def build_recruitment_report():
    wb = new_wb()
    build_summary_sheet(wb, SITE_ORDER, 'Q2 2026 Site Performance - Weekly Variance Report (Network)',
                        subtitle_extra='   |   Full network view for recruitment manager')
    build_com_rollup_sheet(wb)
    build_birc_detail_sheet(wb)
    build_protocol_detail_sheet(wb, SITE_ORDER)
    build_behind_target_sheet(wb, SITE_ORDER)
    build_notes_sheet(wb, 'Network / Recruitment Manager')
    fname = f'Q2_2026_Variance_Report_RECRUITMENT_MGR_{REPORT_DATE.isoformat()}.xlsx'
    return save(wb, fname), fname


def build_com_report(com):
    sites = com_sites(com)
    wb = new_wb()
    build_summary_sheet(wb, sites, f'Q2 2026 Site Performance - {com}',
                        subtitle_extra=f'   |   {com} - {len(sites)} site(s)',
                        total_label=f'{com.upper()} TOTAL')
    if 'BIRC' in sites:
        build_birc_detail_sheet(wb)
    build_protocol_detail_sheet(wb, sites)
    build_behind_target_sheet(wb, sites)
    build_notes_sheet(wb, f'{com}')
    fname = f'Q2_2026_Variance_{slug(com)}_{REPORT_DATE.isoformat()}.xlsx'
    return save(wb, fname), fname


def main():
    manifest = {'report_date': REPORT_DATE.isoformat(), 'pct_elapsed': round(PCT_ELAPSED, 4),
                'days_elapsed': DAYS_ELAPSED, 'days_in_q2': DAYS_IN_Q2, 'files': {}, 'coms': {}}

    rec_path, rec_fname = build_recruitment_report()
    rec_html = build_html_body('recruitment', SITE_ORDER)
    rec_html_path = os.path.join(OUT_DIR, 'body_recruitment_mgr.html')
    open(rec_html_path, 'w', encoding='utf-8').write(rec_html)
    manifest['files']['recruitment_manager'] = {'xlsx': rec_fname, 'html': 'body_recruitment_mgr.html'}

    # network headline numbers
    net_scr = sum(site_metrics(s)['scr_actual'] for s in SITE_ORDER)
    net_rand = sum((site_metrics(s)['rand_actual'] or 0) for s in SITE_ORDER if not site_metrics(s)['is_single'])
    net_scr_goal = sum(SITE_GOALS[s]['screening'] for s in SITE_ORDER)
    net_rand_goal = sum(SITE_GOALS[s]['randomization'] for s in SITE_ORDER)
    net_visits = sum(site_metrics(s)['total_visits'] for s in SITE_ORDER)
    manifest['network'] = {
        'screenings': net_scr, 'randomizations': net_rand, 'total_visits': net_visits,
        'screening_goal': net_scr_goal, 'randomization_goal': net_rand_goal,
        'screening_pct_to_goal': round(net_scr / net_scr_goal, 4) if net_scr_goal else None,
    }

    for com in COM_ORDER:
        sites = com_sites(com)
        path, fname = build_com_report(com)
        html = build_html_body('com', sites, com_name=com)
        html_fname = f'body_{slug(com)}.html'
        open(os.path.join(OUT_DIR, html_fname), 'w', encoding='utf-8').write(html)
        sg = sum(SITE_GOALS[s]['screening'] for s in sites)
        sa = sum(site_metrics(s)['scr_actual'] for s in sites)
        manifest['files'][com] = {'xlsx': fname, 'html': html_fname}
        manifest['coms'][com] = {
            'sites': sites, 'n_sites': len(sites),
            'screenings': sa, 'screening_goal': sg,
            'behind_target': len(behind_target_items(sites)),
        }

    with open(os.path.join(OUT_DIR, 'report_manifest.json'), 'w') as f:
        json.dump(manifest, f, indent=2)

    print('REPORT_DATE:', REPORT_DATE.isoformat(), '| pct_elapsed:', f'{PCT_ELAPSED:.4f}')
    print('Network screenings:', net_scr, '/ goal', net_scr_goal,
          f'({net_scr/net_scr_goal*100:.1f}% to goal)' if net_scr_goal else '')
    print('Files written to:', OUT_DIR)
    for k, v in manifest['files'].items():
        print(f'  {k:20} -> {v["xlsx"]}')


if __name__ == '__main__':
    main()
