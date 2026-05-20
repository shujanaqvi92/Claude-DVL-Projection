"""Parse all 16 site DVLs -> Q2 2026 screening + randomization counts per site/protocol."""
import openpyxl
import json
from datetime import date, datetime
from collections import Counter
import warnings
warnings.filterwarnings("ignore")

DVL_DIR = "/sessions/beautiful-serene-thompson/mnt/outputs/dvls"
OUT_FILE = "/sessions/beautiful-serene-thompson/mnt/outputs/q2_counts.json"

SITES = [
    ('BIRC', '1_BIRC.xlsx', '2026 - DVL'),
    ('HRAS', '2_HRAS.xlsx', '2026 - DVL'),
    ('TARA', '3_TARA.xlsx', '2026 - DVL'),
    ('Kingsland Pediatrics', '4_Kingsland_Pediatrics.xlsx', '2026 - DVL'),
    ('RC', '6_RC.xlsx', '2026 - WVL'),
    ('McAllen', '7_McAllen_.xlsx', '2026 - DVL'),
    ('Angiocardiac Care of TX', '8_Angiocardiac_Care_of_TX.xlsx', '2026 - DVL'),
    ('Nova Oncology', '8_Nova_Oncology.xlsx', '2026 - DVL'),
    ('San Antonio', '11_San_Antonio.xlsx', '2026 - DVL'),
    ('Alabama', '12_Alabama.xlsx', '2026 - DVL'),
    ('Louisiana', '13_Louisiana.xlsx', '2026 - DVL'),
    ('Dallas Heart & Vascular', '14_Dallas_Heart_&_Vascular.xlsx', '2026 - DVL'),
    ('Mercy Family Clinic', '15_Mercy_Family_Clinic.xlsx', '2026 - DVL'),
    ('Los Angeles', '16_Los_Angeles.xlsx', '2026 - DVL'),
    ('RPN', '16_RPN_.xlsx', '2026 - DVL'),
    ('Redding', '17_Redding.xlsx', '2026 - DVL'),
]

SCREENING_TYPES = {'screening', 're-screening', 'rescreening'}
RANDOMIZATION_TYPES = {'randomization', 'randomisation'}
PRE_SCREENING_TYPES = {'pre-screening', 'prescreening', 'pre screening'}


def in_q2(d):
    if not isinstance(d, (date, datetime)):
        return False
    if d.year != 2026:
        return False
    return 4 <= d.month <= 6


def parse_site(name, fn, tab):
    fp = f"{DVL_DIR}/{fn}"
    wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
    if tab not in wb.sheetnames:
        sheets = list(wb.sheetnames)
        wb.close()
        return {'error': f'Tab {tab} not found', 'available_tabs': sheets}
    ws = wb[tab]
    all_rows = list(ws.iter_rows(values_only=True))
    wb.close()

    cols = None
    for r_idx in range(min(6, len(all_rows))):
        row = all_rows[r_idx]
        if not row:
            continue
        row_vals = {}
        for c_idx, v in enumerate(row, start=1):
            if v is None or v == '':
                continue
            row_vals[c_idx] = str(v).strip().lower()
        has_date = any('date' == v or v.startswith('date') for v in row_vals.values())
        has_protocol = any(v.startswith('protocol') for v in row_vals.values())
        has_type = any('visit type' in v for v in row_vals.values())
        if has_date and has_protocol and has_type:
            cols = {'header_row': r_idx + 1}
            for c_idx, v in row_vals.items():
                if v == 'date' or v.startswith('date'):
                    cols['date'] = c_idx
                elif v.startswith('protocol'):
                    cols['protocol'] = c_idx
                elif 'visit type' in v:
                    cols['visit_type'] = c_idx
            break

    if not cols:
        return {'error': 'Could not identify header columns'}

    date_col = cols['date']
    proto_col = cols['protocol']
    vtype_col = cols['visit_type']
    start_idx = cols['header_row']

    q2_screenings = []
    q2_randomizations = []
    q2_pre_screenings = []
    q2_all_visits = 0
    months = Counter()
    visit_types_seen = Counter()

    for row in all_rows[start_idx:]:
        if not row:
            continue
        d = row[date_col - 1] if date_col - 1 < len(row) else None
        proto = row[proto_col - 1] if proto_col - 1 < len(row) else None
        vt = row[vtype_col - 1] if vtype_col - 1 < len(row) else None

        if isinstance(d, (date, datetime)) and d.year == 2026:
            months[d.month] += 1

        if not in_q2(d):
            continue

        q2_all_visits += 1
        if vt:
            vt_norm = str(vt).strip().lower()
            visit_types_seen[vt_norm] += 1
            proto_str = str(proto).strip() if proto else 'UNKNOWN'

            entry = {'date': d.isoformat() if hasattr(d, 'isoformat') else str(d),
                     'protocol': proto_str, 'vt': str(vt)}
            if vt_norm in SCREENING_TYPES:
                q2_screenings.append(entry)
            elif vt_norm in RANDOMIZATION_TYPES:
                q2_randomizations.append(entry)
            elif vt_norm in PRE_SCREENING_TYPES:
                q2_pre_screenings.append(entry)

    return {
        'q2_total_visits': q2_all_visits,
        'q2_screenings_total': len(q2_screenings),
        'q2_randomizations_total': len(q2_randomizations),
        'q2_pre_screenings_total': len(q2_pre_screenings),
        'months_2026': dict(months),
        'screenings_by_protocol': dict(Counter(s['protocol'] for s in q2_screenings)),
        'randomizations_by_protocol': dict(Counter(r['protocol'] for r in q2_randomizations)),
        'pre_screenings_by_protocol': dict(Counter(p['protocol'] for p in q2_pre_screenings)),
        'visit_types_seen_q2': dict(visit_types_seen),
    }


results = {}
for name, fn, tab in SITES:
    print(f"Parsing {name}...", flush=True)
    try:
        res = parse_site(name, fn, tab)
        results[name] = res
        if 'error' in res:
            print(f"  ERROR: {res['error']}")
        else:
            print(f"  Q2 visits: {res['q2_total_visits']}, screenings: {res['q2_screenings_total']}, randomizations: {res['q2_randomizations_total']}")
    except Exception as e:
        print(f"  FAILED: {e}")
        results[name] = {'error': str(e)}

with open(OUT_FILE, 'w') as f:
    json.dump(results, f, indent=2, default=str)
print(f"\nWritten: {OUT_FILE}")
