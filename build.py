#!/usr/bin/env python3
"""Performance Dashboard (Skill / Will + Flight Risk): one protected page + one data slice per SLT.

Inputs (downloaded by fetch_kit.py into ./inputs):
  inputs/access.xlsx       who may see which SLT (Dashboard Access.xlsx)
  inputs/sw/<SLT>.xlsx     "Skill Will - <SLT>.xlsx", one sheet per period (H1 2026, H2 2026, ...)
  inputs/fr/<SLT>.xlsx     "Flight Risk Matrix - <SLT>.xlsx" (optional), joined to Skill Will by (UKG_ID, period)

A person signed in as an SLT gets only the rows of that SLT. Master emails get every SLT.
"""
import argparse, glob, json, os, re, sys, datetime
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import openpyxl
import build_kit as k

PERIOD_RE = re.compile(r'^H[12]\s+\d{4}$', re.I)


def safe_str(v):
    if v is None: return ''
    s = str(v).strip()
    return '' if s in ('-', 'N/A') else s


def norm_color(v):
    s = safe_str(v)
    s = s.strip().capitalize() if s else s
    return 'Yellow' if s and s.lower().replace(' ', '') == 'newhire' else s


def safe_float(v):
    try: return float(v) if v not in (None, '', ' ') else None
    except (TypeError, ValueError): return None


def parse_date(v):
    if v is None or v == '': return ''
    if isinstance(v, datetime.datetime): return v.date().isoformat()
    if isinstance(v, datetime.date): return v.isoformat()
    if isinstance(v, (int, float)):
        try: return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).isoformat()
        except Exception: return ''
    return str(v).strip()


def sheet_rows(ws):
    it = ws.iter_rows(values_only=True)
    try: hdr = [str(h or '').strip() for h in next(it)]
    except StopIteration: return [], []
    return hdr, [r for r in it if r and any(c not in (None, '') for c in r)]


def read_sw(path, slt):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True); rows = []
    for ws in wb:
        name = ws.title.strip()
        if not PERIOD_RE.match(name): continue
        hdr, data = sheet_rows(ws); ix = lambda c: hdr.index(c) if c in hdr else -1
        g = lambda r, c: (r[ix(c)] if 0 <= ix(c) < len(r) else None)
        n = 0
        for r in data:
            uid = safe_str(g(r, 'UKG_ID'))
            if not uid: continue
            rows.append({'UKG_ID': uid, 'Full_Name': safe_str(g(r, 'Full_Name')) or safe_str(g(r, 'Display_Name')),
                         'Display_Name': safe_str(g(r, 'Display_Name')) or safe_str(g(r, 'Full_Name')),
                         'Department': safe_str(g(r, 'Department')), 'Job_Title': safe_str(g(r, 'Job_Title')), 'Supervisor': safe_str(g(r, 'Supervisor')),
                         'Email': safe_str(g(r, 'Email')), 'Hire_Date': parse_date(g(r, 'Hire_Date')), 'Platform': safe_str(g(r, 'Platform')),
                         'SLT_Name': slt, 'Period': name, 'Skill_Score': safe_float(g(r, 'Skill_Score')), 'Will_Score': safe_float(g(r, 'Will_Score')),
                         'PR_Score': safe_float(g(r, 'PR_Score')), 'Color_Code': norm_color(g(r, 'Color_Code')), 'Justification': safe_str(g(r, 'Justification')),
                         'Frustration': None, 'Flight_Potential': None, 'FR_Score': None}); n += 1
        print(f'  {slt} / {name}: {n} rows')
    return rows


def read_fr(path):
    """{(UKG_ID, period): {...}}; period from the sheet name (H1 2026) or from a Period column; sheets without UKG_ID are skipped."""
    out = {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb:
        name = ws.title.strip(); hdr, data = sheet_rows(ws)
        if 'UKG_ID' not in hdr: continue
        ix = lambda c: hdr.index(c) if c in hdr else -1
        g = lambda r, c: (r[ix(c)] if 0 <= ix(c) < len(r) else None)
        for r in data:
            uid = safe_str(g(r, 'UKG_ID'))
            if not uid: continue
            period = name if PERIOD_RE.match(name) else safe_str(g(r, 'Period'))
            if not PERIOD_RE.match(period or ''): continue
            out[(uid, period)] = {'Frustration': safe_float(g(r, 'Frustration')), 'Flight_Potential': safe_float(g(r, 'Flight_Potential')), 'FR_Score': safe_float(g(r, 'FR_Score'))}
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--out', default='site'); ap.add_argument('--api', default='api')
    ap.add_argument('--frame-ancestors', default='https://*.sharepoint.com')
    a = ap.parse_args()
    views, master = k.read_access('inputs/access.xlsx')
    key = lambda s: re.sub(r'\s+', ' ', s.lower()).strip()
    sw_files = {key(os.path.splitext(os.path.basename(p))[0]): p for p in glob.glob('inputs/sw/*.xlsx')}
    fr_files = {key(os.path.splitext(os.path.basename(p))[0]): p for p in glob.glob('inputs/fr/*.xlsx')}
    if not sw_files: raise SystemExit('no "Skill Will - <SLT>.xlsx" file found')
    rows_by = {}                                                           # SLT display name (as in the Views sheet) -> rows
    names = {key(v['name']): v['name'] for v in views}
    for kk, p in sw_files.items():
        slt = names.get(kk)
        if not slt:
            print(f"::warning::File 'Skill Will - {kk}.xlsx' has no row in Dashboard Access.xlsx (sheet Views), so only master can see it."); slt = os.path.splitext(os.path.basename(p))[0]
        rows = read_sw(p, slt)
        fr = read_fr(fr_files[kk]) if kk in fr_files else {}
        for r in rows:
            r.update(fr.get((r['UKG_ID'], r['Period']), {}))
        rows_by[slt] = rows
    # supervisors: English display names (same rule as the old sync script)
    allrows = [r for rs in rows_by.values() for r in rs]
    lookup = {r['Full_Name'].strip(): r['Display_Name'].strip() for r in allrows if r['Full_Name'] and r['Display_Name']}
    def eng(raw):
        raw = (raw or '').strip()
        if raw in lookup: return lookup[raw]
        if ',' in raw:
            last, first = [x.strip() for x in raw.split(',', 1)]
            if first: return f'{first} {last}'
        return raw
    for r in allrows: r['Supervisor'] = eng(r.get('Supervisor', ''))
    meta = {'updated': datetime.date.today().strftime('%d %b %Y').lstrip('0')}
    payloads = {}
    for slt, rows in rows_by.items():
        payloads[k.slug(slt)] = {'DATA': rows, 'ACCESS': {'name': slt, 'slt': slt}, 'META': meta}
    payloads['master'] = {'DATA': allrows, 'ACCESS': {'name': 'Admin', 'slt': None}, 'META': meta}
    k.publish(os.path.join(HERE, 'index.html'), a.out, a.api, payloads, views, master, json.load(open('inputs/auth.json')),
              os.path.join(HERE, 'api_src'), a.frame_ancestors)
    print('SLTs:', {s: len(r) for s, r in rows_by.items()}, '| total rows', len(allrows))


main()
