#!/usr/bin/env python3
"""Update dashboard entitas dari '<ENT> Cash Management Report' (xlsx).
Pakai:  python3 -I tools/update_data.py <report.xlsx> index.html [--entity SDQ]
Entitas default dibaca dari tools/config.json.
Blok yang diganti: omzetRaw, budgetRaw, saldoRaw, cashProjRaw, cfDetailRaw, pnlData, lastActualSaldo, sched, lpk
(di __DATA__ dan/atau window.__DATA__.lpk) + const CP (cashDaily, saldoDaily, omzetNettoDaily, scheduleItems, lastActual*).
Tidak disentuh: AR, AP, SO, Inventory, tema/struktur.
Gerbang aman (exit 2, file TIDAK ditulis): baris omzet/saldo/cash turun >10%, tanggal aktual saldo/omzet mundur,
saldo/omzet pada tanggal yang sudah dilaporkan berubah >1 rupiah (revisi historis -> perlu dicek manual, kecuali --allow-revisi).
data_schedule1 kosong/#ERROR! -> schedule lama dipertahankan (bukan gagal).
"""
import sys, os, json, re, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import *
import openpyxl

ap = argparse.ArgumentParser()
ap.add_argument('xlsx'); ap.add_argument('index'); ap.add_argument('--entity'); ap.add_argument('--allow-revisi', action='store_true')
A = ap.parse_args()
CFG = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'config.json')))
ENT = A.entity or CFG['entity']
OM_ENT = CFG.get('omzet_entity', ENT); BU_ENT = CFG.get('budget_entity', ENT)
dec = json.JSONDecoder()

# ---------- locate helpers (tahan JSON berkunci kutip maupun objek JS berkunci polos)
def obj_span(s, i):
    """i = index '{'. Return end (exclusive) dengan string-aware bracket matching."""
    depth = 0; ins = False; esc = False; j = i; n = len(s)
    while j < n:
        c = s[j]
        if ins:
            if esc: esc = False
            elif c == '\\': esc = True
            elif c == '"': ins = False
        elif c == '"': ins = True
        elif c in '{[': depth += 1
        elif c in '}]':
            depth -= 1
            if depth == 0: return j + 1
        j += 1
    raise ValueError('kurung tidak seimbang')

def top_keys(s, i, e):
    """Posisi nilai tiap key level-1 di objek s[i:e]. Return {key: (vstart, vend)}."""
    out = {}; j = i + 1
    keyre = re.compile(r'\s*(?:"([A-Za-z_$][\w$]*)"|([A-Za-z_$][\w$]*))\s*:\s*')
    while j < e - 1:
        m = keyre.match(s, j)
        if not m: break
        k = m.group(1) or m.group(2); vs = m.end()
        if s[vs] in '{[': ve = obj_span(s, vs)
        else:
            _, ve = dec.raw_decode(s, vs)
        out[k] = (vs, ve)
        j = ve
        while j < e and s[j] in ' \t\r\n,': j += 1
    return out

def data_obj(s):
    for m in re.finditer(r'window\.__DATA__\s*=\s*', s):
        if s[m.end()] == '{': return m.end(), obj_span(s, m.end())
    raise KeyError('window.__DATA__ = { tidak ditemukan')

def get(s, span):
    return json.loads(s[span[0]:span[1]])

# ---------- parse workbook
wb = openpyxl.load_workbook(A.xlsx, data_only=True, read_only=True)
S = lambda n: rows_xlsx(wb, n)
om = build_omzet(S('data_omset'), OM_ENT); bu = build_omzet(S('data_budget_omset'), BU_ENT)
sa = build_saldo(S('data_saldo')); ca = build_cash(S('data_cash'), sa)
try:
    it = build_sched_items(S('data_schedule1')); sc = build_sched(it) if it else None
except Exception as ex:
    print('!! data_schedule1 gagal dibaca:', str(ex)[:80]); it = []; sc = None
SCHED_OK = bool(it)
if not SCHED_OK: print('!! data_schedule1 kosong/#ERROR -> schedule TIDAK diubah')
def cfcell(v):
    if v is None: return ''
    if isinstance(v, (datetime.datetime, datetime.date)): return f'{MN[v.month-1]}-{v.year%100:02d}'
    if isinstance(v, bool): return str(v)
    if isinstance(v, (int, float)): return str(int(round(v))) if abs(v-round(v)) < 1e-9 or abs(v) >= 1000 else repr(round(v, 6))
    return str(v)
cfr = [[cfcell(v) for v in r] for r in S('link_cash_flow26')]
W = max(65, max(max([j for j, c in enumerate(r) if c != ''] + [0]) + 1 for r in cfr)); cfr = [(r + [''] * W)[:W] for r in cfr]
lpk = build_lpk(S('data_lpk'))
if not om or not sa or not ca: sys.exit(f'ABORT: sheet kosong (omzet {len(om)}, saldo {len(sa)}, cash {len(ca)}). Cek nama entitas di config.json.')
lastSaldoRow = [x for x in sa if x['debit'] or x['kredit']][-1]
lastCashRow = [x for x in ca if x['realCashIn'] or x['realCashOut']][-1]
lastOm = [x['date'] for x in om if x['netto'] > 0][-1]

s = open(A.index, encoding='utf-8').read()
s0 = s
di, de = data_obj(s); K = top_keys(s, di, de)
old = {k: get(s, K[k]) for k in ('omzetRaw', 'saldoRaw', 'cashProjRaw') if k in K}
CPm = re.search(r'const CP\s*=\s*', s); CP = json.loads(s[CPm.end():obj_span(s, CPm.end())])

# ---------- gerbang aman
problems = []
for k, new in (('omzetRaw', om), ('saldoRaw', sa), ('cashProjRaw', ca)):
    if k in old and len(new) < len(old[k]) * 0.9: problems.append(f'{k}: baris turun {len(old[k])}->{len(new)}')
if lastSaldoRow['date'] < CP.get('lastActualSaldo', ''): problems.append(f"tanggal saldo mundur {CP['lastActualSaldo']}->{lastSaldoRow['date']}")
if lastOm < CP.get('lastActualOmzet', ''): problems.append(f"tanggal omzet mundur {CP['lastActualOmzet']}->{lastOm}")
rev = []
if 'saldoRaw' in old:
    o = {x['date']: x for x in old['saldoRaw']}
    for x in sa:
        if x['date'] <= CP.get('lastActualSaldo', '') and x['date'] in o and abs(o[x['date']]['saldoAkhir'] - x['saldoAkhir']) > 1:
            rev.append(f"saldo {x['date']}: {o[x['date']]['saldoAkhir']:,.0f} -> {x['saldoAkhir']:,.0f}")
if 'omzetRaw' in old:
    o = {x['date']: x for x in old['omzetRaw']}
    for x in om:
        if x['date'] <= CP.get('lastActualOmzet', '') and x['date'] in o and abs(o[x['date']]['netto'] - x['netto']) > 1:
            rev.append(f"omzet {x['date']}: {o[x['date']]['netto']:,.0f} -> {x['netto']:,.0f}")
if rev:
    print(f'!! revisi data historis ({len(rev)} tanggal):'); [print('   ', r) for r in rev[:15]]
    if not A.allow_revisi: problems.append(f'{len(rev)} revisi historis (jalankan ulang dengan --allow-revisi bila memang benar)')
if problems:
    print('ANOMALI -> index.html TIDAK diubah:'); [print('  -', p) for p in problems]; sys.exit(2)

# ---------- tulis __DATA__ (dari belakang supaya offset aman)
cp_keys = set(old['cashProjRaw'][0].keys()) if old.get('cashProjRaw') else None
repl = dict(omzetRaw=om, budgetRaw=bu, saldoRaw=sa,
            cashProjRaw=[{k: v for k, v in x.items() if cp_keys is None or k in cp_keys} for x in ca],
            cfDetailRaw=cfr, lastActualSaldo=lastSaldoRow['saldoAkhir'], lpk=lpk)
if 'pnlData' in K: repl['pnlData'] = build_pnl(S('data_lr'), get(s, K['pnlData'])['accountOrder'])
if SCHED_OK: repl['sched'] = sc
for k, (vs, ve) in sorted(K.items(), key=lambda kv: -kv[1][0]):
    if k in repl: s = s[:vs] + json.dumps(repl[k], ensure_ascii=False) + s[ve:]
# ---------- CP
CPm = re.search(r'const CP\s*=\s*', s); ce = obj_span(s, CPm.end())
CP.update(cashDaily=ca, lastActualCash=lastCashRow['date'], omzetNettoDaily={x['date']: x['netto'] for x in om},
          saldoDaily=sa, lastActualOmzet=lastOm, lastActualSaldo=lastSaldoRow['date'])
if SCHED_OK: CP['scheduleItems'] = it
s = s[:CPm.end()] + json.dumps(CP, ensure_ascii=False) + s[ce:]
# ---------- window.__DATA__.lpk terpisah (bila ada)
m = re.search(r'window\.__DATA__\.lpk\s*=\s*', s)
if m: s = s[:m.end()] + json.dumps(lpk, ensure_ascii=False) + s[obj_span(s, m.end()):]
# ---------- stempel "Diperbarui" (bila ada)
n = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7)))
s = re.sub(r'(Diperbarui <b[^>]*>)[^<]*(</b>)', r'\g<1>' + f"{n.day} {MN[n.month-1]} {n.year}, {n:%H:%M} WIB" + r'\g<2>', s)

if s == s0: print('TIDAK ADA PERUBAHAN'); sys.exit(0)
open(A.index, 'w', encoding='utf-8').write(s)
print(f"OK {ENT} | omzet {len(om)} last {lastOm} | saldo {lastSaldoRow['date']} {lastSaldoRow['saldoAkhir']:,.0f} | cash {lastCashRow['date']} "
      f"| sched {len(it) if SCHED_OK else 'tetap'} | cf {len(cfr)}x{W} | lpk {lpk['latestMonth']}")
