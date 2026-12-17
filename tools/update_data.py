#!/usr/bin/env python3
"""Update data dashboard SMA (PT Syaamil Media Adicita) — index.html in-place.

Pemakaian (dari root repo):
  python3 -I tools/update_data.py --cash cash.xlsx --so so_raw.csv --piutang piutang.xlsx \
      --html index.html [--today YYYY-MM-DD] [--dry-run]

Sumber (Google Drive):
  --cash     "SMA Cash Management Report" diekspor xlsx (sheet data_omset, data_budget_omset,
             data_saldo, data_cash, data_schedule1, link_cash_flow26, data_lr, lr_2026, data_lpk)
  --so       "2026 - SO Related SMA" diekspor CSV (tab pertama = transaksi SO mentah)
  --piutang  "Data Piutang SMA" diekspor xlsx (sheet drcr = invoice outstanding)
Setiap argumen boleh dihilangkan; blok yang sumbernya tidak ada dibiarkan apa adanya.

AR: snapshot hari ini dibangun dari drcr dan ditambahkan ke tools/ar_history.csv (riwayat snapshot
untuk grafik tren). AP & Inventory SMA belum punya sumber -> tetap kosong.

Exit code: 0 = sukses (index.html ditulis, kecuali --dry-run), 2 = anomali/validasi gagal
(index.html TIDAK ditulis), 1 = error lain.
"""
import argparse, collections, csv, datetime as dt, json, os, re, subprocess, sys, tempfile

ENT = 'SMA'
MN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des']
HERE = os.path.dirname(os.path.abspath(__file__))
AR_HISTORY = os.path.join(HERE, 'ar_history.csv')
ANOM = []


def anomaly(msg):
    ANOM.append(msg)
    print('ANOMALI:', msg)


# ---------------------------------------------------------------- helpers
def ds(d):
    return d.strftime('%Y-%m-%d') if isinstance(d, (dt.datetime, dt.date)) else None


def n(x):
    if x in (None, '', '-'):
        return 0
    try:
        return round(float(x))
    except (TypeError, ValueError):
        return 0


def s_(x):
    return '' if x is None else str(x)


def g(r, i):
    return r[i] if len(r) > i else None


def J(o):
    return json.dumps(o, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')


MON = {'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4, 'Mei': 5, 'Jun': 6, 'Jul': 7, 'Agu': 8, 'Sep': 9, 'Okt': 10,
       'Nov': 11, 'Des': 12, 'Agt': 8, 'Ags': 8, 'May': 5, 'Aug': 8, 'Oct': 10, 'Dec': 12}


def pdate(x):
    x = (x or '').strip()
    m = re.match(r'^(\d{1,2})[- ]([A-Za-z]{3})[a-z]*[- ](\d{4})$', x)
    if m and m.group(2) in MON:
        return f"{int(m.group(3)):04d}-{MON[m.group(2)]:02d}-{int(m.group(1)):02d}"
    m = re.match(r'^(\d{1,2})-(\d{1,2})-(\d{4})$', x)
    if m:
        return f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', x)
    if m:
        return f"{m.group(3)}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
    return ''


def pnum_id(x):
    """Angka format Indonesia: 1.234.567 / 1.234,5 / -1.000 / (1.000)."""
    x = (x or '').strip()
    if x in ('', '-'):
        return 0.0
    neg = x.startswith('-') or x.startswith('(')
    x = x.strip('-()')
    if re.fullmatch(r'\d{1,3}(\.\d{3})+(,\d+)?', x):
        x = x.replace('.', '').replace(',', '.')
    elif re.fullmatch(r'\d+,\d+', x):
        x = x.replace(',', '.')
    try:
        v = float(x)
    except ValueError:
        return 0.0
    return -v if neg else v


# ---------------------------------------------------------------- html template
class Html:
    def __init__(self, path):
        self.path = path
        self.L = open(path, encoding='utf-8').read().split('\n')

    def find(self, pred, what):
        idx = [i for i, s in enumerate(self.L) if pred(s)]
        if len(idx) != 1:
            raise SystemExit(f'Struktur index.html berubah: {what} ditemukan {len(idx)}x')
        return idx[0]

    def dline(self, key):
        return self.find(lambda s: s.lstrip().startswith(f'__D__.{key} ='), f'__D__.{key}')

    def get_d(self, key):
        s = self.L[self.dline(key)].strip()
        return json.loads(s[len(f'__D__.{key} ='):].strip().rstrip(';'))

    def set_d(self, key, obj):
        self.L[self.dline(key)] = f"  __D__.{key} = {J(obj)};"

    def obj_line(self, prefix, what):
        i = self.find(lambda s: s.startswith(prefix), what)
        s = self.L[i]
        j = s.index('||') + 2 if '||' in s[:200] else s.index('{', len(prefix) - 1)
        while s[j] == ' ':
            j += 1
        o, end = json.JSONDecoder().raw_decode(s[j:])
        return i, j, o, end

    def replace_obj(self, prefix, what, fn):
        i, j, o, end = self.obj_line(prefix, what)
        new = fn(o)
        self.L[i] = self.L[i][:j] + J(new) + self.L[i][j + end:]

    def text(self):
        return '\n'.join(self.L)


# ---------------------------------------------------------------- cash management
SHEETS = ['data_saldo', 'data_omset', 'data_budget_omset', 'data_cash', 'data_schedule1', 'link_cash_flow26',
          'data_lr', 'lr_2026', 'data_lpk']


def load_cash(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    miss = [x for x in SHEETS if x not in wb.sheetnames]
    if miss:
        raise SystemExit(f'Sheet tidak ditemukan di Cash Management Report: {miss}')
    return {k: [list(r) for r in wb[k].iter_rows(values_only=True)] for k in SHEETS}


def has_error(rows, cols=8):
    return sum(1 for r in rows for v in r[:cols] if isinstance(v, str) and v.startswith('#'))


def build_cash(S, old_pnl):
    O = {}
    O['omzetRaw'] = [dict(date=ds(r[0]), entitas=r[4], bruto=n(r[1]), diskon=n(r[2]), netto=n(r[3]), cost=n(g(r, 6)), gp=n(g(r, 7)))
                     for r in S['data_omset'][2:] if ds(g(r, 0))]
    O['budgetRaw'] = [dict(date=ds(r[0]), entitas=r[4], bruto=n(r[1]), diskon=n(r[2]), netto=n(r[3]), cost=n(g(r, 5)), gp=n(g(r, 6)))
                      for r in S['data_budget_omset'][2:] if ds(g(r, 0))]
    O['saldoRaw'] = [dict(date=ds(r[0]), entitas=r[5], saldoAwal=n(r[1]), debit=n(r[2]), kredit=n(r[3]), saldoAkhir=n(r[4]), saldoTersedia=n(g(r, 6)))
                     for r in S['data_saldo'][2:] if ds(g(r, 0))]
    O['cashProjRaw'] = [dict(date=ds(r[0]), budgetCashIn=n(r[1]), realCashIn=n(r[2]), budgetCashOut=n(g(r, 7)), realCashOut=n(g(r, 8)))
                        for r in S['data_cash'][2:] if ds(g(r, 0)) and g(r, 4) == ENT and not g(r, 5)]
    # schedule
    items = []
    for r in S['data_schedule1'][2:]:
        if not ds(g(r, 0)) or g(r, 9) != ENT:
            continue
        real = None if r[3] in (None, '', 0, 0.0) else n(r[3])
        items.append(dict(date=ds(r[0]), rincian=s_(r[1]).strip(), budget=n(r[2]), realisasi=real, has_realisasi=real is not None,
                          day=int(r[4]) if isinstance(r[4], (int, float)) and r[4] else r[0].day,
                          week=int(r[5]) if isinstance(r[5], (int, float)) else None,
                          month=int(r[6]) if isinstance(r[6], (int, float)) and r[6] else r[0].month,
                          kelompok=s_(r[7]), budgetNonBudget=s_(r[8]), entitas=s_(r[9]), sisaBudget=n(g(r, 10)), keterangan=s_(g(r, 11)),
                          status=s_(g(r, 12)), statusVendor=s_(g(r, 14)), hold=s_(g(r, 15)), group=s_(g(r, 17))))
    real = [i['date'] for i in items if i['has_realisasi']]
    last = max(real) if real else (max(i['date'] for i in items) if items else '2026-01-01')
    lm = int(last[5:7])
    monthly = []
    for m in range(1, 13):
        its = [i for i in items if int(i['date'][5:7]) == m]
        b = sum(i['budget'] for i in its)
        rr = sum(i['realisasi'] or 0 for i in its)
        monthly.append(dict(month=MN[m - 1], monthNum=m, budget=b, realisasi=rr, count=len(its),
                            countRealized=sum(i['has_realisasi'] for i in its), achievementPct=(rr / b * 100 if b else 0.0),
                            variance=rr - b, isElapsed=m <= lm))
    kel = {}
    for i in items:
        k = kel.setdefault(i['kelompok'], dict(kelompok=i['kelompok'], budget=0, realisasi=0, count=0, countRealized=0))
        k['budget'] += i['budget']; k['realisasi'] += i['realisasi'] or 0; k['count'] += 1; k['countRealized'] += i['has_realisasi']
    kl = sorted(kel.values(), key=lambda k: -k['budget'])
    for k in kl:
        k['achievementPct'] = k['realisasi'] / k['budget'] * 100 if k['budget'] else 0.0
    O['sched'] = dict(items=items, last_actual_date=last, total_items=len(items), total_realized=sum(i['has_realisasi'] for i in items),
                      ytd_budget=sum(m['budget'] for m in monthly if m['isElapsed']),
                      ytd_realisasi=sum(m['realisasi'] for m in monthly if m['isElapsed']),
                      budget_full_year=sum(i['budget'] for i in items), monthly=monthly, kelompok=kl)

    # cash flow detail
    def cs(v):
        if v is None:
            return ''
        if isinstance(v, dt.datetime):
            return ds(v)
        if isinstance(v, float):
            return str(round(v))
        return str(v)
    pad = lambda r: [cs(v) for v in (list(r) + [None] * 71)[:71]]
    lc = S['link_cash_flow26']
    O['cfDetailRaw'] = [pad(r) for r in lc[:4]] + [pad(r) for r in lc[4:] if g(r, 1) == ENT]

    # P&L: data_lr; jika kosong untuk SMA -> fallback lr_2026 (baris SMA, kolom D..O = Jan..Des, juta Rp)
    labels = [a['label'] for a in old_pnl['accountOrder']]
    data, years = {}, set()
    for r in S['data_lr'][1:]:
        if g(r, 3) != ENT or not isinstance(g(r, 5), dt.datetime) or g(r, 6) in (None, ''):
            continue
        lab = r[1].split('_', 2)[2]; years.add(r[5].year)
        data.setdefault(f"{r[5].year}-{r[5].month}", {})[lab] = round((r[6] or 0) * 1e6)
    pnl_src = 'data_lr'
    if not any(v for m in data.values() for v in m.values()):
        pnl_src = 'lr_2026'
        data, years = {}, {2026}
        for r in S['lr_2026']:
            if g(r, 1) == ENT and g(r, 2) in labels:
                for m in range(12):
                    v = g(r, 3 + m)
                    data.setdefault(f"2026-{m + 1}", {})[r[2]] = round(v * 1e6) if isinstance(v, (int, float)) else 0
    O['pnlData'] = dict(accountOrder=old_pnl['accountOrder'], years=sorted(years), data=data)
    O['_pnl_src'] = pnl_src

    # LPK
    lp = S['data_lpk']; hdr = lp[0]
    cols = [(i, f"{MN[h.month - 1]} {str(h.year)[2:]}") for i, h in enumerate(hdr) if isinstance(h, dt.datetime)]
    SUBS = ['Aset Lancar', 'Aset Tetap', 'Total Aset', 'Liabilitas Lancar', 'Liabilitas Tidak Lancar', 'Total Liabilitas', 'Ekuitas',
            'Total Liabilitas & Ekuitas']
    rows = [r for r in lp[1:] if any(v not in (None, '') for v in r[:5])]
    tle = [r for r in rows if g(r, 4) == 'Total Liabilitas & Ekuitas' and not r[0]]
    if not tle:
        raise SystemExit('data_lpk: baris Total Liabilitas & Ekuitas tidak ditemukan')
    li = max(k for k, (i, lab) in enumerate(cols) if n(g(tle[0], i)) != 0)
    full = cols[:li + 1]; latest = full[-1][1]
    desi = [k for k, (i, lab) in enumerate(full) if lab.startswith('Des ') and k < li]
    win = full[max(desi) if desi else 0:]
    noak = lambda v: f"{int(v):,}".replace(',', '.') if isinstance(v, (int, float)) else s_(v)
    detail, subs, subsF = [], {}, {}
    for r in rows:
        if (not r[0]) and g(r, 4) in SUBS:
            subs[r[4]] = {lab: n(g(r, i)) for i, lab in win}
            subsF[r[4]] = {lab: n(g(r, i)) for i, lab in full}
            continue
        vals = {lab: n(g(r, i)) for i, lab in full}
        detail.append(dict(laporanBulanan=s_(r[0]), account1=s_(r[1]) or ('Equities' if r[0] == 'Prive' else ''), account2=s_(g(r, 2)),
                           noAkun=noak(g(r, 3)), namaAkun=s_(g(r, 4)), values=vals, latest=vals[latest]))
    O['lpk'] = dict(months=[l for _, l in win], monthsFull=[l for _, l in full], latestMonth=latest, detail=detail, subtotals=subs,
                    subtotalsFull=subsF)
    return O


# ---------------------------------------------------------------- SO
def build_so(path):
    R = list(csv.DictReader(open(path, encoding='utf-8-sig')))
    need = ['Entity', 'Sold To', 'Description1', 'Sales', 'Qty', 'Total Sales', 'Netto', 'Total Cost', 'Gross Profit', 'Tahun', 'Bulan']
    miss = [c for c in need if c not in (R[0].keys() if R else [])]
    if miss:
        raise SystemExit(f'CSV SO: kolom tidak ditemukan {miss} (tab pertama "2026 - SO Related SMA" harus data transaksi)')
    agg = collections.OrderedDict()
    for r in R:
        if not r['Tahun'].strip().isdigit() or not r['Bulan'].strip().isdigit():
            continue
        k = (r['Entity'].strip(), r['Sold To'].strip(), r['Description1'].strip(), r['Sales'].strip(), int(r['Bulan']), int(r['Tahun']))
        a = agg.setdefault(k, [0.0] * 5)
        a[0] += pnum_id(r['Total Sales']); a[1] += pnum_id(r['Netto']); a[2] += pnum_id(r['Total Cost'])
        a[3] += pnum_id(r['Gross Profit']); a[4] += pnum_id(r['Qty'])
    idx = {k: {} for k in 'escp'}

    def ix(k, v):
        if v not in idx[k]:
            idx[k][v] = len(idx[k])
        return idx[k][v]
    rows = [[ix('e', k[0]), ix('s', k[3]), ix('c', k[1]), ix('p', k[2]), k[5], k[4]] + [round(v) for v in a] for k, a in agg.items()]
    SO = dict(entities=list(idx['e']), sales=list(idx['s']), soldto=list(idx['c']), products=list(idx['p']), rows=rows)
    yr = max(r[4] for r in rows)
    top = {}
    for key, col, lst, lim in [('sales', 1, SO['sales'], 10), ('soldto', 2, SO['soldto'], 10), ('product', 3, SO['products'], 10),
                               ('entity', 0, SO['entities'], None)]:
        top[key] = {}
        for m in range(1, 13):
            a = collections.defaultdict(lambda: [0.0] * 5)
            for r in rows:
                if r[4] == yr and r[5] == m:
                    x = a[lst[r[col]]]
                    for t in range(5):
                        x[t] += r[6 + t]
            it = sorted(a.items(), key=lambda z: -z[1][0])
            it = it[:lim] if lim else it
            top[key][str(m)] = [dict(name=k, bruto=v[0], netto=v[1], cost=v[2], gp=v[3], qty=v[4]) for k, v in it]
    return SO, top


# ---------------------------------------------------------------- AR
AR_FIELDS = ['Entitas', 'Nama Sales', 'Customer', 'Kategori', 'Effective Date', 'Remarks', 'sum Outstanding Payment IDR',
             'update_date', 'aging', 'aging2', 'jenis piutang', 'due_date', 'status']


def bucket(a):
    return ('01_< 45' if a < 45 else '02_45-60' if a <= 60 else '03_61-90' if a <= 90 else '04_91-120' if a <= 120
            else '05_120-360' if a <= 360 else '06_> 360')


def ar_snapshot_from_drcr(path, today):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if 'drcr' not in wb.sheetnames:
        raise SystemExit('Sheet drcr tidak ditemukan di Data Piutang SMA')
    ws = wb['drcr']
    hdr = next(ws.iter_rows(max_row=1, values_only=True))
    H = {h: i for i, h in enumerate(hdr) if h}
    for c in ['Entity', 'Invoice Number', 'Customer', 'Effective Date', 'Due Date', 'Remarks', 'Outstanding Payment IDR', 'kategori', 'sales']:
        if c not in H:
            raise SystemExit(f'drcr: kolom "{c}" tidak ditemukan')
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not g(r, H['Invoice Number']):
            continue
        amt = g(r, H['Outstanding Payment IDR'])
        if not isinstance(amt, (int, float)) or amt <= 0:
            continue
        eff = g(r, H['Effective Date']); due = g(r, H['Due Date'])
        eff = eff.date() if isinstance(eff, dt.datetime) else None
        due = due.date() if isinstance(due, dt.datetime) else None
        ag = (today - eff).days if eff else 0
        dd = (due - today).days if due else None
        st = '' if dd is None else '❌JATUH TEMPO' if dd <= 0 else '⚠️PERINGATAN' if dd <= 5 else '🆗AMAN'
        out.append({'Entitas': s_(r[H['Entity']]), 'Nama Sales': s_(r[H['sales']]), 'Customer': s_(r[H['Customer']]),
                    'Kategori': ' ' + s_(r[H['kategori']]).upper(), 'Effective Date': f'{eff.day}-{eff.month}-{eff.year}' if eff else '',
                    'Remarks': ' ' + s_(r[H['Remarks']]), 'sum Outstanding Payment IDR': str(round(amt)),
                    'update_date': f'{today.day:02d}-{MN[today.month - 1]}-{today.year}', 'aging': str(ag), 'aging2': bucket(ag),
                    'jenis piutang': '', 'due_date': due.strftime('%d-%m-%Y') if due else '', 'status': st})
    return out


def build_ar(history_rows):
    jf = lambda j, a2: j.strip() or ('Piutang Lama' if a2[:2] in ('05', '06') else 'Piutang Baru')
    ari = []
    for r in history_rows:
        ud = pdate(r['update_date'])
        if not ud:
            continue
        a2 = r['aging2'].strip()
        ari.append(dict(entitas=r['Entitas'].strip(), sales=r['Nama Sales'].strip(), customer=r['Customer'].strip(), kategori=r['Kategori'].strip(),
                        nominal=round(pnum_id(r['sum Outstanding Payment IDR'])), update_date=ud, aging2=a2, jenis=jf(r['jenis piutang'], a2),
                        due_date=pdate(r['due_date']), status=r['status'].strip()))
    last = max(i['update_date'] for i in ari)

    def tl(items):
        t = collections.defaultdict(lambda: {'Lama': 0, 'Baru': 0})
        for i in items:
            t[i['update_date']]['Lama' if 'Lama' in i['jenis'] else 'Baru'] += i['nominal']
        return dict(sorted(t.items()))

    def drill(items, nk):
        d = collections.defaultdict(lambda: collections.defaultdict(int))
        for i in items:
            d[i['update_date']][i[nk]] += i['nominal']
        return {k: [{'name': a, 'val': v} for a, v in sorted(d[k].items(), key=lambda x: -x[1])] for k in sorted(d)}
    E = {'piutang_timeline': tl(ari), 'piutang_cust_drill': drill(ari, 'customer')}
    bk = collections.defaultdict(lambda: collections.defaultdict(lambda: {'Lama': 0, 'Baru': 0}))
    for i in ari:
        bk[i['update_date']][i['kategori']]['Lama' if 'Lama' in i['jenis'] else 'Baru'] += i['nominal']
    E['piutang_timeline_by_kategori'] = {d: {k: dict(v) for k, v in bk[d].items()} for d in sorted(bk)}
    dk = collections.defaultdict(lambda: collections.defaultdict(lambda: collections.defaultdict(int)))
    for i in ari:
        dk[i['update_date']][i['kategori']][i['customer']] += i['nominal']
    E['piutang_cust_drill_by_kategori'] = {d: {k: [{'name': a, 'val': v} for a, v in sorted(c.items(), key=lambda x: -x[1])]
                                               for k, c in dk[d].items()} for d in sorted(dk)}
    E['hutang_vendor_aging'] = {}; E['hutang_timeline'] = {}; E['hutang_vendor_drill'] = {}
    return [i for i in ari if i['update_date'] == last], last, E


# ---------------------------------------------------------------- validation
def node_check(html_text):
    blocks = re.findall(r'<script(?![^>]*\bsrc=)[^>]*>(.*?)</script>', html_text, flags=re.S)
    bad = 0
    with tempfile.TemporaryDirectory() as td:
        for k, b in enumerate(blocks):
            if not b.strip():
                continue
            p = os.path.join(td, f'b{k}.js')
            open(p, 'w', encoding='utf-8').write(b)
            r = subprocess.run(['node', '--check', p], capture_output=True, text=True)
            if r.returncode != 0:
                bad += 1
                print('node --check gagal pada blok', k, r.stderr[:300])
    return len(blocks), bad


def last_date(rows, field='bruto'):
    d = [x['date'] for x in rows if x.get(field)]
    return max(d) if d else ''


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--cash'); ap.add_argument('--so'); ap.add_argument('--piutang')
    ap.add_argument('--html', default='index.html'); ap.add_argument('--today'); ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()
    today = dt.date.fromisoformat(a.today) if a.today else (dt.datetime.utcnow() + dt.timedelta(hours=7)).date()
    H = Html(a.html)
    before = H.text()
    old = {k: H.get_d(k) for k in ['omzetRaw', 'saldoRaw', 'sched', 'lpk', 'arItems', 'pnlData']}
    summary = {}

    if a.cash:
        S = load_cash(a.cash)
        for k in ['data_omset', 'data_saldo', 'data_lpk']:
            if has_error(S[k][2:]) > 20:
                anomaly(f'sheet {k} berisi banyak #ERROR/#REF')
        O = build_cash(S, old['pnlData'])
        if not O['omzetRaw'] or not O['saldoRaw']:
            anomaly('data_omset / data_saldo kosong')
        lo, no = last_date(old['omzetRaw']), last_date(O['omzetRaw'])
        if lo and no and no < lo:
            anomaly(f'tanggal omzet terakhir mundur {lo} -> {no}')
        ls_o = last_date([x for x in old['saldoRaw'] if x['entitas'] == ENT], 'debit') or ''
        ls_n = last_date([x for x in O['saldoRaw'] if x['entitas'] == ENT], 'debit') or ''
        if ls_o and ls_n and ls_n < ls_o:
            anomaly(f'tanggal saldo terakhir mundur {ls_o} -> {ls_n}')
        if O['sched']['total_items'] == 0 and old['sched']['total_items'] > 0:
            print('CATATAN: schedule SMA kosong/#ERROR -> schedule lama dipertahankan'); O['sched'] = old['sched']
        sub = O['lpk']['subtotals']; m = O['lpk']['latestMonth']
        diff = sub['Total Aset'][m] - sub['Total Liabilitas & Ekuitas'][m]
        if abs(diff) >= 1000:
            anomaly(f'neraca {m} tidak seimbang, selisih Rp {diff:,}')
        for k in ['omzetRaw', 'budgetRaw', 'saldoRaw', 'cashProjRaw', 'cfDetailRaw', 'sched', 'pnlData', 'lpk']:
            H.set_d(k, O[k])
        act = sum(1 for x in O['omzetRaw'] if x['bruto'])
        H.L = [re.sub(r'\d+ hari transaksi tercatat', f'{act} hari transaksi tercatat', s) if len(s) < 5000 else s for s in H.L]
        sal = [x for x in O['saldoRaw'] if x['entitas'] == ENT and (x['debit'] or x['kredit'])]
        summary.update(omzet_last=no, bruto_ytd=sum(x['bruto'] for x in O['omzetRaw'] if x['date'][:4] == str(today.year)),
                       saldo_last=sal[-1]['date'] if sal else '', saldo_akhir=sal[-1]['saldoAkhir'] if sal else 0,
                       sched_last=O['sched']['last_actual_date'], sched_items=O['sched']['total_items'], lpk=m,
                       total_aset=sub['Total Aset'][m], pnl_src=O['_pnl_src'])

    if a.so:
        SO, top = build_so(a.so)
        i = H.find(lambda s: s.lstrip().startswith('const DATA = {"entities"'), 'SO DATA')
        s = H.L[i]; j = s.index('{'); o, end = json.JSONDecoder().raw_decode(s[j:]); H.L[i] = s[:j] + J(SO) + s[j + end:]
        i = H.find(lambda s: s.lstrip().startswith('const DATA = {"omzet"'), 'overview DATA')
        s = H.L[i]; j = s.index('{'); o, end = json.JSONDecoder().raw_decode(s[j:]); o['top10'] = top; H.L[i] = s[:j] + J(o) + s[j + end:]
        summary.update(so_rows=len(SO['rows']), so_bruto=sum(r[6] for r in SO['rows']), so_last=max((r[4], r[5]) for r in SO['rows']))

    if a.piutang:
        snap = ar_snapshot_from_drcr(a.piutang, today)
        if not snap:
            anomaly('drcr tidak berisi invoice outstanding')
        hist = list(csv.DictReader(open(AR_HISTORY, encoding='utf-8-sig')))
        tag = snap[0]['update_date'] if snap else None
        hist = [r for r in hist if r['update_date'] != tag] + snap
        items, last, E = build_ar(hist)
        prev_total = sum(i['nominal'] for i in old['arItems'])
        tot = sum(i['nominal'] for i in items)
        if prev_total and abs(tot - prev_total) / prev_total > 0.6:
            anomaly(f'total piutang berubah >60%: {prev_total:,} -> {tot:,}')
        H.set_d('arItems', items)
        i = H.find(lambda s: s.startswith('const AR_SNAPSHOT_DATE'), 'AR_SNAPSHOT_DATE'); H.L[i] = f'const AR_SNAPSHOT_DATE = "{last}";'
        i = H.find(lambda s: s.startswith('const EXTRA'), 'EXTRA')
        s = H.L[i]; j = s.index('{'); o, end = json.JSONDecoder().raw_decode(s[j:]); H.L[i] = s[:j] + J(E) + s[j + end:]
        summary.update(ar_date=last, ar_items=len(items), ar_total=tot, ar_snapshots=len(E['piutang_timeline']),
                       ar_jatuh_tempo=sum(i['nominal'] for i in items if 'JATUH' in i['status']))
        if not a.dry_run and not ANOM:
            w = csv.DictWriter(open(AR_HISTORY, 'w', newline='', encoding='utf-8'), fieldnames=AR_FIELDS, extrasaction='ignore')
            w.writeheader(); w.writerows(hist)

    after = H.text()
    nb, bad = node_check(after)
    if after.count('<script') != before.count('<script') or after.count('<iframe') != before.count('<iframe'):
        anomaly('jumlah <script>/<iframe> berubah')
    if bad:
        anomaly(f'{bad} blok script gagal node --check')
    print('RINGKASAN', json.dumps(summary, ensure_ascii=False, default=str))
    if ANOM:
        print(f'GAGAL: {len(ANOM)} anomali, index.html TIDAK ditulis')
        sys.exit(2)
    if after == before:
        print('TIDAK ADA PERUBAHAN DATA')
    elif not a.dry_run:
        open(a.html, 'w', encoding='utf-8').write(after)
        print('OK: index.html diperbarui')


if __name__ == '__main__':
    main()
