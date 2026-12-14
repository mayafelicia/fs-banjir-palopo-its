# Ekspor rumus Excel desain ke data/wb.js untuk web interaktif.
# Pemakaian: python3 skrip/ekspor_excel.py Analisis_Desain_Bangunan_Opsi_Kombinasi_Latuppa_Battang_Boting.xlsx
import openpyxl, openpyxl.utils, json, datetime, re, sys, os
from openpyxl.worksheet.formula import ArrayFormula

# nama sel (defined names) diganti dengan rujukan aslinya, karena mesin rumus web tidak mengenal nama
def peta_nama(wf):
    m = {}
    try: items = list(wf.defined_names.items())
    except Exception: items = [(d.name, d) for d in wf.defined_names.definedName]
    for n, d in items:
        t = d.attr_text
        if t and '#REF' not in t: m[n] = t
    return m
def ganti_nama(f, m):
    if not m or not isinstance(f, str) or not f.startswith('='): return f
    pola = re.compile(r"(?<![A-Za-z0-9_.!$'])(" + '|'.join(sorted(map(re.escape, m), key=len, reverse=True)) + r")(?![A-Za-z0-9_(!])")
    bag = f.split('"')
    for i in range(0, len(bag), 2): bag[i] = pola.sub(lambda k: m[k.group(1)], bag[i])
    return '"'.join(bag)
src = sys.argv[1]
wf = openpyxl.load_workbook(src)
NAMA = peta_nama(wf)
base = datetime.datetime(1899, 12, 30)
out = {}
for ws in wf:
    if ws.title[:2] in ('21', '22'): continue
    R, C = ws.max_row, ws.max_column
    if ws.title.startswith('20'): R = 53
    g = [[None] * C for _ in range(R)]
    for row in ws.iter_rows(max_row=R):
        for c in row:
            v = c.value
            if v is None: continue
            if isinstance(v, ArrayFormula): v = '=ARRAYFORMULA(' + v.text[1:] + ')'
            elif isinstance(v, datetime.datetime): v = (v - base).days
            v = ganti_nama(v, NAMA)
            if ws.title.startswith('20') and c.row < 29 and not (12 <= c.row <= 25 and c.column == 3) and c.column > 1: v = None
            g[c.row - 1][c.column - 1] = v
    if ws.title == '90_BANTU_GAMBAR':
        keep = set()
        for i, row in enumerate(g):
            a = row[0]
            if isinstance(a, str) and not a.startswith('=') and (a == 'indeks' or re.match(r'^[a-z][A-Za-z0-9]* [xz]$', a) or a in ('x', 'ukuran', 'ukr') or len(a) > 20):
                keep.add(i)
                if a == 'x': keep.add(i + 1)
        # garis tanah eksisting, puncak tebing, puncak tanggul, batas lapis beton dari tabel grafik: simpan kolom x dan kolom garis itu saja
        sebagian = {}
        for i, row in enumerate(g):
            if row[0] == 'x':
                cs = [c for c, v in enumerate(row) if isinstance(v, str) and v.startswith(('tanah eksisting', 'batas lapis beton', 'puncak tebing', 'puncak tanggul'))]
                if not cs: continue
                for j in range(i + 2, min(len(g), i + 400)):
                    if g[j][0] is None or (isinstance(g[j][0], str) and not g[j][0].startswith('=')): break
                    sebagian[j] = [0] + cs
        g = [row if i in keep else ([v if c in sebagian[i] else None for c, v in enumerate(row)] if i in sebagian else [None] * len(row)) for i, row in enumerate(g)]
    while g and all(x is None for x in g[-1]): g.pop()
    out[ws.title] = g
# lembar 17: sel masukan (kuning) dan format angka, untuk tabel analisis tambahan di web
fmt17 = {}
if '17_ANALISIS_TAMBAHAN' in wf.sheetnames:
    ws = wf['17_ANALISIS_TAMBAHAN']
    for row in ws.iter_rows():
        for c in row:
            if c.value is None: continue
            f = c.number_format or 'General'
            kuning = (c.fill.fgColor.rgb or '')[-6:] == 'FFF2CC' and not (isinstance(c.value, str) and c.value.startswith('='))
            m = re.search(r'0\.(0+)', f)
            d = len(m.group(1)) if m else (0 if re.search(r'^[#,0]+%?$', f.split(';')[0]) else None)
            if kuning or '%' in f or d is not None:
                fmt17[c.coordinate] = [1 if kuning else 0, 1 if '%' in f else 0, d]
# info baris: uraian, simbol, rumus, sumber, dan rumus terbaca (dari rumus sel) untuk angka DASHBOARD dan cek 14
def kepala(ws, r):
    for rr in range(r, 0, -1):
        if ws.cell(rr, 1).value == 'Uraian':
            return {str(ws.cell(rr, c).value): c for c in range(1, 26) if ws.cell(rr, c).value}
    return {}
REF = re.compile(r"(?:'([^']+)'!)?\$?([A-Z]{1,2})\$?(\d+)(?![\d(])")
def simbol(sh, r):
    ws = wf[sh]; b = ws.cell(r, 2).value; a = ws.cell(r, 1).value
    if isinstance(b, str) and b and not b.startswith('=') and len(b) <= 14: return b
    return None
def terbaca(f, sh):
    if not isinstance(f, str) or not f.startswith('='): return None
    g = f[1:]
    if re.search(r'INDEX|MATCH|OFFSET|COUNTIF|DASHBOARD|90_BANTU', g): return None
    m = re.match(r'IF\((.*?),"([^"]*)",', g)
    if m: g = m.group(1)
    hilang = [False]
    def ganti(mm):
        s2 = mm.group(1) or sh; c = simbol(s2, int(mm.group(3)))
        if c is None: hilang[0] = True; return '?'
        return c
    t = REF.sub(ganti, g)
    if hilang[0] or len(t) > 110: return None
    t = t.replace('<=', ' ≤ ').replace('>=', ' ≥ ').replace('<', ' < ').replace('>', ' > ').replace('*', '·').replace('SQRT', '√').replace('AND(', 'semua(').replace('MAX', 'maks').replace('MIN', 'min')
    return re.sub(r'\s+', ' ', t).strip()
info = {}
def tambah_info(sh, r, kol):
    ws = wf[sh]; h = kepala(ws, r); key = sh + '!' + str(r)
    if key in info: return
    rum = ws.cell(r, h['Rumus']).value if 'Rumus' in h else None
    sum_ = ws.cell(r, h['Sumber atau acuan']).value if 'Sumber atau acuan' in h else None
    if not sum_ and 'Sumber atau acuan' in h:  # sumber baris terdekat di atas dalam blok yang sama
        for rr in range(r - 1, max(1, r - 8), -1):
            if ws.cell(rr, 1).value == 'Uraian': break
            v = ws.cell(rr, h['Sumber atau acuan']).value
            if v: sum_ = v; break
    info[key] = {'u': ws.cell(r, 1).value, 's': simbol(sh, r), 'r': rum if isinstance(rum, str) and not rum.startswith('=') else None,
                 'd': sum_ if isinstance(sum_, str) and not sum_.startswith('=') else None, 'f': terbaca(ws.cell(r, kol).value, sh)}
ds = wf['DASHBOARD']
for r in range(1, ds.max_row + 1):
    v = ds.cell(r, 3).value
    if isinstance(v, str) and v.startswith('='):
        m = re.search(r"'(\d\d_[A-Z_]+)'!\$([A-Z])\$(\d+)", v)
        if m and m.group(1) in wf.sheetnames: tambah_info(m.group(1), int(m.group(3)), openpyxl.utils.column_index_from_string(m.group(2))); info['D' + str(r)] = m.group(1) + '!' + m.group(3)
c14 = wf['14_RINGKASAN_CEK']
for r in range(6, c14.max_row + 1):
    v = c14.cell(r, 4).value
    m = re.match(r"='([^']+)'!\$([A-Z]+)\$(\d+)", v) if isinstance(v, str) else None
    if m: tambah_info(m.group(1), int(m.group(3)), openpyxl.utils.column_index_from_string(m.group(2))); info['C' + str(r)] = m.group(1) + '!' + m.group(3)
tujuan = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data', 'wb.js')
open(tujuan, 'w').write('window.WB=' + json.dumps(out, separators=(',', ':')) + ';window.WBX=' + json.dumps({'f17': fmt17, 'info': info}, separators=(',', ':')) + ';')
print('selesai:', tujuan)
