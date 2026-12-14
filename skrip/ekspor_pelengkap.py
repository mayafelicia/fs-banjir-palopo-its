# Ekspor Excel pelengkap ujian (kalibrasi, gempa, tanah, sedimen, ruang banjir, keruntuhan bendungan) ke data/wbp.js.
# Hanya lembar 00_RINGKASAN dan 06_KERUNTUHAN yang dipakai web; namanya diberi awalan P agar tidak bentrok dengan Excel desain/revisi.
import openpyxl, json, sys, os, datetime
src = sys.argv[1]
wf = openpyxl.load_workbook(src)
ganti = {'00_RINGKASAN': 'P00_RINGKASAN', '06_KERUNTUHAN': 'P06_KERUNTUHAN'}
out = {}
for lama, baru in ganti.items():
    ws = wf[lama]; R, C = ws.max_row, ws.max_column
    g = [[None] * C for _ in range(R)]
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if v is None: continue
            if isinstance(v, str) and v.startswith('='):
                for a, b in ganti.items(): v = v.replace("'" + a + "'!", "'" + b + "'!").replace(a + '!', b + '!')
            g[c.row - 1][c.column - 1] = v
    while g and all(x is None for x in g[-1]): g.pop()
    out[baru] = g
# Rumus yang merujuk lembar lain (mis. 01_KALIBRASI_HIDROLOGI): sel rujukannya ikut diekspor sebagai nilai hasil hitung
# dari salinan yang sudah dihitung LibreOffice (argumen 2, bawaan <folder Excel>/calc/<nama>), di lembar berawalan P.
import re
hitung = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(os.path.abspath(src)), 'calc', os.path.basename(src))
rujuk = {}
for baru, g in out.items():
    for row in g:
        for v in row:
            if isinstance(v, str) and v.startswith('='):
                for sh, ref in re.findall(r"'?(\d\d_[A-Z_]+)'?!\$?([A-Z]+\$?\d+)", v):
                    if sh not in ganti: rujuk.setdefault(sh, set()).add(ref.replace('$', ''))
if rujuk:
    from openpyxl.utils import coordinate_to_tuple
    wv = openpyxl.load_workbook(hitung, data_only=True)
    for sh, refs in rujuk.items():
        baru = 'P' + sh; ganti[sh] = baru
        sel = {r: wv[sh][r].value for r in refs}
        R = max(coordinate_to_tuple(r)[0] for r in refs); C = max(coordinate_to_tuple(r)[1] for r in refs)
        g = [[None] * C for _ in range(R)]
        for r, v in sel.items():
            i, j = coordinate_to_tuple(r); g[i - 1][j - 1] = v
            if v is None: print('PERINGATAN: nilai kosong', sh, r)
        out[baru] = g
    for baru0, g in list(out.items()):
        for row in g:
            for k, v in enumerate(row):
                if isinstance(v, str) and v.startswith('='):
                    for a2, b2 in ganti.items():
                        if a2 in rujuk: v = v.replace("'" + a2 + "'!", "'" + b2 + "'!").replace(a2 + '!', b2 + '!')
                    row[k] = v
tujuan = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data', 'wbp.js')
open(tujuan, 'w').write('window.WBP=' + json.dumps(out, separators=(',', ':'), ensure_ascii=False) + ';')
print('selesai:', tujuan, {k: len(v) for k, v in out.items()})
