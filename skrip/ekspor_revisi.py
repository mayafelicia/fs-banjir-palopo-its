# Ekspor Excel revisi (floodway baru, kolam inlet, bendungan pelimpah + lubang air baku, dinding mangrove, tanaman, reduksi, peringkat)
# ke data/wbr.js. Lembarnya digabung dengan Excel desain di web (nama lembar tidak bentrok; 00_PETUNJUK menjadi R00_PETUNJUK).
import openpyxl, json, sys, os, datetime
from openpyxl.worksheet.formula import ArrayFormula
src = sys.argv[1]
wf = openpyxl.load_workbook(src)
base = datetime.datetime(1899, 12, 30)
out = {}
for ws in wf:
    R, C = ws.max_row, ws.max_column
    g = [[None] * C for _ in range(R)]
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if v is None: continue
            if isinstance(v, ArrayFormula): v = '=ARRAYFORMULA(' + v.text[1:] + ')'
            elif isinstance(v, datetime.datetime): v = (v - base).days
            g[c.row - 1][c.column - 1] = v
    while g and all(x is None for x in g[-1]): g.pop()
    out['R00_PETUNJUK' if ws.title == '00_PETUNJUK' else ws.title] = g
# sel masukan (kuning) per lembar, agar web tahu sel mana yang boleh diubah
kuning = {}
for ws in wf:
    k = []
    for row in ws.iter_rows():
        for c in row:
            if c.value is None or (isinstance(c.value, str) and c.value.startswith('=')): continue
            if (c.fill.fgColor.rgb or '')[-6:] in ('FFF2CC', 'FFFF00', 'FFEB9C', 'FFFF99'): k.append(c.coordinate)
    kuning['R00_PETUNJUK' if ws.title == '00_PETUNJUK' else ws.title] = k
tujuan = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data', 'wbr.js')
open(tujuan, 'w').write('window.WBR=' + json.dumps(out, separators=(',', ':')) + ';window.WBR_KUNING=' + json.dumps(kuning, separators=(',', ':')) + ';')
print('selesai:', tujuan, {k: len(v) for k, v in kuning.items()})
