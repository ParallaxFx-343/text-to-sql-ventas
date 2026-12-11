"""Sábana-rendición en PDF (Google Sheets) -> Excel + lista para SILOMA.
Columnas por posición x: cuenta, cliente, ISBN, título, SALDO (~x703), PVP (~x737), RENDICIÓN (~x789-830).
Uso: python -P sabana_pdf_a_excel.py PDF SALIDA.xlsx LISTA.tsv"""
import re, sys
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
pdf, xlsx, tsv = sys.argv[1:4]
filas = []
for pg in pdfplumber.open(pdf).pages:
    lineas = {}
    for w in pg.extract_words():
        lineas.setdefault(round(w['top']), []).append(w)
    for top, ws in sorted(lineas.items()):
        ws.sort(key=lambda w: w['x0'])
        isbn = [w for w in ws if re.fullmatch(r'97[89]\d{10}', w['text'])]
        if not isbn: continue
        xi = isbn[0]['x1']
        tit = ' '.join(w['text'] for w in ws if xi < w['x0'] < 690)
        saldo = [w['text'] for w in ws if 690 <= w['x0'] < 725]
        pvp = [w['text'] for w in ws if 725 <= w['x0'] < 780]
        ren = [w['text'] for w in ws if w['x0'] >= 780]
        cta = ws[0]['text']; cli = ' '.join(w['text'] for w in ws if ws[0]['x1'] < w['x0'] < isbn[0]['x0'])
        filas.append([int(cta), cli, int(isbn[0]['text']), tit, int(saldo[0]) if saldo else None,
                      int(pvp[0]) if pvp else None, int(ren[0]) if ren else None])
wb = Workbook(); ws = wb.active; ws.title = 'Sabana'
ws.append(['CUENTA', 'CLIENTE', 'ISBN', 'TITULO', 'SALDO', 'PVP', 'RENDICION'])
for c in ws[1]: c.font = Font(bold=True)
amar = PatternFill('solid', fgColor='FFF2CC')
for f in filas:
    ws.append(f)
    if f[6]:
        for c in ws[ws.max_row]: c.fill = amar
for r in ws.iter_rows(min_row=2): r[2].number_format = '0'; r[5].number_format = '#,##0'
for col, w in zip('ABCDEFG', [9, 28, 16, 55, 8, 10, 11]): ws.column_dimensions[col].width = w
ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
wb.save(xlsx)
with open(tsv, 'w', encoding='utf-8') as fo:
    for f in filas:
        if f[6]: fo.write(f'{f[2]}\t-\t{f[3]}\t{f[6]}\n')
print(len(filas), 'filas; saldo', sum(f[4] or 0 for f in filas), '; con rendicion', sum(1 for f in filas if f[6]), 'lineas', sum(f[6] or 0 for f in filas), 'u')
print('sin saldo o pvp:', [f[3] for f in filas if f[4] is None or f[5] is None])
