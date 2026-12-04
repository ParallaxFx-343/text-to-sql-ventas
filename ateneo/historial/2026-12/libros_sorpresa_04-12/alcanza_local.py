"""Agrega al tablero de Sorpresa la hoja "Días x local": cuántos días le alcanza a CADA LOCAL cada título,
al ritmo de venta de ese local en los últimos 7 días completos (Franco 04/12: la cuenta por título suma el
stock de toda la cadena y esconde los locales que ya se quedaron sin un título).

Celda = stock del local (SII) / venta diaria del local en los últimos 7 días.
  "SIN STOCK" = vendió en la semana y hoy tiene 0; vacío = no vendió en la semana (no hay ritmo para medir).
Rojo < 7 días, amarillo 7-14 días. Al final, una lista de los casos urgentes (local x título < 7 días).

Uso: python -P alcanza_local.py DETALLE_SORPRESA.xlsx SII.xls config.json TABLERO.xlsx DESDE HASTA [Noviembre]
     (DESDE/HASTA = aaaa-mm-dd de la semana; TABLERO se modifica en el lugar)
"""
import json
import sys

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

f_det, f_sii, f_cfg, f_tab, desde, hasta = sys.argv[1:7]
OCT = {751420, 751422, 751424, 751426, 751428, 751430}           # colección de octubre
solo_nov = len(sys.argv) > 7 and sys.argv[7] == 'Noviembre'
padron = set(json.load(open(f_cfg, encoding='utf-8'))['orden_paec']) | {'DEVOTO'}

def nombre(x):
    x = str(x).replace('LIBRO SORPRESA ', '').strip()
    w = x.split()
    ac = {'SUPERACION': 'Superación', 'FICCION': 'Ficción'}
    return ' '.join([ac.get(w[0], w[0].capitalize())] + [v.lower() for v in w[1:]])

d = pd.read_excel(f_det)
d['local'] = d.Sucursal.str.replace(r'\s*\(\d+\)\s*$', '', regex=True).str.strip()
d = d[d.local.isin(padron)]
if solo_nov:
    d = d[~d.Articulo.isin(OCT)]
d['dia'] = d.Fecha.dt.normalize()
sem = d[(d.dia >= desde) & (d.dia <= hasta)]
n_dias = (pd.Timestamp(hasta) - pd.Timestamp(desde)).days + 1

s = pd.read_excel(f_sii)
s = s[s.TITULO.astype(str).str.startswith('LIBRO SORPRESA')]
if solo_nov:
    s = s[~s['ID ARTICULO'].isin(OCT)]
cols = [c for c in s.columns if c in padron]
assert len(cols) == len(padron), padron - set(cols)
s['tit'] = s.TITULO.map(nombre)
st = s.set_index('tit')[cols].fillna(0).astype(int).T                       # local x título
vd = (sem.assign(tit=sem.Titulo.map(nombre)).groupby(['local', 'tit']).Cantidad.sum()
      .unstack(fill_value=0).reindex(index=st.index, columns=st.columns, fill_value=0) / n_dias)
orden_t = vd.sum().sort_values(ascending=False).index.tolist()             # títulos: el que más vende primero
tot = pd.DataFrame({'stock': st.sum(1), 'vd': vd.sum(1)})
tot['dias'] = tot.stock / tot.vd.where(tot.vd > 0)
orden_l = tot.sort_values(['dias', 'stock'], na_position='last').index.tolist()

wb = load_workbook(f_tab)
if 'Días x local' in wb.sheetnames:
    del wb['Días x local']
ws = wb.create_sheet('Días x local', 1)
ws.freeze_panes = 'D4'
ws['A1'] = (f'Cuántos días le alcanza a cada local cada título · stock del SII / venta diaria del local del '
            f'{pd.Timestamp(desde):%d/%m} al {pd.Timestamp(hasta):%d/%m} · "SIN STOCK" = vendió en la semana y hoy tiene 0 · '
            'vacío = no vendió en la semana · rojo menos de 7 días, amarillo 7 a 14')
ws['A1'].font = Font(italic=True, size=9, color='555555')
caja = Border(*(Side(style='thin', color='BFBFBF'),) * 4)
rojo = PatternFill('solid', fgColor='F8D7D7'); amar = PatternFill('solid', fgColor='FFF2CC'); gris = PatternFill('solid', fgColor='D9D9D9')
hdr = ['Local', 'Días (total local)', 'Stock total'] + orden_t
for j, h in enumerate(hdr, 1):
    c = ws.cell(3, j, h); c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78')
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = caja
ws.row_dimensions[3].height = 45
urg = []
for i, loc in enumerate(orden_l, 4):
    t = tot.loc[loc]
    ws.cell(i, 1, loc.title()).border = caja
    c = ws.cell(i, 2, round(t.dias, 1) if pd.notna(t.dias) else 'sin venta'); c.border = caja; c.font = Font(bold=True)
    c.alignment = Alignment(horizontal='center'); c.number_format = '0.0'
    if pd.notna(t.dias):
        c.fill = rojo if t.dias < 7 else amar if t.dias < 14 else PatternFill()
    c = ws.cell(i, 3, int(t.stock)); c.border = caja; c.alignment = Alignment(horizontal='center')
    for j, tt in enumerate(orden_t, 4):
        q, v = st.loc[loc, tt], vd.loc[loc, tt]
        c = ws.cell(i, j); c.border = caja; c.alignment = Alignment(horizontal='center')
        if v > 0 and q <= 0:
            c.value = 'SIN STOCK'; c.fill = rojo; c.font = Font(bold=True, color='9C1C1C', size=8)
            urg.append((loc, tt, int(q), v, 0))
        elif v > 0:
            dd = q / v; c.value = round(dd, 1); c.number_format = '0.0'
            if dd < 7:
                c.fill = rojo; urg.append((loc, tt, int(q), v, dd))
            elif dd < 14:
                c.fill = amar
        elif q <= 0:
            c.fill = gris
ult = 3 + len(orden_l)
ws.column_dimensions['A'].width = 30; ws.column_dimensions['B'].width = 11; ws.column_dimensions['C'].width = 9
from openpyxl.utils import get_column_letter as L
for j in range(4, 4 + len(orden_t)):
    ws.column_dimensions[L(j)].width = 11

# lista de urgentes
r0 = ult + 3
ws.cell(r0, 1, f'Urgentes: local y título que vendieron en la semana y les quedan menos de 7 días ({len(urg)} casos)').font = Font(bold=True, size=12)
for j, h in enumerate(['Local', 'Título', 'Stock hoy', 'Vende por día', 'Días'], 1):
    c = ws.cell(r0 + 1, j, h); c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78'); c.border = caja
for k, (loc, tt, q, v, dd) in enumerate(sorted(urg, key=lambda x: (x[4], -x[3])), r0 + 2):
    for j, val in enumerate([loc.title(), tt, q, round(v, 1), 'SIN STOCK' if q <= 0 else round(dd, 1)], 1):
        c = ws.cell(k, j, val); c.border = caja
ws.page_setup.orientation = 'landscape'
wb.save(f_tab)

print(f'{len(orden_l)} locales x {len(orden_t)} títulos | semana {desde} a {hasta} ({n_dias} días)')
print(f'urgentes (<7 días): {len(urg)}, de ellos SIN STOCK: {sum(1 for u in urg if u[2] <= 0)}')
print('locales con menos de 15 días en total:', [(l.title(), round(tot.loc[l, "dias"], 1)) for l in orden_l if tot.loc[l, 'dias'] < 15])
from collections import Counter
print('urgentes por título:', Counter(u[1] for u in urg).most_common())
