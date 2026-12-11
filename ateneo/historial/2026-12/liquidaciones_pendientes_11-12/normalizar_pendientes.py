"""Liquidaciones pendientes: saca Venta Cuentas Directas y las cuentas de la Editorial (El Ateneo, Contado, Gerencia Comercial)
y deja solo los 7 vendedores, agrupado con subtotales. Uso: python -P normalizar_pendientes.py ENTRADA SALIDA.xlsx AAAA-MM-DD"""
import sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
ent, sal, corte = sys.argv[1], sys.argv[2], pd.Timestamp(sys.argv[3])
VEND = ['Claudio Egisti', 'Juan Pablo Fucito', 'Ezequiel Martirena', 'Gonzalo Navarro', 'Houndakjian, Pablo',
        'Gonzalo Martin Rodriguez', 'Marcelo Sálice']   # Rodríguez: nombre como en la FC 40864 de LEAS; no tiene filas en este export
d = pd.read_excel(ent, engine='calamine').dropna(how='all')
d['CUENTA'] = d.CUENTA.astype(int)
d['ULT_LIQUIDACION'] = pd.to_datetime(d.ULT_LIQUIDACION, format='%d-%b-%y', errors='coerce')
d['DIAS'] = (corte - d.ULT_LIQUIDACION).dt.days
fuera = d[~d.VENDEDOR.isin(VEND)]
v = d[d.VENDEDOR.isin(VEND)].sort_values(['VENDEDOR', 'ULT_LIQUIDACION', 'CUENTA'], na_position='first')
cols = ['VENDEDOR', 'CUENTA', 'NOMBRE', 'SUCURSAL', 'ULT_LIQUIDACION', 'DIAS', 'UNIDADESFAC', 'MONTOFAC', 'STOCKCONSIG', 'VALORIZADO']
hdr = ['VENDEDOR', 'CUENTA', 'NOMBRE', 'SUCURSAL', 'ÚLT. LIQUIDACIÓN', 'DÍAS SIN LIQ.', 'UNID. FACT.', 'MONTO FACT.', 'STOCK CONSIG.', 'VALORIZADO']
az = PatternFill('solid', fgColor='1F4E78'); gr = PatternFill('solid', fgColor='D9E1F2'); bold = Font(bold=True)
fmt = {5: 'dd/mm/yyyy', 6: '0', 7: '#,##0', 8: '#,##0', 9: '#,##0', 10: '#,##0'}
def cab(ws):
    ws.append(hdr)
    for c in ws[ws.max_row]: c.font = Font(bold=True, color='FFFFFF'); c.fill = az; c.alignment = Alignment(horizontal='center', wrap_text=True)
def fila(ws, r):
    ws.append([None if pd.isna(x) else (x.to_pydatetime() if isinstance(x, pd.Timestamp) else x) for x in r])
    for i, f in fmt.items(): ws.cell(ws.max_row, i).number_format = f
wb = Workbook(); ws = wb.active; ws.title = 'Por vendedor'
ws.append([f'Liquidaciones pendientes al {corte:%d/%m/%Y} · solo los 7 vendedores (sin Venta Cuentas Directas ni cuentas de la Editorial) · días sin liquidar al {corte:%d/%m/%Y}'])
ws['A1'].font = Font(bold=True, size=12); ws.append([]); cab(ws)
for vend in VEND:
    g = v[v.VENDEDOR == vend]
    if g.empty: continue
    for r in g[cols].itertuples(index=False): fila(ws, r)
    ws.append([f'Total {vend}', None, f'{len(g)} clientes', None, None, None, g.UNIDADESFAC.sum(), g.MONTOFAC.sum(), g.STOCKCONSIG.sum(), g.VALORIZADO.sum()])
    for c in ws[ws.max_row]: c.font = bold; c.fill = gr
    for i, f in fmt.items(): ws.cell(ws.max_row, i).number_format = f
    ws.append([])
ws.append(['TOTAL 7 VENDEDORES', None, f'{len(v)} clientes', None, None, None, v.UNIDADESFAC.sum(), v.MONTOFAC.sum(), v.STOCKCONSIG.sum(), v.VALORIZADO.sum()])
for c in ws[ws.max_row]: c.font = Font(bold=True, color='FFFFFF'); c.fill = az
for i, f in fmt.items(): ws.cell(ws.max_row, i).number_format = f
for col, w in zip('ABCDEFGHIJ', [22, 8, 36, 34, 13, 9, 9, 11, 11, 15]): ws.column_dimensions[col].width = w
ws.freeze_panes = 'A4'
r = wb.create_sheet('Resumen'); r.append(['VENDEDOR', 'CLIENTES', 'SIN LIQ. NUNCA', 'MÁS DE 60 DÍAS', 'STOCK CONSIG.', 'VALORIZADO'])
for c in r[1]: c.font = Font(bold=True, color='FFFFFF'); c.fill = az
for vend in VEND:
    g = v[v.VENDEDOR == vend]
    r.append([vend, len(g), int(g.ULT_LIQUIDACION.isna().sum()), int((g.DIAS > 60).sum()), g.STOCKCONSIG.sum(), g.VALORIZADO.sum()])
r.append(['TOTAL', len(v), int(v.ULT_LIQUIDACION.isna().sum()), int((v.DIAS > 60).sum()), v.STOCKCONSIG.sum(), v.VALORIZADO.sum()])
for c in r[r.max_row]: c.font = bold
for row in r.iter_rows(min_row=2):
    row[4].number_format = '#,##0'; row[5].number_format = '#,##0'
for col, w in zip('ABCDEF', [22, 10, 14, 15, 14, 16]): r.column_dimensions[col].width = w
x = wb.create_sheet('Excluidas'); cab(x)
for rr in fuera.sort_values(['VENDEDOR', 'CUENTA'])[cols].itertuples(index=False): fila(x, rr)
for col, w in zip('ABCDEFGHIJ', [22, 8, 36, 34, 13, 9, 9, 11, 11, 15]): x.column_dimensions[col].width = w
wb.save(sal)
print('total', len(d), '| quedan', len(v), 'clientes', v.STOCKCONSIG.sum(), 'u', round(v.VALORIZADO.sum()), '| afuera', len(fuera), fuera.groupby('VENDEDOR').size().to_dict())
print('cuadre', len(v) + len(fuera) == len(d), d.STOCKCONSIG.sum() == v.STOCKCONSIG.sum() + fuera.STOCKCONSIG.sum())
print(v.groupby('VENDEDOR').agg(n=('CUENTA', 'size'), u=('STOCKCONSIG', 'sum'), nunca=('ULT_LIQUIDACION', lambda s: s.isna().sum()), mas60=('DIAS', lambda s: (s > 60).sum())).to_string())
