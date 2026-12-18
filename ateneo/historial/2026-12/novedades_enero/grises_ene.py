"""Grises de enero 2027 sobre las grillas ya completadas por novedades_ene.py (Franco 18/12/2026).

- Importados (coediciones importadas de China): Tomás Tractor en el campo (P), Felipe Tigre y sus amigos (Q) y Tarot con caja (R).
  Los 0 en gris de "no reciben importados" venían en Q-R (arrastre de meses anteriores). Franco: mismos clientes de siempre
  (no se suman los de baja venta del análisis V3) y el Tarot queda con los grises que ya estaban. Se agrega P (Tomás Tractor):
  0 + el mismo relleno gris de Q en cada fila de cliente que tiene Q en gris.
- Néstor Fabián Soto Vargas 23866 (Houndakjian, ya no trabaja con nosotros): 0 y gris en todas las columnas con título
  (novedades J-R y reimpresiones V-AC).
Solo escribe en celdas vacías o que ya tengan 0; avisa si encuentra otra cosa. Mismo nombre de archivo.
Uso: python3 -P grises_ene.py CARPETA (in place)"""
import sys, os, glob
from copy import copy
import openpyxl
from openpyxl.utils import get_column_letter as L

d = sys.argv[1]
IMP = {16: 'TOMÁS TRACTOR EN EL CAMPO', 17: 'FELIPE TIGRE Y SUS AMIGOS', 18: 'TAROT (CON CAJA Y CARTAS)'}
BAJA = {23866: 'NESTOR FABIAN SOTO VARGAS'}


def gris(c):
    f = c.fill
    return f.fill_type == 'solid' and f.fgColor.type == 'theme' and f.fgColor.theme == 2 and round(f.fgColor.tint, 2) == -0.25


avisos, tot = [], {}
for f in sorted(glob.glob(os.path.join(d, '*SERVICIO NOVEDADES*.xlsx'))):
    wb = openpyxl.load_workbook(f)
    ws = wb['GRILLA'] if 'GRILLA' in wb.sheetnames else wb['Hoja1']
    for c, t in IMP.items():
        assert str(ws.cell(2, c).value).strip().upper() == t, (f, c, ws.cell(2, c).value)
    modelo = None
    for r in range(6, ws.max_row + 1):
        if not isinstance(ws.cell(r, 1).value, (int, float)):
            continue
        q = ws.cell(r, 17)
        if gris(q):
            modelo = modelo or q
            assert gris(ws.cell(r, 18)), (f, r, 'R sin gris')
            p = ws.cell(r, 16)
            if p.value not in (None, 0):
                avisos.append(f'{os.path.basename(f)} {p.coordinate} tenía {p.value!r}: no se pisó')
                continue
            p.value = 0
            p.fill = copy(q.fill)
            tot[os.path.basename(f)] = tot.get(os.path.basename(f), 0) + 1
    for r in range(6, ws.max_row + 1):
        cta = ws.cell(r, 1).value
        if cta in BAJA:
            assert str(ws.cell(r, 2).value).strip().upper() == BAJA[cta], (f, r)
            fill = copy((modelo or ws.cell(r, 17)).fill)
            cols = [c for c in range(10, ws.max_column + 1) if ws.cell(2, c).value]
            for c in cols:
                x = ws.cell(r, c)
                if x.value not in (None, 0):
                    avisos.append(f'{os.path.basename(f)} {x.coordinate} tenía {x.value!r}: no se pisó')
                    continue
                x.value = 0
                x.fill = copy(fill)
            print(f'{os.path.basename(f)}: fila {r} cuenta {cta} en 0 y gris en {L(cols[0])}-{L(cols[-1])} ({len(cols)} columnas)')
    wb.save(f)
for k, v in tot.items():
    print(f'{k}: P (Tomás Tractor) 0 + gris en {v} clientes')
for a in avisos:
    print('AVISO', a)
