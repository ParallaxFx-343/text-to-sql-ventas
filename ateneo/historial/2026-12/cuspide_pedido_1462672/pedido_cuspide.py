"""Orden de pedido de Cúspide (formato 'ORDEN DE PEDIDO NRO', A7 en adelante: ISBN, Cod.Origen=ID, Autor y Titulo, PVP, Cantidad)
-> archivo de pedido por cliente FUCITO_-_CUSPIDE_LIBROS_-_10842_-_PEDIDO_{nro}.xlsx (Hoja1 ISBN+cant desde fila 7, Sheet1 con encabezado).
Uso: python3 -P pedido_cuspide.py ORDEN.xlsx SII.xls SALIDA.xlsx"""
import re, sys
import openpyxl, pandas as pd

orden, fsii, out = sys.argv[1:4]
ws = openpyxl.load_workbook(orden).worksheets[0]
nro = re.search(r"\d+", ws["A1"].value).group()
print(ws["A1"].value, "|", ws["A3"].value, "|", ws["A4"].value)
assert [str(ws.cell(6, c).value).strip() for c in range(1, 6)] == ["ISBN 13", "Cod.Origen", "Autor y Titulo", "PVP", "Cantidad"]
s = pd.read_excel(fsii, engine="calamine")
s.columns = [c.replace("\x00", "") for c in s.columns]
s = s[s["ID ARTICULO"].notna()].copy()
s["n"] = pd.to_numeric(s.ISBN.astype(str).str.replace("\x00", ""), errors="coerce")
s = s.set_index("n")
lineas = []
for r in range(7, ws.max_row + 1):
    isbn = ws.cell(r, 1).value
    if not isbn:
        continue
    isbn, idc, q = int(isbn), int(ws.cell(r, 2).value), int(ws.cell(r, 5).value)
    assert isbn in s.index, isbn
    x = s.loc[isbn]
    assert int(x["ID ARTICULO"]) == idc, (isbn, idc)
    tit = str(x.TITULO).replace("\x00", "")
    lineas.append((isbn, tit, q))
    print(f"{isbn} {idc} x{q:>3}  disp {int(x.DISPONIBLE):>5}{'  <- NO ALCANZA' if x.DISPONIBLE < q else ''}  {tit}")
wb = openpyxl.Workbook()
h1 = wb.active
h1.title = "Hoja1"
for i, (isbn, _, q) in enumerate(lineas, 7):
    h1.cell(i, 1, isbn).number_format = "0"
    h1.cell(i, 2, q)
s1 = wb.create_sheet("Sheet1")
s1.append(["ISBN", "Descripción", "Cantidad"])
for i, (isbn, tit, q) in enumerate(lineas, 2):
    s1.cell(i, 1, isbn).number_format = "0"
    s1.cell(i, 2, tit)
    s1.cell(i, 3, q)
wb.save(out)
print(f"pedido {nro}: {len(lineas)} líneas, {sum(q for *_, q in lineas)} u -> {out}")
