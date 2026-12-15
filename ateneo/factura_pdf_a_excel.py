"""Factura del sistema (PDF 'FACTURA ... GRUPO ILHSA S.A. Nº 0770 - ...') -> Excel con cabecera y renglones.
Uso: python3 -P factura_pdf_a_excel.py FACTURA.pdf SALIDA.xlsx
Controla: descuento = cant x precio x %dto, importe = cant x precio - descuento, suma de importes = TOTAL."""
import re, sys
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

pdf, out = sys.argv[1:3]
with pdfplumber.open(pdf) as p:
    txt = "\n".join(pg.extract_text() for pg in p.pages)

def busca(rx, default=""):
    m = re.search(rx, txt)
    return m.group(1).strip() if m else default

num = busca(r"Nº (\d{4} - \d{8})")
letra = busca(r"FACTURA\s+([A-Z])")
cab = [
    ("Factura", letra + " " + num),
    ("Fecha", busca(r"Fecha: (\d{2}/\d{2}/\d{4})")),
    ("Cliente", busca(r"Cliente:(.+?) C\.U\.I\.T")),
    ("CUIT cliente", busca(r"Cliente:.+?C\.U\.I\.T\.: (\d+)")),
    ("Vendedor", busca(r"VENDEDOR: (.+?) NOTA")),
    ("Nota", busca(r"NOTA:(.*)")),
    ("Condición IVA", busca(r"\n(IVA [A-Z ]+)\n")),
    ("Tipo de compra", busca(r"Tipo de Compra: (\S+)")),
    ("Dirección facturación", busca(r"Dirección Facturación: (.+?) Cantidad Titulos")),
    ("Dirección entrega", busca(r"Dirección Entrega:(.+?) Observaciones")),
    ("Vencimiento", busca(r"Vencimiento: (\d{2}/\d{2}/\d{4})")),
    ("Remitos", busca(r"Remito (.+)")),
    ("CAE", busca(r"C\.A\.E\. Nº:(\d+)")),
    ("Vto. CAE", busca(r"FECHA DE VTO\.: (\d{2}/\d{2}/\d{4})")),
]
f = lambda x: float(x.replace(".", "").replace(",", ".")) if "," in x else float(x)
rx = re.compile(r"^(\d{13}) (.+?) (\d+) ([\d.,]+) (\d+) (\d+) ([\d.,]+) ([\d.,]+)$")
L = []
for l in txt.splitlines():
    m = rx.match(l)
    if m:
        a, b, c, d, e, g, h, i = m.groups()
        L.append((int(a), b, int(c), f(d), int(e), int(g), f(h), f(i)))
total = f(busca(r"TOTAL \$: ([\d.,]+)"))
ntit = int(busca(r"Cantidad Titulos: (\d+)", "0"))
for r in L:
    assert abs(r[2] * r[3] * r[5] / 100 - r[6]) < 0.01 and abs(r[2] * r[3] - r[6] - r[7]) < 0.01, r
assert abs(sum(r[7] for r in L) - total) < 0.01, (sum(r[7] for r in L), total)
assert ntit == len(L), (ntit, len(L))

wb = Workbook()
ws = wb.active
ws.title = "Factura " + num.split(" - ")[1].lstrip("0")
b = Font(bold=True)
for i, (k, v) in enumerate(cab, 1):
    ws.cell(i, 1, k).font = b
    ws.cell(i, 2, v)
r0 = len(cab) + 2
hdr = ["ISBN", "Título", "Cantidad", "Precio unitario", "Alícuota IVA", "% Dto", "Descuento", "Importe", "Bruto (cant x precio)"]
thin = Side(style="thin", color="BFBFBF")
for j, h in enumerate(hdr, 1):
    c = ws.cell(r0, j, h)
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="1F3864")
    c.alignment = Alignment(horizontal="center", wrap_text=True)
for i, r in enumerate(L, r0 + 1):
    vals = list(r) + [r[2] * r[3]]
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v)
        c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    ws.cell(i, 1).number_format = "0"
    for j in (4, 7, 8, 9):
        ws.cell(i, j).number_format = "#,##0.00"
rt = r0 + len(L) + 1
ws.cell(rt, 2, "TOTAL").font = b
for j, col in ((3, "C"), (7, "G"), (8, "H"), (9, "I")):
    c = ws.cell(rt, j, f"=SUM({col}{r0+1}:{col}{rt-1})")
    c.font = b
    if j > 3:
        c.number_format = "#,##0.00"
for col, w in zip("ABCDEFGHI", [16, 52, 10, 15, 11, 8, 14, 14, 18]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = ws.cell(r0 + 1, 1)
wb.save(out)
print(f"{num}: {len(L)} líneas, {sum(r[2] for r in L)} u, bruto {sum(r[2]*r[3] for r in L):,.2f}, "
      f"descuento {sum(r[6] for r in L):,.2f}, total {total:,.2f} (cuadra)")
