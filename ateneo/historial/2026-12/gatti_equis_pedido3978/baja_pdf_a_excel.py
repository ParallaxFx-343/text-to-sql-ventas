"""PDF 'baja_elateneo' (pedido de baja de consignación de librería) -> Excel + SILOMA.
Uso: python -P baja_pdf_a_excel.py CARPETA PDF SII ETIQUETA"""
import sys,re,pdfplumber,pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
D,pdf,siif,etq=sys.argv[1:5]
rows=[]
with pdfplumber.open(pdf) as p:
    for pg in p.pages:
        for l in pg.extract_text().splitlines():
            m=re.match(r'^(\d{6,13}) (.+?) EL ATENEO (\d+) (\d+) (\d+) (\d+)$',l)
            if m: rows.append(m.groups())
print(len(rows),'renglones; stock',sum(int(r[2]) for r in rows),'firme',sum(int(r[3]) for r in rows),'consig',sum(int(r[4]) for r in rows),'baja',sum(int(r[5]) for r in rows))
sii=pd.read_excel(siif); sii=sii[sii.TITULO.notna()].copy()
sii['k']=sii.ISBN.astype(str).str.replace(r'\.0$','',regex=True)
byi=sii.set_index('k'); byid=sii.set_index(sii['ID ARTICULO'].astype(int))
wb=Workbook(); ws=wb.active; ws.title='Baja'
ws.append(['CODIGO','ISBN','ID','TITULO Y AUTOR (PDF)','TITULO SII','STOCK','FIRME','CONSIG','BAJA'])
for c in ws[1]: c.font=Font(bold=True)
for cod,ta,st,fi,co,ba in rows:
    s=None
    if len(cod)==13:
        isbn=cod; s=byi.loc[cod] if cod in byi.index else None
    else:
        s=byid.loc[int(cod)] if int(cod) in byid.index else None; isbn=s['k'] if s is not None else ''
        print('código', cod, 'es ID ->', isbn, s.TITULO if s is not None else 'NO SII')
    if s is None: print('NO SII',cod,ta)
    ws.append([cod,int(isbn) if isbn else None,int(s['ID ARTICULO']) if s is not None else None,ta,s.TITULO if s is not None else '',int(st),int(fi),int(co),int(ba)])
    ws.cell(ws.max_row,2).number_format='0'
n=ws.max_row
ws.append(['TOTAL',None,None,f'{n-1} renglones',None]+[f'=SUM({c}2:{c}{n})' for c in 'FGHI'])
for c in ws[n+1]: c.font=Font(bold=True)
for col,w in zip('ABCDEFGHI',[15,15,9,48,45,8,7,8,7]): ws.column_dimensions[col].width=w
ws.freeze_panes='A2'
wb.save(D+'/Baja_Gatti_Equis_pedido3978.xlsx')
w2=Workbook(); s2=w2.active; s2.title='Hoja1'; r=6
for row in ws.iter_rows(min_row=2,max_row=n,values_only=True):
    s2.cell(r,1,row[1]).number_format='0'; s2.cell(r,2,row[8]); s2.cell(r,3,etq); r+=1
w2.save(D+'/SILOMA GATTI EQUIS PEDIDO 3978.xlsx')
print('SILOMA',r-6,'líneas')
