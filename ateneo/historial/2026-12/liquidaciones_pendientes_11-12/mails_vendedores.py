"""Arma un mail por vendedor (HTML con estilos inline, para pegar en Outlook) con sus liquidaciones pendientes.
Uso: python -P mails_vendedores.py ENTRADA CARPETA_SALIDA AAAA-MM-DD 'Vendedor 1' 'Vendedor 2' ..."""
import sys, html
import pandas as pd
ent, out, corte = sys.argv[1], sys.argv[2], pd.Timestamp(sys.argv[3])
d = pd.read_excel(ent, engine='calamine').dropna(how='all')
d['CUENTA'] = d.CUENTA.astype(int)
d['ULT'] = pd.to_datetime(d.ULT_LIQUIDACION, format='%d-%b-%y', errors='coerce')
d['DIAS'] = (corte - d.ULT).dt.days
mil = lambda x: f'{x:,.0f}'.replace(',', '.')
TH = 'style="background:#1F4E78;color:#fff;padding:4px 8px;border:1px solid #999;font-family:Calibri,Arial;font-size:11pt"'
TD = 'style="padding:3px 8px;border:1px solid #999;font-family:Calibri,Arial;font-size:11pt"'
TDR = 'style="padding:3px 8px;border:1px solid #999;font-family:Calibri,Arial;font-size:11pt;text-align:right"'
for vend in sys.argv[4:]:
    g = d[d.VENDEDOR == vend].sort_values(['ULT', 'CUENTA'], na_position='first')
    nombre = vend.split(',')[-1].strip().split()[0] if ',' in vend else vend.split()[0]
    filas = ''.join(
        f'<tr><td {TD}>{r.CUENTA}</td><td {TD}>{html.escape(r.NOMBRE)}</td><td {TD}>{html.escape(str(r.SUCURSAL))}</td>'
        f'<td {TD}>{"sin liquidar" if pd.isna(r.ULT) else r.ULT.strftime("%d/%m/%Y")}</td>'
        f'<td {TDR}>{"" if pd.isna(r.DIAS) else int(r.DIAS)}</td><td {TDR}>{mil(r.STOCKCONSIG)}</td><td {TDR}>$ {mil(r.VALORIZADO)}</td></tr>'
        for r in g.itertuples())
    tot = (f'<tr><td {TD} colspan="5"><b>Total {len(g)} clientes</b></td><td {TDR}><b>{mil(g.STOCKCONSIG.sum())}</b></td>'
           f'<td {TDR}><b>$ {mil(g.VALORIZADO.sum())}</b></td></tr>')
    cuerpo = (f'<p style="font-family:Calibri,Arial;font-size:11pt">Hola {nombre}, ¿cómo estás?</p>'
              f'<p style="font-family:Calibri,Arial;font-size:11pt">Te paso los clientes que tenemos con la liquidación pendiente al {corte:%d/%m/%Y}. '
              'Te pido por favor que les reclames la liquidación de noviembre a los que todavía no la enviaron.</p>'
              f'<table style="border-collapse:collapse"><tr>' + ''.join(f'<th {TH}>{h}</th>' for h in
              ['Cuenta', 'Cliente', 'Dirección', 'Últ. liquidación', 'Días', 'Stock consig.', 'Valorizado']) + f'</tr>{filas}{tot}</table>'
              '<p style="font-family:Calibri,Arial;font-size:11pt">Gracias.<br>Saludos.</p>')
    slug = vend.split(',')[0].split()[-1].upper() if ',' not in vend else vend.split(',')[0].upper()
    open(f'{out}/mail_pendientes_{slug}.html', 'w', encoding='utf-8').write(
        f'<!doctype html><html><head><meta charset="utf-8"><title>Pendientes {vend}</title></head><body>{cuerpo}</body></html>')
    print(vend, len(g), 'clientes', mil(g.STOCKCONSIG.sum()), 'u', '| nunca', int(g.ULT.isna().sum()), '| >60 días', int((g.DIAS > 60).sum()), '| más viejo', g.ULT.min())
