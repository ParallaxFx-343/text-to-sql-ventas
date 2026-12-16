"""Informe de movimiento de novedades (ago-nov 2026) por cliente, titulo y vendedor.

Uso:
  python3 -P informe_novedades.py SABANA.xlsx LIBRO1.xlsx SII.xls MAESTRO.xls PENDIENTES.xlsx SALIDA.xlsx

- SABANA: sabana consolidada (hoja "Resultado 1", 22 columnas) de los titulos del Libro1.
- LIBRO1: ISBN / ID / Titulo / mes de novedad (col D, fecha 1er dia del mes).
- SII: para el consignado y la clasificacion (GRUPO / FAMILIA / SUBFAMILIA).
- MAESTRO: control del vendedor de cada cuenta.
- PENDIENTES: listado de liquidaciones pendientes (ULT_LIQUIDACION por cuenta), opcional ("-").

Variables de entorno (V2, 16/12/2026):
- DETALLE=Detalle_Venta_Articulo.xlsx: la VENTA sale de lo FACTURADO a cada cuenta (sucursal "EDITORIAL EL ATENEO (4)",
  FAC - NC, hasta HASTA) en vez de la VENTA de la sábana, que solo cuenta los remitos con saldo. ENTREGADA pasa a ser
  SALDO + VENTA + DEVOL + AJUSTE + TRANSF (lo que realmente salió). El facturado no trae la sucursal del cliente: en las
  cuentas con varias sucursales va el total en la primera y se aclara en "Nota". Cuenta x título facturado que no está en
  la sábana (remito cerrado entero) se agrega con saldo 0.
- HASTA=2026-12-11 (fin del período de la sábana). VERSION=V2.
- V3 (16/12/2026): HASTA posterior al corte de la sábana (CORTE_SALDO, default 2026-12-11). Para no contar dos veces lo
  liquidado entre el corte y HASTA (ya está en el SALDO de la sábana y en la venta), el SALDO se estima a HASTA:
  SALDO = max(SALDO de la sábana - facturado entre el corte y HASTA, 0), y ENTREGADA = SALDO + VENTA + DEVOL + AJUSTE +
  TRANSF. Así la entregada queda igual a la del corte, salvo donde se facturó más que el saldo (envío posterior al corte).
"""
import os
import sys
from datetime import datetime, date

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SAB, LIB, SII, MAE, PEN, OUT = sys.argv[1:7]

MESES = {8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre"}
BASE = (9, 10)  # cohortes con las que se clasifica al cliente
CORTE_LIQ = pd.Timestamp("2026-11-01")
VEND_ORDEN = ["Claudio Egisti", "Juan Pablo Fucito", "Houndakjian, Pablo", "Ezequiel Martirena",
              "Gonzalo Navarro", "Gonzalo Martin Rodriguez", "Marcelo Sálice",
              "Venta Cuentas Directas", "Editorial El Ateneo"]


def limpio(x):
    return x.replace("\x00", "").strip() if isinstance(x, str) else x


# ---------- lectura ----------
df = pd.read_excel(SAB, engine="calamine").dropna(subset=["CUENTA"]).rename(columns={"STOCK_$": "STOCK_PESOS"}).copy()
for c in ["CLIENTE", "SUCURSAL", "TITULO", "NOMBRE_VENDEDOR"]:
    df[c] = df[c].map(limpio)
df["SUCURSAL"] = df["SUCURSAL"].fillna("")
for c in ["CUENTA", "CODIGO", "ISBN", "IDVENDEDOR"]:
    df[c] = df[c].astype("int64")
df["FECHA_LIQ"] = pd.to_datetime(df["FECHAULTLIQ"], unit="D", origin="1899-12-30")

lib = pd.read_excel(LIB, header=None, engine="calamine").iloc[:, :4]
lib.columns = ["ISBN", "ID", "TITULO", "MES"]
lib = lib[pd.to_numeric(lib["ID"], errors="coerce").notna()].reset_index(drop=True)
lib["ID"] = lib["ID"].astype("int64")
lib["ISBN"] = lib["ISBN"].astype("int64")
lib["TITULO"] = lib["TITULO"].map(lambda s: str(s).strip().rstrip(",").strip())
lib["MES_N"] = pd.to_datetime(lib["MES"]).dt.month
lib["ORDEN"] = range(len(lib))
assert lib["ID"].is_unique

sii = pd.read_excel(SII, engine="calamine")
sii.columns = [limpio(c) for c in sii.columns]
sii = sii[sii["ID ARTICULO"].isin(lib["ID"])].copy()
for c in ["GRUPO", "FAMILIA", "SUBFAMILIA", "TITULO"]:
    sii[c] = sii[c].map(limpio)
sii = sii.set_index("ID ARTICULO")

mae = pd.read_excel(MAE, engine="xlrd").drop_duplicates("IDCLIENTE").set_index("IDCLIENTE")

ult_pen = {}
if PEN != "-":
    p = pd.read_excel(PEN, engine="calamine").dropna(subset=["CUENTA"])
    for _, r in p.iterrows():
        ult_pen[int(r["CUENTA"])] = pd.to_datetime(str(r["ULT_LIQUIDACION"]), format="%d-%b-%y")

# ---------- controles ----------
faltan = set(lib["ID"]) - set(df["CODIGO"])
extra = set(df["CODIGO"]) - set(lib["ID"])
assert not faltan and not extra, (faltan, extra)
assert not df.duplicated(["CUENTA", "SUCURSAL", "CODIGO"]).any()
cv = df.groupby("CUENTA")["NOMBRE_VENDEDOR"].agg(["first", "nunique"])
assert (cv["nunique"] == 1).all()
mae_vend = cv.join(mae[["VENDEDOR"]])
dif_vend = mae_vend[mae_vend["VENDEDOR"].notna() & (mae_vend["VENDEDOR"] != mae_vend["first"])]
sin_mae = mae_vend[mae_vend["VENDEDOR"].isna()].index.tolist()
print("vendedor distinto del maestro:", len(dif_vend), "| cuentas fuera del maestro:", sin_mae)
nocuadra = df[df.ENTREGADA - df.VENTA - df.DEVOL - df.AJUSTE - df.TRANSF != df.SALDO]
print("filas que no cuadran ENTREGADA-VENTA-DEVOL-AJUSTE-TRANSF=SALDO:", len(nocuadra),
      nocuadra.CUENTA.unique().tolist())

# ---------- venta = facturado (V2) ----------
DET = os.environ.get("DETALLE")
HASTA = pd.Timestamp(os.environ.get("HASTA", "2026-12-11"))
VER = os.environ.get("VERSION", "V2" if DET else "V1")
df["VENTA_SAB"] = df["VENTA"]
df["ENTREGADA_SAB"] = df["ENTREGADA"]
df["NOTA"] = ""
RES_FACT = {}
if DET:
    det = pd.read_pickle(DET) if DET.endswith(".pkl") else pd.read_excel(DET, engine="calamine")
    e = det[det["Sucursal"].astype(str).str.startswith("EDITORIAL EL ATENEO")].copy()
    e["cta"] = e["Cliente"].astype(str).str.strip().str.split().str[0].astype("int64")
    e["Fecha"] = pd.to_datetime(e["Fecha"])
    RES_FACT["fuera"] = int(e[(e.Fecha > HASTA) & e.Articulo.isin(lib.ID)].Cantidad.sum())
    CORTE = pd.Timestamp(os.environ.get("CORTE_SALDO", "2026-12-11"))
    e = e[e.Fecha <= HASTA]
    ult_fact = e[e["Tipo de Comprobante"] == "FAC"].groupby("cta").Fecha.max()
    f = e[e.Articulo.isin(lib.ID)]
    RES_FACT.update(fac=int(f[f["Tipo de Comprobante"] == "FAC"].Cantidad.sum()),
                    nc=int(f[f["Tipo de Comprobante"] == "NC"].Cantidad.sum()),
                    desde=f.Fecha.min(), hasta=f.Fecha.max(), venta_sab=int(df.VENTA.sum()))
    vend = df.groupby("CUENTA")[["NOMBRE_VENDEDOR", "IDVENDEDOR", "CLIENTE"]].first()
    # Ventas que no son de clientes del servicio de novedades (exportación, autores, etc.): afuera, informadas aparte
    EXCL = [v.strip() for v in os.environ.get("EXCLUIR_VEND", "Exterior|Ventas Autores|ADMINISTRACION SERVICIOS").split("|")]
    vcta = {c: (vend.loc[c, "NOMBRE_VENDEDOR"] if c in vend.index else
                (mae.loc[c, "VENDEDOR"] if c in mae.index else
                 # las cuentas 4xxxx son del exterior (40028, 40251, 41366, 41598); Zig Zag 40253 (Chile) es alta nueva
                 ("Exterior" if 40000 <= c < 50000 else "(no está en el maestro)"))) for c in f.cta.unique()}
    f = f.assign(vend=f.cta.map(vcta))
    excl = f[f.vend.isin(EXCL)]
    RES_FACT["excluido"] = excl.groupby("vend").Cantidad.sum().astype(int).to_dict()
    RES_FACT["excluido_ctas"] = excl.groupby(["vend", "cta", "Razon Social"]).Cantidad.sum().astype(int)
    f = f[~f.vend.isin(EXCL)]
    RES_FACT.update(fac=int(f[f["Tipo de Comprobante"] == "FAC"].Cantidad.sum()),
                    nc=int(f[f["Tipo de Comprobante"] == "NC"].Cantidad.sum()))
    fact = f.groupby(["cta", "Articulo"]).Cantidad.sum()
    # facturado después del corte de la sábana (ya descontado del SALDO real): se resta del saldo para no contarlo dos veces
    post = f[f.Fecha > CORTE].groupby(["cta", "Articulo"]).Cantidad.sum()
    RES_FACT["post_corte"] = int(post.sum())
    df["POST"] = 0.0
    razon = f.groupby("cta")["Razon Social"].first()
    sucs = df.groupby("CUENTA").SUCURSAL.apply(lambda x: sorted(set(x)))
    df["VENTA"] = 0.0
    nuevas = []
    for (cta, cod), q in fact.items():
        idx = df[(df.CUENTA == cta) & (df.CODIGO == cod)].sort_values("SUCURSAL").index
        nsuc = len(sucs.get(cta, []))
        if len(idx):
            df.loc[idx[0], "VENTA"] = q
            df.loc[idx[0], "POST"] = post.get((cta, cod), 0)
            if len(idx) > 1:
                df.loc[idx, "NOTA"] = f"Venta = total del cliente (repartido en {len(idx)} sucursales); va en la 1.ª"
        else:
            if cta in vend.index:
                vn, vid, cli = vend.loc[cta]
                suc = sucs[cta][0]
            else:
                vn = vcta[cta]
                vid, cli, suc = 0, str(razon.get(cta, "")).strip(), ""
            nota = "Solo en facturación: el remito ya no tiene saldo (no figura en la sábana)"
            if nsuc > 1:
                nota += f"; total del cliente ({nsuc} sucursales)"
            isbn = int(lib.set_index("ID").loc[cod, "ISBN"])
            nuevas.append(dict(CUENTA=cta, CLIENTE=cli, SUCURSAL=suc, FECHAULTLIQ=None, CODIGO=int(cod), ISBN=isbn,
                               TITULO=lib.set_index("ID").loc[cod, "TITULO"], ENTREGADA=0.0, VENTA=float(q), DEVOL=0.0,
                               AJUSTE=0.0, TRANSF=0.0, SALDO=0.0, PVP=None, NETO=None, STOCK_PESOS=None,
                               IDVENDEDOR=int(vid), NOMBRE_VENDEDOR=vn, FECHA_LIQ=pd.NaT, VENTA_SAB=0.0,
                               ENTREGADA_SAB=0.0, NOTA=nota, POST=float(post.get((cta, cod), 0))))
    if nuevas:
        df = pd.concat([df, pd.DataFrame(nuevas)], ignore_index=True)
    df["SALDO_SAB"] = df["SALDO"]
    if RES_FACT["post_corte"]:
        # saldo estimado a HASTA; si se facturó más que el saldo, lo que excede es un envío posterior al corte
        exc = df.POST - df.SALDO
        RES_FACT["post_excede"] = int(exc[exc > 0].sum())
        RES_FACT["post_excede_filas"] = int((exc > 0).sum())
        df["SALDO"] = (df.SALDO - df.POST).clip(lower=0)
        m_post = df.POST != 0
        df.loc[m_post, "NOTA"] = (df.loc[m_post, "NOTA"] + "; ").str.lstrip("; ") + \
            "Saldo estimado: sábana − facturado " + (CORTE + pd.Timedelta(days=1)).strftime("%d/%m") + "-" + \
            HASTA.strftime("%d/%m") + " (" + df.loc[m_post, "POST"].astype(int).astype(str) + " u)"
    df["ENTREGADA"] = df.SALDO + df.VENTA + df.DEVOL + df.AJUSTE + df.TRANSF
    df["FECHA_LIQ"] = df.CUENTA.map(ult_fact)
    RES_FACT.update(nuevas=len(nuevas), cuentas_nuevas=len({n["CUENTA"] for n in nuevas} - set(vend.index)),
                    repartidas=int((df.NOTA.str.startswith("Venta = total")).sum()),
                    cuentas_rep=df[df.NOTA.str.startswith("Venta = total")].CUENTA.nunique(),
                    negativas=int((df.VENTA < 0).sum()))
    assert abs(df.VENTA.sum() - fact.sum()) < 1e-6
    print("facturado", RES_FACT, "venta total", df.VENTA.sum())

if "SALDO_SAB" not in df:
    df["SALDO_SAB"] = df["SALDO"]
HT = HASTA.strftime("%d/%m")
POSTC = bool(RES_FACT.get("post_corte"))

# ---------- enriquecer ----------
m = lib.set_index("ID")
df["MES_N"] = df["CODIGO"].map(m["MES_N"])
df["MES"] = df["MES_N"].map(MESES)
df["TIT"] = df["CODIGO"].map(m["TITULO"])
df["ORDEN"] = df["CODIGO"].map(m["ORDEN"])
df["GRUPO"] = df["CODIGO"].map(sii["GRUPO"])
df["FAMILIA"] = df["CODIGO"].map(sii["FAMILIA"])
df["SUBFAMILIA"] = df["CODIGO"].map(sii["SUBFAMILIA"])
# Con la venta facturada (sin sucursal) las cuentas con varias sucursales se miden juntas
nsuc = df.groupby("CUENTA").SUCURSAL.transform("nunique")
df["SUC_KEY"] = df.SUCURSAL
if DET:
    df.loc[nsuc > 1, "SUC_KEY"] = "VARIAS SUCURSALES (" + nsuc[nsuc > 1].astype(str) + ")"
df["CLIENTE_KEY"] = list(zip(df.CUENTA, df.SUC_KEY))
VEND_ORDEN += sorted(set(df.NOMBRE_VENDEDOR.astype(str)) - set(VEND_ORDEN))
df["VEND_ORD"] = df["NOMBRE_VENDEDOR"].map({v: i for i, v in enumerate(VEND_ORDEN)}).fillna(99)


def miles(n):
    return f"{int(n):,}".replace(",", ".")


def pct(v, e):
    return v / e if e else None


# ---------- por titulo ----------
rows_t = []
for _, t in lib.iterrows():
    d = df[df.CODIGO == t.ID]
    ent, ven, dev, sal = d.ENTREGADA.sum(), d.VENTA.sum(), d.DEVOL.sum(), d.SALDO.sum()
    sal_sab = d.SALDO_SAB.sum()
    ncli = len(d)
    ncv = int((d.VENTA > 0).sum())
    cons = int(sii.loc[t.ID, "CONSIGNADO"]) if t.ID in sii.index else None
    rows_t.append(dict(mes=MESES[t.MES_N], mes_n=t.MES_N, isbn=t.ISBN, id=t.ID, titulo=t.TITULO,
                       grupo=sii.loc[t.ID, "GRUPO"], familia=sii.loc[t.ID, "FAMILIA"],
                       subfamilia=sii.loc[t.ID, "SUBFAMILIA"], ncli=ncli, ent=ent, ven=ven, dev=dev,
                       sal=sal, pv=pct(ven, ent), ncv=ncv, ncs=ncli - ncv, pcs=pct(ncli - ncv, ncli),
                       cons=cons, dif=(cons - sal_sab) if cons is not None else None, orden=t.ORDEN))
T = pd.DataFrame(rows_t)

# ---------- por cliente (cuenta + sucursal) ----------
rows_c = []
for key, d in df.groupby("CLIENTE_KEY"):
    cta, suc = key
    r = dict(vend=d.NOMBRE_VENDEDOR.iloc[0], vord=d.VEND_ORD.iloc[0], cuenta=cta,
             cliente=d.CLIENTE.iloc[0], suc=suc)
    r["ntit"] = d.CODIGO.nunique()
    r["ent"], r["ven"], r["dev"], r["sal"] = d.ENTREGADA.sum(), d.VENTA.sum(), d.DEVOL.sum(), d.SALDO.sum()
    r["pv"] = pct(r["ven"], r["ent"])
    r["tcv"] = int((d.groupby("CODIGO").VENTA.sum() > 0).sum())
    for mn in MESES:
        dm = d[d.MES_N == mn]
        r[f"pv{mn}"] = pct(dm.VENTA.sum(), dm.ENTREGADA.sum())
        r[f"ent{mn}"] = dm.ENTREGADA.sum()
    db = d[d.MES_N.isin(BASE)]
    r["ent_b"], r["ven_b"] = db.ENTREGADA.sum(), db.VENTA.sum()
    r["pv_b"] = pct(r["ven_b"], r["ent_b"])
    fl = d.FECHA_LIQ.max()
    notas = []
    if suc.startswith("VARIAS SUCURSALES"):
        notas.append("Cuenta con varias sucursales: se mide junta (el facturado no trae la sucursal)")
    nsolo = int(d.NOTA.str.startswith("Solo en facturación").sum())
    if nsolo:
        notas.append(f"{nsolo} título(s) solo en facturación (remito ya cerrado)")
    r["nota"] = "; ".join(notas)
    fp = ult_pen.get(cta)
    ult = max([x for x in (fl, fp) if pd.notna(x)], default=pd.NaT)
    r["ultliq"] = ult
    r["en_pend"] = "Sí" if cta in ult_pen else ""
    if r["ent_b"] == 0:
        cl = "Sin novedades sep-oct"
    elif r["ven_b"] == 0:
        cl = "No vendió (liquidó desde 01/11)" if pd.notna(ult) and ult >= CORTE_LIQ else "No vendió / sin liquidar desde 01/11"
    elif r["pv_b"] < 0.05:
        cl = "Baja (<5%)"
    elif r["pv_b"] < 0.15:
        cl = "Media (5% a 15%)"
    else:
        cl = "Alta (15% o más)"
    r["clasif"] = cl
    r["baja_maestro"] = "Sí" if cta in mae.index and pd.notna(mae.loc[cta, "FECHABAJA"]) else ""
    rows_c.append(r)
C = pd.DataFrame(rows_c).sort_values(["vord", "cliente", "suc"]).reset_index(drop=True)
CLASES = ["Alta (15% o más)", "Media (5% a 15%)", "Baja (<5%)", "No vendió (liquidó desde 01/11)",
          "No vendió / sin liquidar desde 01/11", "Sin novedades sep-oct"]

# ---------- cuadres ----------
assert T.ent.sum() == C.ent.sum() == df.ENTREGADA.sum()
assert T.ven.sum() == C.ven.sum() == df.VENTA.sum()
assert T.ncli.sum() == len(df)
print("total entregada", df.ENTREGADA.sum(), "venta", df.VENTA.sum(), "clientes", len(C), "cuentas", df.CUENTA.nunique())

# ---------- estilos ----------
AZUL = "1F3864"
F_TIT = Font(bold=True, size=14, color=AZUL)
F_SUB = Font(italic=True, size=9, color="595959")
F_H = Font(bold=True, color="FFFFFF")
FILL_H = PatternFill("solid", fgColor=AZUL)
FILL_MES = {8: "DDEBF7", 9: "E2EFDA", 10: "FFF2CC", 11: "FCE4D6"}
FILL_TOT = PatternFill("solid", fgColor="D9D9D9")
FILL_GEN = PatternFill("solid", fgColor="FFFF99")
thin = Side(style="thin", color="BFBFBF")
BORDE = Border(left=thin, right=thin, top=thin, bottom=thin)
P0 = "0.0%"
N0 = "#,##0"
ESCALA = ColorScaleRule(start_type="num", start_value=0, start_color="F8696B",
                        mid_type="num", mid_value=0.08, mid_color="FFEB84",
                        end_type="num", end_value=0.2, end_color="63BE7B")
CL_FILL = {"Alta (15% o más)": "C6EFCE", "Media (5% a 15%)": "FFEB9C", "Baja (<5%)": "F8CBAD",
           "No vendió (liquidó desde 01/11)": "FF7C80", "No vendió / sin liquidar desde 01/11": "D9D9D9",
           "Sin novedades sep-oct": "FFFFFF"}

wb = Workbook()


def encabezado(ws, fila, cols, anchos=None):
    for i, c in enumerate(cols, 1):
        x = ws.cell(fila, i, c)
        x.font, x.fill, x.border = F_H, FILL_H, BORDE
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[fila].height = 44
    if anchos:
        for i, a in enumerate(anchos, 1):
            ws.column_dimensions[get_column_letter(i)].width = a


def titulo(ws, txt, sub):
    ws["A1"] = txt
    ws["A1"].font = F_TIT
    ws["A2"] = sub
    ws["A2"].font = F_SUB


def celda(ws, r, c, v, fmt=None, bold=False, fill=None):
    if isinstance(v, float) and pd.isna(v):
        v = None
    if isinstance(v, pd.Timestamp):
        v = None if pd.isna(v) else v.to_pydatetime()
    x = ws.cell(r, c, v)
    x.border = BORDE
    if fmt:
        x.number_format = fmt
    if bold:
        x.font = Font(bold=True)
    if fill:
        x.fill = PatternFill("solid", fgColor=fill) if isinstance(fill, str) else fill
    return x


SUB = ("Fuente: sábana consolidada de novedades 01/08 al 11/12/2026 (41 títulos), SII 11/12, maestro de clientes 23/11. "
       "% venta = VENTA / ENTREGADA (liquidado sobre enviado).")
if DET:
    SUB = (f"Fuente: VENTA = facturado a cada cuenta 01/08 al {HT}/2026 (Detalle Venta Artículo, sucursal Editorial, FAC − NC); "
           "SALDO y DEVOL de la sábana consolidada" + (f" al 11/12 (SALDO estimado al {HT}: menos lo facturado del 12/12 al {HT})"
                                                      if POSTC else "")
           + "; ENTREGADA = saldo + venta + devol. SII 11/12, maestro 23/11.")

# ===== Resumen =====
ws = wb.active
ws.title = "Resumen"
titulo(ws, f"Novedades agosto-noviembre 2026: cómo se movieron en los clientes ({VER})", SUB)
r = 4
ws.cell(r, 1, "Por mes de novedad").font = Font(bold=True, size=12, color=AZUL)
r += 1
cols = ["Mes", "Títulos", "Clientes con envío", "Entregada", "Venta", "% venta", "Devol.", "Saldo",
        "Clientes sin venta", "% clientes sin venta"]
encabezado(ws, r, cols, [36, 10, 12, 12, 10, 10, 10, 12, 12, 12])
for mn in MESES:
    d = df[df.MES_N == mn]
    r += 1
    ent, ven = d.ENTREGADA.sum(), d.VENTA.sum()
    cl = d.groupby("CLIENTE_KEY").VENTA.sum()
    vals = [MESES[mn], d.CODIGO.nunique(), len(cl), ent, ven, pct(ven, ent), d.DEVOL.sum(), d.SALDO.sum(),
            int((cl == 0).sum()), pct(int((cl == 0).sum()), len(cl))]
    fm = [None, N0, N0, N0, N0, P0, N0, N0, N0, P0]
    for i, (v, f) in enumerate(zip(vals, fm), 1):
        celda(ws, r, i, v, f, fill=FILL_MES[mn])
r += 1
cl = df.groupby("CLIENTE_KEY").VENTA.sum()
vals = ["Total", df.CODIGO.nunique(), len(cl), df.ENTREGADA.sum(), df.VENTA.sum(),
        pct(df.VENTA.sum(), df.ENTREGADA.sum()), df.DEVOL.sum(), df.SALDO.sum(), int((cl == 0).sum()),
        pct(int((cl == 0).sum()), len(cl))]
for i, (v, f) in enumerate(zip(vals, [None, N0, N0, N0, N0, P0, N0, N0, N0, P0]), 1):
    celda(ws, r, i, v, f, bold=True, fill=FILL_TOT)
ws.cell(r + 1, 1, "\"Clientes sin venta\" del mes = no liquidaron ningún título de ese mes. Clientes = cuenta + sucursal"
        + ("; las cuentas con varias sucursales (Unishop, Ajamil…) van juntas porque el facturado no trae la sucursal."
           if DET else "(Unishop, Ajamil, etc. van por sucursal, como en las grillas).")).font = F_SUB

r += 3
ws.cell(r, 1, "Clientes según cuánto liquidan las novedades de septiembre y octubre").font = Font(bold=True, size=12, color=AZUL)
r += 1
encabezado(ws, r, ["Clasificación", "Clientes", "% clientes", "Entregada sep-oct", "Venta sep-oct", "% venta"])
tot_b = C[C.ent_b > 0]
for c_ in CLASES:
    d = C[C.clasif == c_]
    r += 1
    vals = [c_, len(d), pct(len(d), len(C)), d.ent_b.sum(), d.ven_b.sum(), pct(d.ven_b.sum(), d.ent_b.sum())]
    for i, (v, f) in enumerate(zip(vals, [None, N0, P0, N0, N0, P0]), 1):
        celda(ws, r, i, v, f, fill=CL_FILL[c_] if i == 1 else None)
r += 1
for i, (v, f) in enumerate(zip(["Total", len(C), 1.0, C.ent_b.sum(), C.ven_b.sum(), pct(C.ven_b.sum(), C.ent_b.sum())],
                               [None, N0, P0, N0, N0, P0]), 1):
    celda(ws, r, i, v, f, bold=True, fill=FILL_TOT)
nota_cl = [
    "Se clasifica con las novedades de septiembre y octubre: tienen los datos completos y al menos dos ciclos de liquidación.",
    "Agosto queda afuera porque está incompleto (ver advertencias) y noviembre porque es muy reciente (se liquida en diciembre).",
    "Cortes de 5% y 15%: propuesta para ajustar. \"Sin liquidar desde 01/11\" = la última factura al cliente "
    + ("(cualquier título, detalle de facturación) " if DET else "(sábana o listado de pendientes del 11/12) ")
    + "es anterior al 01/11: puede haber venta todavía no informada.",
]
for i, t in enumerate(nota_cl):
    ws.cell(r + 1 + i, 1, t).font = F_SUB

r += len(nota_cl) + 2
ws.cell(r, 1, "Por vendedor").font = Font(bold=True, size=12, color=AZUL)
r += 1
encabezado(ws, r, ["Vendedor", "Cuentas", "Clientes (cta+suc)", "Entregada", "Venta", "% venta", "% venta sep-oct",
                   "Clientes que no vendieron sep-oct", "% de sus clientes"])
for v in VEND_ORDEN:
    d = df[df.NOMBRE_VENDEDOR == v]
    if d.empty:
        continue
    cc = C[C.vend == v]
    nv = int(cc.clasif.str.startswith("No vendió").sum())
    con_b = int((cc.ent_b > 0).sum())
    r += 1
    vals = [v, d.CUENTA.nunique(), len(cc), d.ENTREGADA.sum(), d.VENTA.sum(), pct(d.VENTA.sum(), d.ENTREGADA.sum()),
            pct(cc.ven_b.sum(), cc.ent_b.sum()), nv, pct(nv, con_b)]
    for i, (x, f) in enumerate(zip(vals, [None, N0, N0, N0, N0, P0, P0, N0, P0]), 1):
        celda(ws, r, i, x, f)
r += 1
nv = int(C.clasif.str.startswith("No vendió").sum())
vals = ["Total", df.CUENTA.nunique(), len(C), df.ENTREGADA.sum(), df.VENTA.sum(),
        pct(df.VENTA.sum(), df.ENTREGADA.sum()), pct(C.ven_b.sum(), C.ent_b.sum()), nv, pct(nv, int((C.ent_b > 0).sum()))]
for i, (x, f) in enumerate(zip(vals, [None, N0, N0, N0, N0, P0, P0, N0, P0]), 1):
    celda(ws, r, i, x, f, bold=True, fill=FILL_TOT)

r += 3
ws.cell(r, 1, "Advertencias para leer los números").font = Font(bold=True, size=12, color="C00000")
ago = T[T.mes_n == 8]
adv = [
    f"1. Agosto está incompleto: el servicio de agosto salió antes del 01/08 y la sábana no lo trae. En los 10 títulos de "
    f"agosto el consignado del SII 11/12 supera al saldo de la sábana en {int(ago.dif.sum()):,} u "
    f"(en los 31 de septiembre a noviembre la diferencia es {int(T[T.mes_n > 8].dif.sum()):,} u). Para medir agosto hay que sacar la sábana desde el 01/07.".replace(",", "."),
    "2. Noviembre tiene un solo ciclo de liquidación (llegó a fines de octubre): su % de venta todavía va a subir.",
    "3. VENTA es lo liquidado (lo que el cliente informó y se le facturó), no la venta real en el mostrador.",
    ("4. La VENTA es lo facturado a cada cuenta, no la VENTA de la sábana (que solo cuenta remitos con saldo): "
     f"facturado {miles(RES_FACT.get('fac', 0) + RES_FACT.get('nc', 0))} u netas (FAC {miles(RES_FACT.get('fac', 0))}, NC {miles(RES_FACT.get('nc', 0))}) contra "
     f"{miles(RES_FACT.get('venta_sab', 0))} u de la sábana. Se agregaron {RES_FACT.get('nuevas', 0)} cuenta×título facturados que la sábana ya no "
     f"tenía (remito cerrado). Las cuentas con varias sucursales se miden juntas (en la hoja Sábana la venta va total en la 1.ª "
     "sucursal), porque el facturado no trae la sucursal. El facturado incluye compras en firme de esos títulos, si las hubo. "
     "Quedan afuera las ventas que no son a clientes del servicio de novedades: "
     + ", ".join(f"{k} {miles(v)} u" for k, v in RES_FACT.get("excluido", {}).items()) + ".")
    if DET else
    "4. En la sábana ENTREGADA y VENTA cuentan solo los envíos que todavía tienen saldo: un remito liquidado o devuelto "
    "entero desaparece (verificado en octubre con los movimientos de consignación). El SALDO sí es real. Si un cliente "
    "vendió todo lo que tenía de un título, ese título no le aparece.",
    *([f"4b. Venta con corte al {HT} (la sábana es al 11/12): lo facturado del 12/12 al {HT} "
        f"({miles(RES_FACT['post_corte'])} u de estos títulos, sin Exterior ni Autores) ya estaba en el saldo de la sábana, "
        f"así que se descuenta del saldo para no contarlo dos veces (SALDO estimado al {HT}; la entregada queda igual que al 11/12"
        + (f", salvo {RES_FACT['post_excede_filas']} cuenta×título donde se facturó {miles(RES_FACT['post_excede'])} u más que el "
           "saldo: envío posterior al corte" if RES_FACT.get('post_excede') else "") + ")."] if POSTC else []),
    "5. La columna Género de \"Por título\" queda en blanco para completar; mientras tanto va la clasificación del SII (Grupo / Familia / Subfamilia).",
]
for i, t in enumerate(adv):
    x = ws.cell(r + 1 + i, 1, t)
    x.font = Font(size=9)
ws.freeze_panes = "A4"

# ===== Por titulo =====
ws = wb.create_sheet("Por título")
titulo(ws, "Por título", SUB)
cols = ["Mes novedad", "ISBN", "ID", "Título", "Género (completar)", "Grupo (SII)", "Familia (SII)", "Subfamilia (SII)",
        "Clientes con envío", "Entregada", "Venta", "% venta", "Devol.", "Saldo", "Clientes con venta",
        "Clientes sin venta", "% clientes sin venta", "Consignado SII 11/12", "Consignado − saldo sábana"]
encabezado(ws, 4, cols, [11, 15, 9, 44, 16, 22, 22, 22, 10, 10, 9, 9, 8, 9, 10, 10, 10, 11, 12])
r = 4
for _, t in T.iterrows():
    r += 1
    vals = [t.mes, t.isbn, t.id, t.titulo, None, t.grupo, t.familia, t.subfamilia, t.ncli, t.ent, t.ven, t.pv,
            t.dev, t.sal, t.ncv, t.ncs, t.pcs, t.cons, t.dif]
    fm = [None, "0", "0", None, None, None, None, None, N0, N0, N0, P0, N0, N0, N0, N0, P0, N0, N0]
    for i, (v, f) in enumerate(zip(vals, fm), 1):
        celda(ws, r, i, v, f, fill=FILL_MES[t.mes_n] if i == 1 else (FILL_GEN if i == 5 else None))
r += 1
vals = ["Total", None, None, f"{len(T)} títulos", None, None, None, None, T.ncli.sum(), T.ent.sum(), T.ven.sum(),
        pct(T.ven.sum(), T.ent.sum()), T.dev.sum(), T.sal.sum(), T.ncv.sum(), T.ncs.sum(), pct(T.ncs.sum(), T.ncli.sum()),
        T.cons.sum(), T.dif.sum()]
for i, (v, f) in enumerate(zip(vals, [None, None, None, None, None, None, None, None, N0, N0, N0, P0, N0, N0, N0, N0, P0, N0, N0]), 1):
    celda(ws, r, i, v, f, bold=True, fill=FILL_TOT)
ws.conditional_formatting.add(f"L5:L{r-1}", ESCALA)
ws.auto_filter.ref = f"A4:S{r-1}"
ws.freeze_panes = "E5"

# ===== Por grupo SII =====
ws = wb.create_sheet("Por grupo SII")
titulo(ws, "Por grupo del SII (provisorio hasta tener el género)", SUB)
encabezado(ws, 4, ["Grupo (SII)", "Familia (SII)", "Títulos", "Entregada", "Venta", "% venta", "% venta sep-oct",
                   "% clientes sin venta"], [40, 30, 9, 11, 10, 10, 12, 12])
r = 4
for (g, f_), d in T.groupby(["grupo", "familia"]):
    dd = df[df.CODIGO.isin(d.id)]
    db = dd[dd.MES_N.isin(BASE)]
    r += 1
    vals = [g, f_, len(d), d.ent.sum(), d.ven.sum(), pct(d.ven.sum(), d.ent.sum()),
            pct(db.VENTA.sum(), db.ENTREGADA.sum()), pct(d.ncs.sum(), d.ncli.sum())]
    for i, (v, fm) in enumerate(zip(vals, [None, None, N0, N0, N0, P0, P0, P0]), 1):
        celda(ws, r, i, v, fm)
ws.conditional_formatting.add(f"F5:G{r}", ESCALA)
ws.freeze_panes = "A5"

# ===== Por vendedor x mes =====
ws = wb.create_sheet("Vendedor x mes")
titulo(ws, "Vendedor por mes de novedad (entregada / venta / % venta)", SUB)
cols = ["Vendedor"]
for mn in MESES:
    cols += [f"{MESES[mn]}\nentregada", f"{MESES[mn]}\nventa", f"{MESES[mn]}\n% venta"]
cols += ["Total\nentregada", "Total\nventa", "Total\n% venta"]
encabezado(ws, 4, cols, [26] + [11] * 15)
r = 4
for v in VEND_ORDEN + ["Total"]:
    d = df if v == "Total" else df[df.NOMBRE_VENDEDOR == v]
    if d.empty:
        continue
    r += 1
    vals = [v]
    for mn in MESES:
        dm = d[d.MES_N == mn]
        vals += [dm.ENTREGADA.sum(), dm.VENTA.sum(), pct(dm.VENTA.sum(), dm.ENTREGADA.sum())]
    vals += [d.ENTREGADA.sum(), d.VENTA.sum(), pct(d.VENTA.sum(), d.ENTREGADA.sum())]
    for i, x in enumerate(vals, 1):
        f = P0 if i > 1 and (i - 1) % 3 == 0 else (N0 if i > 1 else None)
        celda(ws, r, i, x, f, bold=(v == "Total"), fill=FILL_TOT if v == "Total" else None)
for k in range(5):
    col = get_column_letter(4 + 3 * k)
    ws.conditional_formatting.add(f"{col}5:{col}{r-1}", ESCALA)
ws.freeze_panes = "B5"

# ===== Por cliente =====
ws = wb.create_sheet("Por cliente")
titulo(ws, "Por cliente (cuenta + sucursal)", SUB + " Clasificación con las novedades de septiembre y octubre.")
cols = ["Vendedor", "Cuenta", "Cliente", "Sucursal", "Clasificación", "Títulos recibidos", "Títulos con venta",
        "Entregada", "Venta", "% venta total", "% venta agosto*", "% venta sep", "% venta oct", "% venta nov",
        "Entregada sep-oct", "Venta sep-oct", "% venta sep-oct", "Devol.", "Saldo", "Últ. liquidación",
        "En pendientes 11/12", "Nota"]
encabezado(ws, 4, cols, [22, 8, 36, 28, 30, 9, 9, 10, 8, 9, 9, 9, 9, 9, 10, 9, 9, 8, 9, 12, 10, 50])
r = 4
for _, c in C.iterrows():
    r += 1
    vals = [c.vend, c.cuenta, c.cliente, c.suc, c.clasif, c.ntit, c.tcv, c.ent, c.ven, c.pv, c.pv8, c.pv9, c.pv10,
            c.pv11, c.ent_b, c.ven_b, c.pv_b, c.dev, c.sal, c.ultliq, c.en_pend, c.nota]
    fm = [None, "0", None, None, None, N0, N0, N0, N0, P0, P0, P0, P0, P0, N0, N0, P0, N0, N0, "dd/mm/yyyy", None, None]
    for i, (v, f) in enumerate(zip(vals, fm), 1):
        celda(ws, r, i, v, f, fill=CL_FILL[c.clasif] if i == 5 else None)
ws.conditional_formatting.add(f"J5:N{r}", ESCALA)
ws.conditional_formatting.add(f"Q5:Q{r}", ESCALA)
ws.auto_filter.ref = f"A4:V{r}"
ws.freeze_panes = "E5"
ws.cell(r + 2, 1, "* Agosto incompleto: la sábana no trae el envío del servicio de agosto (salió antes del 01/08).").font = F_SUB

# ===== Matriz =====
ws = wb.create_sheet("Matriz cliente x título")
titulo(ws, "% venta por cliente y título (vacío = no recibió el título)", SUB)
fija = ["Vendedor", "Cuenta", "Cliente", "Sucursal", "Clasificación", "% venta sep-oct"]
LT = lib.sort_values("ORDEN")
encabezado(ws, 6, fija + [t for t in LT.TITULO] + ["Total"], [20, 8, 30, 22, 26, 9] + [7.5] * len(LT) + [8])
for j, (_, t) in enumerate(LT.iterrows(), len(fija) + 1):
    x = ws.cell(4, j, MESES[t.MES_N])
    x.fill = PatternFill("solid", fgColor=FILL_MES[t.MES_N])
    x.alignment = Alignment(horizontal="center")
    x.font = Font(size=8, bold=True)
    ws.cell(5, j, int(t.ID)).font = Font(size=8)
    h = ws.cell(6, j)
    h.alignment = Alignment(text_rotation=90, horizontal="center", vertical="bottom", wrap_text=True)
    h.font = Font(bold=True, color="FFFFFF", size=8)
ws.cell(4, 1, "Mes de la novedad").font = Font(size=8, bold=True)
ws.cell(5, 1, "ID").font = Font(size=8, bold=True)
ws.row_dimensions[6].height = 150
_pv = df.groupby(["CUENTA", "SUC_KEY", "CODIGO"])[["ENTREGADA", "VENTA"]].sum()
piv = {k: (row.ENTREGADA, row.VENTA) for k, row in _pv.iterrows()}
r = 6
for _, c in C.iterrows():
    r += 1
    k = (c.cuenta, c.suc)
    for i, (v, f) in enumerate(zip([c.vend, c.cuenta, c.cliente, c.suc, c.clasif, c.pv_b],
                                   [None, "0", None, None, None, P0]), 1):
        celda(ws, r, i, v, f, fill=CL_FILL[c.clasif] if i == 5 else None)
    for j, idt in enumerate(LT.ID, len(fija) + 1):
        e, v = piv.get((c.cuenta, c.suc, idt), (0, 0))
        if e > 0:
            x = celda(ws, r, j, v / e, "0%")
            x.font = Font(size=8)
    celda(ws, r, len(fija) + len(LT) + 1, c.pv, "0%")
last = get_column_letter(len(fija) + len(LT) + 1)
ws.conditional_formatting.add(f"F7:{last}{r}", ESCALA)
ws.auto_filter.ref = f"A6:{last}{r}"
ws.freeze_panes = "G7"

# ===== Sabana =====
ws = wb.create_sheet("Sábana")
titulo(ws, "Sábana consolidada de novedades 01/08 al 11/12/2026", "Una fila por cliente (cuenta + sucursal) y título. "
       "Mes novedad y clasificación SII agregados."
       + (f" Venta = facturado (FAC − NC) 01/08-{HT}; Entregada = saldo + venta + devol"
          + (f"; Saldo estimado al {HT} = saldo sábana − facturado 12/12-{HT}" if POSTC else "")
          + ". Las columnas de la sábana original "
          "quedan a la derecha." if DET else ""))
cols = ["Vendedor", "Id vendedor", "Cuenta", "Cliente", "Sucursal", "Mes novedad", "ID", "ISBN", "Título",
        "Grupo (SII)", "Familia (SII)", "Entregada", "Venta", "% venta", "Devol.", "Ajuste", "Transf.", "Saldo",
        "Últ. liquidación" + (" (últ. factura)" if DET else ""), "PVP", "Neto", "Stock $",
        "Entregada sábana", "Venta sábana", "Saldo sábana", "Nota"]
encabezado(ws, 4, cols, [22, 8, 8, 34, 26, 11, 8, 15, 40, 24, 22, 9, 8, 8, 7, 7, 7, 8, 12, 9, 9, 11, 10, 9, 9, 60])
dd = df.sort_values(["VEND_ORD", "CLIENTE", "SUCURSAL", "ORDEN"])
r = 4
for t in dd.itertuples():
    r += 1
    vals = [t.NOMBRE_VENDEDOR, t.IDVENDEDOR, t.CUENTA, t.CLIENTE, t.SUCURSAL, t.MES, t.CODIGO, t.ISBN, t.TIT,
            t.GRUPO, t.FAMILIA, t.ENTREGADA, t.VENTA, pct(t.VENTA, t.ENTREGADA), t.DEVOL, t.AJUSTE, t.TRANSF, t.SALDO,
            t.FECHA_LIQ, t.PVP, t.NETO, t.STOCK_PESOS, t.ENTREGADA_SAB, t.VENTA_SAB, t.SALDO_SAB, t.NOTA]
    for i, v in enumerate(vals, 1):
        if isinstance(v, float) and pd.isna(v):
            v = None
        if isinstance(v, pd.Timestamp):
            v = None if pd.isna(v) else v.to_pydatetime()
        x = ws.cell(r, i, v)
    ws.cell(r, 8).number_format = "0"
    ws.cell(r, 14).number_format = P0
    ws.cell(r, 19).number_format = "dd/mm/yyyy"
    for i in (12, 13, 15, 16, 17, 18, 20, 21, 22, 23, 24, 25):
        ws.cell(r, i).number_format = N0
    if t.NOTA:
        ws.cell(r, 26).fill = PatternFill("solid", fgColor="FFF2CC")
    if t.SALDO != t.SALDO_SAB:
        ws.cell(r, 18).fill = PatternFill("solid", fgColor="E2EFDA")
    if t.VENTA != t.VENTA_SAB:
        ws.cell(r, 13).fill = PatternFill("solid", fgColor="E2EFDA")
ws.auto_filter.ref = f"A4:Z{r}"
ws.freeze_panes = "A5"

wb.save(OUT)
print("OK", OUT, "| títulos", len(T), "| clientes", len(C))
print(T[["mes", "titulo", "ncli", "ent", "ven", "pv", "pcs", "dif"]].to_string())
print(C.clasif.value_counts())
