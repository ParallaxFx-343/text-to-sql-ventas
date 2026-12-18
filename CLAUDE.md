# Notas operativas — Editorial El Ateneo / Grupo ILHSA

Memoria de trabajo para el análisis operativo (reposiciones, progresiones,
liquidaciones, servicio de novedades). Se carga automáticamente en cada sesión.

## Sucursales

### Altas pendientes de confirmar

| Sucursal | Nro. | Estado | Pendiente |
|---|---|---|---|
| **DEVOTO** | **56 — CONFIRMADO por Franco (22/10/2026)** | Nueva — informada 08/09/2026. Inaugura el **jueves 22/10/2026** según Franco | Abrió el 22/10 (13 u en el Detalle); todavía no tiene grupo |

**El número 56 quedó confirmado por Franco el 22/10/2026** (antes lo había dado de memoria).

Estado al 25/09/2026: DEVOTO aparece como columna en el SII desde el
11/09 (76 columnas de sucursal), pero con **0 unidades** en todos los SII
de septiembre (el último, del 25/09, tiene 1.227 artículos). Franco decidió **"devoto no
va"**: quedó afuera de todas las acciones de septiembre. Mientras siga en
cero, excluirla y avisar. El SII no trae números de sucursal, así que no
sirve para confirmar el 56.

**05/10/2026: primer pedido explícito para DEVOTO**: repo de los 5 Libros
Sorpresa, 8 de cada uno (`historial/2026-10/reposicion_DEVOTO_libros_sorpresa.csv`).
Cuando el pedido nombra a DEVOTO, va; la exclusión es solo para acciones
generales mientras siga sin stock.

Libros Sorpresa (EAN internos 290, **no están en el SII de la Editorial**),
**seis** títulos a $12.000, lanzados el 01/10/2026:

| Título | EAN | ID |
|---|---|---|
| Histórica | 2909907514208 | 751420 |
| Romántica | 2909907514222 | 751422 |
| Contemporánea | 2909907514246 | 751424 |
| Misterio | 2909907514260 | 751426 |
| Erótica | 2909907514284 | 751428 |
| Bío | 2909907514307 | 751430 |

Ventas 01/10 al 07/10 (07 parcial), solo locales físicos: 976 u netas,
$11.712.000, 56 de 62 locales. Misterio 268, Erótica 215, Bío solo 25.
Pico el sábado 03/10 (351 u). Sin venta: Grand Splendid, Neuquén Portal
Patagonia, Rosario Portal, Salta Centro, Ushuaia y Devoto. Tablero y script:
`ateneo/historial/2026-10/libros_sorpresa/` (con el SII como 5.º argumento
agrega "vendió por día", "le quedan" y "le alcanza (días)" por local y por título).

Stock en locales al SII del 07/10 07:00: 1.501 u (Bío 431, Contemporánea 306,
Histórica 283, Erótica 234, Misterio 183, Romántica 64). Al ritmo de la primera
semana alcanza para: Romántica 2,5 días, Misterio 4,1, Erótica 6,5, Bío 103.
Grand Splendid, Neuquén Portal Patagonia y Ushuaia tienen 0 (no les llegó);
Rosario Portal (29) y Salta Centro (27) tienen stock y no vendieron; Devoto
tiene 8 de cada uno de los seis. **Del depósito de Sorpresa no informar nada**:
Franco avisó que ese stock se va a liberar (07/10).

**Repo Sorpresa AMBA (07/10/2026)**, un solo PAEC: 6 títulos, 23 locales,
334 u (Misterio 88, Erótica 78, Romántica 71, Contemporánea 48, Histórica 41,
Bío 8). Regla de Franco: **por título en cada local**, entra si el stock le
alcanza para **menos de 3 días** al ritmo del local desde su primera venta, y
se **repone lo vendido** del 01 al 06/10. Grand Splendid (nunca recibió): 8 de
cada uno. Archivos y script en `libros_sorpresa/repo_amba_07-10/`.

**Refuerzo ampliado a 195 de cada título (07/10/2026)**, reemplaza al de 334 u
(que había rebotado por el tipo de pedido): 1.170 u, 59 locales
(`libros_sorpresa/refuerzo_195_07-10/`). Llegaron 195 de cada uno por O/C
224-45127/28/29 (Printing Books, Arcangel Maggio, Talleres Trama). Reglas:
AMBA igual que antes; carga inicial de 8 para Grand Splendid, Neuquén Portal
Patagonia y Ushuaia; interior: primero los de menos de 3 días (reponer lo
vendido; Misterio no alcanzó y se recortó en proporción) y lo que sobra, en
proporción a la venta de cada local; **Bío todo a AMBA "donde se necesite"**,
nivelando el stock de los locales (quedaron en 12-13 cada uno). Ajuste a mano
de Franco: Histórica +5 a Tortugas Open Mall (tenía 5), sacados de Patio Olmos
(recibía 18).

**Pedidos del refuerzo** (TXT por sucursal anotado por Franco, 13/10):
`25-277602` (Abasto) a `25-277660` (Ushuaia), uno por local en el orden del
TXT. En el TXT Plaza Oeste había quedado sin número; Franco dijo que fue un
error al anotar y corrió todo uno: **Plaza Oeste = 25-277623**, y de Quilmes
(277624) a Ushuaia (277660) cada número va uno más arriba de lo anotado. El tablero de ventas incorpora el refuerzo con
el 6.º argumento (`tablero_sorpresa.py … SII.xlsx DESGLOSE_…_con_pedidos.txt`):
hoja "Refuerzo 07-10" y columnas "Con refuerzo" / "Le alcanza c/ refuerzo"
(stock SII 07/10 + refuerzo, sin descontar ventas posteriores). Con refuerzo
la cadena queda en 2.671 u: Misterio 8,5 días, Romántica 10,3, Erótica 12,0.

**Actualización al 13/10** (Detalle y Agrupadas crudos del 13/10 + SII 13/10 07:02):
2.133 u del 01 al 13/10 (13 parcial), 61 de 62 locales (solo Devoto sin venta);
01-06/10 972 u vs 07-12/10 1.157 u (+19%); sábados 351 y 319. Stock en locales
988 u (Romántica 19, Misterio 61): Romántica 0,8 días, Misterio 1,4.
**El refuerzo llegó a medias**: comparando SII 13/10 contra SII 07/10 menos lo
vendido entre los dos, entraron ~418 u; completo en 16 locales, nada en 40,
parcial en 3; **faltan llegar ~752 u**. Además entró mercadería que no es del
refuerzo en Grand Splendid (+178), Neuquén (+23), Alto Comahue (+15, Contemporánea
que no estaba en el refuerzo) y Plaza Oeste (+8): hubo otro envío.
- Los exports crudos traen un styles.xml que openpyxl rechaza: se leen con
  calamine (`pip install python-calamine`). `normalizar_ventas.py` deja el
  Detalle solo con Sorpresa (verificado: 01-06/10 idéntico fila por fila a la
  versión que limpiaba Franco).
- `tablero_sorpresa.py … SII_NUEVO REFUERZO.txt SII_BASE`: con el 7.º argumento
  estima "Entró" / "Falta llegar" por local y título. Franco pidió **sacar la
  hoja Devoluciones** (13/10); las unidades siguen netas.

**Actualización al 16/10** (Detalle crudo 16/10, SII 16/10 07:01, sin Agrupadas: el
script acepta "-" y no cuadra; en su lugar, 01-12/10 idéntico al export del 13/10):
**2.493 u hasta el 15/10** (2.609 con el 16 parcial), 61 de 62 locales, Devoto sin
venta. El Detalle no trae ventas online de Sorpresa. Refuerzo: entraron ~1.030 de
1.170 u; faltan ~140 u (Patio Olmos 54, Comodoro 26, Abasto 16, MdP Aldrey 16,
Ushuaia 9, Borges 8, Devoto 4, Juramento 3, Ateneo La Plata 3, San Luis 1).
El mail de seguimiento pide la venta total los viernes (16, 23 y 30/10).
Después llegó Agrupadas (16/10 16:55): cuadra en 349 de 351 celdas; las 2 que
no (Tucumán Portal Misterio, Caballito Contemporánea) son +1 en Agrupadas, ventas
del 16 entre un export y otro. El script ahora tolera hasta 10 u de más en
Agrupadas (export posterior) y lo aclara en el subtítulo. **DEVOTO no aparece en
ningún reporte de ventas del 01 al 16/10 (ni Detalle ni Agrupadas, ni el código
56), aunque el SII le da 2.398 libros en stock.** Explicación (Franco, 16/10):
**Devoto todavía no inauguró; abre el jueves 22/10** (a confirmar). El stock es
el armado del local. En los tableros, "sin venta" de Devoto no es una alerta
hasta esa fecha; después de abrir, su número de sucursal sale del Detalle.

**Actualización al 23/10** (Detalle 23/10 11:10 con datos hasta el 22/10 completo, Agrupadas, SII 23/10 07:01;
`EXPORT=2026-10-23` le dice al tablero que el último día no es parcial): **3.162 u del 01 al 22/10**
(2.493 hasta el 15/10 + 669 del 16 al 22), 62 de 62 locales, cuadre Agrupadas OK (361 celdas).
**DEVOTO aparece como `DEVOTO (56)`: primera venta el 22/10 (13 u)** → abrió el 22/10 y el número 56 lo
confirma el sistema. La venta cayó a 35-54 u/día del 19 al 22/10 **por falta de stock**: en locales quedan
747 u (Misterio 11, Romántica 15, Erótica 48, Histórica 78, Contemporánea 103, Bío 492). Refuerzo: entraron
1.140 de 1.170, faltan 30. Otras entradas fuera del refuerzo: Grand Splendid +178, Neuquén +71, Alto Comahue +21,
Tucumán Portal +10, Plaza Oeste +8, Comodoro +3.

**Actualización al 20/11** (Detalle 20/11 09:21, Agrupadas 10:45, SII 20/11 07:00; 20/11 parcial): **4.053 u del 01/10 al 20/11**, 62 de 62 locales, cuadre Agrupadas OK (666 celdas); **01-22/10 idéntico fila por fila a la planilla del 23/10** (3.210 filas, 3.162 u). Del 23/10 al 20/11 solo 891 u: la **colección de octubre está agotada** (quedan 397 u en locales, 363 de Bío). **Colección de noviembre** (IDs 753774-753862, EAN 29001075…, $12.000): 29 títulos en el SII. 15 desde el 06/11 en 60 locales (Superación personal 1-6, Salud 1-2, Infantil 1-7; sin Neuquén Portal Patagonia ni Ushuaia) y 14 desde el 19/11 solo en 8 locales AMBA (Abasto, Alto Palermo, Juramento, Devoto, Dot, Lomas, Paseo Alcorta, Quilmes: Ensayo 1-2, Ficción juvenil/relatos de viaje/terror/thriller, Liderazgo 1-2, Pareja 1-3, Testimonio 1-3). 486 u de la nueva colección; stock 4.536 u. El tablero ahora nombra los títulos solo (`nombre()`), separa colecciones, agrega "Unidades por semana" y mide "le alcanza" por título desde su primera venta (mínimo 7 días; el total, al ritmo de los últimos 7 días). `historial/2026-11/libros_sorpresa_20-11/`.

**Actualización al 27/11** (Detalle 27/11 12:28 **solo desde el 01/11**, Agrupadas 12:38 solo noviembre, SII 27/11 07:00; 27/11 parcial): octubre
sale de la hoja Datos de la planilla del 20/11 (`libros_sorpresa_27-11/armar_detalle.py`; control: 01-19/11 idéntico entre la planilla del
20/11 y el export nuevo, 563 celdas, 632 u) y el cuadre contra Agrupadas va desde el 01/11 (`CUADRE_DESDE=2026-11-01`, 686 celdas OK).
**4.880 u del 01/10 al 27/11** ($58.543.200), 62 de 62 locales: octubre 3.599 u, **noviembre 1.281 u** (486 al 20/11; 20-26/11 la venta
subió: sáb 21/11 165, mié 25/11 137, jue 26/11 148). Top: Ficción relatos de viaje 180, Ficción thriller 119, Superación personal 6 104.
Stock en locales: octubre 365 u (Bío 335), noviembre 9.416 u de 29 títulos; 5 títulos (Ensayo 2, Liderazgo 1, Pareja 1, Testimonio 2 y 3)
en 52 locales desde el 21/11; Ushuaia sin colección de noviembre.

**Actualización al 04/12 (pedido de Yamina: "no incluyas las de octubre, solo la tanda de los 29" y "que sea claro cuántos días de stock quedan a este ritmo")**: Detalle 04/12 11:09 (desde el 01/11), Agrupadas 11:13, SII 04/12 07:02; 04/12 parcial. `tablero_sorpresa.py` ahora acepta `SOLO_COLECCION=Noviembre` (filtra Detalle, Agrupadas y SII) y `RITMO_ULT7=1` ("le alcanza" de cada título al ritmo de los últimos 7 días completos, no desde su primera venta: la venta se triplicó). Corrida: `RITMO_ULT7=1 SOLO_COLECCION=Noviembre CUADRE_DESDE=2026-11-01`. **Colección de noviembre: 2.480 u del 06/11 al 04/12** ($29.738.400), 61 de 62 locales, cuadre Agrupadas OK (866 celdas). 06-19/11 482 u → 20/11-03/12 1.993 u (+313%); sáb 28/11 292 u. Ritmo últimos 7 días (27/11-03/12) **174 u/día**; stock en locales **9.078 u → 52 días** para la cadena. Los que se acaban primero: **Ficción relatos de viaje 12,5 días** (498 u, 39,7/día), Ficción thriller 19, Ficción juvenil 30,5, Superación personal 1-6 31-42 días (quedan 60-85 u de cada uno), Ficción terror 33. Ushuaia ya tiene 99 u de noviembre y no vendió. `historial/2026-12/libros_sorpresa_04-12/`.
**Franco (04/12): los días por título de la cadena esconden los locales sin stock** → hoja nueva **"Días x local"** (`libros_sorpresa_04-12/alcanza_local.py DETALLE SII config TABLERO DESDE HASTA Noviembre`, se agrega al tablero ya armado): local x título = stock del local / su venta diaria de la última semana, total por local y lista de urgentes. Al 04/12: **91 local×título con menos de 7 días, 43 ya SIN STOCK** (relatos de viaje 20, thriller 15, Superación personal 1-6 31, juvenil 6, terror 4); locales con menos de 15 días en total: Patio Olmos 11,3 y Plaza Oeste 13,7. **De ahora en más reportar los días por local, no solo la cadena.**
**Actualización al 10/12** (Detalle 11/12 09:24 desde el 01/11 con datos hasta el 10/12 completo, Agrupadas 09:28, SII 11/12 07:01 que cuadra DEPOSITO 637.664 / DISPONIBLE 613.921; `EXPORT=2026-12-11 RITMO_ULT7=1 SOLO_COLECCION=Noviembre CUADRE_DESDE=2026-11-01` + `alcanza_local.py … 2026-12-04 2026-12-10 Noviembre`). Control: 01/11-03/12 idéntico al export del 04/12 (2.067 celdas, 2.678 u). Sin colección de diciembre (mismos 29). **Colección de noviembre: 3.846 u del 06/11 al 10/12** ($46.126.200), 62 de 62 locales (Ushuaia vendió desde el 04/12), cuadre Agrupadas OK (1.065 celdas). Última semana 04-10/12: 1.371 u (196 u/día; sáb 05/12 302). Stock en locales **7.935 u** (~40 días a ese ritmo). Por título: relatos de viaje 11,7 días, thriller 12,8, juvenil 16,7. **Días x local: 139 local×título con menos de 7 días, 86 SIN STOCK** (relatos 20, thriller 19, juvenil 14, terror 13, Superación personal 1-5 39); Mendoza Shopping 9 días en total (7 títulos sin stock), Patio Olmos 16, Bariloche 17,1, Alto Rosario 17,4. `historial/2026-12/libros_sorpresa_11-12/`.
**Actualización al 17/12** (Detalle 18/12 15:02 desde el 01/11, Agrupadas 15:03, SII 18/12 07:01 que cuadra DEPOSITO 653.895 / DISPONIBLE 636.153;
`EXPORT=2026-12-18 RITMO_ULT7=1 SOLO_COLECCION=Noviembre CUADRE_DESDE=2026-11-01` + `alcanza_local.py … 2026-12-11 2026-12-17 Noviembre`). Control: 01/11-10/12
idéntico al export del 11/12 (3.069 celdas, 4.069 u); la planilla "al_11-12" que mandó Franco es idéntica a la nuestra del 10-12. Sin colección nueva
(mismos 29). **Colección de noviembre: 5.138 u del 06/11 al 18/12** (18 parcial, 44 u; $61.606.200), 62 de 62 locales, cuadre Agrupadas OK (1.231 celdas).
Semana 11-17/12: **1.248 u (178 u/día, −9% vs 04-10/12)**. Stock en locales **6.681 u** (~37 días a ese ritmo). Por título: thriller 10,3 días, relatos
10,7, juvenil 12,9. **Días x local: 173 local×título con menos de 7 días, 122 SIN STOCK** (thriller 24, juvenil 17, relatos 17, terror 16, Superación
personal 1-6 51); locales con menos de 15 días: Mendoza Shopping 9,1, Alto Palermo 10,3, Bahía Blanca Shopping 11,7, Patio Olmos 11,8, Comodoro 14,2,
Alto Rosario 14,3, Alto Comahue 14,9. `historial/2026-12/libros_sorpresa_18-12/`.

**Para cargar, Franco va por sucursal**: además del TXT por título (para el
depósito) entregar el **TXT por sucursal**, con **primero AMBA y después el
interior**, cada grupo en orden alfabético, y los títulos en el orden del CSV
(`DESGLOSE_x_SUCURSAL_…txt`).

**Los Sorpresa no son libros de la Editorial en el sistema**: en el SII están
con IDEDITOR 111111 "CONCEPTOS CONTABLES", sección CODIGOS INTERNOS, grupo
CONCEPTOS DE FACTURACION (los títulos de la Editorial son IDEDITOR 44,
sección LIBROS, y casi todos en consignación). Al importar el PAEC con el tipo
de pedido de siempre, el 07/10 rechazó las 6 líneas con "El artículo ingresado
posee una forma comercial diferente a la especificada en 'Tipo de Pedido'".
El archivo estaba bien: hay que cargarlo con el tipo de pedido de esos códigos
(el que se usó para la repo de Devoto del 05/10, que sí entró).

**AMBA para Franco** = CABA (Abasto, Aeroparque, Alto Palermo, los 4 ATENEO
porteños, Borges, Caballito, Dot, Flores, Palermo Portal, Paseo Alcorta, Patio
Bullrich, Solar de la Abadía, Villa Crespo, Villa Urquiza, Devoto) + conurbano
(Avellaneda, Ezeiza, Lomas, Palmas del Pilar, Plaza Oeste, Quilmes Centro,
Remeros, San Justo, San Miguel, Tortugas, Unicenter) **+ Ateneo La Plata y
Calle 12**. **LA PLATA (a secas) no va.** San Miguel es el de Buenos Aires.

**Los reportes de ventas traen el número de sucursal**: el "Detalle Venta
Artículo" lo pone entre paréntesis (`ABASTO  (30)`) y "Ventas Proveedor
Agrupadas" en `Código Sucursal`. Sirven para confirmar el número de DEVOTO
cuando aparezca con ventas (al 07/10 todavía no figura en ninguno de los dos).
"Ventas Proveedor Agrupadas" mezcla canales online (Tienda Nube, Mercado
Libre, Call Center en la columna Canal); para locales físicos, Canal vacío.

### Regla: toda sucursal nueva necesita fecha de apertura

Cuando se da de alta una sucursal hay que registrar su **fecha de apertura**
y tenerla a mano para los comparativos interanuales. Motivo concreto, ya
verificado en la auditoría de agosto 2026:

> El export "ventas por sucursal y proveedor" resuelve los nombres de
> sucursal con el maestro **vigente al momento de la extracción**, no con el
> maestro del período consultado. Una sucursal nueva que reutiliza un código
> de una boca vieja hereda las ventas históricas de esa boca y aparece con
> datos del año anterior que nunca existieron.

En la planilla auditada esto generó **6.460 unidades fantasma** (321 de
Editorial) repartidas en 8 sucursales, y dio vuelta el signo del titular:
publicaba +0,42% cuando el número real era −3,44%.

**Antes de publicar cualquier interanual:** para cada sucursal con fecha de
apertura posterior al inicio del período comparado, el año anterior tiene que
ser 0. Si trae valor, es dato fantasma y hay que excluirla del "mismas bocas".

### Cuadre válido vs. cuadre circular

Un cuadre solo sirve si compara **dos caminos independientes**. La planilla
que falló comparaba "Calculado" contra "Esperado" usando el mismo valor de
origen, así que daba OK siempre y dejó pasar los datos fantasma.

Cuadre correcto para interanuales: `mismas bocas + bocas nuevas = total`.

### Padrón

El SII traía 75 columnas de sucursal; desde el 11/09/2026 trae **76** (se sumó
DEVOTO, ver arriba). Se excluyen siempre estas **14**:

```
CENTRAL                          FERIA ITINERANTE EDITORIAL
CANALES ALTERNATIVOS             FERIA ITINERANTE N 1 - REGION 3
CABILDO                          FERIA ITINERANTE N 2 - REGION 3
PRUEBA 734                       FERIA ITINERANTE REGION 1
EXPERIENCIA G.SPLENDID (SUC)     FERIA ITINERANTE REGION 2
EXPERIENCIA GRAND SPLENDID       FERIA ITINERANTE REGION 4
Futuro local Cordoba             FERIA YENNY ITINERANTES
```

76 − 14 = **62 activas** contando DEVOTO; **61 operativas** sin ella. De las 61,
60 se reparten en 4 grupos de 15 y **ATENEO GRAND SPLENDID queda fuera de los
grupos** porque tiene circuito propio. DEVOTO todavía no tiene grupo.

El padrón completo, los 4 grupos y el orden de los TXT de PAEC están en
**`ateneo/config.json`** (commiteado; claves `orden_paec`, `grupos`,
`excluir_siempre`, `notas_sucursales`).

### Fechas de apertura

Aperturas posteriores al 01/07/2025, según el maestro de sucursales
(columna "Inicio Actividad"):

| Sucursal | Inicio | Marca |
|---|---|---|
| FERIA ITINERANTE REGION 1 | 10/09/2025 | YENNY |
| REMEROS (NORDELTA) | 15/09/2025 | YENNY |
| FERIA ITINERANTE REGION 2 | 17/10/2025 | YENNY |
| USHUAIA | 30/10/2025 | YENNY |
| FERIA ITINERANTE N 2 - REGION 3 | 31/10/2025 | YENNY |
| VILLA CRESPO | 20/11/2025 | YENNY |
| EXPERIENCIA GRAND SPLENDID | 01/12/2025 | EL ATENEO |
| MAR DEL PLATA M. BENDU | 02/01/2026 | YENNY |
| VILLA URQUIZA | 19/02/2026 | YENNY |
| FERIA ITINERANTE REGION 4 | 23/03/2026 | YENNY |
| EXPERIENCIA G.SPLENDID (SUC) | 01/06/2026 | EL ATENEO |
| SAN MIGUEL | 23/07/2026 | YENNY |
| FERIA ITINERANTE EDITORIAL | 27/07/2026 | EL ATENEO |
| FERIA ITINERANTE N 1 - REGION 3 | 31/07/2026 | YENNY |
| DEVOTO (56) | 22/10/2026 (primera venta en el Detalle) | — |

Estas son las 8 que dieron **dato fantasma** en el interanual de julio 26/25
(AT25 = unidades Editorial que el export les atribuía en julio 2025, cuando
todavía no existían):

| Sucursal | Apertura | AT25 | Total 25 |
|---|---|---|---|
| MAR DEL PLATA M. BENDU | 02/01/2026 | 84 | 1.429 |
| VILLA URQUIZA | 19/02/2026 | 57 | 1.443 |
| USHUAIA | 30/10/2025 | 37 | 861 |
| REMEROS (NORDELTA) | 15/09/2025 | 30 | 554 |
| VILLA CRESPO | 20/11/2025 | 46 | 731 |
| SAN MIGUEL | 23/07/2026 | 67 | 1.187 |
| EXPERIENCIA G.SPLENDID (SUC) | 01/06/2026 | 0 | 167 |
| EXPERIENCIA GRAND SPLENDID | 01/12/2025 | 0 | 88 |

## Convenciones de archivos

### CSV de reposición
Separador `;`, sin encabezado, fin de línea CRLF (`\r\n`).
Nombre: `reposicion_{SLUG}.csv` / `refuerzo_{SLUG}.csv` / `quiebre_{SLUG}.csv`.

Orden de los locales: BENDU va entre MAR DEL PLATA LOS GALLEGOS y PASEO ALDREY,
para que quede alineado con el orden de los TXT.

### "Un solo PAEC" (formato pedido desde septiembre 2026)

Cuando una acción va en **un solo PAEC**, el depósito prepara **por título**
(agarra los 240 de un título y los separa por local), y Franco distribuye en
pantalla local por local. Se entrega:

1. **Un solo CSV** con todos los títulos: `ISBN;cantidad total`, sin
   encabezado, CRLF. No un CSV por sucursal (lo pidió explícitamente dos veces).
2. **TXT de desglose por título**: los títulos en el mismo orden que el CSV y,
   dentro de cada título, las sucursales en **orden alfabético** con su
   cantidad. Encabezado de cada bloque: total, ISBN, ID y cantidad de locales.
3. Si hace falta, un Excel con la lista de títulos. Si la acción tiene rótulo
   ("ROTULAR COMO DIA DE LA MADRE"), va arriba del txt.

**Si el PAEC ya se cargó, sus cantidades son fijas.** Al redistribuir con un
SII más nuevo hay que respetar el total por título que ya se cargó y avisar
qué líneas cambiarían, sin aplicarlas.

### Criterios de reposición que Franco fijó

- **Redondeo** (Día de la Madre): el pedido de cada título va al múltiplo de
  10 de arriba, y el excedente se reparte entre **ATENEO GRAND SPLENDID,
  ATENEO JURAMENTO y ATENEO FLORIDA 340** ("pueden recibir un poquito más").
  Nunca redondear por encima del disponible de depósito.
- **"Reponer lo que vendieron"** (reposición del 21 al 25): se repone la
  columna Ventas, salvo que el stock del local ya cubra **más de 3 veces** lo
  vendido (≈ mes y medio de venta). Corte estricto: con 3,0 se repone.
- **"Dejame solo lo que se pueda servir"**: afuera los títulos con disponible
  en 0 y también los que el depósito no puede servir completos. Se aplicó en
  la reposición del 21 al 25 y en el refuerzo de Canales del 23/09. En los
  pedidos con cantidades cerradas (Canales), primero preguntar.
- Cuando la cantidad pedida supera el disponible y Franco dice "dejalos así",
  se cargan igual y se marcan (pasó con HEDY y FIN DEL AUTOODIO).
- Pendiente de decidir: medir la cobertura **después** de reponer (que el
  local no quede con más de 3 veces la venta), en vez de antes.

### Nombres de locales en los pedidos

- **Locales chicos** (van a 3 o a 5 cuando el resto va a 8 o a 10): EZEIZA,
  TRELEW, PATIO BULLRICH, PALERMO PORTAL, BAHIA BLANCA SHOPPING.
- "Ateneo Juramento, **Floridas**, Rosario, Tucumán, La Plata y Córdoba" = los
  **7 ATENEO** del SII sin Grand Splendid (Florida 340 y 632).
- "La Plata" a secas = **LA PLATA**, no ATENEO LA PLATA; "Rosario Portal" y
  "Tucumán Portal" son locales distintos de los ATENEO.
- Cuando un archivo trae nombres cortos, verificar el mapeo cruzando su
  columna Stock contra el SII: la columna correcta coincide en 82-100% de
  los títulos y la segunda no pasa del 36%.

### Canales Alternativos

CSV `refuerzo_CANALES_ALTERNATIVOS.csv` (o `reposicion_…` si viene de
ranking con columna Pedido). Lo que no se sirve se informa con un cuadro HTML
para pegar en el cuerpo del Outlook, **con estilos inline** (Outlook ignora
`<style>`), con las columnas ISBN, título, pedido, disponible y motivo.

**Refuerzo Canales 09/12**: 30 títulos, 87 u, todos con disponible en el SII 09/12 08:26 (cuadra DEPOSITO 639.704 / DISPONIBLE 608.765); el más justo es Tao te ching pocket (15 disp. para 4). `historial/2026-12/canales_refuerzo_09-12/refuerzo_CANALES_ALTERNATIVOS.csv`. PAEC pendiente → bloque CANALES de la planilla de Yamina.
**Agregado Canales 10/12** ("podrás agregarnos estas 12 unidades"): 4 títulos x3 = 12 u, todos con disponible en el SII 09/12 (Tu amigo invisible 2 411, Voy al jardín TR 396, Voy a la escuela 2.480, Ciudades azules 244). **3 de los 4 ya estaban en el refuerzo del 09/12 (x3 cada uno)**; Voy a la escuela es nuevo. Se entregaron las dos variantes: solo el agregado (`refuerzo_CANALES_ALTERNATIVOS_agregado.csv`, 4 líneas, 12 u) y el 09/12 sumado (`…_09-12_con_agregado.csv`, 31 títulos, 99 u). `historial/2026-12/canales_agregado_10-12/`.

### Sábanas de vendedores (`{VENDEDOR}_CONSOLIDADA_dd-mm-aaaa.xlsx`)

Son siete: EGISTI, FUCITO, MARTIRENA, NAVARRO, PABLO, RODRIGUEZ y SALICE. Tienen
una hoja "Resultado 1" con 22 columnas (CUENTA, CLIENTE, SUCURSAL,
FECHAULTLIQ, CODIGO = ID de artículo, ISBN como texto, TITULO, ENTREGADA,
VENTA, DEVOL, SALDO, PVP… NOMBRE_VENDEDOR). **No** son las `_SABANAS_`, que
vienen con una hoja por cliente: esas se mandaron por error. Para filtrar por
títulos se usa el **ISBN exacto**, porque las Vacas tienen otras ediciones con
el mismo título y otro ISBN (9789500210041, 9789500213073, 9789878661735,
9789500213080, 9789878816647).

### Sábanas consolidadas: ENTREGADA y VENTA son solo de los envíos abiertos (21/10/2026)

Verificado contra los movimientos de consignación (`5_titulos_movimientos_historico.xlsx`,
5 títulos, 1.100 cliente×título): la sábana cuenta en ENTREGADA/VENTA **solo los envíos que
todavía tienen saldo** (98% exacto); un remito liquidado entero desaparece. SALDO sí es el stock
real. Por eso **el % liquidado de la sábana no sirve**: Cúspide daba 2% (518 entregadas, 3
vendidas) y en movimientos es **51%** (1.132 enviadas, 581 liquidadas; el resto 36%). Para
rotación usar movimientos (envíos, liquidaciones, devoluciones, transferencias).
Devoluciones a pedir (Gatito, Dino, Stickers x2, Banderas): `historial/2026-10/devoluciones_importados_21-10/`
(`devoluciones_mov.py`). El informe de Importados por cliente del 15/10 usó ENTREGADA/VENTA de la sábana.

### Archivos de pedido por cliente
Nombre: `{VENDEDOR}_-_{CLIENTE}_-_{CUENTA}.xlsx`
- **Hoja1**: ISBN + Cantidad, sin encabezado, datos desde la fila 7.
- **Sheet1**: ISBN + Descripción + Cantidad, encabezado en fila 1, datos desde la fila 2.

**Ampliaciones para SILOMA** (Servicio de Novedades): este mismo formato pero
**solo con la Hoja1, sin la Sheet1** (Franco, 01/10/2026). Un archivo por
cliente: `MARTIRENA_-_ALE_CATALIN_-_22156.xlsx`. Script:
`ateneo/ampliaciones.py` (lee .xls/.xlsx/.ods, descarta filas de relleno,
valida y cuadra). **Se carga todo lo pedido aunque no haya stock**: el sistema
avisa las líneas no satisfechas y eso es tema del depósito. Las ampliaciones
llegan como `AMPLIACION - {CLIENTE} {CUENTA} {dd-mm-aaaa} EL ATENEO.xls` con
encabezados que varían (con o sin CUENTA/CLIENTE/CODIGO/PVP/SALDO; si no hay
columna ISBN, CODIGO trae el ISBN). El wetransfer del vendedor trae también
su grilla de novedades, que no va.
- Martirena octubre 2026: 39 clientes, 545 líneas, 1.201 u
  (`ateneo/historial/2026-10/ampliaciones_martirena/`). Fray Mocho (21896)
  se tomó del archivo que Franco mandó aparte (5 líneas, 49 u), no del zip
  (1 línea). Kessler venía marcado "HECHO" y entró igual. En Bahía, HISTORIA
  DE LAS ELECCIONES vino con 9789500206174 (no existe) → 9789500209052.
- Martirena **noviembre 2026** (wetransfer 29/10, 39 archivos): **38 clientes, 409 líneas, 967 u**
  (`historial/2026-10/ampliaciones_martirena_noviembre/`, zip `AMPLIACIONES_MARTIRENA_NOVIEMBRE_26.zip`). SII 28/10 +
  LP oct con novedades; sin maestro. **Suárez 21926 no va**: el archivo es su sábana (SALDO, FECHAULTLIQ), sin columna
  AMPLIACION (pedido a Franco). Bruno 22444 traía el encabezado en la fila 2 y Boianelli venía como "AMPLIAICON":
  `ampliaciones.py` ahora busca el encabezado en las primeras 5 filas y acepta el typo. Alfa 21889 tenía Gimnasia
  mental: enigmas (9789500217897) dos veces x3 idénticas: quedó **una línea de 3** (avisado; si eran 6, cambiar).
  20 títulos piden más que el disponible (Amigos de la granja 22, Rozas 19, Banderas 17, Stickers…): van igual.
- Martirena **diciembre 2026** (wetransfer 26/11, 47 ampliaciones): **46 clientes, 1.375 líneas, 4.396 u** (`historial/2026-11/ampliaciones_martirena_diciembre/`,
  zip `AMPLIACIONES_MARTIRENA_DICIEMBRE_26.zip`; SII 26/11 + LP Argentina dic; sin maestro). Formatos nuevos que `ampliaciones.py` ahora lee:
  Agencia Sur sobre la LP de noviembre (I.S.B.N./I.D./AMPLIACIÓN, ceros afuera), rankings "RKN OCT2026" con `Código / ISBN` + CANTIDAD (clientes
  nuevos Homero Manzi 24155, La Cueva 24157, La Gruta 24153 —idénticos—, Majluf 22088, Pimpollo 23991), nombre con "INFORME" (Schapira).
  **Franco (27/11): ISBN repetido en un archivo → se SUMA** (`--sumar-repetidos`; reemplaza el criterio "una línea" de Alfa nov);
  **Roza 21257 va con la columna VENTAS** (`--col-cant 21257=VENTAS`, 150 u). **De Belaustegui 22182 afuera**: sábana + ranking top 100 sin
  ninguna cantidad (Franco le pregunta a Martirena). En algunos rankings CODIGO trae el puesto (1-100), no el ID: la carga va por ISBN.

- **Navarro enero 2027** (`AMPLIAR.rar`, 18/12, 32 archivos `PEDIDO {FANTASÍA} - EL ATENEO # 18-12-2026 # AMPLIAR.xlsx`; uno vino con el nombre
  cortado "PEDIDO VI" = Viñas Express): **sin cuenta en el nombre ni adentro**, columnas ISBN / COD. INTERNO / TITULO / AMPLIAR / PVP y una
  **fila de total `=SUM` al pie** (ahora `ampliaciones.py` la saltea y la usa de cuadre; sinónimos AMPLIAR y COD. INTERNO). Cuentas por nombre
  de fantasía en el maestro 23/11, todas de Navarro y en su grilla de enero (Byblos = Serrano 22443, El Maltés = El Halcón Maltés 23720, San José =
  Congregación Verbo Divino 21169, Mandrake = 24007; **Códice Libros = 22165 Altuna** —hay otra Códice de Navarro, 20697 Sinner, Paraná, fuera
  de la grilla—; en el maestro del 27/07 las dos también son de Navarro y activas, pero la 20697 no tiene ningún movimiento: ni sábana de novedades ni facturación ago-dic; la 22165 tiene 39 títulos de novedades y facturó hasta el 01/12 → **va la 22165**). Se renombran a `AMPLIACION - {CLIENTE} {CUENTA} 18-12-2026 EL ATENEO.xlsx` y se corre el script: **32 clientes, 167 líneas,
  340 u**, 0 problemas (IDs = SII 18/12, maestro OK). 6 títulos piden más que el disponible (Aprendo a leer sílabas 31/0, Banderas 32/2…).
  Mi planta de naranja lima escolar viene con la edición vieja 672057 (24 u). `historial/2026-12/ampliaciones_navarro_enero/`.
Los clientes mandan un Excel por sucursal y tipo (`PEDIDO_21653_AJAMIL_SUC._CALAFATE.xlsx`,
`REPO_…`), con el encabezado en la fila 3, 4 o 5 según el archivo.
**"Mergear" = PEDIDO + REPO de la MISMA sucursal** (Madryn pedido + Madryn
repo), un archivo por sucursal, sumando por ISBN. **Las sucursales no se
juntan entre sí** (Franco lo corrigió el 25/09). Nombre:
`EGISTI_-_AJAMIL_SUC._{SUCURSAL}_-_21653.xlsx`. Script: `ateneo/pedido_cliente.py`.
Traen ISBN con el verificador viejo (978 + ISBN-10 entero: El Príncipe
`…286769` → `9789500286763`) y a veces el mismo título en dos ediciones
(Resetea tus intestinos `…213653` y 3ª ed. `…217514`): corregir y avisar.
Si el mismo archivo llega dos veces, se toma una sola vez.

Decisiones de Franco sobre Ajamil (25/09/2026):
- Madryn y Ushuaia piden **Resetea edición aniversario** (`9789500213653`, ID
  705123) **a propósito**: no pasarla a la 3ª edición.
- El Diccionario Escolar viejo (`9789500253376`, ID 392616) está en 0: se
  reemplaza por el **Nuevo Diccionario Escolar** (`9789500215770`, ID 728160).
- Lo que no tiene stock se carga igual.
- Vendedor de la cuenta 21653 (Ajamil): **EGISTI**.

### Servicio de Novedades — planillas por vendedor

Una planilla por vendedor. La grilla de arriba (títulos) y la tabla de clientes
(abajo a la izquierda) **conviven en las mismas filas**, por eso hay que tener
cuidado al escribir.

| Fila | Columnas A-I | Columnas J en adelante |
|---|---|---|
| 1 | nombre del vendedor | `NOVEDADES` (celda combinada) y después `REIMPRESIONES` |
| 2 | — | títulos |
| 3 | — | **ISBN** |
| 4 | — | vacía |
| 5 | **header de la tabla de clientes** | **IDs de artículo** |
| 6 en adelante | clientes | cantidades pedidas |
| último cliente **+ 2** | — | **cuotas por vendedor** |

- El merge de la fila 1 se ajusta al ancho real: con 7 novedades es `J1:P1`,
  no `J1:S1`. Los merges de la izquierda son `A1:I4`.
- **La fila 5 se limpia todos los meses.** Los IDs no se reutilizan del mes
  anterior. Lo mismo las cuotas: nunca copiar las del mes pasado.
- La fila 5 en A-H tiene que quedar **idéntica al original** — se escribe de
  la J en adelante y no se pisa nada.
- La fila de cuotas se calcula, no se asume: es siempre última fila con cliente
  más 2 (si el último cliente está en la 65, la cuota va en la 67).

### Servicio de Novedades — archivo "A PROCESAR" por vendedor
`{VENDEDOR}_SERVICIO_NOVEDADES_{MES}_26_-_A_PROCESAR.xlsx`. **Revisarlo con
`ateneo/valida_novedades.py`** (lista los problemas, no corrige: Franco los
arregla a mano). La hoja que se procesa es la **primera** y tiene `IdCliente`
en A1: en Sálice es Hoja2, en Rodríguez es Hoja3. Rodríguez además trae una
Hoja2 auxiliar vieja (maestro contra clientes) que no se procesa.
- **Hoja de proceso**: fila 1 = encabezado, A
  IdCliente, B DirEnt, C tipocomer `Q`, D DirTrans `2`, E Trans Retira `2`,
  F Observacion (vacía), G Lista Precio (**4902 en octubre 2026**), H vacía,
  **I en adelante un ID por columna**. Una fila por cliente.
- **Hoja1**: la planilla del vendedor (formato de arriba) con RAZON SOCIAL en
  B, así que todo corre una columna (IDs desde la J, clientes desde la fila 6).
  Hoja2 tiene que ser Hoja1 sin la columna B, celda por celda.
- **Ninguna cantidad puede quedar vacía**: poner 0. Una celda vacía hace que
  la macro tire "No coinciden los tipos" y no genere el pedido (Rayuela
  Salta 22449, Sálice octubre 2026: faltaba LA VACA Y LA ESPINACA).
- Controlar también que cada DirEnt sea una dirección `ENTR` activa en el
  maestro de clientes.
- En Sálice octubre 2026 las cuotas quedaron en la fila 29, con el último
  cliente en la 26 (+3, no +2); en Rodríguez, en la 34 con el último en la 32
  (+2). Falta confirmar la regla con Franco.
- Clientes reemplazados: Campanella (23941, baja 06/01/2025) → Ávila Laura
  Sabina (24051), mismo local "Libros y Papeles del Shopping" de Río Cuarto.
- Revisados en octubre 2026: Sálice (celda vacía en Rayuela Salta; 24146 no
  está en el maestro del 21/09) y Rodríguez (sin problemas, 27 clientes).

**Modelo vigente (Egisti, noviembre 2026; `historial/2026-11/egisti_diciembre/a_procesar.py`)**: el A PROCESAR es la grilla del
vendedor con una hoja **`Hoja4` adelante** (activa): fila 1 `IdCliente, DirEnt, tipocomer, DirTrans, Trans Retira, Observacion , Lista Precio,
(vacía)` + IDs desde la I (novedades y reimpresiones seguidas, sin columnas vacías); una fila por fila de cliente de la Hoja1 (sin RAZON
SOCIAL), Observacion = la de la Hoja1 (sucursales de Unishop, La Plata…), DirTrans/Trans Retira los de la grilla (1 o 2), cantidades vacías
= 0. Los IDs también van en la fila 5 de la Hoja1. **Respetar el diseño de la Hoja4 del modelo** (Franco 27/11: colores, negrita, bordes): `a_procesar.py … MODELO.xlsx` copia el formato
celda por celda (bloque A-H azul, novedades verde, reimpresiones naranja, bordes de cierre en la última columna/fila); los grises de "no
reciben importados" quedan donde están en la Hoja1 de la grilla. **Importados de diciembre: Lola entre amapolas, Mateo en el paseo,
Hagamos un pastel y Hagamos el desayuno** (754503/04/02/01): el cliente con gris en uno va en 0 y en gris en los 4, en Hoja1 y Hoja4 (9 clientes,
−89 u → **1.836 u**; argumento IMPORTADOS de `a_procesar.py`). **Lista de precios: noviembre 4922, diciembre 4962** (Franco 27/11).
**Egisti diciembre (27/11)**: 60 filas, 14 IDs, **1.925 u**, lista 4962; clientes y DirEnt idénticos al A PROCESAR de noviembre (la Hoja2
del archivo es un extracto incompleto del maestro: no sirve para validar DirEnt). Franco: **Mi planta de naranja lima escolar 220 u van**
(no tiene cuota de vendedor), **Perritos (213 vs cuota 230) y Vini (246 vs 230) quedan como los cargó Egisti**. Ajamil 21653: 4 REPO por
sucursal (28 u, sin PEDIDO, nada que unir), solo Hoja1.
**Navarro diciembre (27/11, armado por Franco, hoja de carga `Hoja3`)**: revisado contra la Hoja1 y el maestro del 23/11: 45 clientes, 14 IDs
correctos por ISBN, lista 4962, ninguna celda vacía, todas las DirEnt `ENTR` activas de Navarro. 6 clientes sin importados (0 en los 4).
La Hoja1 tiene 4942 en Lista Precio (no se procesa). `historial/2026-11/navarro_diciembre/`.
**Martirena diciembre (27/11, armado por Franco, hoja `Hoja3`)**: 58 clientes, IDs y cantidades OK, sin vacíos, lista 4962. Problemas:
**Homero Manzi 24155** (Barreto Fernando Horacio, alta 04/11) solo tiene dirección FACT (seq 1) en el maestro del 23/11, ninguna ENTR, y la
Hoja3 dice DirEnt 2 / la Hoja1 1; **La Cueva 24157 no está en el maestro del 23/11** (DirEnt 4). Franco (27/11): Manzi está bien (chequeado por afuera); La Cueva es
Hernán Alonso Ramos, que pasó a Martirena. En el maestro del 23/11 es la cuenta **11442** (Fucito), con DirEnt 4 = Calle 2 Nº 1010 Santa Teresita
(ENTR; la 2 y la 3 dicen "NO USAR"): el 4 de la grilla sale de esa cuenta; con la 24157 nueva el número de dirección puede ser otro. **Franco: era la 2** → DirEnt 2 en Hoja3 y Hoja1. Ningún cliente sin importados (Navarro
tenía 6). Repartido por encima de la cuota (Cuaderno 152/120, Vini 150/120, Perritos 145/120, importados 150/110). `historial/2026-11/martirena_diciembre/`.

**Validador genérico** `ateneo/valida_a_procesar.py ARCHIVO LP_ARG SII MAESTRO LISTA [IMPORTADOS]` (hoja de carga = la primera, grilla = la
que tiene NOVEDADES en J1): IDs por ISBN, carga vs grilla celda por celda, vacíos/texto, lista, DirEnt `ENTR` y que no diga "NO USAR",
importados a medias. **Fucito diciembre (27/11)**: general 46 filas 1.920 u; Queleer 13 filas 519 u (= cuotas, sin problemas); Santa Fe 6 filas
287 u (la carga tiene 5 de Hagamos el desayuno en 5 sucursales donde la GRILLA dice 0: la cuota pendiente de Q13). En el general: **Gatti
11368 DirEnt 3 = "NO USAR" Lavalle 1280 con 20/10 u** (ENTR válida: 4 Tucumán 1514); Malba 11111 DirEnt 2 y Nativa 11440 DirEnt 2 "NO USAR"
pero en 0; grises de importados en Hagamos el desayuno (10 clientes): Patria Grande 10807 (Lola 5) y Las mil y una hojas 10809 (Lola 3)
quedaron a medias. **Franco corrigió solo Gatti** (→ DirEnt 4); Malba/Nativa en 0 y los importados de 10807/10809 quedan como están. `historial/2026-11/fucito_diciembre/`.

### Servicio de Novedades — planilla de Cuotas

Archivo aparte, un vendedor por fila:

| Fila | Contenido |
|---|---|
| 3 | ISBN |
| 5 | IDs (rotulada `Id`; se limpia cada mes) |
| 6 a 16 | vendedores |
| 17 | TOTAL PEDIDO (fórmula SUM) |
| 18 | Resto |
| 20 | TIRADA — relleno **verde** si tiene fecha, **amarillo** si ya está en depósito |
| 21 | Cronograma |
| 23 | ML 45% |

Novedades de **noviembre 2026** (cargadas el 19/10 en `Cuotas_novedades_OCTUBRE_2026.xlsx`,
que traía octubre entero; Franco eligió "mes nuevo"): 9 títulos en C-K con título,
ISBN, tirada y cronograma (fecha de ingreso). Se vaciaron IDs (fila 5), cuotas por
vendedor (6-16), las columnas sobrantes L-N y las reimpresiones O-AD (las pasa
después). Ninguno de los 9 está todavía en el SII (al 28/10 tampoco), pero **los IDs salen de la LP** (28/10, igual en la LP
de octubre con novedades y en la LP Argentina de noviembre), en el orden de la planilla: Brigid 753348, Aventureras
753349, La esclava de Qurtuba 753352, Cada niño un mundo 753351, Alicia 753353, Un cuento de Navidad 753354, El Kybalion
753350, Sobre ruedas al rescate 751244, Sobre ruedas en la granja 751245. Reimpresiones de noviembre (6, con ID en el SII 28/10 y en la LP): Vender es poder
747596, Tu amigo invisible 702980, Cuentos cortos de Navidad 737018, Meditaciones 715419, Ansiedad 732723, La vaca no se
calla TR 707948 (orden de `Reimpresiones_noviembre.xlsx`). Las "Observaciones"
(imprenta: Arcángel Maggio, Printing Books, Latingráfica, La Ley; Sobre ruedas =
coedición importada de China) no tienen fila en la planilla y no se cargaron.
`historial/2026-10/cuotas_noviembre/` (`cuotas_nov.py`).
**Cuotas por vendedor noviembre (22/10)**: se escriben en cada grilla en la fila con formato `0` y bordes
debajo de los clientes (rótulo del vendedor en I: Egisti 67, Fucito 55-58 = generales/Cúspide/Queleer/Santa Fe,
Queleer 20, Santa Fe GRILLA 13, Martirena 60, Navarro 52, Rodríguez 34; **sin rótulo: Houndakjian 29 (+2) y
Sálice 29 (+3)**); Cúspide en la columna "Cuotas" (BG) de las filas de novedades. **Importados (Sobre ruedas
x2) en 0** para las 51 cuentas de la solapa "Clientes a no enviar importados" de la sábana (no grisar: no tocar
colores). `historial/2026-10/cuotas_vendedores_noviembre/cuotas_vendedores.py`.
Franco (22/10): si el nombre no coincide, **manda la grilla** (la cuenta 24000 queda en 0). 24146
(González Nicolasa Irene, Sálice) corresponde a **Toppano 22487** en la grilla: lo corrige Franco a mano.

**Novedades de diciembre 2026 (13/11)**: Franco mandó las 10 grillas (`… SERVICIO NOVEDADES DICIEMBRE 26.xlsx` + Cúspide) con
títulos/ISBN vacíos y `Cuotas novedades DICIEMBRE 2026.xlsx` (8 novedades C-J con cuotas, 6 reimpresiones K-P sin cuotas).
Pidió **solo títulos, ISBN y cuotas** (sin IDs: no los tiene), **respetar los nombres de archivo** (sin guiones bajos) y **no
tocar los 0 en gris** (fill theme 2, tint −0,25 = clientes que no reciben importados; quedaron en Q-R, las columnas de Sobre
ruedas de noviembre; si hay que moverlos lo hace él). Novedades en J-Q, reimpresiones en V-AA (títulos en mayúscula, como
venían en Cuotas); Cúspide: filas 5-12 (A ISBN, C título, BG cuota) y 17-22. `novedades_dic.py` solo escribe en celdas
vacías. **Santa Fe GRILLA Q13 tenía un 0 sin gris** (resto de la cuota de Sobre ruedas): no se pisó, la cuota de Hagamos el
desayuno (20) quedó pendiente para Franco. Mi planta de naranja lima (2 ed. escolar) solo tiene cuota de Cúspide (200).
`historial/2026-11/novedades_diciembre/`.
**Novedades de enero 2027 (18/12, mail con `COMPRESION.rar`: 10 grillas + Cúspide + `Cuotas novedades ENERO 2027.xlsx`)**: el .rar es RAR5 y
`unar` falla en 2 archivos → usar `unrar` (apt). 9 novedades (C-K) con cuotas: Cuando ser madre desordena todo, La chica de la tinta, Don
Segundo Sombra, El cazador de tesoros, ¿Falta mucho?, Gauchitos del campo, Tomás Tractor en el campo, Felipe Tigre y sus amigos, Tarot (con caja
y cartas) 9789500218368; 8 reimpresiones (L-S, sin cuotas; "Frankestein" viene así escrito). Ninguna novedad en el SII 11/12. **Importados =
coediciones de China: Tomás Tractor, Felipe Tigre y el Tarot** (Franco; **no confundir el Tarot nuevo con TAROT MARSELLES 426496 saldado**).
`novedades_enero/novedades_ene.py ENTRADA SALIDA 'ENERO 27'` (= novedades_dic generalizado; novedades J-R, reimpresiones V-AC; Cúspide con
`REI0=14`: la plantilla de enero trae 8 filas de color novedad (5-12) y 9 novedades → el Tarot cae en la 13, con color de reimpresión) +
`grises_ene.py SALIDA`: los grises de "no reciben importados" venían en Q-R (65 clientes: Egisti 9, Fucito 10, Queleer 13, Santa Fe 6,
Houndakjian 2, Martirena 10, Navarro 8, Rodríguez 3, Sálice 4) y en enero Q = Felipe Tigre y R = Tarot → se agregó **P (Tomás Tractor) con 0 y
el mismo gris**. Franco: **solo los 65 de siempre** (no sumar los 31 de baja venta del V3) y **el Tarot con los grises que ya estaban** (el resto lo
revisa él). **Soto Vargas 23866 (Houndakjian fila 23): 0 y gris en J-R y V-AC.** Control: los únicos cambios de valor son filas 2-3, cuotas, P de
los grises y la fila de Soto Vargas; los únicos cambios de formato, esas celdas grises. Zip `SERVICIO NOVEDADES ENE 27.zip`. Cuando vuelvan las
grillas: revisar la distribución (Tarot e importados) con el V3.
**Cronograma de reimpresiones (mail del 04/12, "reimpresiones de diciembre")**, guardado para el próximo archivo de Cuotas (fila 20 TIRADA verde con fecha / amarillo si ya está en depósito; fila 21 cronograma): Promesa de sangre 1.000 (en depósito, Printing Books), El libro mágico de los niños valientes 2.000 y Supercuentos de gol 1.000 (ingresaron 04/12, en desbloqueo, Trama), Teo y Ana Argentina 1.000 y Teo y Ana el mundo 1.000 (10-11/12, Trama), La semilla del pecado 1.000 (11 o 14/12, Porter), Rozas 1.500 (21/12, La Ley/Thomson Reuters). IDs y stock al SII 03/12 en `historial/2026-12/cronograma_reimpresiones/cronograma_reimpresiones_04-12.tsv`. **Ojo: no coinciden con las 6 reimpresiones de la planilla de Cuotas de diciembre** (Serás tan feliz, La edad que elegimos, El Príncipe, Liderazgo con propósito, Renata, Benjamín): preguntar si estas 7 van a las cuotas de enero.

### Cúspide — archivo "A PROCESAR"

Hoja `Hoja3`. **Una fila por PEDIDO, no por sucursal**: una misma sucursal puede
aparecer en más de una fila si tiene más de un pedido (por ejemplo servicio de
novedades y ampliación), y **no se unifican** porque cada una lleva su propio
número de pedido.

Fila 1 = encabezado; de la columna I en adelante, **un ID de artículo por columna**.

| Col | Campo | Valor |
|---|---|---|
| A | IdCliente | `10842` |
| B | DirEnt | nro. de sucursal |
| C | tipocomer | `Q` |
| D | DirTrans | `1` |
| E | Trans Retira | `1` |
| F | NRO PEDIDO | uno distinto por fila |
| G | Lista Precio | 4862 en agosto, 4882 en septiembre, **4902 en octubre** |
| H | — | vacía |
| I en adelante | cantidades | por ID de artículo |

**Locales redirigidos.** Gral. Rodríguez, Castelar y Luján entregan sin
excepción en el depósito central de **Ascasubi 3220**. Para esos:

1. `DirEnt` va con el número de Ascasubi (**149**), no el del local.
2. El `NRO PEDIDO` pasa a **texto** con el destino agregado, para que en
   depósito sepan a quién es: `1451836 LUJAN`, `1451846 GENERAL RODRIGUEZ`.

Referencia: `cuspide/ej_agosto.xlsx` (54 filas, 51 DirEnt distintos) y
`CUSPIDE_SEPTIEMBRE_26_A_PROCESAR.xlsx` (91 filas, novedades + ampliación).
En septiembre Castelar no pidió.

**Octubre 2026** (`El_Ateneo_-_OCTUBRE_26_CUSPIDE_GRILLA_NOVEDADES_Y_AMPLIACIONES_-_A_PROCESAR.xlsx`):
la hoja de carga es `Hoja1` (54 filas, 151 artículos, 4.084 u, lista 4902) y
es la **transpuesta** de la hoja `El Ateneo - Ampliación locales`: en la
grilla, fila 2 = nro. de sucursal, fila 3 = orden, fila 4 = ISBN / ID /
"Autor y Titulo" / nombre del local, artículos desde la fila 5. La columna
c de Hoja1 es la fila c−4 de la grilla. DirTrans / Trans Retira van en 1 o
en 2 según el local, no siempre en 1.
- Redirigidas a 149 en octubre: **Luján = 39, Gral. Rodríguez = 140,
  Berazategui = 144** (en la grilla figura el número propio; en Hoja1, 149 y
  el pedido como texto `1455333 LUJAN`). El 149 propio es Ascasubi.
- **ORA-00001 unique constraint (DATOS.ARTICULO) en
  INSERTAR_DET_PEDIDO_NOVEDAD** = el mismo artículo dos veces en un pedido.
  Pasó porque la grilla tenía LA VACA EN SU HAMACA (2 ed) 714679 en dos
  filas (97 y 101) y MITOLOGIA GRIEGA Y ROMANA 647011 en dos (95 y 112):
  fallan las filas con cantidad en las dos columnas. Antes de procesar:
  **ningún ID repetido y ninguna columna sin ID** (MIS EXCAVADORAS vino sin
  ID: es 750395).

**Liquidación Cúspide octubre 2026** (nro. 29007, 2.449 u, neto $33.116.975; `historial/2026-11/cuspide_liq_octubre/`):
facturas 0770-23860 ($32.928.150, 50%) + 23861 ($142.725, 45%: 5 médicos) − NC 2839 (dev. Rutas argentinas $16.450) =
$33.054.425. **Diferencia $62.550, toda en 6 títulos de saldo** que la LP 4902 tiene a precio simbólico ($300-$750) y
Cúspide liquidó a su PVP (Secretos de la historia 2, Dormir sin lágrimas, Las raíces del odio, La sirenita, 50 cosas
cuerpo humano, Testimonios). Cantidades, descuentos y el resto de los precios (incluidos los 5 promo a $12.000 y Vaca va
a ser hermana a $30.900) coinciden. Cúspide además pide "Crédito adicional 5%" ($3.310.400 = 5% del total); la NC 2840
BAPRO fue de $442.622,70 (otro concepto).
**NC 5% adicional = 5% del PVP bruto** (Franco 11/12: "tiene que quedar con 55%"; = 10% del neto al 50%). **LEAS Distribuidora SA (Feria del Libro de Córdoba, Rodríguez)**, FC B 0770-00040864 del 11/12 (resto de la liquidación, 23 títulos, 31 u, todas al 50%): bruto $816.900, facturado $408.450, **NC $40.845** → neto $367.605 (55%). `historial/2026-12/nc_leas_feria_cordoba_40864/`.

**Diciembre 2026 (27/11)**: `historial/2026-11/cuspide_diciembre/cuspide_a_procesar.py GRILLA MODELO LISTA SALIDA` arma la Hoja1 (adelante,
activa) desde la grilla de Cúspide con el A PROCESAR del mes anterior como modelo: DirTrans/Trans Retira de cada local salen del modelo,
**Castelar no trae número en la fila 2 → DirEnt 163 propio** (no se redirige; así fue en noviembre), Luján 39 / Gral. Rodríguez 140 /
Berazategui 144 → 149 y pedido texto; vacíos y ' ' → 0; formato copiado atributo por atributo (amarillo en las 3 redirigidas). Probado:
regenerar noviembre desde su grilla da la Hoja1 real idéntica (valores y formato). Resultado: **53 locales (sin Pacheco 156), 106 IDs,
2.830 u, lista 4962**; todas las DirEnt `ENTR` en el maestro del 23/11. La grilla traía **IDs repetidos: Animales salvajes 751243 (filas
27 y 80, 4 locales con cantidad en las dos) y Mitología 647011 (58 y 71, Depósito)** → una columna con la suma (si no, ORA-00001).

**Orden de pedido Cúspide 1462672 (14/12, "El Ateneo Yenny", entrega Pje. Hilario Ascasubi 3220 = depósito central)**: formato nuevo
(`ORDEN DE PEDIDO NRO` en A1, encabezado fila 6 ISBN 13 / Cod.Origen = nuestro ID / Autor y Titulo / PVP / Cantidad, datos desde A7, ~200
columnas de relleno con espacios). 9 líneas, 154 u: ISBN, ID y PVP coinciden con el SII 11/12 y la LP de diciembre. Armado el pedido por
cliente `FUCITO_-_CUSPIDE_LIBROS_-_10842_-_PEDIDO_1462672.xlsx` (Hoja1 + Sheet1) con `pedido_cuspide.py`. **Mi planta de naranja lima
escolar viene con la edición vieja 672057 (x50, disponible 33)**; la 2ª ed. escolar 2026 es 754498 (disponible 2.910, $28.000). **Franco (16/12): queda la 672057 como lo pidió
Cúspide** (el archivo ya estaba así; disponible 33 para 50: el sistema avisa lo no satisfecho). `historial/2026-12/cuspide_pedido_1462672/`.

### Maestro de clientes (`{fecha}_Maestro_clientes.xls`, viene zipeado)
Hoja "Informe Stock x ISBN", una fila por **dirección** (9.931 filas, 4.831
clientes al 21/09/2026): IDCLIENTE, NOMBRE, **NROSECUENCIA**, **TIPO
DIRECCION** (`FACT` facturación, `ENTR` entrega, `INHA` inhabilitada),
dirección, VENDEDOR, FECHABAJA, DESCUENTOS, COND_IVA…
- El `DirEnt` de los archivos de carga es la **NROSECUENCIA** de una
  dirección `ENTR` del cliente (Cúspide 10842: la secuencia 2, Gral.
  Rodríguez, está `INHA`, por eso entrega en Ascasubi).
- Anomalías del maestro: 10831 (Librería Santa Fe) tiene tres direcciones
  con tipo `ENT` en vez de `ENTR`, y 8 direcciones no tienen tipo.
- **"No coinciden los tipos"** es el error 13 de VBA (*type mismatch*): lo
  tira la macro de carga cuando una celda trae texto donde espera número
  (o un `#N/A`, o un espacio). No es un mensaje del maestro.

### Lista de precios mensual (LP)
**Lo que se sube es `LP_{MES}_26_PARA_SUBIR.xlsx`**: hoja `Sheet`, **dos
columnas sin encabezado: Nro. Art. (ID) e Importe**, desde la fila 1. El
Nro. Lista, la descripción y la vigencia los pone el sistema al cargar.

Cómo se arma (reconstruido de agosto 2026):
1. Base: la LP completa del mes anterior, con las novedades ya agregadas
   (`LP_JULIO_CON_NOVEDADES_AGOSTO_26.xlsx`, hoja `Hoja 1`, 10 columnas:
   Nro. Lista, Descripción, Moneda, Vigencias, **Nro. Art.** (F), Código,
   Título, **Importe** (I), Activo). Se mantiene el orden de filas.
2. Se aplican los cambios de `CAMBIO_DE_PRECIOS_{MES}.xlsx` (hoja `CAMBIO
   PRECIOS`: ISBN, I.D., título, autor, P.V.P., "Novedad/Cambio de precio").
   En agosto hubo uno: OBESIDAD 740759, de 34.500 a 35.500.
3. Lo que está en `LP_ARGENTINA_{MES}.xlsx` y falta en la lista se agrega
   **al final** (agosto: COLLIVADINO 439030 a $77.500).
4. Control: mismo orden que la base, sin IDs duplicados y solo cambian los
   precios indicados. El artículo 734075 (IMPRESOS IMAGE GROUP) va a $0,05.

Octubre 2026: sin cambios de precio. El único cambio fue TAROT: CARTAS DE
ADIVINACION… (ID 740169), que pasó de $46.500 a **$49.900** y ya estaba cargado
en `LP_SEPTIEMBRE_26_CON_NOVEDADES_Y_TAROT_ACTUALIZADO`. No confundir con
TAROT MARSELLES (ID 426496, $300). Sin LP ARGENTINA de octubre no se
controló el paso 3, pero Franco confirmó que están todas las novedades: las
12 de octubre (IDs 751232 a 751243) ya venían en la LP de septiembre,
todavía sin alta en el SII.
**Noviembre 2026** (`historial/2026-10/lp_noviembre/`, `lp_noviembre.py`): base `LP_OCTUBRE_26_CON_NOVEDADES`
(1.564: la de octubre + 9 novedades 751244/45 y 753348-354, sin PINOCHO 619973; ya traía 6 de la promo a $12.000 y
Vaca va a ser hermana a $30.900). CAMBIO: 230 líneas = 196 "Cambio de precio" (194 suben, mediana +4,4%; 2 bajan a
$12.000: 60 Inventos y Guerras de influencia), 33 "Promo Nov-Dic 2026" a $12.000, 1 "Venta en firme" (El espejo
opaco $16.000 → $25.000). LP Argentina (844, 4 repetidos) coincide con el resultado; le faltaban a la base 2 de
$1.100 y $790 sin stock (589472 y 589489, agregados al final). Resultado 1.566. La LP Argentina tiene la columna
"Novedad/Cambio de precio" con marcas que ya estaban aplicadas en la base (las 9 novedades, 14 promo a $18.900).
**Diciembre 2026** (`historial/2026-11/lp_diciembre/`, `lp_diciembre.py`, 20/11): base `LP_NOVIEMBRE_CON_NOVEDADES_DIC_26` (1.574 = los 1.566 de nov + las 8 novedades dic 754497-754504, intercaladas por orden alfabético). CAMBIO: 2 líneas (Benjamín y Renata a $20.900), ya aplicadas en la base. LP Argentina (816, 4 repetidos) toda en la base; único precio distinto: **El espejo opaco 678137** (LP Arg $16.000) → Franco: **queda en $25.000**. Resultado idéntico a la base.
**Rehecha el 27/11 (suba ~10% por el dólar)** sobre la del 20/11 (`lp_diciembre_v2.py`; la anterior quedó como `…_v20-11_REEMPLAZADA.xlsx`): CAMBIO de 580 líneas (579 cambio de precio + Mantos venta en firme 96.900→106.600), suba promedio +10,07%, ningún saldado cambia. **Errores del CAMBIO corregidos (Franco 27/11)**: Amarantia 747595, Aventureras 753349 y Resetea ed. aniversario 705123 venían a $3.800 → **$38.000**; Voy a compartir TD 704437 venía a $29.200 (precio rústica) → **$34.000** como los demás "Voy a" TD. Vacas TD viejas (649061, 679580, 689236) a $35.000 como las actuales. 7 novedades dic con el precio de la LP Argentina (+10%), **Cuaderno del despeinado 754497 queda en $34.500**. **El espejo opaco 678137 baja a $16.000** (distribución; reemplaza el "queda en 25.000" del 20/11). 588 precios cambian; la LP Argentina coincide salvo las 4 corregidas. Con stock y sin suba: Trump y la caída de los Clinton (1.837), Agenda Grand Splendid (1.780, no está en la LP Arg), Un amor al alba (80). **60 Inventos 683963 y Guerras de influencia 700537 son libros que van en los Sorpresa → quedan a $12.000** (el CAMBIO dic los subía a 13.200; Franco los corrigió en el sistema el 02/12 y se ajustó el PARA_SUBIR del repo). Los 4 Carpinchos (732721/22, 745993/94), también de 12.000, quedaron a 13.200. **Ojo en cada LP: revisar saldados ($300+) y precios con un cero de menos.**
Pista para detectar novedades: los IDs de la LP que el SII todavía no tiene
son las del mes que viene; las del mes en curso ya tienen stock en el SII.

**Liquidaciones Ajamil 21653 (Boutique Sur), mails de Egisti del 06/11/2026** ("SOLO BAJA LP OCTUBRE", venta 07/10 a
04/11, baja de consignación sin envío): vienen como .msg **sin adjunto, la tabla está en el cuerpo** (se lee con olefile;
extract-msg no instala). Una planilla SILOMA por sucursal, etiqueta `LIQUIDACIONOCTUBRE`: Calafate PB 28326 30 líneas 39 u,
Madryn PB 28328 41/71, Trelew PB 28327 23/27, Ushuaia PB 28325 17/18 (cuadran con "Cantidad de ejemplares"). El Príncipe
viene con `9789500286769` y Cód. `A1862R` (código del cliente) → 9789500286763. `historial/2026-11/liquidaciones_ajamil_21653/`.

**Liquidaciones Estación Libro 21195 (Egisti, 06/11/2026, venta 05/10 a 31/10, "SOLO BAJA LP OCTUBRE")**: 9 mails .msg,
mismo formato que Ajamil (tabla en el cuerpo). 9 planillas SILOMA + zip, `LIQUIDACIONOCTUBRE`, **226 líneas, 292 u**: Pilar PB
74702 32/38, Nordelta 74703 71/112, San Fernando 74704 30/31, Urquiza 74705 21/27, Adrogué 74706 36/44, Naesqui 74707 8/8,
Talar Pacheco 74708 5/6, Lomas San Isidro 74709 18/21, Tigre 74710 5/5. En Pilar una fila venía partida (ISBN en una línea, el
resto en la siguiente): `leer_mail.py` ahora las une. **COLLIVADINO** (Tigre, 9789500259378) no está en el SII pero sí en la
LP (ID 439030, $77.500): va igual. Los Cód. `A…R`/`A…E` son del cliente. `historial/2026-11/liquidaciones_estacion_libro_21195/`.
**Estación Libro 21195 noviembre (11/12, 9 .msg "Fwd: Venta noviembre…", venta 01-30/11, sólo facturar)**: leídos con `liquidaciones_ajamil_21653/leer_mail.py`, los 9 cuadran con "Cantidad de ejemplares" y todos los ISBN están en el SII 11/12, sin correcciones: Naesqui PB 75051 7/7, Urquiza 75052 13/13, Tigre 75053 16/16, San Fernando 75054 12/12, Talar Pacheco 75055 12 líneas/13 u, Nordelta 75056 58/78, Adrogué 75057 35/44, Lomas San Isidro ("Las lomas SI") 75058 11/11, Pilar 75059 27/32 = **191 líneas, 226 u**, `LIQUIDACIONNOVIEMBRE`. 9 SILOMA + zip en `historial/2026-12/estacion_libro_21195_noviembre/`.

**Etiquetas SILOMA**: liquidación general = `LIQUIDACIONOCTUBRE`; Librería del Palacio PB 11729 (venta 01-15/11) = **`LIQUIDACIONNOVIEMBRE FERIA`** (Franco 20/11, con espacio); **promo Bapro = `LIQPROMOBAPRO OCTUBRE`** (Franco, 17/11; el 11/12 aclaró que el espacio era solo visual: va **sin espacio**, `LIQPROMOBAPRONOVIEMBRE`). Rayuela La Plata 21138 (17/11): general 17 líneas 19 u, Bapro 18 líneas 23 u
(`historial/2026-11/rayuela_la_plata_21138/`).
**Bookin Haedo = Leticia Anabel Ibarra Méndez 23964 (Egisti, "Bookin Libros")**: PB 1468 (venta 31/10-30/11, facturar baja + enviar reposición):
43 líneas, 64 u, etiqueta **`LIQUIDACIONNOVIEMBRE`** (supuesta por el período; confirmar). `historial/2026-12/bookin_haedo_23964/`.
**Centro Cultural Cabildo SRL 22206 (Rodríguez, Jesús María)**: "LIQUIDACION ATENEO- NOVIEMBRE" (.xls de PHPExcel, hoja Cuenta Corriente: Codigo/Detalle/CONSG/VENTAS) → normalizada a .xlsx + SILOMA `LIQUIDACIONNOVIEMBRE` con la columna VENTAS: 15 líneas, 18 u (= total informado), todos los ISBN en el SII 27/11. No confundir con Alfredo Naum 21075 "Cabildo libros" (misma ciudad). `historial/2026-12/cabildo_22206/`.
**Salgado 22074 (Quimhue Libros, Gral. Roca, Houndakjian)**, 02/12: SILOMA armado a mano con **A = cantidad y B = ISBN** (invertidas) → SILOMA tiraba "El Articulo no tiene lista de precio" en todas las líneas (leía el 1 como artículo). Corregido: 5 líneas x1, `LIQUIDACIONNOVIEMBRE`. **Ante ese error, mirar primero el orden de las columnas.** `historial/2026-12/salgado_22074/`.
**liq_cons 18349 (Grupo ILHSA, 02/12)**: el BIFF2 de siempre → .xlsx con `arreglar_planilla.py` (36 filas, idéntico al origen). Columnas ccodigobarra/cdescripcion/cautor/ccatalogo/cisbn/ncantidad/npreciocompra: 35 líneas, 42 u, $792.000; los 35 ISBN en el SII 27/11 y npreciocompra = 66% del PVP de noviembre en todos. ccatalogo es el código del cliente (trae el ID nuestro casi siempre): en Cuentos cortos para soñar 3 (9789500211178, ID 678281) dice 692882 = tomo 5. `historial/2026-12/liq_cons_18349/`.
**Sucursal Thames PB 24155 (02/12, venta 03/11-01/12, "sólo facturar, no enviar")**: mismo formato de mail que Bookin; 15 líneas, 21 u (= ejemplares del mail), todos en el SII 27/11, `LIQUIDACIONNOVIEMBRE`. Cliente probable **Soho Libros / Libros del Pasaje 11110 (Fucito, Thames 1762)**, único librero en Thames en el maestro 23/11: a confirmar. `historial/2026-12/thames_pb24155/`.
**Sucursal Lema PB 1311 (04/12, venta 04/11-02/12, baja de consignación sin envío)**: mismo formato; 8 líneas, 8 u (= mail), todos en el SII 03/12, `LIQUIDACIONNOVIEMBRE`. Cliente sin confirmar: en el maestro hay Lema Libros SRL 20634 (Rodríguez, Río Cuarto) y Casa Lema SA 21968 (Gerencia Comercial, Quilmes); "Thames" y "Lema" pueden ser sucursales de una misma cadena. `historial/2026-12/lema_pb1311/`.
**Sucursal "Local Grande" PB 16371 (04/12, "Origen: faltante de consignación", sólo facturar)**: 29 líneas / 31 u en el mail; van **25 líneas, 27 u** (todas en el SII 03/12). Afuera 4 que no están en el SII ni en la LP Argentina: 2 de otras editoriales (Bellas amistades, Silver Dolphin 9786076183243; Superauto, Panamericana 9789587666878) y 2 Ateneo viejos (Introducción a la publicidad 950-02-6273-8 → 9789500262736, Cód. A0890R; Martha Argerich 9789500205917). ISBN con guiones/ISBN-10 resueltos (Doc en casa, El Príncipe). Etiqueta `LIQUIDACIONNOVIEMBRE` (Franco: se trabaja a mes vencido); cliente sin confirmar. `historial/2026-12/local_grande_pb16371/`.
**Rondina 22106 ("La Recova", Rondina Guadalupe y Sebastián SH, Castelar, Egisti), 04/12**: `VTAS_22106_RONDINA_GUADALUPE.xlsx` (hoja ATENEO: Codigo/TITULO/Cant.Venta Terceros); **las filas en amarillo son Bapro** (Franco). Dos SILOMA: general 5 líneas 5 u `LIQUIDACIONNOVIEMBRE`; Bapro 4 líneas 4 u `LIQPROMOBAPRO NOVIEMBRE` (mismo formato que la de octubre, mes vencido). Todos en el SII 03/12 (el Tarot 9788466244893 es el ID 740169). No confundir con Raúl Enrique Rondina 21628 "La Cueva". `historial/2026-12/rondina_22106/`.
**"LIBRERIA Kier" PB 21320 (09/12, venta 01/11-06/12, baja de consignación sin envío)**: 10 líneas, 11 u (= mail), todos en el SII 04/12; los Cód. del mail son nuestros IDs y coinciden. `LIQUIDACIONNOVIEMBRE`. Cliente: **Editorial Kier SACIFI 10073 (Fucito, Santa Fe 1260)**; la 11317 KI SA está de baja (10/09/24). Resetea viene con el ISBN viejo 9789500212687 (ID 693797). `historial/2026-12/kier_pb21320/`.
**Librería del Palacio PB 11755 (09/12, venta 01/11-30/11, baja de consignación sin envío)**: 7 líneas, 19 u (= mail; Cuentos cortos para soñar x11), todos en el SII 04/12, El Príncipe 950-02-8676-9 → 9789500286763. Etiqueta `LIQUIDACIONNOVIEMBRE` (la PB 11729 del 20/11 era 01-15/11 con `LIQUIDACIONNOVIEMBRE FERIA`). **Ojo: el período se superpone con la PB 11729 (01-15/11)**; 3 títulos están en las dos (Cuentos cortos para soñar, Diccionario esp-ing, Meditaciones): confirmar que no se factura dos veces (si la 11729 era solo la feria, está bien). `historial/2026-12/libreria_del_palacio_pb11755/`.
**Sucursal "Casa Central" PB 4520 (09/12, venta 05/11-06/12)**: mismo formato de mail que Thames/Lema/Local Grande; 43 líneas, 56 u (= mail), todos en el SII 04/12, `LIQUIDACIONNOVIEMBRE`. El Príncipe 9500286769 → 9789500286763; los Cód. de 6 dígitos son del cliente (no son nuestros IDs). Biopausia 9789500218207 = 2da ed. TD (751239). Cliente sin confirmar (¿misma cadena que Thames, Lema y Local Grande?). `historial/2026-12/casa_central_pb4520/`.
**El Mundo del Libro SRL 20192 (Rodríguez, Córdoba, Obispo Trejo 4), sucursal "1 Mundo del Libro" PB 22477 (09/12, sólo facturar)**: el mail trae la cuenta. 56 líneas, 66 u (= mail), todos en el SII 09/12 08:26, `LIQUIDACIONNOVIEMBRE`. El Príncipe 9500286769 → 9789500286763; Cód. "40" en Cuentos de amor propio TD y Preguntón Argentina = código del cliente. Mismo formato de mail que Thames/Lema/Local Grande/Casa Central: **es el formato de un sistema de librerías, no una sola cadena**. `historial/2026-12/mundo_del_libro_20192_pb22477/`.
**Casa Rosario SRL 20466 (Sálice, Mendoza), reclamo 09/12**: la declaración de octubre (`20466_CASA_ROSARIO.xlsx`, hoja PROCESADO = SILOMA `LIQUIDACIONOCTUBRE`) es 47 líneas, 77 u; esa factura ya está pagada. El cliente desconoce la **factura 0770-23921** (11/11/2026 17:37, LP 4902, nota LIQUIDACIONOCTUBRE, 13 títulos, 15 u, $178.550 al 50%): solo 5 de sus 13 títulos están en la declaración y 8 no (Arte de la guerra, Benjamín, Metamorfosis, Mira y descubre cuerpo humano, Pequeños pasos, Teo y Ana seres fantásticos x2, The boy who survived Auschwitz, Vive tu ascendente). No sale de ningún SILOMA del repo: probablemente la liquidación de otro cliente cargada con la cuenta 20466. Sugerido: NC por el total y buscar en el sistema de qué pedido salió para facturársela a quien corresponde. `historial/2026-12/casa_rosario_20466/`.
**ref_cons 32461 (Zivals, "el roto de todos los meses", 09/12)**: mismo BIFF2 que los liq_cons → .xlsx con `arreglar_planilla.py` (29 filas, idéntico al origen). 28 líneas, 51 u, $987.900 (npreciocompra); los 28 ISBN en el SII 09/12. ccatalogo vacío en 5 y Cuentos cortos para soñar 3 vuelve con 692882 (tomo 5; el ID es 678281). Aprendo a leer las sílabas x2 con disponible 0. `historial/2026-12/ref_cons_32461/`.
**Sucursal "Av. Córdoba 960" PB 7949 (09/12, sólo facturar)**: = **Las Mil y Una Hojas SRL 10809 (Fucito)**, única cuenta con esa dirección en el maestro 23/11 (seq 7 ENTR; la 5 INHA). 4 líneas, 16 u (= mail; Nuevo diccionario escolar x13), todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. `historial/2026-12/cordoba960_pb7949/`.
**Ajamil 21653 Ushuaia PB 28523 (09/12, venta 05/11-02/12, sólo facturar)**: 18 líneas, 22 u (= mail), todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. El Príncipe 9789500286769 / A1862R → 9789500286763 (como en octubre). `historial/2026-12/ajamil_21653_ushuaia_pb28523/`.
**Ajamil 21653 Calafate PB 28524 (mail de Egisti 04/12, "SOLO BAJA LP NOVIEMBRE", venta 05/11-02/12)**: 29 líneas, 42 u (= mail), todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. El Príncipe 9789500286769/A1862R → 9789500286763 (x3); Vaca se empaca vino con guiones 978-950021411-7 → 9789500214117 (2da ed. TR). `historial/2026-12/ajamil_21653_calafate_pb28524/`.
**Ajamil 21653 Trelew PB 28525 (04/12, SOLO BAJA LP NOVIEMBRE, venta 05/11-02/12)**: 10 líneas, 11 u (= mail), todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. `historial/2026-12/ajamil_21653_trelew_pb28525/`.
**Ajamil 21653 Madryn PB 28526 (04/12, SOLO BAJA LP NOVIEMBRE, venta 05/11-02/12)**: 24 líneas, 30 u (= mail), todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. "La vaca se empaca (Nuevo)" viene con 9789500213073 (ID 699700, "VACA SE EMPACA, LA", la edición anterior), no con la 2da ed. TR 9789500214117: va como lo declaró el cliente (avisado). Con esto están las 4 sucursales de Ajamil de noviembre (Ushuaia 22, Calafate 42, Trelew 11, Madryn 30 = 105 u).
**Sucursal "Maure" PB 13464 (09/12, venta 01-30/11, sólo facturar)**: 8 líneas, 8 u (= mail), todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. El Príncipe 9789500286769 → 9789500286763. Cliente: **Paradigma Libros, Maure 1786 (Fucito)**, con dos cuentas activas en el maestro 23/11: **11387 Paradigma Libros SRL** (ENTR seq 2) y 10060 Clara Mónica Kleinerman (ENTR seq 1) → a confirmar cuál. `historial/2026-12/maure_pb13464/`.
**Sucursal "Hernandez 1436" PB 67843 (09/12, "Origen: faltante de consignación", sólo facturar)**: 20 líneas, 24 u (= mail), todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. Los Cód. de 6 dígitos coinciden con nuestros IDs; los de 10 son el ISBN sin 978. **Ninguna dirección "Hernandez 1436" en el maestro 23/11**: cliente sin identificar. `historial/2026-12/hernandez1436_pb67843/`.
**Gatti, Andrea Myriam Lorena — sucursal Equis, pedido 3978 (PDF `baja_elateneo_112026.pdf`, 09/12, venta 06/11-03/12)**: PDF de su sistema (CODIGO/TITULO/AUTOR/EDITORIAL/STOCK/FIRME/CONSIG/BAJA) → Excel con `baja_pdf_a_excel.py` + SILOMA `LIQUIDACIONNOVIEMBRE`: **66 renglones, 307 u** (= total del PDF), todos en el SII 09/12. Dos códigos venían como nuestro ID: 576586 = Historia de Belgrano 9789500207850, 516660 = Historia de San Martín 9789500263634. Cuenta probable **Gatti 11368 (Fucito)** (la del DirEnt NO USAR de diciembre). `historial/2026-12/gatti_equis_pedido3978/`.
**Sucursal "GARAY" PB 7045 (09/12, "Sres. GRUPO ILHSA SA", sólo facturar)**: 155 líneas, 344 u (= mail), sin ISBN repetidos, todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. Cliente probable **Queleer SA 11325 (Fucito)**: Av. Garay 2520 es su FACT (seq 1) y ENTR (seq 2) en el maestro 23/11; ninguna otra cuenta librera en Garay. Varias Vacas vienen en las dos ediciones (TD y TR) por separado, como las declaró el cliente. `historial/2026-12/garay_pb7045/`.
**Melómanos SRL 21785 ("Librerías El Atril", Morón, Egisti), PB 18274 (mail de Egisti 11/12, "LIQUIDAC. VTAS … BAJA + REPO LP NOVIEMBRE")**: la cuenta viene en el mail y coincide con el maestro 23/11 (ENTR seq 1 Saavedra 382 = depósito del mail). 95 líneas, 120 u (= mail), sin ISBN repetidos, todos en el SII 09/12, `LIQUIDACIONNOVIEMBRE`. Cód. A3214R/A3212R = del cliente. Es baja + reposición: con disponible 0 Aprendo a leer letras y sílabas, Arte de la guerra x3, Enciclopedia de dinosaurios, Libro mágico de los niños valientes, Metamorfosis x2, Rozas; El Príncipe x5 con 1 disponible. Tres Principitos distintos (617598, 679310, 748670) y dos Vaca no se calla (TR 707948 y 743235), como los declaró. `historial/2026-12/melomanos_21785_pb18274/`.
**Battellini Horacio Marcelo 20568 ("Boutique del Libro", Egisti), sucursal Boutique Martínez PB 12177 (mail de Egisti 11/12, "BAJA + REPO LP NOVIEMBRE"; el mail del cliente dice "sólo facturar, no enviar", venta 10/11-09/12)**: 32 líneas, 37 u (= mail), todos en el SII 11/12 07:01, `LIQUIDACIONNOVIEMBRE`. El Príncipe 9789500286769/A1862R → 9789500286763 (1 disponible). En el maestro 23/11: ENTR seq 1 Arenales 2048 San Isidro, FACT O'Higgins 3311 Martínez. `historial/2026-12/battellini_20568_pb12177/`.
Battellini PB 12177: SILOMA rechazó **Soltar para ser feliz 9789500211116 x2** con "Stock Informado > al Stock Consignado" (declaró más que su saldo en consignación).
**Cippitelli María Alejandra 22331 ("Pasen y Lean", Del Viso, Egisti), 11/12**: `VTAS_22331_CIPPITELLI_A..pdf` = la sábana de diciembre exportada de Google Sheets (cuenta, cliente, ISBN, título, SALDO, PVP y columna **RENDICIÓN**, sin encabezados salvo ese). Convertida a Excel con `sabana_pdf_a_excel.py` (columnas por posición x; ojo: "FORMULA 1" tiene un 1 en el título): **262 títulos, saldo 797 u**; solo **9 líneas con rendición, 9 u** → SILOMA `LIQUIDACIONNOVIEMBRE` (todos en el SII 11/12; Stickers Granja con disponible 0). `historial/2026-12/cippitelli_22331/`.

**Eterna Cadencia SRL 11146 (Fucito, Heredia 1069 CABA), sucursal "Eterna Cadencia" PB 21194 (14/12, venta 01-30/11, sólo facturar)**: 13 líneas, 14 u (= mail), todos en el SII 11/12, `LIQUIDACIONNOVIEMBRE`. Cuenta por nombre en el maestro 23/11 (ENTR seq 1, FACT seq 2). Los Cód. que trae (741981, 741701, 753352) son nuestros IDs. Martín Fierro = ed. bilingüe 737013 y Vaca en su hamaca = la edición 699699 (no la 2 ed. 714679), como los declaró. Stickers dinosaurios con 24 disponibles. `historial/2026-12/eterna_cadencia_pb21194/`.
**FC B 0770-00040895 Jorge Gerardo Bohm 21311 ("Libros Bohm Pinamar", Martirena, 45%), 14/12**: PDF → Excel con `ateneo/factura_pdf_a_excel.py`
(genérico para facturas del sistema: cabecera + renglones; controla descuento, importe y TOTAL). 23 títulos, 29 u, bruto $902.000, dto 45%
$405.900, **total $496.100** (cuadra). Todos los precios = **LP de noviembre** (la de diciembre está ~10% más arriba): liquidación a mes
vencido. `historial/2026-12/bohm_21311_fc_40895/`.
**Liquidaciones pendientes al 11/12 (`LIQUIDACIONES_PENDIENTES_AL_11122026.xls`, en realidad .xlsx; hoja "Resultado 1": VENDEDOR/CUENTA/NOMBRE/SUCURSAL/ULT_LIQUIDACION dd-MON-yy/UNIDADESFAC/MONTOFAC/STOCKCONSIG/VALORIZADO)**: 112 cuentas. Franco: sacar Venta Cuentas Directas (9) y Editorial El Ateneo (3); también quedaron afuera Editorial Contado (1) y GERENCIA COMERCIAL (1) por no ser vendedores (hoja Excluidas). **98 cuentas de 6 vendedores, 76.239 u, $1.333,7 M**; **Rodríguez no tiene ninguna fila**. UNIDADESFAC/MONTOFAC vienen en 0 en todas. 5 de Martirena sin liquidación nunca (altas nuevas 24153-24157), 23 con más de 60 días. `historial/2026-12/liquidaciones_pendientes_11-12/normalizar_pendientes.py`.

### Carga SILOMA
**Etiqueta = mes vencido** (Franco 04/12): todo lo que se factura en diciembre va como `LIQUIDACIONNOVIEMBRE`, aunque sea un faltante sin período de venta.
Hoja `Hoja1`, datos desde la **fila 6** (filas 1-5 vacías).
Columna 1 = ISBN como entero con formato de número `0`; columna 2 = cantidad;
columna 3 = etiqueta de liquidación (ej. `LIQUIDACIONJULIO`).
**El sistema no lee las líneas negativas.**
**Macro de Franco `Procesar_Liquidacion_General`** (PERSONAL.xlsm, Ctrl+Shift+R; copia en `ateneo/macros/`): desde la hoja activa busca encabezados ISBN/cantidad en las filas 1-10 y escribe PROCESADO (y PROCESADOBAPRO) desde la fila 6 con `LIQUIDACION`+mes anterior. Code review 11/12: el encabezado lo engañan los bloques de reporte (Cabildo: "Codigo  :" en A3 y "LIQUIDACION…" en B1 → 0 filas), toma CODIGO antes que ISBN, "VENTA" agarra columnas de precio y suma dos columnas de cantidad, no convierte ISBN-10 ni valida el verificador, un `#N/A` corta todo con error 13, y el concepto Bapro sale sin espacio (`LIQPROMOBAPRONOVIEMBRE`). **Franco (11/12): Bapro va SIN espacio** (el espacio de octubre era solo para que se lea mejor) → de ahora en más `LIQPROMOBAPRONOVIEMBRE`. **Versión corregida** `ateneo/macros/Liquidacion_corregido.bas` (módulo "Liquidacion", cp1252/CRLF; reemplaza a Módulo1): encabezado = primera fila con ISBN y cantidad juntos (ISBN/EAN antes que CODIGO; "Codigo  :" con dos puntos no cuenta), excluye columnas de precio/stock/saldo/entregada/fecha, si hay dos de cantidad pregunta (no suma), ISBN-10 → 13 y verificador corregido (lista en el mensaje), `#N/A` se omite y se informa, total de unidades en el mensaje, limpia un PROCESADOBAPRO viejo, respeta el modo de cálculo. Detección probada en Python con Cabildo, Casa Rosario, liq_cons 18349, ref_cons 32461 y Gatti: todas OK. No se pudo correr VBA acá. **Fix 15/12**: una planilla con **solo** la columna "VENTAS BAPRO" (Fiori 21059, sábana + VENTAS BAPRO en J) daba "Encabezados no encontrados": la BAPRO no contaba como cantidad y el fallback descartaba la última columna por ser la BAPRO. Ahora ISBN + solo BAPRO se acepta y todo va a PROCESADOBAPRO (`LIQPROMOBAPRO`+mes); PROCESADO queda vacío y se activa la hoja BAPRO.

## SII — trampas del export

- **Trae una fila de totales al pie**, sin ID ni título. Hay que excluirla
  antes de sumar cualquier columna: sumando todo, el disponible del depósito
  al 22/09/2026 daba 1.268.404 en vez de 634.202. Usarla como cuadre:
  DEPOSITO y DISPONIBLE de la suma de artículos coinciden exacto con esa fila.
  La columna CADENA **no** cuadra contra ella (179.837 vs 194.382), así que
  para stock en locales se suman las columnas de sucursal activas.
- Hay filas con ISBN-10 terminado en X (texto, no número). Al convertir el
  ISBN a número quedan en NaN; hoy todas tienen stock cero.
- `DISPONIBLE` no es `DEPOSITO − FALLADOS − EMPENIADOS`: esa cuenta cierra
  solo en un tercio de los artículos. El depósito puede tener stock físico
  que no figura como disponible (Stickers Dinosaurios: 28 físicos, 2
  disponibles). Para reponer, mirar siempre `DISPONIBLE`.

## Catálogo

- **"TR" = tapa Rústica (blanda), NO tapa dura.** Verificado por precio: TR y
  RUSTICA comparten tramo ($24.500 en agosto, $25.500 en septiembre), mientras
  que los títulos sin marca van a $29.900 / $30.900.
- Los códigos de 10 dígitos que arrancan en `950` suelen ser el ISBN-13 sin el
  prefijo `978`, pero **no siempre**: algunos son ISBN-10 viejos de verdad y
  ahí hay que descartar el dígito verificador y recalcularlo. Validar siempre
  el dígito verificador antes de dar por bueno un ISBN.

## Entorno (contenedor en la nube)

- **Para ver un Excel renderizado**: `apt-get install -y libreoffice-calc` (viene
  solo el núcleo y sin él no abre ningún xlsx), después
  `soffice -env:UserInstallation=file://$PWD/_lohome --headless --convert-to pdf archivo.xlsx`
  y `pypdfium2` para pasar la página a PNG. En LibreOffice falta Calibri, así que
  la letra sale distinta, y los miles aparecen con coma.
- Si pdfplumber falla con `_cffi_backend`: `pip install --force-reinstall --no-cache-dir cffi`.
- **No se pueden transcribir audios**: desde el 02/11 hay ffmpeg, pero no whisper, y aunque el paquete se baja de
  PyPI, los modelos no (la red bloquea openaipublic.azureedge.net y huggingface.co, 403). Pedirle a Franco el texto.
- `/design` (Claude Design) solo lo puede lanzar Franco. No edita Excel: arma
  láminas que se exportan a PDF o PNG.
- El scratchpad se borra. Lo que tenga que sobrevivir va al repo.
- Python sobre archivos subidos: correr con `python3 -P` desde otra carpeta.
  `-I` no sirve porque deja afuera `~/.local`, donde está dateutil, y pandas
  no importa. Para pasar PDF a PNG hacen falta `pip install pypdfium2 pillow`.
- **Cuando se reinicia el contenedor, la rama local vuelve al commit inicial**
  (le faltan el `CLAUDE.md` y `ateneo/`). Al arrancar hay que hacer
  `git fetch origin claude/buscar-isbn-d6x9cp` y
  `git merge --ff-only origin/claude/buscar-isbn-d6x9cp`, y reinstalar
  `python3 -m pip install pandas openpyxl xlrd python-calamine` (con `pip` a secas se instala en otro Python).
- Antes de afirmar si algo se pusheó o no, mirar `git status -sb` / el remoto.
  El 25/09 un push que se dio por no hecho sí había salido.

## Repos por sucursal (14 y 15/10/2026)

Planilla "Ranking de Ventas" con un bloque por sucursal (nombre en C, encabezado
Orden/Ventas/Título/ISBN/Stock): **enviar la cantidad exacta de "Ventas", un
PAEC por sucursal** (`reposicion_{SUC}.csv`). Decisiones de Franco: **sacar los
Libros Sorpresa** (van con otro tipo de pedido y el refuerzo todavía no llegó
entero) y **cargar igual los sin stock** (marcados en el TXT). Validar el mapeo
de nombres cruzando la columna Stock contra el SII. Scripts y archivos en
`historial/2026-10/reposicion_14-10/` y `reposicion_15-10/`.
- 14/10: 11 sucursales, 387 líneas, 3.105 u; PAEC 25-88251 a 25-88261.
- 20/10: 9 sucursales, 314 líneas, 1.931 u; PAEC 25-88410 a 25-88418.
- 21/10: **regla nueva en la planilla**: puestos 1-10 = Ventas exactas; 11-40 = completar a 10 con el
  Stock de la planilla (Franco: lo que está en camino no se descuenta). 7 sucursales, 158 líneas, 1.192 u;
  PAEC 25-88427 a 25-88433 (Corrientes vino como "22 488429", es 25-88429).
- 22/10: misma regla. 6 sucursales (Villa Crespo, Remeros, Palermo Portal, Villa Urquiza, San Miguel,
  Mendoza Shopping), 131 líneas, 841 u; PAEC 25-88443 a 25-88448. Palermo Portal (local chico) quedó en 10
  por decisión de Franco.
- 27/10: misma regla. 11 sucursales del interior (Mendoza Centro, Paraná, Bahía Blanca = BAHIA BLANCA SHOPPING,
  Ateneo Tucumán, Río Cuarto, Jujuy, San Luis, Resistencia, Trelew, Salta Centro, Bendú), 278 líneas, 1.888 u;
  primero sin SII (`repo2710_out.py … -`, nombre mapeado con `repo2710_map.py`) y después con el **SII 27/10 07:01**
  (mapeo por Stock 98-100%, CSV sin cambios): **435 u sin disponible en 14 títulos** (Gatito 72, Rozas 57, El Príncipe 54,
  Stickers Dinosaurios 44, Bonaparte 41, Imperfectos 35, Stickers Granja 34, Dino 27…); no alcanza: Bitácora
  astrológica (33 pedidas, 13 disp.), Teo y Ana (10/3), Hedy (6/3). Trelew y Bahía Blanca Shopping (locales chicos) quedaron en 10, como Palermo el 22/10.
  PAEC 25-88496 a 25-88507 (el 88505 era otro pedido, confirmado por Franco 28/10), cargados en la planilla de Yamina.
  `historial/2026-10/reposicion_27-10/`.
- **12/11 (Grupo 1)**: la planilla cambió la regla: **puestos 11-40 = completar a 20** (antes a 10); `repo1211_parse.py`
  lee el objetivo del encabezado. Franco pidió dejar afuera además **6 títulos que van dentro de los Sorpresa**
  (`excluir_extra_12-11.tsv`: Todo por volver a verte, La mediadora, La mujer poco probable, Mal de muchas, Claroscuro,
  Mujeres faro); de esos solo aparecía Claroscuro (Abasto, 14 u). 14 sucursales (Unicenter, Dot, Alto Palermo, Caballito,
  Florida 340, Avellaneda, Alto Rosario, Plaza Oeste, Nuevo Centro, Abasto, Tortugas, Ateneo Rosario, Paseo Alcorta,
  Patio Olmos), **390 líneas, 4.883 u**, SII 11/11 07:08 (cuadra DEPOSITO 628.631 / DISPONIBLE 616.443); 317 u sin
  disponible y otros 12 títulos que no alcanzan (Gatito 133 pedidas / 5 disp., Stickers Dinosaurios 126/3, Dino 110/5,
  Stickers Granja 100/2, Liderazgo 73/5, Tao 202/184…). `historial/2026-11/reposicion_12-11/`.
  **PAEC 25-88585 a 25-88599** (sin el 88589: Ateneo Rosario es 88590), cargados en la planilla de Yamina el 12/11.
- 15/10: 5 sucursales + **Sugerido Halloween** (13 títulos, a la derecha de la
  planilla, columnas I-M): completar a 10, chicos a 3, sin Juramento, con
  Grand Splendid y Devoto. Todo junto, un PAEC por sucursal (61). Halloween =
  objetivo − (stock SII 15/10 + repo 14/10 en camino + repo 15/10). 637 líneas,
  3.742 u (repo 1.399 + Halloween 2.343).

## Religiosos visita del Papa (28/10/2026, un solo PAEC)

Exhibición de noviembre: 5 títulos (Volver a creer, Biblia de los niños, Virgen de Luján madre de todos y su versión (P),
100 historias de la Biblia). Completar a 10; a 5 Patio Bullrich, Bahía Blanca Shopping, Trelew, Ezeiza y Palermo Portal;
sin Juramento; con Grand Splendid y Devoto (61 locales). Primero con el SII 27/10 (1.544 u) y rehecho con el **SII 28/10
07:00** (cuadra DEPOSITO 624.602 y DISPONIBLE 615.656): **1.523 u** (Virgen 495 y 491, 100 historias 283, Biblia 229,
Volver a creer 25), 11 líneas cambian (entró stock en Tucumán Portal, Aeroparque, Palmas). Sin descontar lo que está en
camino (repo 27/10 lleva 20 u de estos títulos). Todo con disponible. PAEC único + TXT por título + TXT por sucursal. `historial/2026-10/religiosos_papa_28-10/` (`religiosos.py`).
**PAEC 25-88514** (uno solo), cargado en la planilla de Yamina el 28/10: una fila por sucursal (61) con sus unidades.

## Refuerzo fiestas (24/11/2026, un solo PAEC, rótulo "Refuerzos fiestas")

Planilla `REfu_navidad.xlsx` (hoja "Para navidad"): marca por título en L (a 10), M (a 20), N (a 5) u O ("Completar a 30/40"); 189 títulos, ninguna fila oculta con marca. Van todas las librerías salvo Grand Splendid, Unicenter, Bahía Blanca Shopping, Ezeiza, Patio Bullrich, Patio Olmos, Paseo Alcorta, Palermo Portal, Ushuaia y Trelew (52 locales, con Juramento y Devoto). El mail decía "Refuerzos fiestas" y el Excel "Refuerzo navideño": Franco eligió **"Refuerzos fiestas"**. SII 24/11 07:02 (cuadra DEPOSITO 622.877 / DISPONIBLE 612.785): **186 títulos, 52 locales, 41.991 u** (AMBA 19.862, interior 22.129). 14 títulos piden más que el disponible (faltan 2.915 u; Supercuentos de gol y El arte de la guerra en 0): **se cargan igual, marcados con *** (Franco). `historial/2026-11/refuerzo_fiestas/` (`fiestas.py`).
**Rehecho el 26/11** con la planilla corregida (`REfu_navidad_26-11.xlsx`: 19 títulos de 20 a 10, 29 de 10 a 5, Tarot 20→10, salen los 4 Preguntón, "Completar a 30" pasa de Cuentos de amor propio TD a la 2da edición) y el **SII 26/11 07:02** (cuadra DEPOSITO 623.484 / DISPONIBLE 615.575). **Dos PAEC: AMBA e interior** (Franco): `PAEC_REFUERZO_FIESTAS_AMBA.csv` (179 títulos, 25 locales, 13.852 u) e `_INTERIOR.csv` (177 títulos, 27 locales, 15.347 u) = **29.199 u**, 182 títulos; TXT por título uno por PAEC; TXT por sucursal y Word separados por PAEC (el interior arranca en página nueva; 37 páginas). 8 títulos piden más que el disponible sumando los dos PAEC (faltan 1.709 u), marcados con *. Cruce independiente desde planilla + SII: idéntico.

## Progresiones de venta (planilla de Franco, 02/11/2026: octubre)

Planilla `Progresiones_Cadena_*.xlsx`: hojas **Inf_Progresiones** (export "Inf Progresiones con fechas ing": libros,
música, juguetes, facturas, unidades y visitas por local, mes 24/25/26; Franco agrega el nro. de sucursal en B),
**2025** y **2026** (export "Ventas por sucursal y proveedor", Editorial El Ateneo 1044, cantidad en J), **Regiones**
(fórmulas: Editorial 25/26 y Libros 25/26 por local en las 4 regiones + Grand Splendid; J "Volumen esperado" = Editorial
del mes completo del año anterior; K = Libros Sorpresa del local, SUMIF sobre la hoja **Sorpresa** = Detalle Venta
Artículo de los Sorpresa; M = progresión sin Sorpresa; filas 75-83 superficie comparable = sin las bocas nuevas:
Villa Urquiza, Villa Crespo, Ushuaia, Bendú, San Miguel). Devoto (56), Editorial (4) y ferias no están en Regiones.
Script `historial/2026-11/progresiones_octubre/progresiones.py`. **La planilla la usa el jefe de Franco: no cambiar el
diseño** (formatos, rayado, celdas, etiquetas); sí completar datos y corregir fórmulas. Arreglos del 02/11: rangos cortos
('2026'!A2:J75 y Sorpresa!B2:B3040 cortaban datos), pies auxiliares de 2025/2026/Inf en las mismas celdas pero
apuntando a las filas nuevas de la Editorial (4) y las ferias, J75 tenía la Sorpresa fija (−2129) y K80-K83 restaban
la Sorpresa de toda la región (con bocas nuevas). Control: pie 2025 J80 = C90 de Regiones (21.040), pie 2026 J78 =
D90 + Devoto (26.315), Inf D77 = F90 (268.197).
**Octubre 2026** (exports del mes completo): Editorial total librerías 19.790 → 25.453 (+28,6%), comparable +22,5%;
Libros 253.127 → 297.363 (+17,5%), comparable +11,2%. Sin phantom: las bocas nuevas no traen 2025. Cuadre del export
2026: regiones + GS 25.453 + canales 666 + Devoto 196 + Editorial(4) 16.247 + ferias 248 = 42.810. **Sorpresa solo
01-22/10** (tablero, 3.162 u): falta el Detalle 01-31/10 para cerrar la columna K (con eso, comparable sin Sorpresa
daba +7,45%, va a bajar).

## Recomposición de fondo (19/10/2026, para el lunes antes de las 11)

Lista "Recomposición a uno" (516 filas, 514 títulos; GATITO TITO y RANA LILIANA
repetidos): **1 ejemplar a cada local que tiene 0** en el SII, excluyendo Ezeiza,
Patio Bullrich, Trelew, Devoto y Juramento (57 locales destino, Grand Splendid
incluido). **Fuera: los 29 títulos de la hoja "Libro sorpresa"** del Listado Final
Libro Sorpresa Octubre 2026 (son los libros que van dentro de los Sorpresa) y las
**38 filas ocultas** de la lista (filas 4-40 y 59: casi todas sin stock; Franco no
contestó, se sacaron y se listaron en `NO_VAN_filas_ocultas.txt`). SII 19/10:
307 títulos, 56 locales (Ateneo La Plata no necesitaba nada), 951 u, todo con
disponible. Se entregó en los dos formatos (PAEC único + TXT por título y por
sucursal, y CSV por sucursal). `historial/2026-10/recomposicion_19-10/`.

**Recomposición a uno 13/11/2026**: misma lista actualizada (459 visibles, mismas 38 ocultas, Gatito Tito y Rana Liliana
repetidos; al final suma las novedades de noviembre) con el SII 13/11 07:01 (cuadra DEPOSITO 627.539 / DISPONIBLE 616.457).
Mismas reglas del 19/10 (sin Ezeiza, Patio Bullrich, Trelew, Devoto, Juramento; sin ocultas) y además sin los 6 del 12/11
(salieron Mediadora, Claroscuro y Todo por volver a verte) y Líderes de hoy (lista de 29). Primero sin Devoto (813 u); Franco:
**Devoto sí va** → **293 títulos, 58 locales, 954 u** (Devoto 141), todo con disponible; pidió **un CSV por sucursal** (zip). **PAEC 25-88637 a 25-88696** (sin 88657 ni 88661), cargados en la planilla de
Yamina el 13/11 (58 filas, 954 u). `historial/2026-11/recomposicion_13-11/` (`recomp1311.py`).

## Planilla de seguimiento "Cadena Stock 26.27" (obligatoria, 20/10/2026)

Hoja **"Reposición x local"**: por grupo y sucursal, una fila por movimiento con
Concepto, Fecha, **Paec** y Cant. Unid. Franco/jefa: completarla con cada PAEC
"no es opcional, no queda para después". Estaba cargada hasta fines de agosto
(Repo 50 más vendidos Grupo 4). El 20/10 se agregaron 377 movimientos de sep-oct
(`historial/2026-10/cadena_stock/`, `movimientos.py` junta todo desde los archivos
de cada acción; `cargar_cadena.py` inserta debajo de cada sucursal). Nombres de la
hoja: QUILMES, REMEROS, BENDÚ, LOS GALLEGOS, MAR DEL PLATA SHOP (= Paseo Aldrey).
DEVOTO se agregó al final (no tiene grupo). PAEC de septiembre (mails a Yamina,
`paecs_septiembre.py`): Promo 2x1 25-87951…87990 por local, Día de la Madre
25-88006, Agenda + autores 25-88034, Repo 21-25 25-88085. Canales (mails con Damián Winnik, `canales_septiembre.py`):
01/09 25-87894 (31 u), 09/09 25-87940 (25 u), ranking 17/09 25-88029, 21/09
25-88068 (22 u) y 25-88083 (10 u); los del 01, 09 y 21/09 con las unidades pedidas
en el mail (`2026-09/canales_refuerzo_*.csv`). El 20/10 Franco pidió **sacar** lo que no cargó él: Devoto 05/10 (lo cargó otro) y
Canales 23/09, 09, 14 y 19/10 (no encuentra el PAEC); `sacar_sin_paec.py`.
Repo 20/10: 25-88410…88418 (9 locales, 1.931 u). **Al 20/10 sep-oct queda completo,
todas las filas con PAEC.**
Recomposición 19/10: 25-88348…88406 (56 locales; en el mail Ateneo Rosario decía
"22 88358", es 25-88358). "Achiques" (devoluciones RACH) solo trae junio.
**De ahora en más, cada acción nueva se carga en esta hoja.**
**21/10: Yamina exige usar SU archivo `Cadena. Stock 26.27.xlsx`** (en `cadena_stock/`), con la hoja
"Reposición x local" rediseñada: Sucursal | Fecha | Paec | Cant. Unid. (sin Concepto, sin títulos de grupo,
grupos separados por una fila vacía). **No cambiar el diseño ni agregar columnas.** Se le pasó todo el
historial (`historial_a_planilla_yamina.py`, 785 filas: un movimiento por fila, nombre solo en la primera,
filas insertadas con el formato de la sucursal; DEVOTO agregada al final). Las acciones nuevas se cargan con
`cargar_planilla_yamina.py` (agrega al final del bloque, no duplica fecha+unidades, completa el PAEC después,
no pisa un PAEC distinto). Nuestra versión con Concepto (`Cadena_Stock_26.27_ACTUALIZADO.xlsx`) queda de respaldo. Las repos con la
planilla "Ranking de Ventas" también sacan los 29 títulos de la lista
"Libro sorpresa" (20/10).

## Estado al 22/10/2026 (antes de compactar)

**Cómo arrancar una repo "Ranking de Ventas"** (regla vigente desde el 21/10, dice arriba de la planilla):
puestos 1-10 = Ventas exactas; 11-40 = completar a 10 con el Stock de la planilla; sin Libros Sorpresa
(EAN 290) ni los 29 títulos de la hoja "Libro sorpresa" de `ateneo/ref/Listado_Final_Libro_Sorpresa_Octubre_2026.xlsx`;
sin stock van igual marcados; un PAEC por sucursal. Scripts: `historial/2026-10/reposicion_22-10/repo2210_parse.py`
(planilla → blocks.pkl, solo columnas A-E), `repo2210_check.py SII config` (mapea el nombre por la columna Stock),
`repo2210_out.py BLOCKS SII config SALIDA excluir.xlsx 'SII dd/mm'` (CSV + DETALLE + TXT de PAEC `NOMBRE: `).
Después: `cadena_stock/cargar_planilla_yamina.py` con fecha + DETALLE (y con el TXT de PAEC cuando Franco los pasa).
El último SII que hubo fue el del **27/10 07:01** (no está en el repo: pedir uno nuevo si hace falta disponible).

Hecho del 20 al 22/10:
| Fecha | Qué | Dónde |
|---|---|---|
| 20/10 | Repo 9 suc. 1.931 u (PAEC 25-88410/18) y planilla Cadena Stock completa sep-oct | `reposicion_20-10/`, `cadena_stock/` |
| 21/10 | Repo 7 suc. 1.192 u (PAEC 25-88427/33); planilla de Yamina con historial completo | `reposicion_21-10/`, `cadena_stock/Cadena. Stock 26.27.xlsx` |
| 21/10 | Canales refuerzo 6 títulos 33 u (**PAEC pendiente**, cargar en el bloque CANALES de la planilla de Yamina) | `canales_refuerzo_21-10.csv` |
| 21/10 | Reimpresiones nov normalizadas (fecha, cantidad, ISBN, título) | `cuotas_noviembre/Reimpresiones_noviembre.xlsx` |
| 21/10 | Devoluciones importados: con movimientos reales (la sábana engaña); Cúspide liquida 51% | `devoluciones_importados_21-10/Devoluciones_candidatos_v2.xlsx` |
| 22/10 | Repo 6 suc. 841 u (PAEC 25-88443/48) | `reposicion_22-10/` |
| 22/10 | Cuotas de noviembre en las 10 grillas + Sobre ruedas en 0 a 51 cuentas de baja rotación | `cuotas_vendedores_noviembre/` |
| 22/10 | Sábanas Martirena/Navarro/Pablo/Rodríguez/Sálice solo con las 6 reimpresiones nov (Egisti y Fucito no) | `sabanas_reimpresiones_noviembre/` |

Pendientes al 22/10:
- PAEC de Canales 21/10 → planilla de Yamina.
- Toppano (22487, Sálice): Franco le pone a mano el 0 de Sobre ruedas (era la 24146 de la lista).
- Informe de Importados por cliente del 15/10: rehacer con movimientos (usó ENTREGADA/VENTA de la sábana).
- Libros Sorpresa: venta total los viernes 23 y 30/10.
- DEVOTO: 56 y apertura 22/10 confirmados (Detalle del 23/10). Falta el grupo.
- Libros Sorpresa: viernes 23/10 entregado (3.162 u al 22/10); falta el del 30/10.

## Estado al 07/10/2026

Hecho entre el 25/09 y el 07/10 (todo en `ateneo/historial/2026-10/`):

| Fecha | Qué | Resultado |
|---|---|---|
| 25/09 | Revisión A PROCESAR Sálice y Rodríguez | Sálice: celda vacía en Rayuela Salta (era el "No coinciden los tipos"); Rodríguez sin problemas |
| 30/09 | Cúspide A PROCESAR octubre (ORA-00001) | IDs repetidos en la grilla (Vaca en su hamaca 2 ed, Mitología) y Mis excavadoras sin ID |
| 01/10 | Ampliaciones Martirena para SILOMA | 39 clientes, 545 líneas, 1.201 u (`ampliaciones.py`) |
| 05/10 | Repo Libros Sorpresa a Devoto | 5 títulos x 8 |
| 07/10 | Tablero de Libros Sorpresa | ventas por local y día, stock y días de cobertura (`libros_sorpresa/`) |
| 07/10 | Refuerzo Sorpresa 195 de cada uno | 1.170 u, 59 locales, PAEC + TXT por título + TXT por sucursal |
| 05-07/10 | Liquidaciones "rotas" (liq_cons .xls BIFF2 y .ods) | pasadas a .xlsx con `arreglar_planilla.py` |

Herramientas en `ateneo/`: `refuerzo.py`, `isbn.py`, `pedido_cliente.py`,
`valida_novedades.py`, `ampliaciones.py`, `arreglar_planilla.py`; los scripts
de cada acción quedan junto a sus archivos en `historial/`.

Liquidaciones que llegan rotas (`arreglar_planilla.py`): el `liq_cons….xls`
de clientes es **BIFF2 (Excel 2.1) suelto**, no está dañado pero Excel lo
bloquea; el `Liquidacion-….ods` traía la hoja con salto de línea en el nombre
(>31 caracteres) y totales `oooc:=SUM(...)` sin valor. En los dos se copian
los datos tal cual y se cruzan los ISBN contra el SII.

Pendientes al 07/10:
- **Cargar el refuerzo Sorpresa** con el tipo de pedido de los códigos
  internos (con el de siempre rebota). Confirmar que entró.
- DEVOTO: confirmar el número (56?) cuando aparezca en un "Detalle Venta
  Artículo" o en "Ventas Agrupadas" con ventas; al 07/10 no figura.
- Sorpresa: Rosario Portal (29) y Salta Centro (27) tienen stock y no
  vendieron nada; preguntar si están exhibidos.
- Servicio de Novedades: confirmar si las cuotas van en último cliente +2
  (Rodríguez) o +3 (Sálice). Revisar los A PROCESAR de los demás vendedores
  con `valida_novedades.py`. Francisco Carranza (23771, Rodríguez) activo y
  fuera de la planilla: ¿a propósito? 24146 (Sálice) no estaba en el maestro
  del 21/09.
- LP ARGENTINA de octubre para cruzar contra la LP.
- Los de abajo (25/09) siguen abiertos.

## Estado al 25/09/2026

Acciones de septiembre (archivos cargados en `ateneo/historial/2026-09/`):

| Fecha | Acción | Títulos | Locales | Unidades |
|---|---|---|---|---|
| 11/09 | Promo 2x1 $28.500 | 11 | 33 | 255 |
| 15/09 | Día de la Madre (PAEC único, redondeo a 10) | 38 | 61 | 5.101 |
| 17/09 | Agenda + autores de octubre | 12 | 61 | 2.819 |
| 17/09 | Canales · ranking | 56 | — | 243 |
| 21/09 | Reposición 21 al 25 (6.201 vendidas → 4.004) | 170 | 20 | 4.004 |
| 23/09 | Canales · refuerzo (126 pedidas → 101) | 43 | — | 101 |

Total 12.523 u. y 247 títulos distintos. El faltante de depósito sumó 2.016
u.: el 76% está en PRINCIPITO, GATITO ¿POR QUE ESTAS ENOJADO?, SAGA DE LOS
ROMANOV y los dos STICKERS MAGICOS. Los Stickers no están agotados, sino en
la cadena (711 y 377) y en consignación (1.212 y 1.008).

Tablero del mes: `ateneo/historial/2026-09/Reposicion_Septiembre_2026_tablero.xlsx`
(armado con `tablero.py` a partir de los `dash_*.json`). La versión web es
el artifact "Reposición Septiembre 2026".

Hecho el 25/09:

| Qué | Resultado | Dónde |
|---|---|---|
| Pedidos de Ajamil (cuenta 21653, EGISTI) | 6 archivos (el PEDIDO de Madryn llegó dos veces) → 4 por sucursal: Calafate 26, Madryn 18, Trelew 4, Ushuaia 2 = 50 u | `ateneo/historial/2026-09/ajamil_21653_25-09/` |
| LP de octubre para subir | 1.556 artículos, igual que la de septiembre; Tarot a $49.900 y las 12 novedades de octubre incluidas | `ateneo/historial/2026-10/LP_OCTUBRE_26_PARA_SUBIR.xlsx` |

SII del 25/09 (07:00): DEPOSITO 638.003 y DISPONIBLE 627.438, que cuadran
contra la fila de totales.

**Novedades de octubre** (12, IDs 751232-751243, todavía sin alta en el SII):
`ateneo/historial/2026-10/novedades_octubre.csv`, en el orden de la planilla
de Novedades. **Reimpresiones de octubre** (16 títulos). La lista con ISBN e ID está en
`ateneo/historial/2026-09/reimpresiones_octubre.csv`.

Pendientes:
- LP ARGENTINA de octubre: si llega, cruzarla contra la LP para ver si falta
  algún título (en agosto faltaba COLLIVADINO).
- DEVOTO: número de sucursal y grupo (el Excel nunca llegó).
- TAO TE CHING en Ateneo Córdoba: Franco ve 33 y el SII dice 20. Hay que ver
  qué pantalla muestra 33; si incluye mercadería en tránsito, el SII no la ve
  y se estaría reponiendo encima de envíos en viaje.
- Situación x Vendedor 08/2026: la fila "Ejercicio 2026-27" está cargada a
  mano y desactualizada; a GESUALDI (24135) le falta la fila en la hoja EM; el
  BUSCARV de AD y AE llega hasta la fila 623 y deja afuera 8 clientes.
- Servicio de Novedades de septiembre: faltan las cuotas, la fila de precios,
  el cronograma y las reimpresiones.

## Informe de novedades ago-nov 2026 (pedido para ver con Marcela, 14/12/2026)

Objetivo: ver cómo se movieron las últimas novedades en los clientes para decidir si se grisan grillas y ajustar las tiradas de
febrero (el género lo agregan ellos). Entrada: `SABANA_CONSOLIDADA_NOVEDADES_0108_AL_111226.xlsx` (41 títulos del `Libro1`, que trae
el mes de cada novedad: ago 10, sep 10, oct 12, nov 9; 8.614 filas, 255 cuentas, 271 cuenta+sucursal). **Franco: el archivo va con
"V1"** (lo van puliendo). `historial/2026-12/informe_novedades_11-12/informe_novedades.py SABANA LIBRO1 SII MAESTRO PENDIENTES SALIDA`
→ `Informe_novedades_ago-nov_2026_V1.xlsx` (Resumen, Por título con Género en blanco + Grupo/Familia SII, Por grupo SII, Vendedor x mes,
Por cliente, Matriz cliente x título, Sábana). Vendedor de la sábana = maestro 23/11 en las 254 cuentas que están (24157 La Cueva no).
Totales: entregada 48.642, venta 3.674 (7,6%); por mes ago 10,3% / sep 10,6% / oct 6,2% / nov 3,5%. Clasificación del cliente con
sep+oct (cortes 5% y 15%, propuesta V1): alta 51, media 114, baja 61, no vendió 38 (15 liquidaron desde el 01/11, 23 no), sin envío 7.
**Agosto incompleto**: el servicio de agosto salió antes del 01/08; consignado SII 11/12 − saldo sábana = 4.311 u en los 10 de agosto
(256 en los otros 31) → para agosto pedir la sábana desde el 01/07. FECHAULTLIQ es por cliente (Cúspide: la misma en las 41 filas).
21822 Miszei: 6 filas con AJUSTE que no cuadran (ENTREGADA−VENTA−DEVOL−AJUSTE ≠ SALDO).
**V2 (16/12, Franco: "las sábanas no reflejan la venta real")**: la VENTA sale del **Detalle Venta Artículo** (16/12 11:10, 01/08-16/12),
sucursal **"EDITORIAL EL ATENEO (4)" = facturación a clientes** (Cliente = "CUENTA x-xxx", FAC − NC), hasta el 11/12 (los 12-16/12, 1.151 u de
estos títulos, quedan afuera). Extracto en el repo: `Detalle_Venta_Articulo_16-12-2026_solo_EDITORIAL.xlsx`. Corrida:
`DETALLE=… HASTA=2026-12-11 VERSION=V2 python3 -P informe_novedades.py …` → `Informe_novedades_ago-nov_2026_V2.xlsx`.
ENTREGADA = saldo + venta + devol + ajuste + transf (las columnas originales de la sábana quedan a la derecha en la hoja Sábana).
**Afuera las ventas que no son a clientes del servicio**: Exterior 1.246 u (Fuentes González 1.110), Ventas Autores 715 u, Administración
Servicios 2 u (`EXCLUIR_VEND`). Se agregan 454 cuenta×título facturados que la sábana ya no tenía (remito cerrado; 27 cuentas nuevas).
**Cuentas con varias sucursales** (Unishop 9, Ajamil 4, Rondina, Guardia, Guiraud, Ayuso): el facturado no trae sucursal → en la Sábana la
venta va total en la 1.ª sucursal con nota, y en el resto del informe la cuenta se mide junta ("VARIAS SUCURSALES (n)").
Resultado: **venta 3.674 (sábana) → 8.316 u facturadas** (15,6% de 53.304 entregadas): ago 30,7% / sep 19,4% / oct 9,6% / nov 4,7%;
282 clientes, clasificación sep-oct: alta 86, media 106, baja 39, no vendió 33 (19 liquidaron desde el 01/11), sin envío 18. Cúspide El
Principito 748670: sábana 0 → facturado 107 (sep 21, oct 20, nov 14, 04/12 52). El Príncipe que mencionó Franco (188707) no es de estos 41.
Franco (16/12): **Exterior y Autores afuera, está bien**. Cuentas 4xxxx que no están en el maestro = Exterior (**Zig Zag 40253, Chile**: 4.500 u
el 15/12, 300 de cada uno de 15 títulos, sin descuento). **Con ventas hasta el 16/12** (misma entregada del 11/12): noviembre 4,7% → 5,5%
(512 → 589 u; clientes de noviembre sin venta 125 → 98 de 226), agosto 30,7 → 31,4, septiembre 19,4 → 19,8, octubre 9,6 → 9,9, total 15,6 → 16,1.
Sin Zig Zag, Cada niño un mundo y La esclava de Qurtuba saltaban a 27% y 22%. El V2 entregado queda con corte al 11/12.
**V3 (16/12, Franco: "pasalo con corte al 16/12")**: `HASTA=2026-12-16 VERSION=V3` (+ `CORTE_SALDO=2026-12-11`, default). Lo facturado
del 12 al 16/12 (251 u) ya estaba en el saldo de la sábana: el script estima el **SALDO al 16/12 = saldo sábana − facturado post-corte**
(mín. 0; columna "Saldo sábana" nueva en la hoja Sábana, nota en la fila) → la entregada queda como al 11/12 salvo 11 cuenta×título con 16 u
facturadas de más (envío posterior al corte). Resultado: entregada 53.320, **venta 8.567 (16,1%)**: ago 31,3% / sep 19,8% / oct 9,9% /
**nov 5,5% (589 u, 98 de 226 clientes sin venta)**. Clasificación sep-oct: alta 90, media 105, baja 42, no vendió 27 (17 liquidaron desde
01/11), sin envío 18. Excluido: Exterior 2.146 (con Zig Zag 900 de estos títulos), Autores 715. Regenerar V2 con el script nuevo da la hoja
Sábana idéntica a la entregada. `Informe_novedades_ago-nov_2026_V3.xlsx`.
**Ciudad 3D del V3 (16/12, Franco mandó de referencia "Sheet City", una demo de terceros que usa HTML-in-Canvas experimental)**: página propia con
three.js r128 (no copia la demo): vista Títulos (4 barrios por mes, 41 torres) y Clientes (barrios por vendedor, 282 torres; color = clasificación
sep-oct); altura = entregada (clientes en raíz), parte pintada = vendido; tocar → ficha, buscador por título/cliente/cuenta; abajo barras por mes,
tabla de títulos y vendedores x mes. Datos sacados del V3 (cuadra 53.320 / 8.567; nov 589). Artifact "Ciudad de novedades"; copia
`ciudad_novedades_V3.html` (los colores de WebGL se resuelven con un elemento sonda porque `light-dark()` no lo entiende THREE.Color).

## Clientes que ya no trabajan con nosotros

Avisar cada vez que aparezcan en un pedido, una grilla de novedades, una ampliación, una liquidación o un reporte, y no
incluirlos en acciones nuevas sin preguntar.

| Cuenta | Cliente | Vendedor | Desde | Nota |
|---|---|---|---|---|
| **23866** | **Néstor Fabián Soto Vargas ("Literal", Elflein 115 local 3, Bariloche)** | Houndakjian | aviso de Franco 14/12/2026 | **No vende más con nosotros.** En el maestro del 23/11 sigue activo (sin FECHABAJA; FACT seq 1, ENTR seq 2). |

## Regla general de trabajo

Antes de entregar cualquier número: revisar exhaustivamente, no dar nada por
sentado y apoyarse en los archivos que pasa Franco. Si un control no cierra,
decirlo; si una hipótesis no aguanta los datos, decirlo también.
