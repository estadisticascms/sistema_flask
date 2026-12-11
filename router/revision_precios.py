"""Revisión de precios de productos con existencia:
- Margen bajo: el precio de referencia deja un margen sobre la venta igual o menor al umbral (30%).
- Sin movimiento con margen alto: no se venden desde hace N meses y su margen supera el umbral (50%),
  candidatos a rebajar el precio.
- Todos: todos los productos con existencia.
Con «incluir sin existencia» entran también los productos que están en el inventario con existencia 0 o negativa (suma de todas
las bodegas); los que nunca tuvieron registro en ninguna bodega no se incluyen.
El Excel trae la vista elegida agrupada en: 1) nunca vendidos, 2) lento movimiento (sin venta en los últimos N meses) y
3) vendidos en el período, con el margen contra el último costo usando Precio 1."""
import io
from datetime import datetime, timedelta

from flask import Blueprint, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from utils.db import get_connection
from router.accesos import requiere_acceso
from router.sugerido_compras import a_fecha
from router.productos_agotarse import lista_marcas
from router.productos_sin_movimiento import DIAS_MES, MESES_SIN_VENTA, PRECIOS, TC_DEFECTO, margen

revision_precios_bp = Blueprint("revision_precios", __name__)

VISTAS = {"bajo": "Margen bajo", "alto": "Sin movimiento con margen alto", "todos": "Todos los productos"}
ESTADOS = {"sin_venta": ("Sin venta", "1. PRODUCTOS SIN VENTA (nunca vendidos)"),
           "lento": ("Lento", "2. LENTO MOVIMIENTO (sin venta en los últimos {meses} meses)"),
           "vendido": ("Se vende", "3. PRODUCTOS VENDIDOS (con venta en los últimos {meses} meses)")}
VERDE, NARANJA = "027266", "FE6412"
POR_PAGINA = 200
# Márgenes fuera de este rango casi siempre son un error de costo o precio en el catálogo
# (costo por caja y precio por unidad, costo en otra moneda, precio sin actualizar...)
DUDOSO_MIN, DUDOSO_MAX = -1.0, 0.95
MESES_INGRESO_VIEJO = 6   # se sombrean los productos cuya última compra fue hace más de esto (o que no tienen compras)
SOMBRA_VIEJO = "E4E1D8"


def ingreso_viejo(x):
    return x["meses_ingreso"] is None or x["meses_ingreso"] > MESES_INGRESO_VIEJO


def por_descripcion(x):
    return (" ".join((x["nombre"] or "").upper().split()), x["numero_parte"] or "", x["codigo"])


def numero(valor, defecto, minimo, maximo):
    try:
        v = float(valor)
    except (TypeError, ValueError):
        return defecto
    return v if minimo <= v <= maximo else defecto


def leer_filtros(args):
    vista = args.get("vista")
    meses = int(numero(args.get("meses"), 6, 1, 120))
    return {"vista": vista if vista in VISTAS else "bajo",
            "margen_bajo": numero(args.get("margen_bajo"), 30, -100, 100),
            "margen_alto": numero(args.get("margen_alto"), 50, 0, 100),
            "precio": int(numero(args.get("precio"), 1, 1, 4)),
            "meses": meses if meses in MESES_SIN_VENTA else 6,
            "tc": numero(args.get("tc"), TC_DEFECTO, 1, 1000),
            "marca": (args.get("marca") or "").strip(), "q": (args.get("q") or "").strip(),
            "estado": args.get("estado") if args.get("estado") in ESTADOS else "",
            "con_cero": args.get("con_cero") == "1"}


def resumen_estados(filas):
    """Por estado de venta: productos, existencia, unidades vendidas en el período y costo total de la existencia."""
    r = {k: {"productos": 0, "existencia": 0.0, "unidades": 0.0, "valor": 0.0} for k in ESTADOS}
    for x in filas:
        e = r[x["estado"]]
        e["productos"] += 1
        e["existencia"] += x["existencia"]
        e["unidades"] += x["unidades"]
        e["valor"] += x["valor"]
    return r


def calcular(f):
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT Codigo_producto, SUM(Cant_Final) FROM existencias_bodega "
                       "GROUP BY Codigo_producto" + ("" if f["con_cero"] else " HAVING SUM(Cant_Final) > 0"))
        existencias = {r[0]: float(r[1] or 0) for r in cursor.fetchall()}

        # Última venta (salidas por factura del inventario, usa el índice producto/fecha/tipo)
        cursor.execute("SELECT /*+ INDEX(transacciones_inventario idx_transacciones_producto_fecha) */ "
                       "codigo_producto, MAX(fecha) FROM transacciones_inventario "
                       "WHERE tipo_transaccion = 'SALIDA' GROUP BY codigo_producto")
        salidas = [(cod, a_fecha(fecha)) for cod, fecha in cursor.fetchall() if fecha]
        ultima_venta = {cod: fecha for cod, fecha in salidas if cod in existencias}
        fin = max((fecha for _, fecha in salidas), default=None) or datetime.today().date()
        corte = fin - timedelta(days=round(f["meses"] * DIAS_MES))

        # Ventas reales del período: unidades, venta neta (después de descuento, sin IVA) y su costo
        cursor.execute("""
            SELECT Codigo, SUM(`Cantidad Vendida`), SUM(`Sub-Total 2`), SUM(`Cantidad Vendida` * `Costo Unit.`)
            FROM ventas_por_producto WHERE Fecha > %s AND Estatus <> 'Anulado' GROUP BY Codigo
        """, (corte.isoformat(),))
        ventas = {r[0]: (float(r[1] or 0), float(r[2] or 0), float(r[3] or 0)) for r in cursor.fetchall() if r[0] in existencias}

        where, params = ["p.`Codigo Producto` IS NOT NULL"], []
        if f["marca"]:
            where.append("p.Marca = %s"); params.append(f["marca"])
        for palabra in f["q"].split():
            where.append("(p.`Codigo Producto` LIKE %s OR p.Nombre LIKE %s OR p.`Numero Parte` LIKE %s)")
            params += [f"%{palabra}%"] * 3
        cursor.execute(f"""
            SELECT /*+ NO_INDEX(c) */ p.`Codigo Producto`, p.Nombre, p.`Numero Parte`, p.Marca, p.Moneda,
                   p.`Costo Promedio`, p.`Ultimo Costo`, p.`Precio 1`, p.`Precio 2`, p.`Precio 3`, p.`Precio 4`, c.familia,
                   p.Equivalencias
            FROM catalogo_productos p LEFT JOIN clase_prod c ON c.codigo = p.`Codigo Producto`
            WHERE {' AND '.join(where)}
        """, params)
        catalogo = [r for r in cursor.fetchall() if r[0] in existencias]

        # Último ingreso por compra: fecha, cantidad (suma de ese día) y costo unitario de esa compra
        cursor.execute("SELECT codigo_producto, fecha, cantidad, costo_unitario_mn FROM transacciones_inventario "
                       "WHERE tipo_transaccion = 'ENTRADA' AND tipo_documento_origen = 'ORDEN COMPRA'")
        ingresos = {}
        for cod, fecha, cant, costo_u in cursor.fetchall():
            if cod not in existencias or not fecha:
                continue
            fecha, cant, costo_u = a_fecha(fecha), float(cant or 0), float(costo_u or 0)
            actual = ingresos.get(cod)
            if actual is None or fecha > actual["fecha"]:
                ingresos[cod] = {"fecha": fecha, "cantidad": cant, "monto": cant * costo_u}
            elif fecha == actual["fecha"]:
                actual["cantidad"] += cant
                actual["monto"] += cant * costo_u
    finally:
        cursor.close()
        conn.close()

    bajo, alto, todos, sin_datos = [], [], [], 0
    ref = f["precio"] - 1
    for cod, nombre, parte, marca, moneda, costo_prom, ultimo_costo, p1, p2, p3, p4, familia, equivalencias in catalogo:
        costo_prom, ultimo_costo = float(costo_prom or 0), float(ultimo_costo or 0)
        costo = ultimo_costo or costo_prom
        factor = f["tc"] if (moneda or "U$") != "C$" else 1.0
        precios = []
        for nombre_precio, p in zip(PRECIOS, (p1, p2, p3, p4)):
            cs = float(p or 0) * factor
            precios.append({"nombre": nombre_precio, "usd": float(p or 0) if factor != 1 else None, "cs": cs,
                            "margen": margen(cs, costo) if cs > 0 and costo > 0 else None})
        m = precios[ref]["margen"]
        uv = ultima_venta.get(cod)
        ing = ingresos.get(cod)
        unidades, venta, costo_venta = ventas.get(cod, (0.0, 0.0, 0.0))
        x = {"codigo": cod, "nombre": nombre, "numero_parte": parte, "marca": marca, "familia": familia,
             "existencia": existencias[cod], "costo": costo, "costo_promedio": costo_prom, "ultimo_costo": ultimo_costo,
             "valor": max(existencias[cod], 0) * (costo_prom or ultimo_costo), "precios": precios, "precio_ref": precios[ref],
             "margen": m, "ultima_venta": uv, "meses_sin_venta": (fin - uv).days / DIAS_MES if uv else None,
             "unidades": unidades, "venta": venta,
             "precio_real": venta / unidades if unidades > 0 else None,
             "margen_real": (venta - costo_venta) / venta if venta > 0 else None,
             "factor": factor, "dudoso": m is not None and not (DUDOSO_MIN <= m <= DUDOSO_MAX),
             "equivalencias": " ".join((equivalencias or "").split()),
             "ultimo_ingreso": ing["fecha"] if ing else None, "cantidad_ingreso": ing["cantidad"] if ing else None,
             "costo_ingreso": ing["monto"] / ing["cantidad"] if ing and ing["cantidad"] else None,
             "meses_ingreso": (fin - ing["fecha"]).days / DIAS_MES if ing else None}
        sin_movimiento = uv is None or uv <= corte
        # Estado para agrupar: nunca vendido, lento (vendido antes pero no en el período) o vendido en el período
        x["estado"] = "vendido" if unidades > 0 or not sin_movimiento else ("sin_venta" if uv is None else "lento")
        todos.append(x)
        if m is None:   # sin costo o sin precio de referencia: no se puede revisar el margen
            sin_datos += 1
            continue
        if m <= f["margen_bajo"] / 100:
            # Precio de referencia que daría el margen mínimo: costo / (1 − margen)
            objetivo = f["margen_bajo"] / 100
            x["precio_minimo"] = costo / (1 - objetivo) if objetivo < 1 else None
            bajo.append(x)
        if sin_movimiento and m > f["margen_alto"] / 100:
            alto.append(x)

    # Los posibles errores de catálogo van al final para no tapar los casos reales
    bajo.sort(key=lambda x: (x["dudoso"], x["margen"], -x["unidades"]))
    alto.sort(key=lambda x: (x["dudoso"], -x["margen"], -x["valor"]))
    orden_estado = list(ESTADOS)
    todos.sort(key=lambda x: (orden_estado.index(x["estado"]), por_descripcion(x)))
    return {"bajo": bajo, "alto": alto, "todos": todos, "sin_datos": sin_datos, "fin": fin, "corte": corte}


@revision_precios_bp.route("/revision_precios")
@requiere_acceso("revision_precios")
def reporte():
    f = leer_filtros(request.args)
    d = calcular(f)
    estados_lista = resumen_estados(d[f["vista"]])
    filas = [x for x in d[f["vista"]] if not f["estado"] or x["estado"] == f["estado"]]
    paginas = max(1, -(-len(filas) // POR_PAGINA))
    try:
        pagina = min(max(1, int(request.args.get("pagina", 1))), paginas)
    except ValueError:
        pagina = 1
    bajo = d["bajo"]
    return render_template(
        "revision_precios.html", f=f, d=d, vistas=VISTAS, estados=ESTADOS, precios=PRECIOS, opciones_meses=MESES_SIN_VENTA,
        marcas=lista_marcas(), filas=filas[(pagina - 1) * POR_PAGINA: pagina * POR_PAGINA], total=len(filas),
        pagina=pagina, paginas=paginas, desde=(pagina - 1) * POR_PAGINA,
        negativos=sum(1 for x in bajo if x["margen"] < 0),
        bajo_con_venta=sum(1 for x in bajo if x["unidades"] > 0),
        dudosos=sum(1 for x in filas if x["dudoso"]), estados_lista=estados_lista, meses_viejo=MESES_INGRESO_VIEJO,
        ingreso_viejo=ingreso_viejo,
        valor_alto=sum(x["valor"] for x in d["alto"]))


def hoja(ws, f, d, vista):
    """Una hoja con los productos de la vista, agrupados por estado de venta; margen contra el último costo con Precio 1."""
    filas = d[vista]
    desde = d["corte"] + timedelta(days=1)
    titulos = {"bajo": f"Productos con margen igual o menor a {f['margen_bajo']:g}% ({PRECIOS[f['precio'] - 1]})",
               "alto": f"Productos sin ventas en {f['meses']} meses o más con margen mayor a {f['margen_alto']:g}% ({PRECIOS[f['precio'] - 1]})",
               "todos": "Revisión de precios · todos los productos " + ("(con y sin existencia)" if f["con_cero"] else "con existencia")}
    filtros = " · ".join(t for t in (f"Marca: {f['marca']}" if f["marca"] else "", f"Búsqueda: {f['q']}" if f["q"] else "") if t)
    ws["A1"] = titulos[vista]
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    ws["A2"] = (f"Margen Precio 1 = (Precio 1 − último costo) ÷ Precio 1 · Precio 1 en U$ × TC {f['tc']:g} · "
                f"Costo total existencia = existencia × costo promedio{' · incluye productos con existencia 0 o negativa' if f['con_cero'] else ''}{' · ' + filtros if filtros else ''} · Generado {datetime.now():%d/%m/%Y %H:%M}")
    ws["A2"].font = Font(size=9, color="52514E")
    ws["A3"] = (f"* Venta período: unidades vendidas del {desde:%d/%m/%Y} al {d['fin']:%d/%m/%Y} (últimos {f['meses']} meses), sin facturas anuladas. "
                f"Filas sombreadas: última compra hace más de {MESES_INGRESO_VIEJO} meses o sin compras registradas. Cada grupo va ordenado por descripción.")
    ws["A3"].font = Font(size=9, italic=True, color="52514E")

    columnas = [("Nº", 5), ("Nº parte", 18), ("Descripción", 34), ("Equivalencias", 30), ("Estado", 11), ("Fecha ingreso", 12),
                ("Cant. ingreso", 10), ("Existencia", 11), ("Venta período (unid.)*", 11), ("Última venta", 12),
                ("Costo total existencia C$", 15), ("Último costo C$", 13), ("Precio 1 C$", 13), ("Margen Precio 1", 11)]
    ft = 4
    for i, (nombre, ancho) in enumerate(columnas, start=1):
        c = ws.cell(row=ft, column=i, value=nombre)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NARANJA if nombre in ("Venta período (unid.)*", "Margen Precio 1") else VERDE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = ancho
    ws.row_dimensions[ft].height = 45
    centro = Alignment(horizontal="center", vertical="center")
    arriba = Alignment(vertical="center", wrap_text=True)
    gris, verde_claro = PatternFill("solid", fgColor="F3F2EF"), PatternFill("solid", fgColor="E9F4F2")
    rojo = Font(color="B42318", bold=True)
    sombra = PatternFill("solid", fgColor=SOMBRA_VIEJO)

    n, subtotales = ft + 1, []
    for estado, (etiqueta, titulo) in ESTADOS.items():
        grupo = [x for x in filas if x["estado"] == estado]
        if not grupo:
            continue
        grupo.sort(key=por_descripcion)
        c = ws.cell(row=n, column=1, value=f"{titulo.format(meses=f['meses'])} · {len(grupo):,} productos")
        c.font = Font(bold=True, size=12, color=VERDE)
        for col in range(1, len(columnas) + 1):
            ws.cell(row=n, column=col).fill = verde_claro
        n += 1
        ini = n
        for i, x in enumerate(grupo, start=1):
            p1 = x["precios"][0]["cs"]
            valores = [i, x["numero_parte"], x["nombre"], x["equivalencias"] or None, etiqueta, x["ultimo_ingreso"],
                       x["cantidad_ingreso"], x["existencia"], x["unidades"], x["ultima_venta"] or "Sin venta",
                       round(x["valor"], 2), round(x["costo"], 4) if x["costo"] else None, round(p1, 2) if p1 else None,
                       f'=IF(AND(M{n}>0,L{n}>0),(M{n}-L{n})/M{n},"")']
            for col, v in enumerate(valores, start=1):
                c = ws.cell(row=n, column=col, value=v)
                if c.data_type == "f" and col != 14:   # texto que empieza con "=" no es fórmula
                    c.data_type = "s"
            for col in (1, 5, 6, 7, 8, 9, 10):
                ws.cell(row=n, column=col).alignment = centro
            for col in (3, 4):
                ws.cell(row=n, column=col).alignment = arriba
            ws.cell(row=n, column=4).font = Font(size=9)
            ws.cell(row=n, column=6).number_format = ws.cell(row=n, column=10).number_format = "dd/mm/yyyy"
            for col in (7, 8, 9):
                ws.cell(row=n, column=col).number_format = "#,##0.##"
            for col in (11, 12, 13):
                ws.cell(row=n, column=col).number_format = "#,##0.00"
            ws.cell(row=n, column=14).number_format = "0.0%"
            if ingreso_viejo(x):
                for col in range(1, len(columnas) + 1):
                    ws.cell(row=n, column=col).fill = sombra
            if x["precios"][0]["margen"] is not None and x["precios"][0]["margen"] < 0:
                ws.cell(row=n, column=14).font = rojo
            n += 1
        ws.cell(row=n, column=3, value=f"Subtotal {etiqueta.lower()}")
        for col in (8, 9, 11):
            letra = get_column_letter(col)
            ws.cell(row=n, column=col, value=f"=SUM({letra}{ini}:{letra}{n - 1})").number_format = "#,##0.00" if col == 11 else "#,##0.##"
        for col in range(1, len(columnas) + 1):
            ws.cell(row=n, column=col).font = Font(bold=True)
            ws.cell(row=n, column=col).fill = gris
        subtotales.append(n)
        n += 2
    if subtotales:
        ws.cell(row=n, column=3, value=f"TOTAL · {len(filas):,} productos")
        for col in (8, 9, 11):
            letra = get_column_letter(col)
            ws.cell(row=n, column=col, value="=" + "+".join(f"{letra}{s}" for s in subtotales)).number_format = "#,##0.00" if col == 11 else "#,##0.##"
        for col in range(1, len(columnas) + 1):
            ws.cell(row=n, column=col).font = Font(bold=True, size=12, color=NARANJA)
    else:
        ws.cell(row=n, column=1, value="No hay productos con estos criterios.")
    ws.freeze_panes = ws.cell(row=ft + 1, column=4)
    ws.print_title_rows = f"{ft}:{ft}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def hoja_resumen(wb, f, d, vista):
    """Primera hoja: cuántos productos hay sin venta, lentos y vendidos, con su existencia y costo."""
    ws = wb.create_sheet("Resumen por estado", 0)
    wb.active = 0
    ws["A1"] = f"Revisión de precios · {VISTAS[vista].lower()} · resumen por estado de venta"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    ws["A2"] = (f"Sin venta = nunca se vendió · Lento = se vendió antes pero no en los últimos {f['meses']} meses · "
                f"Se vende = con venta en el período ({d['corte'] + timedelta(days=1):%d/%m/%Y} al {d['fin']:%d/%m/%Y})")
    ws["A2"].font = Font(size=9, color="52514E")
    columnas = [("Estado", 34), ("Productos", 12), ("% de productos", 12), ("Existencia (unid.)", 15),
                ("Venta período (unid.)", 15), ("Costo total existencia C$", 20), ("% del costo", 12)]
    for i, (nombre, ancho) in enumerate(columnas, start=1):
        c = ws.cell(row=4, column=i, value=nombre)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NARANJA if nombre == "Productos" else VERDE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = ancho
    ws.row_dimensions[4].height = 32
    r = resumen_estados(d[vista])
    n = 5
    for k, (etiqueta, titulo) in ESTADOS.items():
        e = r[k]
        ws.cell(row=n, column=1, value=titulo.split(". ", 1)[1].split(" (")[0].capitalize() + f" ({etiqueta})")
        ws.cell(row=n, column=2, value=e["productos"]).number_format = "#,##0"
        ws.cell(row=n, column=3, value=f"=IF($B$8=0,0,B{n}/$B$8)").number_format = "0.0%"
        ws.cell(row=n, column=4, value=e["existencia"]).number_format = "#,##0.##"
        ws.cell(row=n, column=5, value=e["unidades"]).number_format = "#,##0.##"
        ws.cell(row=n, column=6, value=round(e["valor"], 2)).number_format = "#,##0.00"
        ws.cell(row=n, column=7, value=f"=IF($F$8=0,0,F{n}/$F$8)").number_format = "0.0%"
        n += 1
    ws.cell(row=n, column=1, value="TOTAL")
    for col, fmt in ((2, "#,##0"), (4, "#,##0.##"), (5, "#,##0.##"), (6, "#,##0.00")):
        letra = get_column_letter(col)
        ws.cell(row=n, column=col, value=f"=SUM({letra}5:{letra}{n - 1})").number_format = fmt
    ws.cell(row=n, column=3, value=1).number_format = "0.0%"
    ws.cell(row=n, column=7, value=1).number_format = "0.0%"
    for col in range(1, 8):
        ws.cell(row=n, column=col).font = Font(bold=True, color=NARANJA)
    if f["estado"]:
        ws.cell(row=n + 2, column=1, value=f"La hoja de detalle trae solo: {ESTADOS[f['estado']][0]}.").font = Font(italic=True, color="52514E")


@revision_precios_bp.route("/revision_precios/excel")
@requiere_acceso("revision_precios")
def descargar_excel():
    f = leer_filtros(request.args)
    d = calcular(f)
    wb = Workbook()
    if f["estado"]:
        d = {**d, f["vista"]: [x for x in d[f["vista"]] if x["estado"] == f["estado"]]}
    hoja(wb.active, f, d, f["vista"])
    wb.active.title = {"bajo": f"Margen hasta {f['margen_bajo']:g}%", "alto": f"Sin mov. margen > {f['margen_alto']:g}%",
                       "todos": "Todos los productos"}[f["vista"]]
    hoja_resumen(wb, f, d, f["vista"])
    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    nombre = f"revision_precios_{f['vista']}_{f['marca'].replace(' ', '_') + '_' if f['marca'] else ''}{datetime.now():%Y-%m-%d}.xlsx"
    return send_file(salida, as_attachment=True, download_name=nombre,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
