"""Top marcas: ventas por marca del período y qué vendedores venden cada marca.

Ventas = Sub-Total 2 de ventas_por_producto (sin IVA, ya con descuento), sin facturas anuladas.
Costo = cantidad × Costo Unit. de la venta; margen = ganancia ÷ ventas.
Vistas: por marca, marca → vendedores y vendedor → marcas. Excel con las mismas vistas y los Top 15 por margen."""
import io
from collections import defaultdict
from datetime import datetime

from flask import Blueprint, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from utils.db import get_connection
from router.accesos import requiere_acceso

top_marcas_bp = Blueprint("top_marcas", __name__)

VERDE, NARANJA = "027266", "FE6412"
SIN_MARCA = "SIN MARCA"
VISTAS = {"marca": "Por marca", "marca_vendedor": "Marca y vendedor", "vendedor_marca": "Vendedor y marca"}


def limpiar_vendedor(nombre):
    """«MOSTRADOR . . .» -> «MOSTRADOR», «Eddy . Chevez .» -> «Eddy Chevez»."""
    return " ".join(p for p in (nombre or "").split() if p != ".") or "SIN VENDEDOR"


def leer_filtros(args):
    """La marca puede venir varias veces (?marca=SKF&marca=PFI): se filtra por cualquiera de ellas."""
    hoy = datetime.today()
    marcas = []
    for m in args.getlist("marca"):
        m = m.strip()
        if m and m.upper() not in (x.upper() for x in marcas):
            marcas.append(m)
    return {"fecha_inicio": args.get("fecha_inicio") or hoy.strftime("%Y-%m-01"),
            "fecha_fin": args.get("fecha_fin") or hoy.strftime("%Y-%m-%d"),
            "marcas": marcas, "marca": ", ".join(marcas), "vendedor": (args.get("vendedor") or "").strip(),
            "vista": args.get("vista") if args.get("vista") in VISTAS else "marca"}


def nuevo():
    return {"ventas": 0.0, "unidades": 0.0, "costo": 0.0}


def completar(x, total_ventas):
    x["ganancia"] = x["ventas"] - x["costo"]
    x["margen"] = x["ganancia"] / x["ventas"] * 100 if x["ventas"] else 0.0
    x["participacion"] = x["ventas"] / total_ventas * 100 if total_ventas else 0.0
    return x


def obtener_top_marcas(fecha_inicio, fecha_fin, marcas=(), vendedor=""):
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        filtro, params = "", [fecha_inicio, fecha_fin]
        if isinstance(marcas, str):
            marcas = [marcas] if marcas else []
        condiciones = []
        for marca in marcas:
            if marca.upper() == SIN_MARCA:
                condiciones.append("Marca IS NULL OR TRIM(Marca) = '' OR Marca = %s")
                params.append(marca)
            else:
                # Marca exacta o la familia completa: "SKF" incluye SKF-GENA, SKF-USA…
                condiciones.append("Marca = %s OR Marca LIKE %s")
                params += [marca, marca.replace("%", "").replace("_", r"\_") + "-%"]
        if condiciones:
            filtro = " AND (" + " OR ".join(f"({c})" for c in condiciones) + ")"
        cursor.execute("SELECT Marca AS marca, Vendedor AS vendedor, Cliente AS cliente, SUM(`Sub-Total 2`) AS ventas, "
                       "SUM(`Cantidad Vendida`) AS unidades, SUM(`Cantidad Vendida` * `Costo Unit.`) AS costo "
                       "FROM ventas_por_producto WHERE Estatus <> 'Anulado' AND Fecha BETWEEN %s AND %s" + filtro +
                       " GROUP BY Marca, Vendedor, Cliente", params)
        filas = cursor.fetchall()
        cursor.execute("SELECT DISTINCT Vendedor FROM ventas_por_producto WHERE Estatus <> 'Anulado' AND Fecha BETWEEN %s AND %s",
                       (fecha_inicio, fecha_fin))
        vendedores_periodo = sorted({limpiar_vendedor(r["Vendedor"]) for r in cursor.fetchall()})
        cursor.execute("SELECT DISTINCT Marca FROM ventas_por_producto WHERE Estatus <> 'Anulado' AND Fecha BETWEEN %s AND %s",
                       (fecha_inicio, fecha_fin))
        marcas_periodo = sorted({(r["Marca"] or "").strip() or SIN_MARCA for r in cursor.fetchall()})
    finally:
        cursor.close()
        conn.close()

    marcas, pares, por_vendedor = defaultdict(nuevo), defaultdict(nuevo), defaultdict(nuevo)
    clientes_marca, clientes_par, clientes_vend = defaultdict(set), defaultdict(set), defaultdict(set)
    for r in filas:
        m = (r["marca"] or "").strip() or SIN_MARCA
        v = limpiar_vendedor(r["vendedor"])
        if vendedor and v.upper() != vendedor.upper():
            continue
        for destino in (marcas[m], pares[(m, v)], por_vendedor[v]):
            destino["ventas"] += float(r["ventas"] or 0)
            destino["unidades"] += float(r["unidades"] or 0)
            destino["costo"] += float(r["costo"] or 0)
        clientes_marca[m].add(r["cliente"])
        clientes_par[(m, v)].add(r["cliente"])
        clientes_vend[v].add(r["cliente"])

    totales = nuevo()
    for x in marcas.values():
        for k in totales:
            totales[k] += x[k]
    total_ventas = totales["ventas"]
    completar(totales, total_ventas)
    totales["clientes"] = len(set().union(*clientes_marca.values())) if clientes_marca else 0

    # Marca -> vendedores
    vendedores_de = defaultdict(list)
    for (m, v), x in pares.items():
        x.update(vendedor=v, marca=m, clientes=len(clientes_par[(m, v)]))
        completar(x, total_ventas)
        x["de_marca"] = x["ventas"] / marcas[m]["ventas"] * 100 if marcas[m]["ventas"] else 0.0
        x["de_vendedor"] = x["ventas"] / por_vendedor[v]["ventas"] * 100 if por_vendedor[v]["ventas"] else 0.0
        vendedores_de[m].append(x)
    detalle = []
    for m, x in marcas.items():
        x.update(marca=m, clientes=len(clientes_marca[m]))
        completar(x, total_ventas)
        x["vendedores"] = sorted(vendedores_de[m], key=lambda y: -y["ventas"])
        x["principal"] = x["vendedores"][0] if x["vendedores"] else None
        detalle.append(x)
    detalle.sort(key=lambda x: -x["ventas"])

    # Vendedor -> marcas
    vendedores = []
    for v, x in por_vendedor.items():
        x.update(vendedor=v, clientes=len(clientes_vend[v]))
        completar(x, total_ventas)
        x["marcas"] = sorted((y for y in pares.values() if y["vendedor"] == v), key=lambda y: -y["ventas"])
        vendedores.append(x)
    vendedores.sort(key=lambda x: -x["ventas"])

    con_venta = [x for x in detalle if x["ventas"] > 0]
    return {"detalle": detalle, "totales": totales, "vendedores": vendedores,
            "top_mayor": sorted(con_venta, key=lambda x: -x["margen"])[:15],
            "top_menor": sorted(con_venta, key=lambda x: x["margen"])[:15],
            "lista_marcas": marcas_periodo, "lista_vendedores": vendedores_periodo}


MAX_MARCAS_GRAFICO = 30
VENDEDORES_CON_COLOR = 7   # el resto se junta en "Otros" (no más de 8 colores en un gráfico)


def datos_grafico_vendedores(detalle, vendedores):
    """Barras 100% por marca (de la más vendida a la menor): % de la venta de la marca que hizo cada vendedor.
    Los 7 vendedores que más venden en el período tienen color fijo; los demás van en «Otros»."""
    marcas = detalle[:MAX_MARCAS_GRAFICO]
    principales = [v["vendedor"] for v in vendedores[:VENDEDORES_CON_COLOR]]
    series = {v: {"vendedor": v, "pct": [], "ventas": []} for v in principales + ["Otros"]}
    for m in marcas:
        por_vendedor = {y["vendedor"]: y for y in m["vendedores"]}
        otros_pct = otros_ventas = 0.0
        for y in m["vendedores"]:
            if y["vendedor"] not in principales:
                otros_pct += y["de_marca"]
                otros_ventas += y["ventas"]
        for v in principales:
            y = por_vendedor.get(v)
            series[v]["pct"].append(round(y["de_marca"], 2) if y else 0)
            series[v]["ventas"].append(round(y["ventas"], 2) if y else 0)
        series["Otros"]["pct"].append(round(otros_pct, 2))
        series["Otros"]["ventas"].append(round(otros_ventas, 2))

    otros_nombres = [v["vendedor"] for v in vendedores[VENDEDORES_CON_COLOR:]]
    return {"marcas": [m["marca"] for m in marcas], "ventas_marca": [round(m["ventas"], 2) for m in marcas],
            "series": [x for x in series.values() if any(x["pct"])], "otros": otros_nombres}


MARCAS_GRAFICO_EXCEL = 20
COLORES_VENDEDORES = [VERDE, NARANJA, "257DE0", "F2A600", "6A4CE2", "EE7FAC", "EC4647"]
GRIS_OTROS = "B8B6AE"


def hoja_grafico_vendedores(wb, d, encabezado, escribir, fmt_c, fmt_p, borde):
    """Tabla de ventas por marca y vendedor (los 7 que más venden + Otros) y un gráfico de barras 100% apiladas."""
    g = datos_grafico_vendedores(d["detalle"], d["vendedores"])
    n = min(len(g["marcas"]), MARCAS_GRAFICO_EXCEL)
    ws = wb.create_sheet("Gráfico vendedores", 1)
    series = g["series"]
    cols = [("Marca", 26)] + [(x["vendedor"], 14) for x in series] + [("Total marca C$", 16)]
    encabezado(ws, f"QUIÉN VENDE CADA MARCA: % DE LA VENTA DE LA MARCA POR VENDEDOR (las {n} marcas más vendidas)", cols)
    ws.cell(3, 1, "Ventas en C$ por vendedor; el gráfico muestra el % de cada vendedor dentro de la marca. "
                  + (f"«Otros»: {', '.join(g['otros'])}." if g["otros"] else "")).font = Font(italic=True, size=9, color="666666")
    if not n:
        return
    for i in range(n):
        fila = 5 + i
        valores = [g["marcas"][i]] + [x["ventas"][i] for x in series] + [f"=SUM(B{fila}:{get_column_letter(len(series) + 1)}{fila})"]
        escribir(ws, fila, valores, [None] + [fmt_c] * (len(series) + 1))
    # Tabla de % debajo, para leer las cifras exactas
    inicio_pct = 5 + n + 2
    ws.cell(inicio_pct - 1, 1, "% de la venta de la marca").font = Font(bold=True, color=VERDE)
    for i in range(n):
        fila, origen = inicio_pct + i, 5 + i
        total = f"${get_column_letter(len(series) + 2)}{origen}"
        valores = [g["marcas"][i]] + [f"=IF({total}=0,0,{get_column_letter(j + 2)}{origen}/{total})" for j in range(len(series))]
        escribir(ws, fila, valores, [None] + ["0.0%"] * len(series))

    graf = BarChart()
    graf.type = "bar"
    graf.grouping = "percentStacked"
    graf.overlap = 100
    graf.gapWidth = 40
    graf.title = "% de la venta de cada marca por vendedor"
    graf.y_axis.number_format = "0%"
    graf.y_axis.majorGridlines = None
    graf.x_axis.scaling.orientation = "maxMin"     # la marca más vendida arriba
    graf.y_axis.crosses = "max"                     # con el orden invertido, el eje de % queda abajo
    graf.x_axis.delete = False
    graf.y_axis.delete = False
    graf.legend.position = "b"
    graf.legend.overlay = False
    graf.title.overlay = False
    datos = Reference(ws, min_col=2, max_col=len(series) + 1, min_row=4, max_row=4 + n)
    graf.add_data(datos, titles_from_data=True)
    graf.set_categories(Reference(ws, min_col=1, min_row=5, max_row=4 + n))
    for x, serie in zip(series, graf.series):
        color = GRIS_OTROS if x["vendedor"] == "Otros" else COLORES_VENDEDORES[series.index(x) % len(COLORES_VENDEDORES)]
        serie.graphicalProperties.solidFill = color
        serie.graphicalProperties.line.solidFill = "FFFFFF"
        serie.graphicalProperties.line.width = 19050   # 1.5 pt: separa los vendedores
    graf.height = max(10, n * 0.8 + 5)
    graf.width = 26
    ws.add_chart(graf, f"{get_column_letter(len(series) + 4)}4")
    ws.freeze_panes = "B5"


@top_marcas_bp.route("/top_marcas", methods=["GET", "POST"])
@requiere_acceso("top_marcas")
def reporte_top_marcas():
    f = leer_filtros(request.form if request.method == "POST" else request.args)
    datos = obtener_top_marcas(f["fecha_inicio"], f["fecha_fin"], f["marcas"], f["vendedor"])
    return render_template("reporte_top_marcas.html", f=f, vistas=VISTAS, fecha_inicio=f["fecha_inicio"], fecha_fin=f["fecha_fin"],
                           grafico_vendedores=datos_grafico_vendedores(datos["detalle"], datos["vendedores"]), **datos)


@top_marcas_bp.route("/top_marcas/excel")
@requiere_acceso("top_marcas")
def excel_top_marcas():
    """Hojas: Marcas, Marca y vendedor, Vendedor y marca, Top 15 mayor margen, Top 15 menor margen."""
    f = leer_filtros(request.args)
    d = obtener_top_marcas(f["fecha_inicio"], f["fecha_fin"], f["marcas"], f["vendedor"])
    fmt_c, fmt_n, fmt_p = '"C$" #,##0.00;[Red]-"C$" #,##0.00;"C$" -', '#,##0;[Red]-#,##0', '0.0"%";[Red]-0.0"%"'
    linea = Side(style="thin", color="BFBFBF")
    borde = Border(left=linea, right=linea, top=linea, bottom=linea)
    blanco = Font(bold=True, color="FFFFFF")
    fondo_verde, fondo_grupo, fondo_total = PatternFill("solid", fgColor=VERDE), PatternFill("solid", fgColor="E3F3F1"), PatternFill("solid", fgColor="FFF1E8")
    try:
        periodo = "del {:%d/%m/%Y} al {:%d/%m/%Y}".format(*(datetime.strptime(x, "%Y-%m-%d") for x in (f["fecha_inicio"], f["fecha_fin"])))
    except ValueError:
        periodo = f"del {f['fecha_inicio']} al {f['fecha_fin']}"
    filtros = "".join([f" · Marca{'s' if len(f['marcas']) > 1 else ''}: {f['marca']}" if f["marcas"] else "", f" · Vendedor: {f['vendedor']}" if f["vendedor"] else ""])

    def encabezado(ws, titulo, columnas, fila=4):
        ws.cell(1, 1, titulo).font = Font(bold=True, size=13, color=VERDE)
        ws.cell(2, 1, f"Período {periodo}{filtros} · Ventas = subtotal sin IVA, con descuento, sin anuladas · Margen = ganancia ÷ ventas · "
                      f"Generado {datetime.now():%d/%m/%Y %H:%M}").font = Font(size=9, color="52514E")
        for i, (t, ancho) in enumerate(columnas, start=1):
            c = ws.cell(fila, i, t)
            c.font, c.fill, c.border = blanco, fondo_verde, borde
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(i)].width = ancho
        ws.row_dimensions[fila].height = 45

    def escribir(ws, fila, valores, formatos, fuente=None, relleno=None, nivel=0):
        for i, (v, fmt) in enumerate(zip(valores, formatos), start=1):
            c = ws.cell(fila, i, round(v, 4) if isinstance(v, float) else v)
            c.border = borde
            if fmt:
                c.number_format = fmt
            if fuente:
                c.font = fuente
            if relleno:
                c.fill = relleno
        if nivel:
            ws.row_dimensions[fila].outlineLevel = nivel

    def fila_total(ws, fila, col_ventas, desde, hasta, cols_suma, col_margen, col_ganancia, extra=()):
        ws.cell(fila, 2, "TOTAL").font = Font(bold=True, color=NARANJA)
        for col in cols_suma:
            letra = get_column_letter(col)
            c = ws.cell(fila, col, f"=SUBTOTAL(9,{letra}{desde}:{letra}{hasta})")
            c.number_format = fmt_n if col == cols_suma[1] else fmt_c
        v, g = get_column_letter(col_ventas), get_column_letter(col_ganancia)
        ws.cell(fila, col_margen, f"=IF({v}{fila}=0,0,{g}{fila}/{v}{fila}*100)").number_format = fmt_p
        for col, valor, fmt in extra:
            ws.cell(fila, col, valor).number_format = fmt
        for col in range(1, ws.max_column + 1):
            c = ws.cell(fila, col)
            c.font, c.fill, c.border = Font(bold=True, color=NARANJA), fondo_total, borde

    # Hoja 1: marcas
    wb = Workbook()
    ws = wb.active
    ws.title = "Marcas"
    cols = [("#", 5), ("Marca", 28), ("Ventas C$", 17), ("Unidades", 11), ("Costo C$", 17), ("Ganancia C$", 17), ("Margen %", 10),
            ("% de la venta", 11), ("Clientes", 11), ("Nº de vendedores", 11), ("Vendedor principal", 30), ("% del principal", 12),
            ("Todos los vendedores de la marca (% de la venta de la marca)", 90)]
    encabezado(ws, "VENTAS POR MARCA", cols)
    fila = 5
    for n, x in enumerate(d["detalle"], start=1):
        p = x["principal"]
        escribir(ws, fila, [n, x["marca"], x["ventas"], x["unidades"], x["costo"], f"=C{fila}-E{fila}", f"=IF(C{fila}=0,0,F{fila}/C{fila}*100)",
                            x["participacion"], x["clientes"], len(x["vendedores"]), p["vendedor"] if p else "", p["de_marca"] if p else 0,
                            " · ".join(f"{y['vendedor']} {y['de_marca']:.1f}%" for y in x["vendedores"])],
                 [None, None, fmt_c, fmt_n, fmt_c, fmt_c, fmt_p, fmt_p, fmt_n, fmt_n, None, fmt_p, None])
        ws.cell(fila, 13).alignment = Alignment(wrap_text=True, vertical="top")
        fila += 1
    if d["detalle"]:
        fila_total(ws, fila, 3, 5, fila - 1, [3, 4, 5, 6], 7, 6, [(8, f"=SUBTOTAL(9,H5:H{fila - 1})", fmt_p)])
        ws.auto_filter.ref = f"A4:M{fila - 1}"
    ws.freeze_panes = "C5"

    # Hoja 2: marca -> vendedores (agrupado, se puede contraer)
    ws = wb.create_sheet("Marca y vendedor")
    cols = [("#", 5), ("Marca / Vendedor", 34), ("Ventas C$", 17), ("Unidades", 11), ("Costo C$", 17), ("Ganancia C$", 17), ("Margen %", 10),
            ("% de la marca", 10), ("% de la venta total", 10), ("Clientes", 9)]
    encabezado(ws, "VENTAS POR MARCA Y VENDEDOR: QUÉ VENDEDOR VENDE CADA MARCA", cols)
    ws.cell(3, 1, "Use los botones 1 / 2 a la izquierda para ver solo las marcas o abrir los vendedores.").font = Font(italic=True, size=9, color="666666")
    fila = 5
    formatos = [None, None, fmt_c, fmt_n, fmt_c, fmt_c, fmt_p, fmt_p, fmt_p, fmt_n]
    for n, x in enumerate(d["detalle"], start=1):
        escribir(ws, fila, [n, x["marca"], x["ventas"], x["unidades"], x["costo"], x["ganancia"], x["margen"], 100.0, x["participacion"], x["clientes"]],
                 formatos, Font(bold=True, color=VERDE), fondo_grupo)
        fila += 1
        for y in x["vendedores"]:
            escribir(ws, fila, [None, "    " + y["vendedor"], y["ventas"], y["unidades"], y["costo"], y["ganancia"], y["margen"],
                                y["de_marca"], y["participacion"], y["clientes"]], formatos, nivel=1)
            fila += 1
    if d["detalle"]:
        t = d["totales"]
        escribir(ws, fila, [None, "TOTAL", t["ventas"], t["unidades"], t["costo"], t["ganancia"], t["margen"], None, 100.0, t["clientes"]],
                 formatos, Font(bold=True, color=NARANJA), fondo_total)
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.freeze_panes = "C5"

    # Hoja 3: vendedor -> marcas
    ws = wb.create_sheet("Vendedor y marca")
    cols = [("#", 5), ("Vendedor / Marca", 34), ("Ventas C$", 17), ("Unidades", 11), ("Costo C$", 17), ("Ganancia C$", 17), ("Margen %", 10),
            ("% de la venta del vendedor", 11), ("% de la marca", 10), ("Clientes", 9)]
    encabezado(ws, "VENTAS POR VENDEDOR Y MARCA: QUÉ MARCAS VENDE CADA VENDEDOR", cols)
    fila = 5
    for n, x in enumerate(d["vendedores"], start=1):
        escribir(ws, fila, [n, x["vendedor"], x["ventas"], x["unidades"], x["costo"], x["ganancia"], x["margen"], 100.0, x["participacion"], x["clientes"]],
                 formatos, Font(bold=True, color=VERDE), fondo_grupo)
        fila += 1
        for y in x["marcas"]:
            escribir(ws, fila, [None, "    " + y["marca"], y["ventas"], y["unidades"], y["costo"], y["ganancia"], y["margen"],
                                y["de_vendedor"], y["de_marca"], y["clientes"]], formatos, nivel=1)
            fila += 1
    ws.cell(4, 9, "% de la marca (en fila del vendedor: % de la venta total)")
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.freeze_panes = "C5"

    # Hoja: gráfico de quién vende cada marca (barras 100% apiladas, marcas de mayor a menor venta)
    hoja_grafico_vendedores(wb, d, encabezado, escribir, fmt_c, fmt_p, borde)

    # Hojas 4 y 5: top 15 por margen
    for nombre, titulo, filas in (("Top 15 mayor margen", "TOP 15 MARCAS CON MAYOR MARGEN", d["top_mayor"]),
                                  ("Top 15 menor margen", "TOP 15 MARCAS CON MENOR MARGEN", d["top_menor"])):
        ws = wb.create_sheet(nombre)
        encabezado(ws, titulo, [("#", 5), ("Marca", 28), ("Ventas C$", 17), ("Unidades", 11), ("Costo C$", 17), ("Ganancia C$", 17),
                                ("Margen %", 10), ("% de la venta", 10), ("Vendedor principal", 30)])
        for n, x in enumerate(filas, start=1):
            fila = n + 4
            escribir(ws, fila, [n, x["marca"], x["ventas"], x["unidades"], x["costo"], x["ganancia"], x["margen"], x["participacion"],
                                x["principal"]["vendedor"] if x["principal"] else ""],
                     [None, None, fmt_c, fmt_n, fmt_c, fmt_c, fmt_p, fmt_p, None])
        ws.freeze_panes = "C5"

    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"top_marcas_{f['fecha_inicio']}_a_{f['fecha_fin']}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
