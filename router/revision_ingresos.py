"""Revisión de ingresos: a partir de una fecha de ingreso (orden de compra), cómo va la venta de lo que entró.

Por producto ingresado en el período (filtrable por proveedor o marca):
- Existencia antes del ingreso = existencia actual − movimientos desde el primer día de ingreso del período
  (ENTRADA y AJUSTE ENTRADA suman; SALIDA y AJUSTE SALIDA restan).
- Vendido desde el ingreso = salidas por factura − devoluciones de clientes (unidades, de transacciones_inventario).
- Monto vendido y clientes desde ventas_por_producto (Sub-Total 2, sin anuladas).
- Ritmo mensual antes (los N meses previos al ingreso) contra el ritmo después del ingreso, y meses para agotar lo actual.
El permiso es el mismo de la revisión de factura de ingreso ("revision_ingreso")."""
import io
from collections import defaultdict
from datetime import date, datetime, timedelta

from flask import Blueprint, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from utils.db import get_connection
from router.accesos import requiere_acceso
from router.productos_agotarse import lista_marcas
from router.seguimiento_ingresos import HINT, en_lista, lista_proveedores

revision_ingresos_bp = Blueprint("revision_ingresos", __name__)

VERDE, NARANJA = "027266", "FE6412"
ESTADOS = {"": "Todos", "sin_venta": "Sin venta", "con_venta": "Con venta", "agotado": "Agotado"}
ORDENES = {"vendido": "Más vendido (unid.)", "pct": "Mayor % vendido", "pct_asc": "Menor % vendido",
           "agotar": "Más meses para agotar", "descripcion": "Descripción"}
MESES_ANTES = (3, 6, 12)
DIAS_MES = 30.4


def ultima_fecha_ingreso():
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT MAX(fecha) FROM transacciones_inventario WHERE tipo_transaccion = 'ENTRADA' "
                       "AND tipo_documento_origen = 'ORDEN COMPRA'")
        r = cursor.fetchone()
        return r[0] if r and r[0] else date.today()
    finally:
        cursor.close()
        conn.close()


def leer_filtros(args):
    def fecha(nombre):
        try:
            return datetime.strptime(args.get(nombre, ""), "%Y-%m-%d").date()
        except ValueError:
            return None
    desde = fecha("desde") or ultima_fecha_ingreso()
    hasta = fecha("hasta") or desde
    if hasta < desde:
        desde, hasta = hasta, desde
    try:
        meses = int(args.get("meses_antes", 6))
    except ValueError:
        meses = 6
    return {"desde": desde, "hasta": hasta, "proveedor": (args.get("proveedor") or "").strip(),
            "marca": (args.get("marca") or "").strip(), "q": (args.get("q") or "").strip(),
            "meses_antes": meses if meses in MESES_ANTES else 6,
            "estado": args.get("estado") if args.get("estado") in ESTADOS else "",
            "orden": args.get("orden") if args.get("orden") in ORDENES else "vendido"}


def calcular(f):
    hoy = date.today()
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        # 1) Lo que ingresó por orden de compra en el período, por producto
        cursor.execute("SELECT codigo_producto AS codigo, MIN(fecha) AS fecha, MAX(fecha) AS fecha_ult, MAX(producto) AS producto, "
                       "MAX(marca) AS marca, SUM(cantidad) AS cantidad, SUM(total_mn) AS costo, "
                       "GROUP_CONCAT(DISTINCT id_documento_origen ORDER BY id_documento_origen SEPARATOR ', ') AS documentos, "
                       "GROUP_CONCAT(DISTINCT bodega SEPARATOR ', ') AS bodegas "
                       "FROM transacciones_inventario WHERE tipo_transaccion = 'ENTRADA' AND tipo_documento_origen = 'ORDEN COMPRA' "
                       "AND fecha BETWEEN %s AND %s GROUP BY codigo_producto HAVING SUM(cantidad) > 0", (f["desde"], f["hasta"]))
        lineas = cursor.fetchall()
        if not lineas:
            return []
        codigos = {x["codigo"] for x in lineas}
        catalogo = {r["codigo"]: r for r in en_lista(cursor, "SELECT `Codigo Producto` AS codigo, Nombre, `Numero Parte` AS parte, Marca, "
                                                            "`Proveedor Ultima Compra` AS proveedor FROM catalogo_productos "
                                                            "WHERE `Codigo Producto` IN ({IN})", codigos)}
        for x in lineas:
            cat = catalogo.get(x["codigo"], {})
            x["nombre"] = cat.get("Nombre") or x["producto"] or ""
            x["parte"] = cat.get("parte") or ""
            x["marca"] = (x["marca"] or cat.get("Marca") or "").strip()
            x["proveedor"] = (cat.get("proveedor") or "").strip()
            x["cantidad"] = float(x["cantidad"])
            x["costo"] = float(x["costo"] or 0)

        # 2) Filtros de proveedor, marca y búsqueda antes de leer movimientos
        def pasa(x):
            m = f["marca"].upper()
            if m and x["marca"].upper() != m and not x["marca"].upper().startswith(m + "-"):
                return False
            if f["proveedor"] and f["proveedor"].upper() not in x["proveedor"].upper():
                return False
            if f["q"]:
                q = f["q"].upper()
                return q in x["codigo"].upper() or q in x["nombre"].upper() or q in x["parte"].upper() or q in (x["documentos"] or "").upper()
            return True
        lineas = [x for x in lineas if pasa(x)]
        if not lineas:
            return []
        codigos = {x["codigo"] for x in lineas}
        inicio_previo = f["desde"] - timedelta(days=round(f["meses_antes"] * DIAS_MES))

        # 3) Existencia actual
        existencia = {r["codigo"]: float(r["e"] or 0) for r in en_lista(
            cursor, "SELECT Codigo_producto AS codigo, SUM(Cant_Final) AS e FROM existencias_bodega "
                    "WHERE Codigo_producto IN ({IN}) GROUP BY Codigo_producto", codigos)}

        # 4) Movimientos desde el inicio del período previo
        movs = en_lista(cursor, f"SELECT {HINT} codigo_producto AS codigo, fecha, tipo_transaccion AS tipo, "
                                "tipo_documento_origen AS doc, SUM(cantidad) AS cantidad FROM transacciones_inventario "
                                "WHERE codigo_producto IN ({IN}) AND fecha >= %s "
                                "GROUP BY codigo_producto, fecha, tipo_transaccion, tipo_documento_origen", codigos, (inicio_previo,))

        # 5) Venta en dinero y clientes desde el ingreso
        ventas = en_lista(cursor, "SELECT Codigo AS codigo, Fecha AS fecha, Cliente AS cliente, SUM(`Sub-Total 2`) AS monto "
                                  "FROM ventas_por_producto WHERE Codigo IN ({IN}) AND Fecha >= %s AND Estatus <> 'Anulado' "
                                  "GROUP BY Codigo, Fecha, Cliente", codigos, (f["desde"].isoformat(),))
    finally:
        cursor.close()
        conn.close()

    por_codigo = defaultdict(list)
    for m in movs:
        por_codigo[m["codigo"]].append(m)
    ventas_codigo = defaultdict(list)
    for v in ventas:
        ventas_codigo[v["codigo"]].append(v)

    for x in lineas:
        inicio = x["fecha"]
        neto_desde = vendido = devuelto = otros_ingresos = ajustes = previo = 0.0
        for m in por_codigo[x["codigo"]]:
            cant = float(m["cantidad"] or 0)
            es_factura = m["tipo"] == "SALIDA"
            es_devolucion = m["tipo"] == "ENTRADA" and m["doc"] == "DEVOLUCION"
            if m["fecha"] < inicio:
                if m["fecha"] >= inicio_previo:
                    previo += cant if es_factura else (-cant if es_devolucion else 0)
                continue
            neto_desde += cant if m["tipo"] in ("ENTRADA", "AJUSTE ENTRADA") else -cant
            if es_factura:
                vendido += cant
            elif es_devolucion:
                devuelto += cant
            elif m["tipo"] == "ENTRADA" and m["doc"] == "ORDEN COMPRA":
                otros_ingresos += cant
            else:
                ajustes += cant if m["tipo"] == "AJUSTE ENTRADA" else -cant
        actual = existencia.get(x["codigo"], 0.0)
        desde_txt = inicio.isoformat()
        v = [r for r in ventas_codigo[x["codigo"]] if r["fecha"] >= desde_txt]
        x["actual"] = actual
        x["antes"] = actual - neto_desde
        x["otros_ingresos"] = otros_ingresos - x["cantidad"]      # órdenes de compra después del período (o de otros días dentro)
        x["ajustes"] = ajustes
        x["vendido"] = vendido - devuelto
        # Si la existencia actual no cuadra con los movimientos (traslados o cargas que no están en transacciones), "antes" sale negativo
        x["inconsistente"] = x["antes"] < -0.005
        x["disponible"] = max(x["antes"], 0) + x["cantidad"]
        x["pct"] = x["vendido"] / x["disponible"] if x["disponible"] > 0 else 0
        x["pct_ingreso"] = min(x["vendido"] / x["cantidad"], 1) if x["cantidad"] else 0
        dias = max((hoy - inicio).days, 1)
        x["dias"] = dias
        x["ritmo_despues"] = x["vendido"] / (dias / DIAS_MES)
        x["ritmo_antes"] = previo / f["meses_antes"]
        x["meses_agotar"] = (actual / x["ritmo_despues"]) if x["ritmo_despues"] > 0 and actual > 0 else None
        x["monto"] = sum(float(r["monto"] or 0) for r in v)
        x["clientes"] = len({r["cliente"] for r in v})
        x["ultima_venta"] = max((r["fecha"] for r in v), default="")
        x["estado"] = "agotado" if actual <= 0 else ("con_venta" if x["vendido"] > 0 else "sin_venta")
    return lineas


def ordenar(lineas, orden):
    claves = {"vendido": lambda x: (-x["vendido"], x["nombre"]), "pct": lambda x: (-x["pct"], x["nombre"]),
              "pct_asc": lambda x: (x["pct"], x["nombre"]),
              "agotar": lambda x: (-(x["meses_agotar"] if x["meses_agotar"] is not None else 1e9 if x["actual"] > 0 else -1), x["nombre"]),
              "descripcion": lambda x: x["nombre"]}
    return sorted(lineas, key=claves[orden])


def resumen(lineas):
    r = {"productos": len(lineas), "ingresado": sum(x["cantidad"] for x in lineas), "costo": sum(x["costo"] for x in lineas),
         "antes": sum(x["antes"] for x in lineas), "actual": sum(x["actual"] for x in lineas),
         "vendido": sum(x["vendido"] for x in lineas), "monto": sum(x["monto"] for x in lineas),
         "estados": {k: sum(1 for x in lineas if x["estado"] == k) for k in ESTADOS if k},
         "inconsistentes": sum(1 for x in lineas if x["inconsistente"])}
    disponible = sum(x["disponible"] for x in lineas)
    r["pct"] = r["vendido"] / disponible if disponible > 0 else 0
    return r


def datos(f):
    todas = calcular(f)
    r = resumen(todas)
    filas = [x for x in todas if not f["estado"] or x["estado"] == f["estado"]]
    return ordenar(filas, f["orden"]), r


@revision_ingresos_bp.route("/revision_ingresos")
@requiere_acceso("revision_ingreso")
def reporte():
    f = leer_filtros(request.args)
    filas, r = datos(f)
    return render_template("revision_ingresos.html", f=f, filas=filas, r=r, estados=ESTADOS, ordenes=ORDENES,
                           meses_antes=MESES_ANTES, marcas=lista_marcas(), proveedores=lista_proveedores())


@revision_ingresos_bp.route("/revision_ingresos/excel")
@requiere_acceso("revision_ingreso")
def excel():
    f = leer_filtros(request.args)
    filas, r = datos(f)
    wb = Workbook()
    ws = wb.active
    ws.title = "Revisión de ingresos"
    blanco = Font(bold=True, color="FFFFFF")
    ws["A1"] = "Revisión de ingresos: cómo va la venta de lo que ingresó"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    ws["A2"] = (f"Ingreso del {f['desde']:%d/%m/%Y} al {f['hasta']:%d/%m/%Y} · Proveedor: {f['proveedor'] or 'todos'} · "
                f"Marca: {f['marca'] or 'todas'} · Ritmo previo: {f['meses_antes']} meses · Generado {datetime.now():%d/%m/%Y %H:%M}")
    ws["A3"] = ("Existencia antes = existencia actual − movimientos desde el ingreso. Vendido = facturado − devoluciones de clientes. "
                "Monto vendido sin IVA, ya con descuento. "
                "Existencia antes en rojo y negativa: la existencia actual no cuadra con los movimientos registrados (traslados o cargas).")
    ws["A3"].font = Font(italic=True, size=9, color="666666")
    columnas = [("Código", 11), ("Nº parte", 18), ("Descripción", 36), ("Marca", 14), ("Proveedor", 28), ("Fecha ingreso", 12),
                ("Documentos", 14), ("Bodegas", 14), ("Exist. antes", 10), ("Cant. ingresada", 10), ("Costo ingreso C$", 14),
                ("Otros ingresos después", 11), ("Ajustes", 9), ("Vendido desde ingreso", 11), ("% vendido (antes + ingreso)", 11),
                ("Exist. actual", 10), ("Monto vendido C$", 14), ("Clientes", 9), ("Última venta", 12),
                (f"Venta/mes antes ({f['meses_antes']} m)", 11), ("Venta/mes después", 11), ("Meses para agotar", 10), ("Estado", 11)]
    fila = 5
    for i, (titulo, ancho) in enumerate(columnas, 1):
        c = ws.cell(fila, i, titulo)
        c.font = blanco
        c.fill = PatternFill("solid", fgColor=VERDE)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(i)].width = ancho
    ws.row_dimensions[fila].height = 42
    for x in filas:
        fila += 1
        valores = [x["codigo"], x["parte"], x["nombre"], x["marca"], x["proveedor"], x["fecha"], x["documentos"], x["bodegas"],
                   x["antes"], x["cantidad"], x["costo"], x["otros_ingresos"], x["ajustes"], x["vendido"], x["pct"], x["actual"],
                   x["monto"], x["clientes"], datetime.strptime(x["ultima_venta"], "%Y-%m-%d").date() if x["ultima_venta"] else None,
                   x["ritmo_antes"], x["ritmo_despues"], x["meses_agotar"], ESTADOS[x["estado"]]]
        for i, v in enumerate(valores, 1):
            c = ws.cell(fila, i, v)
            if i in (6, 19):
                c.number_format = "dd/mm/yyyy"
            elif i in (11, 17):
                c.number_format = "#,##0.00"
            elif i == 15:
                c.number_format = "0.0%"
            elif i in (20, 21, 22):
                c.number_format = "#,##0.0"
            elif i in (9, 10, 12, 13, 14, 16, 18):
                c.number_format = "#,##0.##"
        if x["estado"] == "sin_venta":
            ws.cell(fila, 23).font = Font(bold=True, color=NARANJA)
        if x["inconsistente"]:
            ws.cell(fila, 9).font = Font(bold=True, color="B42318")
    fila += 1
    ws.cell(fila, 1, "TOTAL").font = Font(bold=True)
    for i, clave in ((9, "antes"), (10, "cantidad"), (11, "costo"), (14, "vendido"), (16, "actual"), (17, "monto")):
        c = ws.cell(fila, i, sum(x[clave] for x in filas))
        c.font = Font(bold=True)
        c.number_format = "#,##0.00" if i in (11, 17) else "#,##0.##"
    ws.freeze_panes = "D6"
    ws.auto_filter.ref = f"A5:{get_column_letter(len(columnas))}{max(fila - 1, 5)}"
    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"revision_ingresos_{f['desde']:%Y%m%d}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
