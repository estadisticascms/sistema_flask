"""Existencias y costo por bodega: una o varias bodegas a la vez, con total al costo y orden por montos.
Costo = existencia × Costo Promedio del catálogo (en córdobas, aunque la moneda del producto sea U$). El Monto Final del Reporte de
Análisis de Inventario no sirve por bodega: arrastra diferencias de costo de los traslados (montos sin unidades, costos inflados).
Solo si el producto no tiene costo promedio en el catálogo se usa ese Monto Final.
Cada producto lleva además su última compra y última venta (transacciones de inventario) y los precios 1 a 4 del catálogo en C$.
Rotación (mismo criterio que Productos con poco movimiento): meses de existencia = existencia total en todas las bodegas ÷ venta
mensual neta de los últimos 12 meses. Se vende: menos de 12 meses · Lento: 12 a 24 · Muy lento: 24 o más · Sin venta en 12 meses."""
import io
from datetime import datetime

from flask import Blueprint, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.pagebreak import Break

from utils.db import get_connection
from router.accesos import requiere_acceso
from router.equivalentes import equivalentes_catalogo, texto_equivalentes
from router.productos_sin_movimiento import TC_DEFECTO
from router.sugerido_compras import a_fecha, en_lotes

existencias_bodegas_bp = Blueprint("existencias_bodegas", __name__)

ROTACION = {"se_vende": "Se vende", "lento": "Lento", "muy_lento": "Muy lento", "sin_venta": "Sin venta 12 m"}
MESES_LENTO, MESES_MUY_LENTO = 12, 24

MAX_FILAS_PANTALLA = 2000        # el Excel lleva todo
# Qué productos se muestran
MOSTRAR = {
    "existencia": "Solo con existencia",
    "movimiento": "Con movimiento en bodega (incluye negativos y saldos de costo)",
    "catalogo": "Todo el catálogo (incluye los que no tienen existencia)",
}
VERDE, NARANJA = "027266", "FE6412"
SIN_COSTO = float("inf")
ORDENES = {
    "costo_total_desc": ("Mayor costo total", lambda x: (-x["costo_total"], x["codigo"])),
    "costo_total_asc": ("Menor costo total", lambda x: (x["costo_total"], x["codigo"])),
    "costo_unit_desc": ("Mayor costo unitario", lambda x: (-(x["costo_unit"] or 0), x["codigo"])),
    "costo_unit_asc": ("Menor costo unitario", lambda x: (SIN_COSTO if x["costo_unit"] is None else x["costo_unit"], x["codigo"])),
    "existencia_desc": ("Mayor existencia", lambda x: (-x["existencia"], x["codigo"])),
    "marca": ("Marca y descripción", lambda x: (x["marca"], x["nombre"], x["codigo"])),
    "nombre": ("Descripción", lambda x: (x["nombre"], x["codigo"])),
}


def leer_filtros(fuente):
    return {
        "bodegas": sorted({b.strip() for b in fuente.getlist("bodega") if b.strip()}),
        "marcas": sorted({m.strip() for m in fuente.getlist("marca") if m.strip()}),
        "proveedores": sorted({p.strip() for p in fuente.getlist("proveedor") if p.strip()}),
        "q": (fuente.get("q") or "").strip(),
        "orden": fuente.get("orden") if fuente.get("orden") in ORDENES else "costo_total_desc",
        "rotacion": fuente.get("rotacion") if fuente.get("rotacion") in ROTACION else "",
        "mostrar": leer_mostrar(fuente),
        "tc": tipo_cambio(fuente.get("tc")),
    }


def leer_mostrar(fuente):
    """Productos a mostrar; por defecto solo con existencia. Los enlaces viejos con la casilla solo_con_existencia=0 siguen
    sirviendo (= con movimiento en bodega)."""
    if fuente.get("mostrar") in MOSTRAR:
        return fuente.get("mostrar")
    return "movimiento" if fuente.get("solo_con_existencia") == "0" else "existencia"


def tipo_cambio(valor):
    try:
        tc = float(valor or TC_DEFECTO)
    except ValueError:
        return TC_DEFECTO
    return tc if 1 <= tc <= 1000 else TC_DEFECTO


def params_url(f):
    p = [("bodega", b) for b in f["bodegas"]]
    p += [("marca", m) for m in f["marcas"]]
    p += [("proveedor", m) for m in f["proveedores"]]
    p += [(k, f[k]) for k in ("q", "orden", "rotacion") if f[k]]
    if f["tc"] != TC_DEFECTO:
        p.append(("tc", f["tc"]))
    return p + [("mostrar", f["mostrar"])]


def descripcion_filtros(f):
    partes = [("Bodega: " if len(f["bodegas"]) == 1 else "Bodegas: ") + ", ".join(f["bodegas"]) if f["bodegas"] else "Todas las bodegas"]
    if f["proveedores"]:
        partes.append(("Proveedor: " if len(f["proveedores"]) == 1 else "Proveedores: ") + ", ".join(f["proveedores"]))
    if f["marcas"]:
        partes.append(("Marca: " if len(f["marcas"]) == 1 else "Marcas: ") + ", ".join(f["marcas"]))
    if f["q"]:
        partes.append(f"Búsqueda: {f['q']}")
    if f["rotacion"]:
        partes.append(f"Rotación: {ROTACION[f['rotacion']]}")
    if f["mostrar"] != "existencia":
        partes.append(MOSTRAR[f["mostrar"]])
    return " · ".join(partes)


def lista_bodegas():
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT DISTINCT Bodega FROM existencias_bodega WHERE Bodega IS NOT NULL AND Bodega <> '' ORDER BY Bodega")
        return [r[0] for r in cursor.fetchall()]
    finally:
        cursor.close()
        conn.close()


def lista_marcas():
    """Marcas presentes en existencias, con cuántos productos tienen unidades."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT TRIM(Marca), COUNT(DISTINCT CASE WHEN Cant_Final > 0 THEN Codigo_producto END) FROM existencias_bodega "
                       "WHERE Marca IS NOT NULL AND TRIM(Marca) <> '' GROUP BY TRIM(Marca) ORDER BY TRIM(Marca)")
        return cursor.fetchall()
    finally:
        cursor.close()
        conn.close()


def lista_proveedores():
    """Proveedores de última compra (catálogo) con cuántos productos tienen existencia."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("""
            SELECT TRIM(p.`Proveedor Ultima Compra`), COUNT(DISTINCT e.Codigo_producto)
            FROM existencias_bodega e JOIN catalogo_productos p ON p.`Codigo Producto` = e.Codigo_producto
            WHERE e.Cant_Final > 0 AND p.`Proveedor Ultima Compra` IS NOT NULL AND TRIM(p.`Proveedor Ultima Compra`) <> ''
            GROUP BY 1 ORDER BY 1
        """)
        return cursor.fetchall()
    finally:
        cursor.close()
        conn.close()


def clasificacion():
    """({código: (segmento, familia, subfamilia)} de clase_prod, {código: Equivalencias} del catálogo de productos)."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT codigo, segmento, familia, subfamilia FROM clase_prod")
        clase = {str(c).strip(): (s, fa, sf) for c, s, fa, sf in cursor.fetchall()}
        cursor.execute("SELECT `Codigo Producto`, Equivalencias FROM catalogo_productos "
                       "WHERE Equivalencias IS NOT NULL AND TRIM(Equivalencias) <> ''")
        equivalencias = {str(c).strip(): " ".join(e.split()) for c, e in cursor.fetchall() if c}
        return clase, equivalencias
    finally:
        cursor.close()
        conn.close()


def compras_ventas_precios(codigos, tc):
    """{código: {ultima_compra, origen_compra, ultima_venta, precios}}.
    Última compra = último ingreso por orden de compra; si nunca se compró, el último ajuste de entrada (en 2021 = inventario inicial).
    Última venta = última salida en transacciones de inventario (mismo criterio que Productos sin movimiento).
    Precios = Precio 1 a 4 del catálogo, en C$ (los de U$ × tipo de cambio)."""
    if not codigos:
        return {}
    conn = get_connection()
    cursor = conn.cursor()
    try:
        compras = dict(en_lotes(cursor, "SELECT codigo_producto, MAX(fecha) FROM transacciones_inventario WHERE codigo_producto IN ({IN}) "
                                        "AND tipo_transaccion = 'ENTRADA' AND tipo_documento_origen = 'ORDEN COMPRA' GROUP BY codigo_producto", codigos))
        sin_compra = [c for c in codigos if not compras.get(c)]
        ajustes = dict(en_lotes(cursor, "SELECT codigo_producto, MAX(fecha) FROM transacciones_inventario WHERE codigo_producto IN ({IN}) "
                                        "AND tipo_transaccion = 'AJUSTE ENTRADA' GROUP BY codigo_producto", sin_compra)) if sin_compra else {}
        ventas = dict(en_lotes(cursor, "SELECT codigo_producto, MAX(fecha) FROM transacciones_inventario WHERE codigo_producto IN ({IN}) "
                                       "AND tipo_transaccion = 'SALIDA' GROUP BY codigo_producto", codigos))
        precios = {r[0]: r for r in en_lotes(cursor, "SELECT `Codigo Producto`, Moneda, `Precio 1`, `Precio 2`, `Precio 3`, `Precio 4`, "
                                                     "`Costo Promedio`, `Ultimo Costo`, `Codigo SAC`, `Proveedor Ultima Compra` "
                                                     "FROM catalogo_productos WHERE `Codigo Producto` IN ({IN})", codigos)}
    finally:
        cursor.close()
        conn.close()
    datos = {}
    for c in codigos:
        compra, origen = compras.get(c), "compra"
        if not compra and ajustes.get(c):
            compra = ajustes[c]
            origen = "inicial" if a_fecha(compra).year <= 2021 else "ajuste"
        p = precios.get(c)
        factor = tc if p and (p[1] or "U$") != "C$" else 1.0
        datos[c] = {"ultima_compra": a_fecha(compra) if compra else None, "origen_compra": origen if compra else None,
                    "ultima_venta": a_fecha(ventas[c]) if ventas.get(c) else None,
                    "precios": [float(v or 0) * factor or None for v in p[2:6]] if p else [None] * 4,
                    # costos del catálogo (en C$ aunque la moneda del producto sea U$) y código SAC (arancel)
                    "costo_promedio": float(p[6] or 0) or None if p else None, "ultimo_costo": float(p[7] or 0) or None if p else None,
                    "sac": (str(p[8]).strip() or None) if p and p[8] is not None else None,
                    "proveedor": " ".join(str(p[9] or "").split()) or None if p else None}
    return datos


def agregar_compras_ventas_precios(filas, tc):
    extra = compras_ventas_precios([x["codigo"] for x in filas], tc)
    for x in filas:
        x.update(extra.get(x["codigo"]) or {"ultima_compra": None, "origen_compra": None, "ultima_venta": None, "precios": [None] * 4,
                                           "costo_promedio": None, "ultimo_costo": None, "sac": None,
                                           "proveedor": None})
    return filas


def clasificar_rotacion(filas):
    """Agrega a cada producto su rotación con los datos de Productos con poco movimiento (caché de 10 minutos)."""
    from router.estrategia_productos import datos_base   # aquí para no cargar ese módulo al importar este
    base = datos_base()
    for x in filas:
        existencia = base["existencias"].get(x["codigo"], 0.0)   # todas las bodegas, solo saldos positivos
        v12 = base["ventas"].get(x["codigo"], (0.0, 0.0, 0))[0]
        mensual = v12 / 12
        meses = existencia / mensual if mensual > 0 else None
        if mensual <= 0:
            clase = "sin_venta"
        elif meses >= MESES_MUY_LENTO:
            clase = "muy_lento"
        elif meses >= MESES_LENTO:
            clase = "lento"
        else:
            clase = "se_vende"
        ingreso = base["ingreso"].get(x["codigo"])
        x.update(rotacion=clase, venta_mensual=mensual, meses_existencia=meses,
                 # compra de menos de 3 meses: puede verse lento solo porque es nueva
                 compra_reciente=bool(ingreso and (base["fin"] - ingreso).days <= 92 and clase != "se_vende"))
    return base["fin"]


ORIGEN_COMPRA = {"compra": "", "inicial": "inventario inicial", "ajuste": "ajuste de entrada (sin compras)"}


def calcular(f):
    where, params = ["(Cant_Final <> 0 OR `Monto Final` <> 0)"], []
    if f["bodegas"]:
        where.append(f"Bodega IN ({', '.join(['%s'] * len(f['bodegas']))})")
        params += f["bodegas"]
    if f["marcas"]:
        where.append(f"TRIM(Marca) IN ({', '.join(['%s'] * len(f['marcas']))})")
        params += f["marcas"]
    if f["proveedores"]:
        where.append(f"Codigo_producto IN (SELECT `Codigo Producto` FROM catalogo_productos "
                     f"WHERE TRIM(`Proveedor Ultima Compra`) IN ({', '.join(['%s'] * len(f['proveedores']))}))")
        params += f["proveedores"]
    for palabra in f["q"].split():
        where.append("(Codigo_producto LIKE %s OR Producto LIKE %s OR `Número Parte` LIKE %s)")
        params += [f"%{palabra}%"] * 3

    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute(f"""
            SELECT Bodega, Codigo_producto, Producto, `Número Parte`, Marca, UOM, Cant_Final, `Monto Final`
            FROM existencias_bodega WHERE {' AND '.join(where)}
        """, params)
        registros = cursor.fetchall()
        # Costo promedio del catálogo (en C$ aunque la moneda del producto sea U$)
        cursor.execute("SELECT `Codigo Producto`, `Costo Promedio` FROM catalogo_productos WHERE `Costo Promedio` > 0")
        costos = {c: float(v) for c, v in cursor.fetchall()}
    finally:
        cursor.close()
        conn.close()

    productos, bodegas, fuera, sin_costo = {}, {}, 0.0, set()
    for bodega, codigo, nombre, parte, marca, uom, cantidad, monto_final in registros:
        cantidad, costo_prom = float(cantidad or 0), costos.get(codigo, 0.0)
        if costo_prom > 0:
            monto = cantidad * costo_prom
        else:   # sin costo en el catálogo: lo que diga el reporte de inventario
            monto = float(monto_final or 0)
            if cantidad > 0:
                sin_costo.add(codigo)
        # Las existencias negativas quedan fuera, pero se informa su valor
        if f["mostrar"] == "existencia" and cantidad <= 0:
            fuera += monto
            continue
        x = productos.setdefault(codigo, {"codigo": codigo, "nombre": (nombre or "").strip(), "numero_parte": (parte or "").strip(),
                                          "marca": (marca or "").strip() or "Sin marca", "uom": uom or "",
                                          "existencia": 0.0, "costo_total": 0.0, "detalle": [], "montos": []})
        x["existencia"] += cantidad
        x["costo_total"] += monto
        x["detalle"].append((bodega, cantidad))
        x["montos"].append((bodega, monto, cantidad))
        b = bodegas.setdefault(bodega, {"bodega": bodega, "productos": 0, "unidades": 0.0, "costo": 0.0})
        b["productos"] += 1
        b["unidades"] += cantidad
        b["costo"] += monto

    if f["mostrar"] == "catalogo":
        agregar_sin_existencia(f, productos)
    filas = list(productos.values())
    for x in filas:
        x["costo_unit"] = x["costo_total"] / x["existencia"] if x["existencia"] > 0 else None
        x["detalle"].sort(key=lambda d: -d[1])
    filas.sort(key=ORDENES[f["orden"]][1])
    corte = clasificar_rotacion(filas)
    resumen_rot = {k: {"productos": 0, "costo": 0.0} for k in ROTACION}
    for x in filas:
        resumen_rot[x["rotacion"]]["productos"] += 1
        resumen_rot[x["rotacion"]]["costo"] += x["costo_total"]
    if f["rotacion"]:
        filas = [x for x in filas if x["rotacion"] == f["rotacion"]]
        bodegas = {}
        for x in filas:
            for bodega, cantidad in x["detalle"]:
                bodegas.setdefault(bodega, {"bodega": bodega, "productos": 0, "unidades": 0.0, "costo": 0.0})
            for bodega, monto, cantidad in x["montos"]:
                b = bodegas[bodega]
                b["productos"] += 1
                b["unidades"] += cantidad
                b["costo"] += monto

    total = sum(x["costo_total"] for x in filas)
    por_bodega = sorted(bodegas.values(), key=lambda b: -b["costo"])
    for b in por_bodega:
        b["pct"] = b["costo"] / total * 100 if total else 0
    return filas, por_bodega, {"productos": len(filas), "unidades": sum(x["existencia"] for x in filas), "costo": total,
                               "bodegas": len(por_bodega), "fuera": fuera, "rotacion": resumen_rot, "corte": corte,
                               "sin_costo": len(sin_costo & {x["codigo"] for x in filas})}


def agregar_sin_existencia(f, productos):
    """Todo el catálogo: agrega con existencia 0 los productos del catálogo (con los mismos filtros de marca, proveedor y
    búsqueda) que no tienen existencia en las bodegas elegidas."""
    where, params = [], []
    if f["marcas"]:
        where.append(f"TRIM(Marca) IN ({', '.join(['%s'] * len(f['marcas']))})")
        params += f["marcas"]
    if f["proveedores"]:
        where.append(f"TRIM(`Proveedor Ultima Compra`) IN ({', '.join(['%s'] * len(f['proveedores']))})")
        params += f["proveedores"]
    for palabra in f["q"].split():
        where.append("(`Codigo Producto` LIKE %s OR Nombre LIKE %s OR `Numero Parte` LIKE %s)")
        params += [f"%{palabra}%"] * 3
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT `Codigo Producto`, Nombre, `Numero Parte`, Marca, `Unidad Medida` FROM catalogo_productos"
                       + (" WHERE " + " AND ".join(where) if where else ""), params)
        catalogo = cursor.fetchall()
    finally:
        cursor.close()
        conn.close()
    for codigo, nombre, parte, marca, uom in catalogo:
        if codigo and codigo not in productos:
            productos[codigo] = {"codigo": codigo, "nombre": (nombre or "").strip(), "numero_parte": (parte or "").strip(),
                                 "marca": (marca or "").strip() or "Sin marca", "uom": uom or "",
                                 "existencia": 0.0, "costo_total": 0.0, "detalle": [], "montos": []}


def texto_detalle(x):
    return " · ".join(f"{b}: {c:,.2f}".replace(".00", "") for b, c in x["detalle"])


# -----------------------------
# Vistas
# -----------------------------
@existencias_bodegas_bp.route("/existencias_bodegas")
@requiere_acceso("existencias_bodegas")
def reporte():
    f = leer_filtros(request.args)
    filas, por_bodega, t = calcular(f)
    return render_template("existencias_bodegas.html", f=f, mostrar=MOSTRAR, filas=agregar_compras_ventas_precios(filas[:MAX_FILAS_PANTALLA], f["tc"]), t=t, por_bodega=por_bodega,
                           bodegas=lista_bodegas(), marcas=lista_marcas(), proveedores=lista_proveedores(), ordenes=ORDENES, params=params_url(f),
                           filtros_txt=descripcion_filtros(f), texto_detalle=texto_detalle, origen_compra=ORIGEN_COMPRA,
                           rotaciones=ROTACION, meses_lento=MESES_LENTO, meses_muy_lento=MESES_MUY_LENTO)


# Estilos del Excel: se crean una sola vez y se reutilizan en todas las celdas (crearlos por celda lo hacía muy lento)
F_ENCABEZADO = Font(bold=True, color="FFFFFF")
F_NEGRITA = Font(bold=True)
F_ROJO, F_ROJO_NEGRITA = Font(color="B42318"), Font(bold=True, color="B42318")
F_ROTACION = {"se_vende": Font(bold=True, color=VERDE), "lento": Font(bold=True, color="854D0E"),
              "muy_lento": Font(bold=True, color="9A3412"), "sin_venta": Font(bold=True, color="B42318")}
RELLENO = {VERDE: PatternFill("solid", fgColor=VERDE), NARANJA: PatternFill("solid", fgColor=NARANJA)}
CENTRO = Alignment(horizontal="center", vertical="center", wrap_text=True)
MONEDA, CANTIDAD, FECHA = "#,##0.00", "#,##0.##", "dd/mm/yyyy"


def celda(ws, valor, formato=None, fuente=None, texto=False):
    """Celda para una hoja de escritura rápida (write-only). texto=True: un '=' inicial del inventario no se vuelve fórmula."""
    c = WriteOnlyCell(ws, value=valor if valor != "" else None)
    if texto and c.data_type == "f":
        c.data_type = "s"
    if formato and valor is not None:
        c.number_format = formato
    if fuente:
        c.font = fuente
    return c


def fila_encabezados(ws, columnas):
    """Anchos de columna y fila de encabezados (verde; naranja los de costo total)."""
    for i, (_, ancho) in enumerate(columnas, start=1):
        ws.column_dimensions[get_column_letter(i)].width = ancho
    fila = []
    for nombre, _ in columnas:
        c = WriteOnlyCell(ws, value=nombre)
        c.font, c.alignment = F_ENCABEZADO, CENTRO
        c.fill = RELLENO[NARANJA if nombre.startswith("Costo total") else VERDE]
        fila.append(c)
    return fila


@existencias_bodegas_bp.route("/existencias_bodegas/excel")
@requiere_acceso("existencias_bodegas")
def excel():
    f = leer_filtros(request.args)
    filas, por_bodega, t = calcular(f)
    agregar_compras_ventas_precios(filas, f["tc"])
    # Escritura rápida (write-only): las filas se escriben en orden y no se guardan todas en memoria
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("Existencias")
    columnas = [("Código", 12), ("Nº parte", 20), ("Descripción", 42), ("Equivalencias", 34),
                ("Equivalentes en catálogo (código marca: Precio 1 C$)", 60), ("Marca", 16), ("Segmento", 16),
                ("Familia", 22), ("Subfamilia", 24), ("Unidad", 8), ("Bodegas", 44), ("Existencia", 11), ("Costo unitario C$", 14),
                ("Costo total C$", 16), ("Última compra", 12), ("Origen", 14), ("Última venta", 12),
                ("Precio 1 C$", 12), ("Precio 2 C$", 12), ("Precio 3 C$", 12), ("Precio 4 C$", 12),
                ("Valor total a Precio 1 C$", 17), ("Rotación", 15), ("Meses de existencia", 11), ("Venta mensual (12 m)", 11),
                ("Costo promedio C$ (catálogo)", 14), ("Último costo C$ (catálogo)", 14), ("Código SAC", 18),
                ("Proveedor última compra", 34)]
    ft = 4
    encabezado = fila_encabezados(ws, columnas)
    ws.freeze_panes = f"D{ft + 1}"
    ws.auto_filter.ref = f"A{ft}:AC{ft + max(len(filas), 1)}"
    ws.append([celda(ws, "Grupo Comersa · Existencias y costo por bodega", fuente=Font(bold=True, size=14, color=VERDE))])
    ws.append([celda(ws, f"{descripcion_filtros(f)} · Orden: {ORDENES[f['orden']][0]} · Precios del catálogo en C$ (U$ × TC {f['tc']:g}) · "
                         f"Equivalentes en catálogo = otros códigos nuestros del mismo repuesto, del menor al mayor Precio 1 · "
                         f"Valor total a Precio 1 = existencia × Precio 1 · Última compra = último ingreso por orden de compra · Rotación: meses de existencia (todas las bodegas) ÷ venta mensual "
                         f"de 12 meses; se vende < {MESES_LENTO}, lento {MESES_LENTO}–{MESES_MUY_LENTO}, muy lento ≥ {MESES_MUY_LENTO} · "
                         f"Generado {datetime.now():%d/%m/%Y %H:%M}", fuente=Font(size=9, color="52514E"))])
    ws.append([])
    ws.append(encabezado)
    clase, equivalencias = clasificacion()
    equivalentes = equivalentes_catalogo(f["tc"])
    for n, x in enumerate(filas, start=ft + 1):
        codigo = str(x["codigo"]).strip()
        seg, fam, sub = clase.get(codigo, (None, None, None))
        fila = [celda(ws, v, texto=True) for v in (x["codigo"], x["numero_parte"], x["nombre"], equivalencias.get(codigo),
                                                   texto_equivalentes(equivalentes.get(codigo)), x["marca"], seg or "Sin clasificar",
                                                   fam or "Sin clasificar", sub or "Sin clasificar", x["uom"], texto_detalle(x))]
        fila += [celda(ws, x["existencia"], CANTIDAD), celda(ws, x["costo_unit"], MONEDA), celda(ws, x["costo_total"], MONEDA),
                 celda(ws, x["ultima_compra"], FECHA),
                 celda(ws, ORIGEN_COMPRA.get(x["origen_compra"]) if x["ultima_compra"] else "sin ingresos", texto=True),
                 celda(ws, x["ultima_venta"], FECHA)]
        fila += [celda(ws, round(precio, 2) if precio else None, MONEDA) for precio in x["precios"]]
        # Existencia valorada al precio de primera (Precio 1); vacío si el catálogo no tiene precio
        fila.append(celda(ws, f"=ROUND(L{n}*R{n},2)" if x["precios"][0] else None, MONEDA))
        fila.append(celda(ws, ROTACION[x["rotacion"]] + (" (compra reciente)" if x["compra_reciente"] else ""), fuente=F_ROTACION[x["rotacion"]]))
        fila.append(celda(ws, round(x["meses_existencia"], 1) if x["meses_existencia"] is not None else None, "#,##0.0"))
        fila.append(celda(ws, round(x["venta_mensual"], 2), CANTIDAD))
        for clave in ("costo_promedio", "ultimo_costo"):
            fila.append(celda(ws, round(x[clave], 2), MONEDA) if x[clave] else celda(ws, "Sin costo", fuente=F_ROJO_NEGRITA))
        fila.append(celda(ws, x["sac"], texto=True) if x["sac"] else celda(ws, "Sin SAC", fuente=F_ROJO))
        fila.append(celda(ws, x["proveedor"], texto=True) if x["proveedor"] else celda(ws, "Sin proveedor", fuente=F_ROJO))
        ws.append(fila)
    if filas:
        tot = ft + len(filas) + 1
        totales = {1: celda(ws, f"Total · {len(filas):,} productos", fuente=F_NEGRITA)}
        for col, formato in ((12, CANTIDAD), (14, MONEDA), (22, MONEDA)):
            letra = get_column_letter(col)
            totales[col] = celda(ws, f"=SUM({letra}{ft + 1}:{letra}{tot - 1})", formato, F_NEGRITA)
        ws.append([totales.get(col) for col in range(1, 23)])

    hoja = wb.create_sheet("Por bodega")
    hoja.append(fila_encabezados(hoja, [("Bodega", 34), ("Productos", 11), ("Unidades", 13), ("Costo total C$", 17), ("% del costo", 11),
                                        ("Valor a Precio 1 C$", 18)]))
    valor_precio1 = {}
    for x in filas:
        for b, cant in x["detalle"]:
            valor_precio1[b] = valor_precio1.get(b, 0) + cant * round(x["precios"][0] or 0, 2)
    for b in por_bodega:
        hoja.append([celda(hoja, b["bodega"], texto=True), celda(hoja, b["productos"], "#,##0"), celda(hoja, b["unidades"], CANTIDAD),
                     celda(hoja, b["costo"], MONEDA), celda(hoja, b["pct"] / 100, "0.0%"),
                     celda(hoja, round(valor_precio1.get(b["bodega"], 0), 2), MONEDA)])
    if por_bodega:
        tot = len(por_bodega) + 2
        hoja.append([celda(hoja, "Total", fuente=F_NEGRITA), None]
                    + [celda(hoja, f"=SUM({l}2:{l}{tot - 1})", formato, F_NEGRITA) if l else None
                       for l, formato in (("C", CANTIDAD), ("D", MONEDA), (None, None), ("F", MONEDA))])

    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"existencias_costo_bodegas_{datetime.now():%Y-%m-%d}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# -----------------------------
# Excel para conteo físico: índice + por familia y subfamilia, una columna por bodega, total del sistema, conteo físico y diferencia
# -----------------------------
SIN_FAMILIA = "Sin clasificar"
SIN_SUBFAMILIA = "Sin subfamilia"


@existencias_bodegas_bp.route("/existencias_bodegas/conteo")
@requiere_acceso("existencias_bodegas")
def excel_conteo():
    f = leer_filtros(request.args)
    filas, _, _ = calcular(f)
    clase, equivalencias = clasificacion()
    bodegas = sorted({b for x in filas for b, _ in x["detalle"]})
    nb = len(bodegas)

    # Columnas: Código, Nº parte, Equivalencia, Descripción, Marca, Unidad, <bodegas>, Total sistema, Conteo físico, Diferencia
    c_bod = 7
    c_tot, c_conteo, c_dif = c_bod + nb, c_bod + nb + 1, c_bod + nb + 2
    L = get_column_letter
    fino, grueso = Side(style="thin", color="000000"), Side(style="medium", color="000000")
    borde = Border(left=fino, right=fino, top=fino, bottom=fino)
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    izq = Alignment(horizontal="left", vertical="center", wrap_text=True)
    NUM = '#,##0;-#,##0;"-"'

    wb = Workbook()
    ws = wb.active
    ws.title = "Conteo físico"
    ws["A1"] = "Grupo Comersa · Inventario por familia y bodega"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = (f"{descripcion_filtros(f)} · Existencias del sistema al {datetime.now():%d/%m/%Y %H:%M}. "
                f"Columna {L(c_conteo)} para el conteo físico; {L(c_dif)} calcula la diferencia (conteo − sistema).")
    ws["A2"].font = Font(italic=True, size=9)

    enc = 4
    nombres = ["Código", "Nº parte", "Equivalencia", "Descripción", "Marca", "Unidad"] + bodegas + ["Total sistema", "Conteo físico", "Diferencia"]
    anchos = [11, 18, 34, 40, 11, 7] + [8] * nb + [8, 13, 11]
    for i, (nombre, ancho) in enumerate(zip(nombres, anchos), start=1):
        c = ws.cell(row=enc, column=i, value=nombre)
        c.font = Font(bold=True, size=9)
        c.border = Border(left=fino, right=fino, top=grueso, bottom=grueso)
        vertical = c_bod <= i <= c_tot
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, text_rotation=90 if vertical else 0)
        ws.column_dimensions[L(i)].width = ancho
    ws.row_dimensions[enc].height = 70 if nb else 30

    # Agrupar por familia y subfamilia (sin clasificar al final) y ordenar por número de parte
    grupos = {}
    for x in filas:
        _, fam, sub = clase.get(str(x["codigo"]).strip(), (None, None, None))
        fam = (fam or "").strip() or SIN_FAMILIA
        sub = (sub or "").strip() or SIN_SUBFAMILIA
        grupos.setdefault(fam, {}).setdefault(sub, []).append(x)
    orden_fam = sorted(grupos, key=lambda k: (k == SIN_FAMILIA, k.upper()))

    def titulo(n, texto, tamano, relleno):
        c = ws.cell(row=n, column=1, value=texto)
        c.font = Font(bold=True, size=tamano)
        ws.merge_cells(start_row=n, start_column=1, end_row=n, end_column=c_dif)
        for col in range(1, c_dif + 1):
            celda = ws.cell(row=n, column=col)
            celda.border = Border(top=grueso, bottom=grueso, left=grueso if col == 1 else None,
                                  right=grueso if col == c_dif else None)
            if relleno:
                celda.fill = PatternFill("solid", fgColor=relleno)
        ws.row_dimensions[n].height = 18

    def subtotal(n, texto, articulos, ini, fin, tamano, relleno=None):
        # SUBTOTAL ignora los subtotales anidados, así familia y total general no cuentan dos veces
        ws.cell(row=n, column=1, value=texto)
        ws.cell(row=n, column=6, value=f"{articulos:,} artículo{'s' if articulos != 1 else ''}")
        for col in sumables:
            ws.cell(row=n, column=col, value=f"=SUBTOTAL(9,{L(col)}{ini}:{L(col)}{fin})").number_format = NUM
        for col in range(1, c_dif + 1):
            c = ws.cell(row=n, column=col)
            c.font = Font(bold=True, size=tamano)
            c.border = Border(left=fino, right=fino, top=grueso, bottom=Side(style="double", color="000000"))
            if relleno:
                c.fill = PatternFill("solid", fgColor=relleno)
            if col >= 6:
                c.alignment = centro

    def filas_productos(ws, n, prods):
        for x in prods:
            codigo = str(x["codigo"]).strip()
            por_bod = {}
            for b, cant in x["detalle"]:
                por_bod[b] = por_bod.get(b, 0) + cant
            for col, valor in ((1, x["codigo"]), (2, x["numero_parte"]), (3, equivalencias.get(codigo)), (4, x["nombre"]),
                               (5, x["marca"]), (6, x["uom"])):
                celda_texto(ws, n, col, valor)
                ws.cell(row=n, column=col).alignment = centro if col in (5, 6) else izq
            for j, b in enumerate(bodegas):
                ws.cell(row=n, column=c_bod + j, value=por_bod.get(b, 0))
            ws.cell(row=n, column=c_tot, value=f"=SUM({L(c_bod)}{n}:{L(c_tot - 1)}{n})" if nb else x["existencia"])
            ws.cell(row=n, column=c_dif, value=f'=IF({L(c_conteo)}{n}="","",{L(c_conteo)}{n}-{L(c_tot)}{n})')
            for col in range(1, c_dif + 1):
                c = ws.cell(row=n, column=col)
                c.border = borde
                c.font = Font(size=8, bold=(col == c_tot))
                if col >= c_bod:
                    c.number_format = NUM
                    c.alignment = centro
            n += 1
        return n

    n = enc + 1
    sumables = list(range(c_bod, c_conteo + 1)) + [c_dif]
    primera_prod = n
    indice = []                                   # (familia, subfamilia | None, artículos, existencia, fila)
    for fam in orden_fam:
        subs = grupos[fam]
        fila_fam = ini_fam = n                    # sin fila de familia: cada subfamilia lleva "FAMILIA | Subfamilia"
        pos_fam = len(indice)
        for sub in sorted(subs, key=lambda k: (k == SIN_SUBFAMILIA, k.upper())):
            prods = sorted(subs[sub], key=lambda x: (x["numero_parte"] or "", x["codigo"]))
            indice.append((fam, sub, len(prods), sum(x["existencia"] for x in prods), n))
            titulo(n, f"{fam.upper()} | {sub}", 11, "EDEDED")
            n += 1
            n = filas_productos(ws, n, prods)
            subtotal(n, f"Subtotal {sub}", len(prods), n - len(prods), n - 1, 8)
            n += 1
        articulos = sum(len(p) for p in subs.values())
        indice.insert(pos_fam, (fam, None, articulos, sum(x["existencia"] for p in subs.values() for x in p), fila_fam))
        subtotal(n, f"Subtotal familia {fam}", articulos, ini_fam, n - 1, 9, "D9D9D9")
        ws.row_breaks.append(Break(id=n))          # cada familia empieza en hoja nueva al imprimir
        n += 1
    if filas:
        n += 1
        ws.cell(row=n, column=1, value="TOTAL GENERAL")
        ws.cell(row=n, column=6, value=f"{len(filas):,} artículos")
        for col in sumables:
            ws.cell(row=n, column=col, value=f"=SUBTOTAL(9,{L(col)}{primera_prod}:{L(col)}{n - 2})").number_format = NUM
        for col in range(1, c_dif + 1):
            c = ws.cell(row=n, column=col)
            c.font = Font(bold=True, size=9)
            c.border = Border(top=grueso, bottom=grueso, left=grueso if col == 1 else fino, right=grueso if col == c_dif else fino)
            if col >= 6:
                c.alignment = centro
    else:
        ws.cell(row=n, column=1, value="No hay productos con esos filtros.")

    hoja_indice(wb, ws, f, indice, len(filas), sum(x["existencia"] for x in filas))
    hoja_indice(wb, ws, f, indice, len(filas), sum(x["existencia"] for x in filas), menor_a_mayor=True)

    # Impresión: horizontal, a lo ancho de una hoja, encabezado repetido y número de página
    ws.freeze_panes = ws.cell(row=enc + 1, column=1)
    ws.print_title_rows = f"{enc}:{enc}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top, ws.page_margins.bottom = 0.5, 0.6
    ws.oddFooter.center.text = "Página &P de &N · &F"
    ws.oddFooter.center.size = 8

    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    nombre = "_".join(x for x in ["inventario_conteo", "_".join(f["proveedores"] or f["marcas"])[:40], f"{datetime.now():%Y-%m-%d}"] if x)
    nombre = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in nombre)
    return send_file(salida, as_attachment=True, download_name=f"{nombre}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def hoja_indice(wb, ws, f, indice, articulos, existencia, menor_a_mayor=False):
    """Índice: familia, subfamilia, artículos y existencias, con vínculo a la sección del conteo.
    Normal (primera hoja): en el orden del conteo. menor_a_mayor (segunda hoja): familias de menos a más artículos y, dentro de
    cada una, sus subfamilias también de menos a más (empate: menos existencias primero), para planear el conteo."""
    if menor_a_mayor:
        familias = []
        for fam, sub, items, exist, fila in indice:
            if sub is None:
                familias.append([(fam, None, items, exist, fila), []])
            else:
                familias[-1][1].append((fam, sub, items, exist, fila))
        familias.sort(key=lambda g: (g[0][2], g[0][3], g[0][0].upper()))
        indice = []
        for cabeza, subs in familias:
            indice.append(cabeza)
            indice += sorted(subs, key=lambda e: (e[2], e[3], e[1].upper()))
    hi = wb.create_sheet("Índice menor a mayor" if menor_a_mayor else "Índice", 1 if menor_a_mayor else 0)
    wb.active = 0
    hi["A1"] = ("Grupo Comersa · Índice de menor a mayor (familias y subfamilias por número de ítems)" if menor_a_mayor
                else "Grupo Comersa · Índice del inventario por familia y subfamilia")
    hi["A1"].font = Font(bold=True, size=13, color=VERDE)
    hi["A2"] = f"{descripcion_filtros(f)} · Existencias del sistema al {datetime.now():%d/%m/%Y %H:%M}. Clic en el nombre para ir a su sección del conteo."
    hi["A2"].font = Font(italic=True, size=9, color="52514E")
    fino = Side(style="thin", color="BFBFBF")
    borde = Border(left=fino, right=fino, top=fino, bottom=fino)
    encabezados(hi, 4, [("Familia | Subfamilia", 58), ("Nº de ítems", 12), ("Total existencias", 16)])
    hoja = ws.title.replace("'", "''")
    # Una fila por subfamilia ("Familia | Subfamilia") y al cierre de cada familia su total
    filas_indice, total_fam = [], None
    for fam, sub, items, exist, fila in indice + [(None, None, 0, 0, 0)]:
        if sub is None:
            if total_fam:
                filas_indice.append(total_fam)
            total_fam = (f"Total {fam}", items, exist, fila, True) if fam is not None else None
        else:
            filas_indice.append((f"{fam} | {sub}", items, exist, fila, False))
    n = 5
    for texto, items, exist, fila, es_fam in filas_indice:
        for col, valor in enumerate((texto, items, exist), start=1):
            c = hi.cell(row=n, column=col, value=valor)
            if c.data_type == "f":
                c.data_type = "s"
            c.border = borde
            c.font = Font(bold=es_fam, size=10 if es_fam else 9)
            if es_fam:
                c.fill = PatternFill("solid", fgColor="E6F1EF")
            if col >= 2:
                c.number_format = "#,##0" if col == 2 else "#,##0.##"
        vinculo = hi.cell(row=n, column=1)
        vinculo.hyperlink = Hyperlink(ref=vinculo.coordinate, location=f"'{hoja}'!A{fila}")
        vinculo.font = Font(bold=es_fam, size=10 if es_fam else 9, color="0563C1", underline="single")
        n += 1
    hi.cell(row=n, column=1, value="TOTAL GENERAL")
    hi.cell(row=n, column=2, value=articulos).number_format = "#,##0"
    hi.cell(row=n, column=3, value=existencia).number_format = "#,##0.##"
    for col in range(1, 4):
        c = hi.cell(row=n, column=col)
        c.font = Font(bold=True)
        c.border = Border(top=Side(style="medium"), bottom=Side(style="double"))
    hi.freeze_panes = "A5"
    hi.print_title_rows = "4:4"
    hi.page_setup.fitToWidth, hi.page_setup.fitToHeight = 1, 0
    hi.sheet_properties.pageSetUpPr.fitToPage = True
    hi.oddFooter.center.text = "Página &P de &N"
    hi.oddFooter.center.size = 8
