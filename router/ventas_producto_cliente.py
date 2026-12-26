"""Clientes A, B y C: clasificación de los clientes por lo que compran de los productos filtrados, la marca que más compran
y cómo pagan (crédito). Cada cliente tiene un botón para ver su detalle (marcas, productos, meses, facturas y pagos).

- Filtros: período, bodegas (productos que HOY tienen existencia ahí), proveedor (última compra del catálogo), marcas, producto
  y cliente. Venta = Sub-Total 2 de ventas_por_producto (neto de descuento, sin IVA), sin anuladas.
- Clase por venta C$ del período, igual que el ABC de productos del Sugerido: A = clientes que suman el 80% de la venta,
  B = el siguiente 15%, C = el último 5%. El filtro de cliente se aplica después de clasificar.
- Pagos: directo de la tabla recuperacion (cada abono con su fecha de pago y días desde la factura), desde el inicio del
  período hasta el último pago cargado, así está al día aunque las ventas del período terminen antes.
  Días de pago = promedio ponderado por monto; «a tiempo» = pagado dentro del plazo + 5 días de gracia.
  Plazo = términos de la ficha del cliente; si no tiene, el plazo más usado en sus facturas de crédito del período.
  Si el cliente paga en promedio más de 30 días después de su plazo, baja una clase (A → B, B → C) y se anota el motivo.
- Vendedor = el asignado en la ficha del cliente (tabla clientes). La tabla no tiene el código de cliente de las ventas, así que
  se une por nombre (el más reciente y los otros con que se le ha facturado; también ignorando la Ñ o tildes mal grabadas).
- Código de cliente 0 = venta de contado a cliente sin ficha (nombre escrito): se separa por nombre.
- Lo calculado se guarda unos minutos por combinación de filtros (las ventas no cambian a cada rato)."""
import io
import re
import time
import unicodedata
from datetime import date, datetime, timedelta

from flask import Blueprint, abort, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from utils.db import get_connection
from router.accesos import requiere_acceso
from router.existencias_bodegas import lista_bodegas
from router.sugerido_compras import ABC_A, ABC_B

ventas_producto_cliente_bp = Blueprint("ventas_producto_cliente", __name__)
VISTA = "ventas_producto_cliente"
VERDE, NARANJA, GRIS = "027266", "FE6412", "8A8984"
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
LOTE_CODIGOS = 1000               # códigos por consulta IN (...)
DIAS_TARDE = 30                   # paga en promedio más de estos días después de su plazo: baja una clase
GRACIA = 5                        # días de gracia para contar un pago «a tiempo» (como el Análisis de cartera)
PLAZO_DEFECTO = 30
CLASES = {"A": f"suman el {ABC_A}% de la venta", "B": f"el siguiente {ABC_B - ABC_A}%", "C": f"el último {100 - ABC_B}%"}
CACHE_SEGUNDOS, CACHE_MAX = 600, 6
_CACHE = {}


# -----------------------------
# Filtros
# -----------------------------
def fecha(valor):
    try:
        return datetime.strptime(valor or "", "%Y-%m-%d").date()
    except ValueError:
        return None


def ultima_venta():
    conn = get_connection()
    cursor = conn.cursor()
    try:
        # Con el índice por fecha, buscar primero en los últimos 60 días es inmediato; si no hay nada, en toda la tabla
        cursor.execute("SELECT MAX(Fecha) FROM ventas_por_producto WHERE Fecha >= %s", ((date.today() - timedelta(days=60)).isoformat(),))
        v = cursor.fetchone()[0]
        if not v:
            cursor.execute("SELECT MAX(Fecha) FROM ventas_por_producto")
            v = cursor.fetchone()[0]
    finally:
        cursor.close()
        conn.close()
    return date.fromisoformat(str(v)[:10]) if v else date.today()


def leer_filtros(args):
    hasta = fecha(args.get("hasta")) or ultima_venta()
    mes = hasta.month - 11
    desde = fecha(args.get("desde")) or date(hasta.year + (mes - 1) // 12, (mes - 1) % 12 + 1, 1)   # 12 meses completos
    if desde > hasta:
        desde, hasta = hasta, desde
    return {
        "desde": desde, "hasta": hasta,
        "bodegas": sorted({b for b in args.getlist("bodega") if b.strip()}),
        "proveedores": sorted({p.strip() for p in args.getlist("proveedor") if p.strip()}),
        "marcas": sorted({m.strip() for m in args.getlist("marca") if m.strip()}),
        "q": (args.get("q") or "").strip(), "cliente": (args.get("cliente") or "").strip(),
    }


def params_url(f, con_cliente=True):
    p = [("desde", f["desde"].isoformat()), ("hasta", f["hasta"].isoformat()), ("q", f["q"])]
    p += [("cliente", f["cliente"])] if con_cliente else []
    p += [("bodega", b) for b in f["bodegas"]] + [("proveedor", x) for x in f["proveedores"]] + [("marca", m) for m in f["marcas"]]
    return [(k, v) for k, v in p if v]


def descripcion_filtros(f, con_cliente=True):
    partes = [f"Del {f['desde']:%d/%m/%Y} al {f['hasta']:%d/%m/%Y}"]
    if f["bodegas"]:
        partes.append("Productos que hoy están en: " + ", ".join(f["bodegas"]))
    if f["proveedores"]:
        partes.append("Proveedor: " + ", ".join(f["proveedores"]))
    if f["marcas"]:
        partes.append("Marca: " + ", ".join(f["marcas"]))
    if f["q"]:
        partes.append(f"Producto: «{f['q']}»")
    if f["cliente"] and con_cliente:
        partes.append(f"Cliente: «{f['cliente']}»")
    return " · ".join(partes)


def listas_catalogo():
    """(marcas, proveedores) del catálogo con cuántos productos tienen."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT TRIM(Marca), COUNT(*) FROM catalogo_productos WHERE Marca IS NOT NULL AND TRIM(Marca) <> '' GROUP BY 1 ORDER BY 1")
        marcas = cursor.fetchall()
        cursor.execute("SELECT TRIM(`Proveedor Ultima Compra`), COUNT(*) FROM catalogo_productos "
                       "WHERE `Proveedor Ultima Compra` IS NOT NULL AND TRIM(`Proveedor Ultima Compra`) <> '' GROUP BY 1 ORDER BY 1")
        return marcas, cursor.fetchall()
    finally:
        cursor.close()
        conn.close()


def sin_acentos(texto):
    return "".join(ch for ch in unicodedata.normalize("NFD", (texto or "").upper()) if unicodedata.category(ch) != "Mn")


def clave(nombre):
    """Nombre normalizado para unir ventas, fichas de clientes y pagos (como el Análisis de cartera)."""
    return " ".join((nombre or "").upper().split())


def claves_pago(nombre):
    """Formas en que el nombre puede venir en recuperacion: el reporte de recuperación corta el nombre a 45 letras."""
    return {clave(nombre), clave((nombre or "").strip()[:45]), clave(nombre)[:45].strip()} - {""}


def numero_factura(valor):
    try:
        return int(float(str(valor).strip()))
    except (TypeError, ValueError):
        return None


def plazo_de(terminos):
    m = re.search(r"(\d+)", terminos or "")
    return int(m.group(1)) if m else None


# -----------------------------
# Lectura de datos
# -----------------------------
def codigos_filtrados(cursor, f):
    """Códigos que cumplen los filtros de producto, o None si no hay filtros de producto."""
    if not (f["marcas"] or f["proveedores"] or f["q"] or f["bodegas"]):
        return None
    where, params = ["`Codigo Producto` IS NOT NULL"], []
    if f["marcas"]:
        where.append(f"TRIM(Marca) IN ({', '.join(['%s'] * len(f['marcas']))})"); params += f["marcas"]
    if f["proveedores"]:
        where.append(f"TRIM(`Proveedor Ultima Compra`) IN ({', '.join(['%s'] * len(f['proveedores']))})"); params += f["proveedores"]
    for palabra in f["q"].split():
        where.append("(`Codigo Producto` LIKE %s OR Nombre LIKE %s OR `Numero Parte` LIKE %s)"); params += [f"%{palabra}%"] * 3
    cursor.execute(f"SELECT `Codigo Producto` FROM catalogo_productos WHERE {' AND '.join(where)}", params)
    codigos = {r[0] for r in cursor.fetchall()}
    if f["bodegas"] and codigos:
        cursor.execute(f"SELECT Codigo_producto FROM existencias_bodega WHERE Bodega IN ({', '.join(['%s'] * len(f['bodegas']))}) "
                       "GROUP BY Codigo_producto HAVING SUM(Cant_Final) > 0", f["bodegas"])
        codigos &= {r[0] for r in cursor.fetchall()}
    return codigos


def leer_ventas(cursor, f, columnas, extra_where="", extra_params=()):
    """Filas de ventas_por_producto del período con los filtros de producto (por lotes de códigos si hay filtros)."""
    sql = f"SELECT {columnas} FROM ventas_por_producto WHERE Fecha BETWEEN %s AND %s AND Estatus <> 'Anulado' {extra_where}"
    params = [f["desde"].isoformat(), f["hasta"].isoformat(), *extra_params]
    codigos = codigos_filtrados(cursor, f)
    if codigos is None:
        cursor.execute(sql, params)
        return cursor.fetchall()
    filas, lista = [], sorted(codigos)
    for i in range(0, len(lista), LOTE_CODIGOS):
        lote = lista[i:i + LOTE_CODIGOS]
        cursor.execute(sql + f" AND Codigo IN ({', '.join(['%s'] * len(lote))})", params + lote)
        filas += cursor.fetchall()
    return filas


def id_cliente(cod_cli, cliente):
    """Código del cliente; el código 0 (contado sin ficha) se separa por nombre."""
    return int(cod_cli) if cod_cli else clave(cliente) or "(SIN NOMBRE)"


def es_credito(valor):
    return (valor or "").strip().upper().startswith("CRED")


def clave_suelta(nombre):
    """Solo letras A-Z y números: une nombres con la Ñ o tildes mal grabadas («COMPA�IA» = «COMPAÑIA»)."""
    return re.sub(r"[^A-Z0-9]", "", (nombre or "").upper())


def leer_fichas(cursor):
    """Fichas de la tabla clientes por nombre (la tabla no tiene el código de cliente de las ventas); la activa gana."""
    cursor.execute("SELECT nombre, estado, terminos_pago, vendedor, departamento, municipio, direccion, tipo_cliente FROM clientes")
    fichas = {}
    for nombre, estado, terminos, vendedor, departamento, municipio, direccion, tipo in cursor.fetchall():
        ficha = {"plazo": plazo_de(terminos), "terminos": terminos, "vendedor": (vendedor or "").strip(), "activo": estado == "Activo",
                 "tipo_cliente": (tipo or "").strip(),
                 "departamento": (departamento or "").strip(), "municipio": (municipio or "").strip(),
                 "direccion": " ".join((direccion or "").split())}
        for k in (clave(nombre), "~" + clave_suelta(nombre)):
            if k not in ("", "~") and (k not in fichas or estado == "Activo"):
                fichas[k] = ficha
    return fichas


def ficha_de(fichas, nombres):
    """Ficha del cliente: por el nombre más reciente primero y luego por los otros nombres con que se le ha facturado."""
    for k in [clave(n) for n in nombres] + ["~" + clave_suelta(n) for n in nombres]:
        if k in fichas:
            return fichas[k]
    return {}


def leer_pagos(cursor, desde, nombre=None):
    """Abonos de la tabla recuperacion desde «desde» hasta el último cargado: (cliente, factura, recibo, fecha factura,
    fecha pago, días, monto). Con «nombre», solo los de ese cliente."""
    sql = ("SELECT TRIM(cliente), nfactura, nrecibo, fechafact, fechapago, drecuperado, mpagado FROM recuperacion "
           "WHERE fechapago >= %s")
    params = [desde]
    if nombre and nombre.split():
        sql += " AND cliente LIKE %s"; params.append(f"%{nombre.split()[0]}%")
    cursor.execute(sql + " ORDER BY fechapago DESC, nrecibo DESC", params)
    filas = cursor.fetchall()
    return [r for r in filas if clave(r[0]) in claves_pago(nombre)] if nombre else filas


def resumen_pagos(pagos, plazo):
    """Días promedio (ponderado por monto), % a tiempo, monto y último pago de una lista de abonos."""
    monto = sum(float(p[6] or 0) for p in pagos)
    if not pagos or monto <= 0:
        return None
    dias = sum(float(p[6] or 0) * float(p[5] or 0) for p in pagos) / monto
    a_tiempo = sum(float(p[6] or 0) for p in pagos if float(p[5] or 0) <= plazo + GRACIA)
    return {"dias": dias, "pct_a_tiempo": a_tiempo / monto * 100, "monto": monto, "abonos": len(pagos),
            "ultimo": max((p[4] for p in pagos if p[4]), default=None), "plazo": plazo}


def plazo_mas_usado(plazos):
    """{plazo: facturas} → el plazo con más facturas (en empate, el mayor)."""
    return max(plazos.items(), key=lambda x: (x[1], x[0]))[0] if plazos else PLAZO_DEFECTO


# -----------------------------
# Clientes A, B y C
# -----------------------------
def calcular(f):
    """(clientes clasificados, fecha del último pago cargado). Se guarda unos minutos por combinación de filtros."""
    llave = (f["desde"], f["hasta"], tuple(f["bodegas"]), tuple(f["proveedores"]), tuple(f["marcas"]), f["q"])
    ahora = time.time()
    if llave in _CACHE and ahora - _CACHE[llave][0] < CACHE_SEGUNDOS:
        return _CACHE[llave][1]
    resultado = _calcular(f)
    _CACHE[llave] = (ahora, resultado)
    for k in sorted(_CACHE, key=lambda k: _CACHE[k][0])[:-CACHE_MAX]:
        del _CACHE[k]
    return resultado


def _calcular(f):
    conn = get_connection()
    cursor = conn.cursor()
    try:
        ventas = leer_ventas(cursor, f, "`Cod. CLiente`, Cliente, `Tipo Factura`, `No. Factura`, Fecha, `Cantidad Vendida`, "
                                        "`Sub-Total 2`, Vendedor, `Contado/Credito`, `Plazo Pago`, Codigo, Marca")
        fichas = leer_fichas(cursor)
        pagos = leer_pagos(cursor, f["desde"])
    finally:
        cursor.close()
        conn.close()

    clientes, factura_de = {}, {}
    for cod_cli, cliente, tipo, factura, fch, cant, monto, vendedor, cont_cred, plazo, codigo, marca in ventas:
        cid = id_cliente(cod_cli, cliente)
        fch = str(fch)[:10]
        cant, monto = float(cant or 0), float(monto or 0)
        c = clientes.get(cid)
        if c is None:
            c = clientes[cid] = {"id": cid, "codigo": cid if isinstance(cid, int) else None, "cliente": (cliente or "(sin nombre)").strip(),
                                 "venta": 0.0, "unidades": 0.0, "credito": 0.0, "facturas": set(), "fact_credito": set(), "productos": set(),
                                 "marcas": {}, "plazos": {}, "ultima": fch, "nombres": set(), "_fv": ""}
        c["venta"] += monto; c["unidades"] += cant
        c["facturas"].add((tipo, factura)); c["productos"].add(codigo)
        m = (marca or "").strip() or "Sin marca"
        c["marcas"][m] = c["marcas"].get(m, 0.0) + monto
        if es_credito(cont_cred):
            c["credito"] += monto
            c["fact_credito"].add((tipo, factura))
            num = numero_factura(factura)
            if num is not None:
                factura_de[num] = cid if factura_de.get(num, cid) == cid else None     # mismo número en dos clientes: no se usa
            if plazo is not None:
                c["plazos"].setdefault(int(plazo), set()).add((tipo, factura))
        if cliente:
            c["nombres"].add(cliente.strip())
        if fch >= c["_fv"]:
            c["_fv"], c["cliente"] = fch, (cliente or c["cliente"]).strip()      # el nombre más reciente
        c["ultima"] = max(c["ultima"], fch)

    # Pagos de cada cliente: por número de factura (sus facturas de crédito del período); los de facturas anteriores, por nombre
    por_nombre = {}
    for c in clientes.values():
        if c["credito"] > 0:
            for k in claves_pago(c["cliente"]):
                por_nombre.setdefault(k, c["id"])
    pagos_por_cliente = {}
    for p in pagos:
        cid = factura_de.get(numero_factura(p[1])) or por_nombre.get(clave(p[0]))
        if cid is not None:
            pagos_por_cliente.setdefault(cid, []).append(p)
    ultimo_pago = max((p[4] for p in pagos if p[4]), default=None)

    lista = sorted(clientes.values(), key=lambda c: (-c["venta"], c["cliente"]))
    total = sum(max(c["venta"], 0) for c in lista)
    acumulado = 0.0
    for c in lista:
        antes = acumulado / total * 100 if total else 100
        acumulado += max(c["venta"], 0)
        c["clase_venta"] = "A" if antes < ABC_A else "B" if antes < ABC_B else "C"
        c["pct"] = c["venta"] / total * 100 if total else 0
        c["pct_acum"] = acumulado / total * 100 if total else 0
        facturas, fact_credito = c.pop("facturas"), c.pop("fact_credito")
        c["n_facturas"], c["n_productos"], c["n_marcas"] = len(facturas), len(c.pop("productos")), len(c["marcas"])
        c["n_fact_credito"], c["n_fact_contado"] = len(fact_credito), len(facturas - fact_credito)
        c["contado"] = c["venta"] - c["credito"]
        c["marcas_top"] = [(m, v, v / c["venta"] * 100 if c["venta"] else 0)
                           for m, v in sorted(c["marcas"].items(), key=lambda x: (-x[1], x[0]))[:3] if v > 0]
        c["pct_credito"] = c["credito"] / c["venta"] * 100 if c["venta"] else 0
        c["ultima"] = date.fromisoformat(c["ultima"])
        c.pop("_fv")
        # Vendedor = el asignado en la ficha del cliente (tabla clientes), no el de las facturas
        ficha = ficha_de(fichas, [c["cliente"]] + sorted(c.pop("nombres") - {c["cliente"]}))
        c["vendedor"] = vendedor_corto(ficha.get("vendedor"))
        c["vendedor_completo"] = ficha.get("vendedor") or ""
        c["con_ficha"] = bool(ficha)
        plazos = {k: len(v) for k, v in c.pop("plazos").items()}
        # Pagos (solo clientes con ventas a crédito en el período)
        c["pago"], c["clase"], c["motivo"] = None, c["clase_venta"], ""
        if c["credito"] > 0:
            plazo = ficha.get("plazo")
            estimado = not plazo
            plazo = plazo or plazo_mas_usado(plazos)
            c["pago"] = resumen_pagos(pagos_por_cliente.get(c["id"], []), plazo) or {"plazo": plazo, "dias": None}
            c["pago"]["plazo_estimado"] = estimado
            d = c["pago"]["dias"]
            if d is not None and d > plazo + DIAS_TARDE and c["clase"] != "C":
                c["clase"] = "B" if c["clase"] == "A" else "C"
                c["motivo"] = f"Bajó de {c['clase_venta']}: paga en promedio a {d:.0f} días con plazo de {plazo}"
    return lista, ultimo_pago


def filtrar_cliente(lista, f):
    palabras = [sin_acentos(p) for p in f["cliente"].split()]
    return [c for c in lista if all(p in sin_acentos(c["cliente"]) for p in palabras)] if palabras else lista


def resumen_clases(lista):
    venta = sum(c["venta"] for c in lista)
    resumen = {}
    for k in CLASES:
        de_k = [c for c in lista if c["clase"] == k]
        resumen[k] = {"clientes": len(de_k), "venta": sum(c["venta"] for c in de_k),
                      "contado": sum(c["contado"] for c in de_k), "credito": sum(c["credito"] for c in de_k),
                      "pct": sum(c["venta"] for c in de_k) / venta * 100 if venta else 0,
                      "bajaron": sum(1 for c in lista if c["clase_venta"] == k and c["clase"] != k)}
    return resumen


def vendedor_corto(nombre):
    """Nombre y primer apellido del vendedor, solo informativo: «Glen G. Mayorga C.» → «Glen Mayorga»,
    «JOSE ADALID PORRAS GARCIA» → «Jose Porras», «Eddy . Chevez .» → «Eddy Chevez», «MOSTRADOR . . .» → «Mostrador»."""
    partes = (nombre or "").split()
    inicial = lambda t: t == "." or (len(t) <= 2 and (t.endswith(".") or len(t) == 1))
    while partes and inicial(partes[0]) and any(not inicial(t) for t in partes[1:]):
        partes.pop(0)                                    # «A. Javier Torres M.»: la inicial del primer nombre no cuenta
    if not partes:
        return ""
    primero, resto = partes[0], partes[1:]
    completos = [t for t in resto if not inicial(t)]
    if not completos:
        apellido = ""
    elif resto and inicial(resto[0]):
        apellido = completos[0]                          # segundo nombre abreviado o vacío: lo que sigue es el apellido
    else:
        apellido = completos[1] if len(completos) >= 2 else completos[0]   # segundo nombre + apellido(s)
    return " ".join(w.capitalize() if w.isupper() or w.islower() else w for w in (primero, apellido) if w)


# -----------------------------
# Detalle de un cliente
# -----------------------------
def detalle_cliente(f, cid):
    """Marcas, productos, meses, facturas y pagos de un cliente con los mismos filtros."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        if isinstance(cid, int):
            extra, params = "AND `Cod. CLiente` = %s", [cid]
        else:
            palabra = cid.split()[0] if cid.split() and cid != "(SIN NOMBRE)" else ""
            extra, params = "AND COALESCE(`Cod. CLiente`, 0) = 0 AND COALESCE(Cliente, '') LIKE %s", [f"%{palabra}%"]
        ventas = leer_ventas(cursor, f, "Cliente, `Tipo Factura`, `No. Factura`, Fecha, `Cantidad Vendida`, `Sub-Total 2`, Vendedor, "
                                        "`Contado/Credito`, `Plazo Pago`, Codigo, `Num. Parte`, `Descrip Prod.`, Marca", extra, params)
        if not isinstance(cid, int):
            ventas = [v for v in ventas if (clave(v[0]) or "(SIN NOMBRE)") == cid]
        if not ventas:
            return None
        nombre = (max(ventas, key=lambda v: str(v[3]))[0] or "(sin nombre)").strip()
        fichas = leer_fichas(cursor)
        pagos = leer_pagos(cursor, f["desde"], nombre)
        numeros = sorted({n for v in ventas if es_credito(v[7]) for n in [numero_factura(v[2])] if n is not None})
        vistos = {(p[1], p[2], p[4], p[6]) for p in pagos}
        for i in range(0, len(numeros), LOTE_CODIGOS):       # pagos de sus facturas aunque el nombre venga distinto
            lote = [str(x) for x in numeros[i:i + LOTE_CODIGOS]]
            cursor.execute("SELECT TRIM(cliente), nfactura, nrecibo, fechafact, fechapago, drecuperado, mpagado FROM recuperacion "
                           f"WHERE fechapago >= %s AND nfactura IN ({', '.join(['%s'] * len(lote))})", [f["desde"], *lote])
            pagos += [p for p in cursor.fetchall() if (p[1], p[2], p[4], p[6]) not in vistos]
        pagos.sort(key=lambda p: (p[4] or date.min, str(p[2] or "")), reverse=True)
    finally:
        cursor.close()
        conn.close()

    marcas, productos, meses, facturas = {}, {}, {}, {}
    for _, tipo, factura, fch, cant, monto, vendedor, cont_cred, plazo, codigo, parte, descr, marca in ventas:
        fch = str(fch)[:10]
        cant, monto = float(cant or 0), float(monto or 0)
        m = (marca or "").strip() or "Sin marca"
        mk = marcas.setdefault(m, {"marca": m, "venta": 0.0, "unidades": 0.0, "productos": set(), "facturas": set()})
        mk["venta"] += monto; mk["unidades"] += cant; mk["productos"].add(codigo); mk["facturas"].add((tipo, factura))
        p = productos.setdefault(codigo, {"codigo": codigo, "parte": (parte or "").strip(), "nombre": (descr or "").strip(), "marca": m,
                                          "venta": 0.0, "unidades": 0.0, "facturas": set(), "ultima": fch})
        p["venta"] += monto; p["unidades"] += cant; p["facturas"].add((tipo, factura)); p["ultima"] = max(p["ultima"], fch)
        mes = meses.setdefault(fch[:7], [0.0, set(), 0.0])
        mes[0] += monto; mes[1].add((tipo, factura))
        if es_credito(cont_cred):
            mes[2] += monto
        fa = facturas.setdefault((tipo, factura), {"tipo": tipo, "numero": int(factura) if factura is not None else None, "fecha": fch,
                                                    "credito": es_credito(cont_cred), "plazo": int(plazo) if plazo is not None else None,
                                                    "vendedor": vendedor_corto(vendedor), "venta": 0.0, "lineas": 0})
        fa["venta"] += monto; fa["lineas"] += 1

    venta = sum(p["venta"] for p in productos.values())
    for x in list(marcas.values()) + list(productos.values()):
        x["pct"] = x["venta"] / venta * 100 if venta else 0
        x["n_facturas"] = len(x.pop("facturas"))
    for x in marcas.values():
        x["n_productos"] = len(x.pop("productos"))
    for p in productos.values():
        p["ultima"] = date.fromisoformat(p["ultima"])
    lista_meses, a, mm = [], f["desde"].year, f["desde"].month
    while (a, mm) <= (f["hasta"].year, f["hasta"].month):
        venta_mes, facts, credito_mes = meses.get(f"{a}-{mm:02d}", (0.0, set(), 0.0))
        lista_meses.append({"mes": f"{MESES[mm - 1]} {str(a)[2:]}", "venta": venta_mes, "facturas": len(facts),
                            "credito": credito_mes, "contado": venta_mes - credito_mes})
        a, mm = (a + 1, 1) if mm == 12 else (a, mm + 1)
    lista_facturas = sorted(facturas.values(), key=lambda x: (x["fecha"], x["numero"] or 0), reverse=True)
    for x in lista_facturas:
        x["fecha"] = date.fromisoformat(x["fecha"])
    credito = sum(x["venta"] for x in lista_facturas if x["credito"])
    ficha = ficha_de(fichas, [nombre] + sorted({(v[0] or "").strip() for v in ventas if v[0]} - {nombre}))
    usados = {}
    for x in lista_facturas:
        if x["credito"] and x["plazo"] is not None:
            usados[x["plazo"]] = usados.get(x["plazo"], 0) + 1
    plazo = ficha.get("plazo") or plazo_mas_usado(usados)
    return {"cliente": nombre, "codigo": cid if isinstance(cid, int) else None, "venta": venta,
            "unidades": sum(p["unidades"] for p in productos.values()), "credito": credito, "contado": venta - credito,
            "n_fact_credito": sum(1 for x in lista_facturas if x["credito"]), "n_fact_contado": sum(1 for x in lista_facturas if not x["credito"]),
            "pct_credito": credito / venta * 100 if venta else 0, "terminos": ficha.get("terminos"),
            "vendedor": vendedor_corto(ficha.get("vendedor")), "vendedor_completo": ficha.get("vendedor") or "", "con_ficha": bool(ficha),
            "vendedor_ultima": lista_facturas[0]["vendedor"] if lista_facturas else "",
            "marcas": sorted(marcas.values(), key=lambda x: -x["venta"]),
            "productos": sorted(productos.values(), key=lambda x: (-x["venta"], x["codigo"])),
            "meses": lista_meses, "facturas": lista_facturas, "plazo": plazo, "plazo_estimado": not ficha.get("plazo"),
            "pagos": [{"factura": p[1], "recibo": p[2], "fecha_factura": p[3], "fecha_pago": p[4], "dias": int(p[5] or 0),
                       "monto": float(p[6] or 0), "tarde": float(p[5] or 0) > plazo + GRACIA} for p in pagos],
            "resumen_pagos": resumen_pagos(pagos, plazo)}


# -----------------------------
# Vistas
# -----------------------------
@ventas_producto_cliente_bp.route("/ventas_producto_cliente")
@requiere_acceso(VISTA)
def reporte():
    f = leer_filtros(request.args)
    marcas, proveedores = listas_catalogo()
    generado = request.args.get("generar") == "1"
    lista, ultimo_pago = calcular(f) if generado else ([], None)
    abc = filtrar_cliente(lista, f)
    return render_template("ventas_producto_cliente.html", f=f, generado=generado, abc=abc, resumen_abc=resumen_clases(abc),
                           ultimo_pago=ultimo_pago, clases=CLASES, dias_tarde=DIAS_TARDE, gracia=GRACIA,
                           bodegas=lista_bodegas(), marcas=marcas, proveedores=proveedores,
                           params=params_url(f), params_sin_cliente=params_url(f, False), filtros_txt=descripcion_filtros(f))


@ventas_producto_cliente_bp.route("/ventas_producto_cliente/cliente")
@requiere_acceso(VISTA)
def cliente():
    f = leer_filtros(request.args)
    cod = (request.args.get("cod") or "").strip()
    cid = int(cod) if cod.isdigit() and int(cod) else clave(request.args.get("nombre")) or "(SIN NOMBRE)"
    d = detalle_cliente(f, cid)
    if d is None:
        abort(404)
    lista, ultimo_pago = calcular(f)
    clasificado = next((c for c in lista if c["id"] == cid), None)
    return render_template("ventas_cliente_detalle.html", f=f, d=d, c=clasificado, clases=CLASES, dias_tarde=DIAS_TARDE, gracia=GRACIA,
                           ultimo_pago=ultimo_pago, max_mes=max((m["venta"] for m in d["meses"]), default=0),
                           params=params_url(f), filtros_txt=descripcion_filtros(f, False), n_clientes=len(lista))


@ventas_producto_cliente_bp.route("/ventas_producto_cliente/excel")
@requiere_acceso(VISTA)
def excel():
    f = leer_filtros(request.args)
    lista, ultimo_pago = calcular(f)
    abc = filtrar_cliente(lista, f)
    resumen = resumen_clases(abc)
    wb = Workbook()

    def encabezar(ws, fila, columnas):
        for n, (nombre, ancho) in enumerate(columnas, start=1):
            c = ws.cell(row=fila, column=n, value=nombre)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=VERDE)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(n)].width = ancho
        ws.row_dimensions[fila].height = 32

    def titulo(ws, texto):
        ws["A1"] = texto
        ws["A1"].font = Font(bold=True, size=13, color=VERDE)
        ws["A2"] = f"{descripcion_filtros(f)} · Venta = sub-total neto sin IVA, sin anuladas · Generado {datetime.now():%d/%m/%Y %H:%M}"
        ws["A2"].font = Font(size=9, color="52514E")
        ws["A3"] = (f"Clase por venta C$: A = {CLASES['A']}, B = {CLASES['B']}, C = {CLASES['C']}. Crédito: si paga en promedio más de "
                    f"{DIAS_TARDE} días después de su plazo baja una clase. Pagos de la tabla de recuperación desde {f['desde']:%d/%m/%Y}"
                    + (f" hasta el {ultimo_pago:%d/%m/%Y} (último cargado)." if ultimo_pago else "."))
        ws["A3"].font = Font(size=9, color="52514E")

    def escribir(hoja, fila, valores, formatos):
        for col, v in enumerate(valores, start=1):
            c = hoja.cell(row=fila, column=col, value=v)
            if isinstance(v, str) and v.startswith("="):
                c.data_type = "s"          # texto, no fórmula
            elif col in formatos:
                c.number_format = formatos[col]

    def pintar_clase(celda, k):
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor={"A": VERDE, "B": NARANJA, "C": GRIS}[k])
        celda.alignment = Alignment(horizontal="center")

    # Hoja 1: un renglón por cliente
    ws = wb.active
    ws.title = "Clientes A B C"
    titulo(ws, "Grupo Comersa · Clientes A, B y C")
    cols = [("Clase", 7), ("Clase por venta", 8), ("Motivo del cambio", 40), ("Código cliente", 10), ("Cliente", 36), ("Vendedor asignado", 16),
            ("Venta C$", 14), ("% de la venta", 9), ("% acumulado", 9), ("Venta de contado C$", 14), ("Venta a crédito C$", 14),
            ("% a crédito", 9), ("Facturas de contado", 9), ("Facturas de crédito", 9), ("Unidades", 10), ("Productos distintos", 10), ("Marca que más compra", 18), ("Venta en esa marca C$", 14),
            ("% de su compra", 9), ("2ª marca", 18), ("3ª marca", 18), ("Marcas distintas", 9), ("Plazo (días)", 8),
            ("Días promedio de pago", 9), ("% pagado a tiempo", 9), ("Abonos", 8), ("Pagado C$", 14), ("Último pago", 11), ("Última compra", 11)]
    encabezar(ws, 5, cols)
    fmt = {7: "#,##0.00", 8: "0.0%", 9: "0.0%", 10: "#,##0.00", 11: "#,##0.00", 12: "0.0%", 15: "#,##0.##", 18: "#,##0.00", 19: "0.0%",
           24: "#,##0", 25: "0.0%", 27: "#,##0.00", 28: "dd/mm/yyyy", 29: "dd/mm/yyyy"}
    for n, c in enumerate(abc, start=6):
        mt, pg = c["marcas_top"], c["pago"] or {}
        otra = lambda j: f"{mt[j][0]} ({mt[j][2]:.0f}%)" if len(mt) > j else None
        escribir(ws, n, [c["clase"], c["clase_venta"], c["motivo"] or None, c["codigo"], c["cliente"],
                         c["vendedor"] or ("Sin asignar" if c["con_ficha"] else "Sin ficha"),
                         round(c["venta"], 2), c["pct"] / 100, c["pct_acum"] / 100, round(c["contado"], 2) or None, round(c["credito"], 2) or None,
                         c["pct_credito"] / 100, c["n_fact_contado"] or None, c["n_fact_credito"] or None, c["unidades"], c["n_productos"],
                         mt[0][0] if mt else None, round(mt[0][1], 2) if mt else None, mt[0][2] / 100 if mt else None,
                         otra(1), otra(2), c["n_marcas"], pg.get("plazo"),
                         round(pg["dias"]) if pg.get("dias") is not None else None,
                         pg["pct_a_tiempo"] / 100 if pg.get("pct_a_tiempo") is not None else None,
                         pg.get("abonos"), round(pg["monto"], 2) if pg.get("monto") else None, pg.get("ultimo"), c["ultima"]], fmt)
        pintar_clase(ws.cell(row=n, column=1), c["clase"])
        if c["motivo"]:
            ws.cell(row=n, column=3).font = Font(color="9A3412")
    fila = len(abc) + 7
    for k in CLASES:
        r = resumen[k]
        pintar_clase(ws.cell(row=fila, column=1, value=k), k)
        ws.cell(row=fila, column=5, value=f"{r['clientes']:,} clientes · {CLASES[k]}" + (f" · {r['bajaron']} bajaron por pago" if r["bajaron"] else ""))
        ws.cell(row=fila, column=7, value=round(r["venta"], 2)).number_format = "#,##0.00"
        ws.cell(row=fila, column=8, value=r["pct"] / 100).number_format = "0.0%"
        ws.cell(row=fila, column=10, value=round(r["contado"], 2)).number_format = "#,##0.00"
        ws.cell(row=fila, column=11, value=round(r["credito"], 2)).number_format = "#,##0.00"
        fila += 1
    ws.freeze_panes = "F6"
    ws.auto_filter.ref = f"A5:{get_column_letter(len(cols))}{max(len(abc) + 5, 5)}"

    # Hoja 2: todas las marcas de cada cliente
    hm = wb.create_sheet("Marcas por cliente")
    titulo(hm, "Grupo Comersa · Marcas que compra cada cliente")
    cols_m = [("Clase", 7), ("Código cliente", 10), ("Cliente", 36), ("Vendedor asignado", 16), ("Marca", 20), ("Venta C$", 14), ("% de su compra", 9),
              ("Puesto", 7)]
    encabezar(hm, 5, cols_m)
    n = 6
    for c in abc:
        for puesto, (m, v) in enumerate(sorted(c["marcas"].items(), key=lambda x: (-x[1], x[0])), start=1):
            escribir(hm, n, [c["clase"], c["codigo"], c["cliente"], c["vendedor"] or ("Sin asignar" if c["con_ficha"] else "Sin ficha"), m, round(v, 2), v / c["venta"] if c["venta"] else None, puesto],
                     {6: "#,##0.00", 7: "0.0%"})
            pintar_clase(hm.cell(row=n, column=1), c["clase"])
            n += 1
    hm.freeze_panes = "D6"
    hm.auto_filter.ref = f"A5:{get_column_letter(len(cols_m))}{max(n - 1, 5)}"

    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"clientes_abc_{f['desde']:%Y%m%d}_{f['hasta']:%Y%m%d}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
