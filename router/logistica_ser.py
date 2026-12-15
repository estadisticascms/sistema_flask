"""Logística · Envíos SER (docs/sql/log_logistica.sql).

- Registro (/logistica/ser): los envíos del día que el mensajero entrega a SER. Al escribir el cliente se escoge una de sus
  direcciones del directorio (un cliente puede tener varias tiendas) y se llenan dirección, teléfono y destino; quedan libres
  para editar en ese envío. Si cambian respecto al directorio el envío queda marcado (direccion_cambiada / telefono_cambiado)
  y se puede guardar el dato en el directorio (corregir esa dirección o agregarla como otra).
  La tarifa (C$ por bulto, sin IVA) sale de log_ser_tarifas por destino y tamaño; si no se conoce, la escrita en el envío se
  guarda en la tabla para los siguientes. Costo = tarifa × bultos + IVA. El envío lo paga la empresa.
- Importar envíos (/logistica/ser/importar): el Excel de registro que se llevaba antes (Fecha, Nombre, Dirección, Teléfono,
  Factura(s), Destino, Tamaño, Cantidad). Vista previa y luego se confirma. Cada envío se amarra a la dirección del directorio
  con el mismo nombre (la de igual dirección, si no la de igual destino) y queda con la bandera si dirección o teléfono cambian.
  No se repiten los envíos ya registrados (misma fecha, cliente y facturas).
- Formato SER (/logistica/ser/formato): el mismo formato que se imprime para entregar los bultos (15 renglones por hoja).
- Directorio de clientes (/logistica/clientes): direcciones corregidas por mensajería; se carga desde su lista (Excel o CSV).
- Tarifas (/logistica/ser/tarifas): destino × tamaño; las vacías son tarifas todavía no conocidas.
- Costo SER por vendedor (/logistica/ser/reporte): lo facturado (facturas de los envíos, en ventas_historicas) contra lo que
  costó enviarlo. El costo de un envío con varias facturas se reparte según el monto de cada factura. Las facturas se cargan
  con un día de atraso: las que todavía no están se muestran aparte y se completan solas al cargarlas.
"""
import csv
import io
import json
import os
import secrets
import time
import re
import unicodedata
from collections import defaultdict
from datetime import date, datetime, timedelta

from flask import Blueprint, current_app, flash, jsonify, redirect, render_template, request, send_file, session, url_for
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from router.accesos import requiere_acceso
from utils.db import get_connection

logistica_ser_bp = Blueprint("logistica_ser", __name__)

TAMANOS = {"PEQUENO": "PEQUEÑO", "MEDIANO": "MEDIANO", "GRANDE": "GRANDE"}
FILAS_HOJA = 15
VERDE, NARANJA = "027266", "FE6412"
# Escrituras distintas del mismo destino (se guardan con el nombre de la tabla de tarifas)
ALIAS_DESTINO = {"SAN JUAN RIO COCO": "SAN JUAN DE RIO COCO", "MASATAPE": "MASATEPE", "BLUFIELDS": "BLUEFIELDS",
                 "SN CARLOS": "SAN CARLOS", "YALI": "SAN SEBASTIAN DE YALI", "CIUDAD DARIO": "DARIO"}


# -----------------------------
# Utilidades
# -----------------------------
def sin_acentos(texto):
    return "".join(c for c in unicodedata.normalize("NFD", texto or "") if unicodedata.category(c) != "Mn")


def normalizar_destino(texto):
    d = re.sub(r"\s+", " ", sin_acentos(texto).upper()).strip()
    return ALIAS_DESTINO.get(d, d)


def comparable(texto):
    """Para decidir si la dirección o el teléfono cambiaron: sin mayúsculas, espacios ni signos."""
    return re.sub(r"[^0-9A-Z]", "", sin_acentos(texto).upper())


def numeros_factura(texto):
    return [n.lstrip("0") or "0" for n in re.findall(r"\d+", texto or "")]


def fecha_param(valor, defecto):
    try:
        return datetime.strptime(valor or "", "%Y-%m-%d").date()
    except ValueError:
        return defecto


def numero(valor):
    try:
        v = float(str(valor).replace(",", "").replace("C$", "").strip())
        return v if v >= 0 else None
    except (TypeError, ValueError):
        return None


def usuario():
    return (session.get("usuario") or "")[:60]


def iva_ser(cursor):
    cursor.execute("SELECT valor FROM log_configuracion WHERE clave = 'iva_ser'")
    r = cursor.fetchone()
    try:
        return float((r["valor"] if isinstance(r, dict) else r[0]) if r else 15)
    except ValueError:
        return 15.0


def leer_tarifas(cursor):
    cursor.execute("SELECT destino, tamano, precio FROM log_ser_tarifas")
    return {(r["destino"], r["tamano"]): float(r["precio"]) for r in cursor.fetchall()}


def leer_destinos(cursor):
    cursor.execute("SELECT destino FROM log_ser_destinos ORDER BY destino")
    return [r["destino"] for r in cursor.fetchall()]


def costo(e):
    """(sin IVA, con IVA) del envío; None si no tiene tarifa."""
    if e["tarifa"] is None:
        return None, None
    base = float(e["tarifa"]) * int(e["bultos"])
    return base, base * (1 + float(e["iva_pct"]) / 100)


# -----------------------------
# Registro de envíos
# -----------------------------
@logistica_ser_bp.route("/logistica/ser")
@requiere_acceso("log_ser_envios")
def registro():
    fecha = fecha_param(request.args.get("fecha"), date.today())
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT e.*, c.direccion AS dir_directorio, c.telefono AS tel_directorio FROM log_ser_envios e "
                       "LEFT JOIN log_clientes c ON c.id = e.cliente_id WHERE e.fecha = %s ORDER BY e.anulado, e.id", (fecha,))
        envios = cursor.fetchall()
        editar = None
        if request.args.get("editar", type=int):
            editar = next((e for e in envios if e["id"] == request.args.get("editar", type=int)), None)
        tarifas = leer_tarifas(cursor)
        destinos = leer_destinos(cursor)
        iva = iva_ser(cursor)
        cursor.execute("SELECT fecha, COUNT(*) AS n, SUM(bultos) AS b FROM log_ser_envios WHERE anulado = 0 AND fecha >= %s "
                       "GROUP BY fecha ORDER BY fecha DESC", (fecha - timedelta(days=45),))
        recientes = cursor.fetchall()
    finally:
        cursor.close()
        conn.close()
    total = {"envios": 0, "bultos": 0, "sin_iva": 0.0, "con_iva": 0.0, "sin_tarifa": 0}
    for e in envios:
        e["costo"], e["costo_iva"] = costo(e)
        if e["anulado"]:
            continue
        total["envios"] += 1
        total["bultos"] += e["bultos"]
        if e["costo"] is None:
            total["sin_tarifa"] += 1
        else:
            total["sin_iva"] += e["costo"]
            total["con_iva"] += e["costo_iva"]
    tarifas_js = {f"{d}|{t}": p for (d, t), p in tarifas.items()}
    return render_template("logistica_ser.html", fecha=fecha, envios=envios, total=total, editar=editar, tamanos=TAMANOS,
                           destinos=destinos, tarifas_js=tarifas_js, iva=iva, recientes=recientes,
                           anterior=fecha - timedelta(days=1), siguiente=fecha + timedelta(days=1))


@logistica_ser_bp.route("/logistica/ser/clientes_buscar")
@requiere_acceso("log_ser_envios")
def clientes_buscar():
    """Direcciones del directorio que coinciden con lo escrito (todas las palabras), para el registro."""
    palabras = [p for p in re.split(r"\s+", (request.args.get("q") or "").strip()) if p][:6]
    if not palabras or len("".join(palabras)) < 2:
        return jsonify([])
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT id, nombre, direccion, telefono, destino FROM log_clientes WHERE activo = 1 AND "
                       + " AND ".join(["nombre LIKE %s"] * len(palabras)) + " ORDER BY nombre, destino LIMIT 25",
                       [f"%{p}%" for p in palabras])
        return jsonify(cursor.fetchall())
    finally:
        cursor.close()
        conn.close()


@logistica_ser_bp.route("/logistica/ser/guardar", methods=["POST"])
@requiere_acceso("log_ser_envios")
def guardar():
    f = request.form
    fecha = fecha_param(f.get("fecha"), date.today())
    id_ = f.get("id", type=int)
    nombre = re.sub(r"\s+", " ", (f.get("nombre") or "").strip().upper())[:150]
    direccion = (f.get("direccion") or "").strip()[:400]
    telefono = (f.get("telefono") or "").strip()[:60]
    facturas = "/".join(numeros_factura(f.get("facturas")))[:150]
    destino = normalizar_destino(f.get("destino"))[:80]
    tamano = f.get("tamano") if f.get("tamano") in TAMANOS else ""
    bultos = f.get("bultos", type=int) or 0
    cliente_id = f.get("cliente_id", type=int)
    volver = redirect(url_for("logistica_ser.registro", fecha=fecha.isoformat()))
    if not nombre or not destino or not tamano or bultos < 1:
        flash("Falta el cliente, el destino, el tipo de paquete o la cantidad de bultos.", "warning")
        return volver

    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        directorio = None
        if cliente_id:
            cursor.execute("SELECT * FROM log_clientes WHERE id = %s", (cliente_id,))
            directorio = cursor.fetchone()
            if not directorio or comparable(directorio["nombre"]) != comparable(nombre):
                directorio, cliente_id = None, None   # cambió el nombre después de escoger: ya no es esa dirección
        dir_cambio = bool(directorio) and comparable(directorio["direccion"]) != comparable(direccion)
        tel_cambio = bool(directorio) and comparable(directorio["telefono"]) != comparable(telefono)

        # Directorio: cliente nuevo, corregir la dirección escogida o agregarla como otra dirección
        accion = f.get("directorio") or ""
        if not directorio and accion in ("agregar", "nuevo"):
            cursor.execute("INSERT INTO log_clientes (nombre, direccion, telefono, destino, actualizado_por) VALUES (%s, %s, %s, %s, %s)",
                           (nombre, direccion or None, telefono or None, destino, usuario()))
            cliente_id = cursor.lastrowid
        elif directorio and (dir_cambio or tel_cambio) and accion == "corregir":
            cursor.execute("UPDATE log_clientes SET direccion = %s, telefono = %s, destino = %s, actualizado_por = %s WHERE id = %s",
                           (direccion or None, telefono or None, destino, usuario(), cliente_id))
            dir_cambio = tel_cambio = False
        elif directorio and (dir_cambio or tel_cambio) and accion == "agregar":
            cursor.execute("INSERT INTO log_clientes (nombre, direccion, telefono, destino, actualizado_por) VALUES (%s, %s, %s, %s, %s)",
                           (nombre, direccion or None, telefono or None, destino, usuario()))
            cliente_id = cursor.lastrowid
            dir_cambio = tel_cambio = False

        # Destino y tarifa
        cursor.execute("INSERT IGNORE INTO log_ser_destinos (destino) VALUES (%s)", (destino,))
        cursor.execute("SELECT precio FROM log_ser_tarifas WHERE destino = %s AND tamano = %s", (destino, tamano))
        fila = cursor.fetchone()
        tarifa = float(fila["precio"]) if fila else numero(f.get("tarifa"))
        if not fila and tarifa:
            cursor.execute("INSERT INTO log_ser_tarifas (destino, tamano, precio, actualizado_por) VALUES (%s, %s, %s, %s)",
                           (destino, tamano, tarifa, usuario()))
        tarifa = tarifa or None
        iva = iva_ser(cursor)

        valores = (fecha, cliente_id, nombre, direccion or None, telefono or None, facturas or None, destino, tamano, bultos,
                   tarifa, iva, int(dir_cambio), int(tel_cambio))
        if id_:
            cursor.execute("UPDATE log_ser_envios SET fecha=%s, cliente_id=%s, nombre=%s, direccion=%s, telefono=%s, facturas=%s, "
                           "destino=%s, tamano=%s, bultos=%s, tarifa=%s, iva_pct=%s, direccion_cambiada=%s, telefono_cambiado=%s "
                           "WHERE id = %s", valores + (id_,))
        else:
            cursor.execute("INSERT INTO log_ser_envios (fecha, cliente_id, nombre, direccion, telefono, facturas, destino, tamano, "
                           "bultos, tarifa, iva_pct, direccion_cambiada, telefono_cambiado, registrado_por) "
                           "VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)", valores + (usuario(),))
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    avisos = []
    if dir_cambio or tel_cambio:
        avisos.append("🚩 " + " y ".join(x for x, c in (("dirección", dir_cambio), ("teléfono", tel_cambio)) if c)
                      + " distinto al directorio (quedó en este envío)")
    if tarifa is None:
        avisos.append(f"sin tarifa para {destino} {TAMANOS[tamano]}: el costo queda pendiente")
    flash(("✅ Envío guardado: " if not avisos else "Envío guardado: ") + nombre + (". " + "; ".join(avisos) + "." if avisos else ""),
          "warning" if avisos else "success")
    return volver


@logistica_ser_bp.route("/logistica/ser/<int:id_>/anular", methods=["POST"])
@requiere_acceso("log_ser_envios")
def anular(id_):
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT fecha, anulado FROM log_ser_envios WHERE id = %s", (id_,))
        e = cursor.fetchone()
        if not e:
            flash("El envío no existe.", "warning")
            return redirect(url_for("logistica_ser.registro"))
        cursor.execute("UPDATE log_ser_envios SET anulado = %s WHERE id = %s", (0 if e["anulado"] else 1, id_))
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    flash("Envío restaurado." if e["anulado"] else "Envío anulado: no sale en el formato ni en los costos.", "success")
    return redirect(url_for("logistica_ser.registro", fecha=e["fecha"].isoformat()))


@logistica_ser_bp.route("/logistica/ser/formato")
@requiere_acceso("log_ser_envios")
def formato():
    fecha = fecha_param(request.args.get("fecha"), date.today())
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT * FROM log_ser_envios WHERE fecha = %s AND anulado = 0 ORDER BY id", (fecha,))
        envios = cursor.fetchall()
    finally:
        cursor.close()
        conn.close()
    hojas = [envios[i:i + FILAS_HOJA] for i in range(0, len(envios), FILAS_HOJA)] or [[]]
    return render_template("logistica_ser_formato.html", fecha=fecha, hojas=hojas, filas=FILAS_HOJA, tamanos=TAMANOS,
                           total_bultos=sum(e["bultos"] for e in envios))


# -----------------------------
# Importar envíos desde el Excel de registro
# -----------------------------
COLUMNAS_IMPORTAR = {"FECHA": "fecha", "NOMBRE": "nombre", "CLIENTE": "nombre", "DIRECCION": "direccion", "TELEFONO": "telefono",
                     "FACTURA": "facturas", "DESTINO": "destino", "TAMANO": "tamano", "TIPODEPAQUETE": "tamano",
                     "CANTIDAD": "bultos", "BULTOS": "bultos"}


def carpeta_temporal():
    ruta = os.path.join(current_app.config["UPLOAD_FOLDER"], "logistica", "tmp")
    os.makedirs(ruta, exist_ok=True)
    limite = time.time() - 6 * 3600
    for nombre in os.listdir(ruta):
        try:
            if os.path.getmtime(os.path.join(ruta, nombre)) < limite:
                os.remove(os.path.join(ruta, nombre))
        except OSError:
            pass
    return ruta


def a_fecha_excel(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    texto = str(v or "").strip()[:10]
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            continue
    return None


def leer_envios_excel(archivo):
    """Filas del registro de envíos (Excel o CSV). Devuelve (filas, error)."""
    nombre = (archivo.filename or "").lower()
    if nombre.endswith((".xlsx", ".xlsm")):
        wb = load_workbook(archivo, read_only=True, data_only=True)
        hojas = [wb[n] for n in wb.sheetnames]
        tablas = [[list(r) for r in ws.iter_rows(values_only=True)] for ws in hojas]
    else:
        crudo = archivo.read()
        texto = next((crudo.decode(c) for c in ("utf-8-sig", "cp1252", "latin-1") if _decodifica(crudo, c)), "")
        sep = ";" if texto.count(";") >= texto.count(",") else ","
        tablas = [list(csv.reader(io.StringIO(texto), delimiter=sep))]
    for tabla in tablas:   # la primera hoja que tenga los encabezados Fecha, Nombre y Destino
        for i, fila in enumerate(tabla[:30]):
            cab = [comparable(str(c or "")) for c in fila]
            col = {}
            for j, c in enumerate(cab):
                campo = next((v for k, v in COLUMNAS_IMPORTAR.items() if c.startswith(k)), None)
                if campo and campo not in col:
                    col[campo] = j
            if {"fecha", "nombre", "destino"} <= set(col):
                filas = []
                for n, f in enumerate(tabla[i + 1:], start=i + 2):
                    def valor(campo):
                        j = col.get(campo)
                        return f[j] if j is not None and j < len(f) else None
                    if not any(str(valor(k) or "").strip() for k in ("nombre", "facturas", "destino")):
                        continue
                    filas.append({"fila": n, "fecha": valor("fecha"), "nombre": valor("nombre"), "direccion": valor("direccion"),
                                  "telefono": valor("telefono"), "facturas": valor("facturas"), "destino": valor("destino"),
                                  "tamano": valor("tamano"), "bultos": valor("bultos")})
                return filas, None
    return None, "No encontré los encabezados Fecha, Nombre y Destino en el archivo."


def _decodifica(crudo, codificacion):
    try:
        crudo.decode(codificacion)
        return True
    except UnicodeDecodeError:
        return False


def preparar_importacion(filas, cursor):
    """Valida y amarra cada fila al directorio, a la tarifa y a los envíos ya registrados."""
    cursor.execute("SELECT id, nombre, direccion, telefono, destino FROM log_clientes WHERE activo = 1")
    directorio = defaultdict(list)
    for c in cursor.fetchall():
        directorio[comparable(c["nombre"])].append(c)
    tarifas = leer_tarifas(cursor)
    fechas = [a_fecha_excel(f["fecha"]) for f in filas]
    fechas = [f for f in fechas if f]
    ya = set()
    if fechas:
        cursor.execute("SELECT fecha, nombre, facturas FROM log_ser_envios WHERE anulado = 0 AND fecha BETWEEN %s AND %s",
                       (min(fechas), max(fechas)))
        ya = {(r["fecha"].isoformat(), comparable(r["nombre"]), "/".join(numeros_factura(r["facturas"]))) for r in cursor.fetchall()}
    tam = {"PEQUENO": "PEQUENO", "MEDIANO": "MEDIANO", "GRANDE": "GRANDE"}
    salida, vistos = [], set()
    for f in filas:
        r = {"fila": f["fila"], "errores": []}
        fecha = a_fecha_excel(f["fecha"])
        r["fecha"] = fecha.isoformat() if fecha else None
        r["nombre"] = re.sub(r"\s+", " ", str(f["nombre"] or "").strip().upper())[:150]
        r["direccion"] = str(f["direccion"] or "").strip()[:400]
        telefono = f["telefono"]
        r["telefono"] = (str(int(telefono)) if isinstance(telefono, float) and telefono.is_integer() else str(telefono or "")).strip()[:60]
        r["facturas"] = "/".join(numeros_factura(str(f["facturas"] or "")))[:150]
        r["destino"] = normalizar_destino(str(f["destino"] or ""))[:80]
        r["tamano"] = tam.get(comparable(str(f["tamano"] or "PEQUENO")), "")
        try:
            r["bultos"] = int(float(str(f["bultos"] or 1).strip()))
        except ValueError:
            r["bultos"] = 0
        if not fecha:
            r["errores"].append("fecha")
        if not r["nombre"]:
            r["errores"].append("nombre")
        if not r["destino"]:
            r["errores"].append("destino")
        if not r["tamano"]:
            r["errores"].append("tamaño")
        if r["bultos"] < 1:
            r["errores"].append("cantidad")
        # Dirección del directorio: la de igual dirección; si no, la de igual destino; si no, la primera
        opciones = directorio.get(comparable(r["nombre"]), [])
        elegido = (next((c for c in opciones if comparable(c["direccion"]) == comparable(r["direccion"])), None)
                   or next((c for c in opciones if c["destino"] == r["destino"]), None) or (opciones[0] if opciones else None))
        r["cliente_id"] = elegido["id"] if elegido else None
        r["dir_cambio"] = bool(elegido) and comparable(elegido["direccion"]) != comparable(r["direccion"])
        r["tel_cambio"] = bool(elegido) and comparable(elegido["telefono"]) != comparable(r["telefono"])
        r["tarifa"] = tarifas.get((r["destino"], r["tamano"]))
        clave = (r["fecha"], comparable(r["nombre"]), r["facturas"])
        r["repetido"] = clave in ya or clave in vistos
        vistos.add(clave)
        r["estado"] = "error" if r["errores"] else ("repetido" if r["repetido"] else "nuevo")
        salida.append(r)
    return salida


@logistica_ser_bp.route("/logistica/ser/importar", methods=["GET", "POST"])
@requiere_acceso("log_ser_envios")
def importar():
    if request.method == "GET":
        return render_template("logistica_ser_importar.html", filas=None)
    archivo = request.files.get("archivo")
    if not archivo or not archivo.filename:
        flash("Escoja el archivo del registro de envíos.", "warning")
        return redirect(url_for("logistica_ser.importar"))
    filas, error = leer_envios_excel(archivo)
    if error:
        flash(error, "warning")
        return redirect(url_for("logistica_ser.importar"))
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        filas = preparar_importacion(filas, cursor)
    finally:
        cursor.close()
        conn.close()
    token = secrets.token_hex(12)
    with open(os.path.join(carpeta_temporal(), token + ".json"), "w", encoding="utf-8") as fh:
        json.dump(filas, fh)
    nuevas = [r for r in filas if r["estado"] == "nuevo"]
    por_dia = defaultdict(lambda: {"envios": 0, "bultos": 0})
    for r in nuevas:
        por_dia[r["fecha"]]["envios"] += 1
        por_dia[r["fecha"]]["bultos"] += r["bultos"]
    resumen = {"nuevas": len(nuevas), "repetidas": sum(r["estado"] == "repetido" for r in filas),
               "errores": sum(r["estado"] == "error" for r in filas), "bultos": sum(r["bultos"] for r in nuevas),
               "sin_tarifa": sum(r["tarifa"] is None for r in nuevas),
               "sin_directorio": sorted({r["nombre"] for r in nuevas if not r["cliente_id"]}),
               "con_bandera": sum(r["dir_cambio"] or r["tel_cambio"] for r in nuevas),
               "por_dia": sorted(por_dia.items())}
    return render_template("logistica_ser_importar.html", filas=filas, token=token, resumen=resumen, tamanos=TAMANOS,
                           archivo=archivo.filename)


@logistica_ser_bp.route("/logistica/ser/importar/confirmar", methods=["POST"])
@requiere_acceso("log_ser_envios")
def importar_confirmar():
    token = request.form.get("token", "")
    ruta = os.path.join(carpeta_temporal(), token + ".json")
    if not re.fullmatch(r"[0-9a-f]{24}", token) or not os.path.isfile(ruta):
        flash("La vista previa venció: vuelva a subir el archivo.", "warning")
        return redirect(url_for("logistica_ser.importar"))
    with open(ruta, encoding="utf-8") as fh:
        filas = json.load(fh)
    agregar_directorio = request.form.get("agregar_directorio") == "1"
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        filas = [r for r in preparar_importacion(filas, cursor) if r["estado"] == "nuevo"]   # otra vez: por si cambió algo
        iva = iva_ser(cursor)
        nuevos_clientes = {}
        for r in filas:
            cliente_id = r["cliente_id"]
            if not cliente_id and agregar_directorio:
                clave = comparable(r["nombre"])
                if clave not in nuevos_clientes:
                    cursor.execute("INSERT INTO log_clientes (nombre, direccion, telefono, destino, actualizado_por) "
                                   "VALUES (%s, %s, %s, %s, %s)", (r["nombre"], r["direccion"] or None, r["telefono"] or None,
                                                                   r["destino"], usuario()))
                    nuevos_clientes[clave] = cursor.lastrowid
                cliente_id = nuevos_clientes[clave]
            cursor.execute("INSERT IGNORE INTO log_ser_destinos (destino) VALUES (%s)", (r["destino"],))
            cursor.execute("INSERT INTO log_ser_envios (fecha, cliente_id, nombre, direccion, telefono, facturas, destino, tamano, bultos, "
                           "tarifa, iva_pct, direccion_cambiada, telefono_cambiado, registrado_por) "
                           "VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)",
                           (r["fecha"], cliente_id, r["nombre"], r["direccion"] or None, r["telefono"] or None, r["facturas"] or None,
                            r["destino"], r["tamano"], r["bultos"], r["tarifa"], iva, int(r["dir_cambio"]), int(r["tel_cambio"]),
                            usuario()))
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    try:
        os.remove(ruta)
    except OSError:
        pass
    flash(f"✅ {len(filas)} envíos importados" + (f"; {len(nuevos_clientes)} clientes nuevos agregados al directorio" if nuevos_clientes else "")
          + ".", "success")
    fechas = sorted(r["fecha"] for r in filas)
    return redirect(url_for("logistica_ser.reporte", desde=fechas[0], hasta=fechas[-1]) if fechas else url_for("logistica_ser.importar"))


# -----------------------------
# Directorio de clientes
# -----------------------------
@logistica_ser_bp.route("/logistica/clientes")
@requiere_acceso("log_ser_envios")
def clientes():
    q = (request.args.get("q") or "").strip()
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        where, params = ["1 = 1"], []
        for p in q.split()[:6]:
            where.append("(c.nombre LIKE %s OR c.direccion LIKE %s OR c.destino LIKE %s OR c.telefono LIKE %s)")
            params += [f"%{p}%"] * 4
        if not request.args.get("inactivos"):
            where.append("c.activo = 1")
        cursor.execute(f"""SELECT c.*, COUNT(e.id) AS envios, MAX(e.fecha) AS ultimo FROM log_clientes c
                           LEFT JOIN log_ser_envios e ON e.cliente_id = c.id AND e.anulado = 0
                           WHERE {' AND '.join(where)} GROUP BY c.id ORDER BY c.nombre, c.destino LIMIT 500""", params)
        lista = cursor.fetchall()
        cursor.execute("SELECT COUNT(*) AS n, COUNT(DISTINCT nombre) AS c FROM log_clientes WHERE activo = 1")
        conteo = cursor.fetchone()
        editar = None
        if request.args.get("editar", type=int):
            cursor.execute("SELECT * FROM log_clientes WHERE id = %s", (request.args.get("editar", type=int),))
            editar = cursor.fetchone()
        destinos = leer_destinos(cursor)
    finally:
        cursor.close()
        conn.close()
    varias = defaultdict(int)
    for c in lista:
        varias[c["nombre"]] += 1
    return render_template("logistica_clientes.html", lista=lista, q=q, conteo=conteo, editar=editar, destinos=destinos,
                           nueva=request.args.get("nueva"), varias=varias, inactivos=request.args.get("inactivos"))


@logistica_ser_bp.route("/logistica/clientes/guardar", methods=["POST"])
@requiere_acceso("log_ser_envios")
def cliente_guardar():
    f = request.form
    nombre = re.sub(r"\s+", " ", (f.get("nombre") or "").strip().upper())[:150]
    if not nombre:
        flash("Escriba el nombre del cliente.", "warning")
        return redirect(url_for("logistica_ser.clientes"))
    valores = (nombre, (f.get("direccion") or "").strip()[:400] or None, (f.get("telefono") or "").strip()[:60] or None,
               normalizar_destino(f.get("destino"))[:80] or None, 1 if f.get("activo", "1") == "1" else 0, usuario())
    conn = get_connection()
    cursor = conn.cursor()
    try:
        if f.get("id", type=int):
            cursor.execute("UPDATE log_clientes SET nombre=%s, direccion=%s, telefono=%s, destino=%s, activo=%s, actualizado_por=%s "
                           "WHERE id = %s", valores + (f.get("id", type=int),))
        else:
            cursor.execute("INSERT INTO log_clientes (nombre, direccion, telefono, destino, activo, actualizado_por) "
                           "VALUES (%s, %s, %s, %s, %s, %s)", valores)
        if valores[3]:
            cursor.execute("INSERT IGNORE INTO log_ser_destinos (destino) VALUES (%s)", (valores[3],))
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    flash(f"✅ {nombre} guardado en el directorio.", "success")
    return redirect(url_for("logistica_ser.clientes", q=nombre))


def leer_lista_clientes(archivo):
    """Filas (nombre, dirección, teléfono, destino) de la lista de clientes de mensajería (Excel o CSV con ; o ,).
    Busca el encabezado «Cliente» y toma Dirección, Teléfono y Destino habitual."""
    nombre = (archivo.filename or "").lower()
    if nombre.endswith((".xlsx", ".xlsm")):
        ws = load_workbook(archivo, read_only=True, data_only=True).active
        filas = [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True)]
    else:
        crudo = archivo.read()
        for cod in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                texto = crudo.decode(cod)
                break
            except UnicodeDecodeError:
                continue
        sep = ";" if texto.count(";") >= texto.count(",") else ","
        filas = list(csv.reader(io.StringIO(texto), delimiter=sep))
    for i, fila in enumerate(filas):
        cab = [comparable(c) for c in fila]
        if "CLIENTE" in cab:
            col = {k: next((j for j, c in enumerate(cab) if c.startswith(k)), None)
                   for k in ("CLIENTE", "DIRECCION", "TELEFONO", "DESTINO")}
            break
    else:
        return None
    salida = []
    for fila in filas[i + 1:]:
        def valor(k):
            j = col[k]
            return (fila[j] if j is not None and j < len(fila) else "").strip()
        n = re.sub(r"\s+", " ", valor("CLIENTE").upper())
        if n:
            salida.append((n[:150], valor("DIRECCION")[:400], valor("TELEFONO")[:60], normalizar_destino(valor("DESTINO"))[:80]))
    return salida


@logistica_ser_bp.route("/logistica/clientes/cargar", methods=["POST"])
@requiere_acceso("log_ser_envios")
def clientes_cargar():
    archivo = request.files.get("archivo")
    if not archivo or not archivo.filename:
        flash("Escoja el archivo de la lista de clientes.", "warning")
        return redirect(url_for("logistica_ser.clientes"))
    filas = leer_lista_clientes(archivo)
    if filas is None:
        flash("No encontré el encabezado «Cliente» en el archivo.", "warning")
        return redirect(url_for("logistica_ser.clientes"))
    conn = get_connection()
    cursor = conn.cursor()
    nuevas = repetidas = 0
    try:
        cursor.execute("SELECT nombre, direccion, telefono FROM log_clientes")
        ya = {(comparable(n), comparable(d), comparable(t)) for n, d, t in cursor.fetchall()}
        for n, d, t, dest in filas:
            clave = (comparable(n), comparable(d), comparable(t))
            if clave in ya:   # misma dirección y teléfono: no se repite
                repetidas += 1
                continue
            ya.add(clave)
            cursor.execute("INSERT INTO log_clientes (nombre, direccion, telefono, destino, actualizado_por) VALUES (%s, %s, %s, %s, %s)",
                           (n, d or None, t or None, dest or None, usuario()))
            if dest and dest != "OTROS":
                cursor.execute("INSERT IGNORE INTO log_ser_destinos (destino) VALUES (%s)", (dest,))
            nuevas += 1
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    flash(f"✅ Directorio: {nuevas} direcciones agregadas"
          + (f"; {repetidas} ya estaban (mismo cliente, dirección y teléfono) y no se repitieron" if repetidas else "") + ".", "success")
    return redirect(url_for("logistica_ser.clientes"))


# -----------------------------
# Tarifas
# -----------------------------
@logistica_ser_bp.route("/logistica/ser/tarifas", methods=["GET", "POST"])
@requiere_acceso("log_ser_tarifas")
def tarifas():
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        if request.method == "POST":
            actuales = leer_tarifas(cursor)
            cambios = 0
            nuevo = normalizar_destino(request.form.get("nuevo_destino"))
            if nuevo:
                cursor.execute("INSERT IGNORE INTO log_ser_destinos (destino) VALUES (%s)", (nuevo,))
            for destino in leer_destinos(cursor):
                for t in TAMANOS:
                    campo = f"t|{destino}|{t}"
                    if campo not in request.form:
                        continue
                    v = numero(request.form.get(campo)) if request.form.get(campo, "").strip() else None
                    antes = actuales.get((destino, t))
                    if v == antes or (v is not None and antes is not None and abs(v - antes) < 0.005):
                        continue
                    if v:
                        cursor.execute("INSERT INTO log_ser_tarifas (destino, tamano, precio, actualizado_por) VALUES (%s, %s, %s, %s) "
                                       "ON DUPLICATE KEY UPDATE precio = VALUES(precio), actualizado_por = VALUES(actualizado_por)",
                                       (destino, t, v, usuario()))
                    else:
                        cursor.execute("DELETE FROM log_ser_tarifas WHERE destino = %s AND tamano = %s", (destino, t))
                    cambios += 1
            iva = numero(request.form.get("iva"))
            if iva is not None and iva <= 100:
                cursor.execute("INSERT INTO log_configuracion (clave, valor) VALUES ('iva_ser', %s) "
                               "ON DUPLICATE KEY UPDATE valor = VALUES(valor)", (f"{iva:g}",))
            conn.commit()
            flash(f"✅ Tarifas guardadas ({cambios} cambio{'s' if cambios != 1 else ''})."
                  + (f" Destino {nuevo} agregado." if nuevo else ""), "success")
            return redirect(url_for("logistica_ser.tarifas"))
        lista = leer_tarifas(cursor)
        destinos = leer_destinos(cursor)
        iva = iva_ser(cursor)
        cursor.execute("SELECT destino, tamano, COUNT(*) AS n FROM log_ser_envios WHERE anulado = 0 AND tarifa IS NULL "
                       "GROUP BY destino, tamano")
        sin_tarifa = {(r["destino"], r["tamano"]): r["n"] for r in cursor.fetchall()}
    finally:
        cursor.close()
        conn.close()
    conocidas = len(lista)
    return render_template("logistica_ser_tarifas.html", tarifas=lista, destinos=destinos, tamanos=TAMANOS, iva=iva,
                           conocidas=conocidas, total=len(destinos) * len(TAMANOS), sin_tarifa=sin_tarifa)


@logistica_ser_bp.route("/logistica/ser/aplicar_tarifas", methods=["POST"])
@requiere_acceso("log_ser_tarifas")
def aplicar_tarifas():
    """Envíos que quedaron sin tarifa: toman la de la tabla (ya conocida)."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("UPDATE log_ser_envios e JOIN log_ser_tarifas t ON t.destino = e.destino AND t.tamano = e.tamano "
                       "SET e.tarifa = t.precio WHERE e.tarifa IS NULL")
        n = cursor.rowcount
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    flash(f"✅ {n} envío{'s' if n != 1 else ''} sin tarifa tomaron la de la tabla.", "success")
    return redirect(url_for("logistica_ser.tarifas"))


# -----------------------------
# Costo SER por vendedor
# -----------------------------
def datos_reporte(desde, hasta):
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT * FROM log_ser_envios WHERE anulado = 0 AND fecha BETWEEN %s AND %s ORDER BY fecha, id", (desde, hasta))
        envios = cursor.fetchall()
        numeros = sorted({n for e in envios for n in numeros_factura(e["facturas"])})
        facturas = {}
        for i in range(0, len(numeros), 500):
            bloque = numeros[i:i + 500]
            cursor.execute("SELECT factura, MAX(vendedor) AS vendedor, MAX(cliente) AS cliente, MIN(Fecha) AS fecha, "
                           "SUM(SubTotal - Descuento) AS neto, MAX(COALESCE(estado_factura, '') = 'Anulado') AS anulada "
                           f"FROM ventas_historicas WHERE factura IN ({', '.join(['%s'] * len(bloque))}) GROUP BY factura", bloque)
            for r in cursor.fetchall():
                facturas[str(r["factura"]).lstrip("0")] = r
        # Venta total de cada vendedor en el período (para ver el costo SER contra todo lo que vende)
        cursor.execute("SELECT vendedor, SUM(SubTotal - Descuento) AS neto FROM ventas_historicas WHERE Fecha BETWEEN %s AND %s "
                       "AND COALESCE(estado_factura, '') <> 'Anulado' GROUP BY vendedor", (desde, hasta))
        venta_total = {r["vendedor"]: float(r["neto"] or 0) for r in cursor.fetchall()}
        cursor.execute("SELECT MAX(Fecha) AS f FROM ventas_historicas")
        ultima_carga = cursor.fetchone()["f"]
    finally:
        cursor.close()
        conn.close()

    vendedores = defaultdict(lambda: {"envios": set(), "bultos": 0.0, "facturas": set(), "facturado": 0.0, "costo": 0.0})
    pendientes, sin_tarifa = [], []
    for e in envios:
        e["costo"], e["costo_iva"] = costo(e)
        nums = numeros_factura(e["facturas"])
        e["lineas"] = []
        encontradas = [(n, facturas[n]) for n in nums if n in facturas and not facturas[n]["anulada"]]
        e["faltan"] = [n for n in nums if n not in facturas]
        e["anuladas"] = [n for n in nums if n in facturas and facturas[n]["anulada"]]
        e["facturado"] = sum(float(f["neto"] or 0) for _, f in encontradas)
        if e["costo_iva"] is None:
            sin_tarifa.append(e)
        if not encontradas:
            pendientes.append(e)
            continue
        # Reparto del costo entre las facturas según su monto (en partes iguales si no tienen monto)
        pesos = [max(float(f["neto"] or 0), 0) for _, f in encontradas]
        suma = sum(pesos)
        for (n, f), p in zip(encontradas, pesos):
            parte = (p / suma) if suma > 0 else 1 / len(encontradas)
            v = vendedores[f["vendedor"] or "Sin vendedor"]
            v["envios"].add(e["id"])
            v["bultos"] += e["bultos"] * parte
            v["facturas"].add(n)
            v["facturado"] += float(f["neto"] or 0)
            v["costo"] += (e["costo_iva"] or 0) * parte
            e["lineas"].append({"factura": n, "vendedor": f["vendedor"], "cliente": f["cliente"], "neto": float(f["neto"] or 0)})
        e["vendedores"] = sorted({l["vendedor"] or "Sin vendedor" for l in e["lineas"]})

    filas = []
    for nombre, v in vendedores.items():
        total = venta_total.get(nombre, 0.0)
        filas.append({"vendedor": nombre, "envios": len(v["envios"]), "bultos": v["bultos"], "facturas": len(v["facturas"]),
                      "facturado": v["facturado"], "costo": v["costo"],
                      "pct": v["costo"] / v["facturado"] if v["facturado"] else None,
                      "venta_total": total, "pct_total": v["costo"] / total if total else None})
    filas.sort(key=lambda x: -x["costo"])
    tot = {"envios": len(envios), "bultos": sum(e["bultos"] for e in envios),
           "costo": sum(e["costo_iva"] or 0 for e in envios), "facturado": sum(x["facturado"] for x in filas),
           "costo_asignado": sum(x["costo"] for x in filas), "costo_pendiente": sum(e["costo_iva"] or 0 for e in pendientes),
           "venta_total": sum(x["venta_total"] for x in filas)}
    tot["pct"] = tot["costo_asignado"] / tot["facturado"] if tot["facturado"] else None
    tot["pct_total"] = tot["costo_asignado"] / tot["venta_total"] if tot["venta_total"] else None
    return {"filas": filas, "envios": envios, "pendientes": pendientes, "sin_tarifa": sin_tarifa, "tot": tot,
            "ultima_carga": ultima_carga}


def leer_periodo(args):
    hoy = date.today()
    hasta = fecha_param(args.get("hasta"), hoy)
    desde = fecha_param(args.get("desde"), hasta.replace(day=1))
    return (desde, hasta) if desde <= hasta else (hasta, desde)


@logistica_ser_bp.route("/logistica/ser/reporte")
@requiere_acceso("log_ser_reporte")
def reporte():
    desde, hasta = leer_periodo(request.args)
    d = datos_reporte(desde, hasta)
    hoy = date.today()
    lunes = hoy - timedelta(days=hoy.weekday())
    rangos = [("Esta semana", lunes, hoy), ("Semana pasada", lunes - timedelta(days=7), lunes - timedelta(days=1)),
              ("Este mes", hoy.replace(day=1), hoy),
              ("Mes pasado", (hoy.replace(day=1) - timedelta(days=1)).replace(day=1), hoy.replace(day=1) - timedelta(days=1))]
    return render_template("logistica_ser_reporte.html", desde=desde, hasta=hasta, rangos=rangos, tamanos=TAMANOS, **d)


@logistica_ser_bp.route("/logistica/ser/reporte/excel")
@requiere_acceso("log_ser_reporte")
def reporte_excel():
    desde, hasta = leer_periodo(request.args)
    d = datos_reporte(desde, hasta)
    wb = Workbook()
    blanco = Font(bold=True, color="FFFFFF")

    def hoja(ws, titulo, columnas, filas, formatos):
        ws["A1"] = titulo
        ws["A1"].font = Font(bold=True, size=13, color=VERDE)
        ws["A2"] = (f"Del {desde:%d/%m/%Y} al {hasta:%d/%m/%Y} · Envíos SER pagados por la empresa, con IVA · Facturado sin IVA "
                    f"y con descuento · Facturas cargadas hasta {d['ultima_carga']:%d/%m/%Y}" if d["ultima_carga"] else "")
        ws["A2"].font = Font(italic=True, size=9, color="666666")
        for i, (t, ancho) in enumerate(columnas, 1):
            c = ws.cell(4, i, t)
            c.font = blanco
            c.fill = PatternFill("solid", fgColor=VERDE)
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            ws.column_dimensions[get_column_letter(i)].width = ancho
        ws.row_dimensions[4].height = 32
        for r, fila in enumerate(filas, 5):
            for i, v in enumerate(fila, 1):
                c = ws.cell(r, i, v)
                if i in formatos:
                    c.number_format = formatos[i]
        ws.freeze_panes = "B5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(columnas))}{max(4 + len(filas), 5)}"

    ws = wb.active
    ws.title = "Por vendedor"
    hoja(ws, "Costo de envíos SER por vendedor",
         [("Vendedor", 30), ("Envíos", 9), ("Bultos", 9), ("Facturas", 9), ("Facturado enviado C$", 16), ("Costo SER C$", 14),
          ("% costo / facturado enviado", 13), ("Venta total del vendedor C$", 17), ("% costo / venta total", 12)],
         [[x["vendedor"], x["envios"], round(x["bultos"], 2), x["facturas"], x["facturado"], x["costo"], x["pct"],
           x["venta_total"], x["pct_total"]] for x in d["filas"]],
         {3: "#,##0.##", 5: "#,##0.00", 6: "#,##0.00", 7: "0.0%", 8: "#,##0.00", 9: "0.00%"})
    ws = wb.create_sheet("Envíos")
    hoja(ws, "Envíos SER del período",
         [("Fecha", 11), ("Cliente", 34), ("Destino", 16), ("Tipo de paquete", 11), ("Bultos", 8), ("Tarifa C$ sin IVA", 11),
          ("Costo con IVA C$", 12), ("Facturas", 22), ("Vendedor(es)", 28), ("Facturado C$", 14), ("% costo", 9),
          ("Facturas no cargadas", 16), ("Cambió dirección/teléfono", 12)],
         [[e["fecha"], e["nombre"], e["destino"], TAMANOS[e["tamano"]], e["bultos"], e["tarifa"], e["costo_iva"], e["facturas"],
           ", ".join(e.get("vendedores") or []), e["facturado"] or None,
           (e["costo_iva"] / e["facturado"]) if e["costo_iva"] and e["facturado"] else None, ", ".join(e["faltan"]) or None,
           " y ".join(x for x, c in (("dirección", e["direccion_cambiada"]), ("teléfono", e["telefono_cambiado"])) if c) or None]
          for e in d["envios"]],
         {1: "dd/mm/yyyy", 6: "#,##0.00", 7: "#,##0.00", 10: "#,##0.00", 11: "0.0%"})
    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"costo_ser_{desde:%Y%m%d}_{hasta:%Y%m%d}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
