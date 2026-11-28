"""Borrar datos cargados por fecha, para volver a cargarlos y que cuadren con el sistema de facturación (por ejemplo, cuando en el
sistema se reasignan vendedores o hay anulaciones fuera de tiempo).

Flujo: escoger los datos y el período (máximo DIAS_MAXIMOS días) → revisar cuántas filas y qué monto se borran por tabla →
escribir BORRAR y confirmar → se guarda un respaldo (.zip con un CSV por tabla, en uploads/respaldos_borrado/) y se borra todo en
una sola transacción (si algo falla no se borra nada). Queda anotado en la bitácora.

Fecha que se usa en cada tabla (la misma con que se saca el reporte en el sistema):
- Ventas del día, ventas por producto, trabajos de taller, transacciones, recibos y devoluciones: fecha del documento.
- Facturas anuladas (sistema): fecha de la FACTURA (una factura de octubre anulada en noviembre se borra con octubre).
- Recuperación: fecha de PAGO.

No se toca lo anulado en el módulo «Anular factura» (facturas_anuladas): así, al recargar, esas facturas siguen sin entrar.
Las cargas no duplican lo que ya está, así que se puede volver a subir el mismo período sin problema.
"""
import csv
import io
import os
import re
import zipfile
from datetime import date, datetime, timedelta
from decimal import Decimal

from flask import Blueprint, abort, current_app, flash, redirect, render_template, request, send_file, session, url_for

from router.accesos import requiere_acceso
from utils.db import get_connection

borrar_datos_bp = Blueprint("borrar_datos", __name__)

DIAS_MAXIMOS = 92
PALABRA = "BORRAR"
# clave, nombre, tabla, expresión de fecha, columna de monto (o None), nota de la fecha, pantalla de carga
TIPOS = [
    ("ventas", "Ventas del día (facturas)", "ventas_historicas", "Fecha", "Total", "fecha de la factura", "/cargar_ventas"),
    ("ventas_producto", "Ventas por producto", "ventas_por_producto", "LEFT(Fecha, 10)", "Total", "fecha de la factura", "/cargar_ventas_producto"),
    ("armados", "Trabajos de taller (armados)", "ventas_armados", "fecha", "subtotal", "fecha de la factura", "/cargar_armados"),
    ("transacciones", "Transacciones de inventario", "transacciones_inventario", "fecha", None, "fecha de la transacción", "/cargar_inventario"),
    ("recibos", "Recibos de caja", "reciboscaja", "fecharc", "total", "fecha del recibo", "/cargar_recibos"),
    ("recuperacion", "Recuperación (comisiones)", "recuperacion", "fechapago", "mpagado", "fecha de pago", "/cargar_recuperacion"),
    ("devoluciones", "Devoluciones", "devoluciones", "fechadv", "totaldv", "fecha de la devolución", "/devoluciones"),
    ("anuladas", "Facturas anuladas (sistema)", "facturas_anuladas_sistema", "fecha", "total", "fecha de la factura", "/cargar_anuladas_sistema"),
]
POR_CLAVE = {t[0]: t for t in TIPOS}


def carpeta_respaldos():
    ruta = os.path.join(current_app.config["UPLOAD_FOLDER"], "respaldos_borrado")
    os.makedirs(ruta, exist_ok=True)
    return ruta


def leer_form(datos):
    def fecha(nombre):
        try:
            return datetime.strptime(datos.get(nombre) or "", "%Y-%m-%d").date()
        except ValueError:
            return None
    desde, hasta = fecha("desde"), fecha("hasta")
    tipos = [t for t in datos.getlist("tipo") if t in POR_CLAVE] if hasattr(datos, "getlist") else []
    errores = []
    if not desde or not hasta:
        errores.append("Escriba las dos fechas.")
    elif hasta < desde:
        errores.append("La fecha final es anterior a la inicial.")
    elif (hasta - desde).days + 1 > DIAS_MAXIMOS:
        errores.append(f"El período no puede pasar de {DIAS_MAXIMOS} días; bórrelo por partes.")
    if not tipos:
        errores.append("Marque qué datos quiere borrar.")
    return {"desde": desde, "hasta": hasta, "tipos": tipos}, errores


def resumen(cursor, f):
    """Por tabla: filas, monto y primer / último día con datos en el período."""
    filas = []
    for clave in f["tipos"]:
        _, nombre, tabla, col, monto, nota, carga = POR_CLAVE[clave]
        suma = f", SUM(`{monto}`)" if monto else ", NULL"
        cursor.execute(f"SELECT COUNT(*), MIN({col}), MAX({col}){suma} FROM `{tabla}` WHERE {col} BETWEEN %s AND %s",
                       (f["desde"].isoformat(), f["hasta"].isoformat()))
        n, primero, ultimo, total = cursor.fetchone()
        filas.append({"clave": clave, "nombre": nombre, "tabla": tabla, "filas": n, "primero": como_fecha(primero), "ultimo": como_fecha(ultimo),
                      "monto": float(total) if total is not None else None, "nota": nota, "carga": carga})
    return filas


def como_fecha(v):
    """ventas_por_producto guarda la fecha como texto: 'aaaa-mm-dd' -> date."""
    if isinstance(v, str):
        try:
            return datetime.strptime(v[:10], "%Y-%m-%d").date()
        except ValueError:
            return v
    return v


def ultimos_dias(cursor):
    r = {}
    for clave, _, tabla, col, *_ in TIPOS:
        cursor.execute(f"SELECT MAX({col}) FROM `{tabla}`")
        r[clave] = como_fecha(cursor.fetchone()[0])
    return r


def texto_csv(v):
    if isinstance(v, Decimal):
        return str(v)
    if isinstance(v, (date, datetime)):
        return v.isoformat()
    return v


def respaldar_y_borrar(cursor, f, usuario):
    """Guarda el respaldo (.zip) y borra. Devuelve (nombre del respaldo, {clave: filas borradas})."""
    momento = datetime.now()
    usuario_archivo = re.sub(r"[^A-Za-z0-9_-]", "_", usuario or "usuario")[:30]
    nombre = f"borrado_{momento:%Y%m%d_%H%M%S}_{usuario_archivo}_{f['desde']:%Y%m%d}_{f['hasta']:%Y%m%d}.zip"
    ruta = os.path.join(carpeta_respaldos(), nombre)
    borradas = {}
    params = (f["desde"].isoformat(), f["hasta"].isoformat())
    try:
        with zipfile.ZipFile(ruta, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("LEAME.txt", f"Respaldo de datos borrados el {momento:%d/%m/%Y %I:%M %p} por {usuario}.\n"
                                    f"Período: {f['desde']:%d/%m/%Y} al {f['hasta']:%d/%m/%Y}.\n"
                                    "Un CSV por tabla (UTF-8, separado por comas), con las filas tal como estaban.\n")
            for clave in f["tipos"]:
                _, _, tabla, col, *_ = POR_CLAVE[clave]
                cursor.execute(f"SELECT * FROM `{tabla}` WHERE {col} BETWEEN %s AND %s FOR UPDATE", params)
                columnas = [d[0] for d in cursor.description]
                datos = cursor.fetchall()
                salida = io.StringIO()
                w = csv.writer(salida)
                w.writerow(columnas)
                for fila in datos:
                    w.writerow([texto_csv(v) for v in fila])
                z.writestr(f"{tabla}.csv", "﻿" + salida.getvalue())
                cursor.execute(f"DELETE FROM `{tabla}` WHERE {col} BETWEEN %s AND %s", params)
                borradas[clave] = cursor.rowcount
    except Exception:
        if os.path.exists(ruta):
            os.remove(ruta)
        raise
    return nombre, borradas


def respaldos_recientes(n=15):
    carpeta = carpeta_respaldos()
    archivos = sorted((a for a in os.listdir(carpeta) if a.endswith(".zip")), reverse=True)[:n]
    return [{"nombre": a, "kb": max(1, os.path.getsize(os.path.join(carpeta, a)) // 1024),
             "fecha": datetime.fromtimestamp(os.path.getmtime(os.path.join(carpeta, a)))} for a in archivos]


def pantalla(f=None, errores=None, revision=None):
    conn = get_connection()
    cursor = conn.cursor()
    try:
        ultimos = ultimos_dias(cursor)
    finally:
        cursor.close()
        conn.close()
    hoy = date.today()
    f = f or {"desde": hoy, "hasta": hoy, "tipos": []}
    return render_template("borrar_datos.html", tipos=TIPOS, f=f, errores=errores or [], revision=revision, ultimos=ultimos,
                           respaldos=respaldos_recientes(), dias_maximos=DIAS_MAXIMOS, palabra=PALABRA)


@borrar_datos_bp.route("/borrar_datos", methods=["GET"])
@requiere_acceso("borrar_datos")
def borrar_datos():
    return pantalla()


@borrar_datos_bp.route("/borrar_datos/revisar", methods=["POST"])
@requiere_acceso("borrar_datos")
def revisar():
    f, errores = leer_form(request.form)
    if errores:
        return pantalla(f, errores)
    conn = get_connection()
    cursor = conn.cursor()
    try:
        revision = resumen(cursor, f)
    finally:
        cursor.close()
        conn.close()
    return pantalla(f, revision=revision)


@borrar_datos_bp.route("/borrar_datos/confirmar", methods=["POST"])
@requiere_acceso("borrar_datos")
def confirmar():
    f, errores = leer_form(request.form)
    if not errores and (request.form.get("palabra") or "").strip().upper() != PALABRA:
        errores.append(f"Para confirmar escriba {PALABRA}.")
    if not errores and request.form.get("entiendo") != "1":
        errores.append("Marque la casilla de confirmación.")
    if errores:
        conn = get_connection()
        cursor = conn.cursor()
        try:
            revision = resumen(cursor, f) if f["desde"] and f["hasta"] and f["tipos"] else None
        finally:
            cursor.close()
            conn.close()
        return pantalla(f, errores, revision)
    usuario = session.get("usuario")
    conn = get_connection()
    cursor = conn.cursor()
    try:
        conn.start_transaction()
        nombre, borradas = respaldar_y_borrar(cursor, f, usuario)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cursor.close()
        conn.close()
    from router.bitacora import registrar
    registrar("borrado")
    detalle = ", ".join(f"{POR_CLAVE[k][1]}: {n:,}" for k, n in borradas.items())
    flash(f"✅ Borrado del {f['desde']:%d/%m/%Y} al {f['hasta']:%d/%m/%Y} — {detalle}. Respaldo: {nombre}. Ya puede volver a cargar ese período.",
          "success")
    return redirect(url_for("borrar_datos.borrar_datos"))


@borrar_datos_bp.route("/borrar_datos/respaldo/<nombre>")
@requiere_acceso("borrar_datos")
def respaldo(nombre):
    if not re.fullmatch(r"borrado_[A-Za-z0-9_-]+\.zip", nombre):
        abort(404)
    ruta = os.path.join(carpeta_respaldos(), nombre)
    if not os.path.isfile(ruta):
        abort(404)
    return send_file(os.path.abspath(ruta), as_attachment=True, download_name=nombre, mimetype="application/zip")
