"""Logística · Combustible de los mensajeros (docs/sql/log_combustible.sql).

Lo registra una sola persona: quien da las órdenes de combustible y coordina los envíos.
- Órdenes (/logistica/combustible): cada orden del talonario de la gasolinera (Nº, fecha, producto, litros, precio, total),
  el vehículo, quién lo llevaba y el km del odómetro en ese momento (no se pide en el vehículo con el odómetro dañado).
- Gestiones del día (/logistica/combustible/recorridos): a dónde anduvo cada mensajero (entrega a cliente, SER, banco,
  aduana…) y para qué área.
- Vehículos (/logistica/combustible/vehiculos): catálogo con su mensajero asignado (puede manejarlo otro).
- Informe (/logistica/combustible/reporte):
  * Km recorridos: del km de una orden al de la siguiente del mismo vehículo. Ese tramo se anduvo con el combustible de la
    orden anterior (y de las que hubo en medio sin km), de ahí salen km por litro y costo por km.
  * Costo por área y por tipo de gestión: el gasto del período de cada vehículo se reparte en partes iguales entre las
    gestiones que hizo en el período (así entra también el vehículo sin odómetro).
"""
import io
import os
import re
import secrets
from collections import defaultdict
from datetime import date, datetime, timedelta

from flask import Blueprint, abort, current_app, flash, redirect, render_template, request, send_file, session, url_for
from mysql.connector.errors import IntegrityError
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from router.accesos import requiere_acceso
from utils.db import get_connection

logistica_comb_bp = Blueprint("logistica_comb", __name__)

TIPOS_VEHICULO = {"MOTO": "Moto", "CAMION": "Camión", "CARRO": "Carro", "CAMIONETA": "Camioneta", "OTRO": "Otro"}
PRODUCTOS = {"PLUS_91": "Plus 91", "PREMIUM_95": "Premium 95", "DIESEL": "Diesel", "OTRO": "Otro"}
TIPOS_GESTION = {"ENTREGA_CLIENTE": "Entrega a cliente", "SER": "Envío a SER", "BANCO": "Banco", "CHEQUES": "Cheques",
                 "COMPRAS": "Compras", "ADUANA": "Aduana", "OTRA": "Otra"}
AREAS = {"VENTAS": "Ventas", "GERENCIA": "Gerencia", "RRHH": "RRHH", "TESORERIA": "Tesorería",
         "CONTABILIDAD": "Contabilidad", "OTRA": "Otra"}
GASOLINERA_DEFECTO = "Estación Delicias del Volga"
VERDE, NARANJA = "027266", "FE6412"
RINDE_MENOS = 0.8          # aviso si en el período un vehículo rinde menos del 80 % de sus 90 días anteriores
DIAS_NORMAL = 90
LADO_FOTO, CALIDAD_FOTO = 1600, 80
DIAS_PROGRAMAR = 60        # hasta cuántos días adelante se pueden programar gestiones


# -----------------------------
# Utilidades
# -----------------------------
def usuario():
    return (session.get("usuario") or "")[:60]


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


def texto(valor, largo):
    return " ".join((valor or "").split())[:largo]


def leer_periodo(args):
    hoy = date.today()
    hasta = fecha_param(args.get("hasta"), hoy)
    desde = fecha_param(args.get("desde"), hasta.replace(day=1))
    return (desde, hasta) if desde <= hasta else (hasta, desde)


def rangos_rapidos():
    hoy = date.today()
    lunes = hoy - timedelta(days=hoy.weekday())
    fin_pasado = hoy.replace(day=1) - timedelta(days=1)
    return [("Esta semana", lunes, hoy), ("Semana pasada", lunes - timedelta(days=7), lunes - timedelta(days=1)),
            ("Este mes", hoy.replace(day=1), hoy), ("Mes pasado", fin_pasado.replace(day=1), fin_pasado)]


def leer_vehiculos(cursor, solo_activos=False):
    cursor.execute("SELECT * FROM log_vehiculos" + (" WHERE activo = 1" if solo_activos else "") + " ORDER BY activo DESC, nombre")
    return cursor.fetchall()


def leer_mensajeros(cursor):
    """Nombres ya usados (asignados, en órdenes y gestiones) para sugerirlos al escribir."""
    cursor.execute("SELECT mensajero FROM log_vehiculos WHERE mensajero IS NOT NULL AND mensajero <> '' "
                   "UNION SELECT mensajero FROM log_combustible UNION SELECT mensajero FROM log_recorridos")
    return sorted({r["mensajero"] for r in cursor.fetchall() if r["mensajero"]}, key=str.lower)


def carpeta_fotos():
    ruta = os.path.join(current_app.config["UPLOAD_FOLDER"], "logistica", "combustible", date.today().strftime("%Y"))
    os.makedirs(ruta, exist_ok=True)
    return ruta


def guardar_foto(archivo):
    """Foto de la orden (opcional): se reduce a JPG. Devuelve la ruta relativa o None; ValueError si no es imagen."""
    if not archivo or not archivo.filename:
        return None
    datos = archivo.read()
    if not datos:
        return None
    if len(datos) > 15 * 1024 * 1024:
        raise ValueError("La foto pesa demasiado (máximo 15 MB).")
    try:
        from PIL import Image, ImageOps
        img = ImageOps.exif_transpose(Image.open(io.BytesIO(datos)))
        if img.mode != "RGB":
            img = img.convert("RGB")
        img.thumbnail((LADO_FOTO, LADO_FOTO))
        salida = io.BytesIO()
        img.save(salida, "JPEG", quality=CALIDAD_FOTO, optimize=True)
    except Exception:
        raise ValueError("La foto debe ser una imagen (JPG o PNG).")
    ruta = os.path.join(carpeta_fotos(), f"orden_{secrets.token_hex(6)}.jpg")
    with open(ruta, "wb") as f:
        f.write(salida.getvalue())
    return os.path.relpath(ruta, current_app.config["UPLOAD_FOLDER"]).replace(os.sep, "/")


def ruta_foto(relativa):
    base = os.path.realpath(os.path.join(current_app.config["UPLOAD_FOLDER"], "logistica", "combustible"))
    ruta = os.path.realpath(os.path.join(current_app.config["UPLOAD_FOLDER"], relativa or ""))
    return ruta if ruta.startswith(base + os.sep) and os.path.isfile(ruta) else None


# -----------------------------
# Cálculo de km y rendimiento
# -----------------------------
def calcular_tramos(ordenes):
    """ordenes: las no anuladas de UN vehículo, en orden (fecha, id). Agrega a cada orden con km:
    tramo_km (desde la orden anterior con km), tramo_litros y tramo_monto (lo echado desde esa orden hasta la anterior a
    esta: con eso se anduvo el tramo) y aviso (km que no avanza)."""
    previa, litros, monto, litros_completos = None, 0.0, 0.0, True
    for o in ordenes:
        o["tramo_km"] = o["tramo_litros"] = o["tramo_monto"] = None
        o["aviso"] = None
        if o["km"] is not None:
            if previa is not None:
                km = o["km"] - previa["km"]
                if km <= 0:
                    o["aviso"] = f"El km ({o['km']:,}) no es mayor que el de la orden anterior ({previa['km']:,})."
                else:
                    o["tramo_km"], o["tramo_monto"] = km, monto
                    if litros_completos and litros > 0:
                        o["tramo_litros"] = litros
            previa, litros, monto, litros_completos = o, 0.0, 0.0, True
        if previa is not None:
            litros += float(o["litros"] or 0)
            monto += float(o["monto"])
            litros_completos = litros_completos and o["litros"] is not None
    return ordenes


def ordenes_con_tramos(cursor, hasta, vehiculo_id=None):
    """Órdenes no anuladas hasta la fecha, con sus tramos calculados, agrupadas por vehículo."""
    filtro, params = "", [hasta]
    if vehiculo_id:
        filtro, params = " AND vehiculo_id = %s", [hasta, vehiculo_id]
    cursor.execute("SELECT * FROM log_combustible WHERE anulado = 0 AND fecha <= %s" + filtro + " ORDER BY vehiculo_id, fecha, id", params)
    por_vehiculo = defaultdict(list)
    for o in cursor.fetchall():
        por_vehiculo[o["vehiculo_id"]].append(o)
    for lista in por_vehiculo.values():
        calcular_tramos(lista)
    return por_vehiculo


def rendimiento(tramos):
    """Km por litro de un conjunto de tramos (se suma todo: una sola orden varía mucho según cuánto quedó en el tanque)."""
    con_litros = [o for o in tramos if o["tramo_km"] and o["tramo_litros"]]
    litros = sum(o["tramo_litros"] for o in con_litros)
    return sum(o["tramo_km"] for o in con_litros) / litros if litros else None


# -----------------------------
# Órdenes de combustible
# -----------------------------
@logistica_comb_bp.route("/logistica/combustible")
@requiere_acceso("log_combustible")
def ordenes():
    desde, hasta = leer_periodo(request.args)
    vehiculo_f = request.args.get("vehiculo", type=int)
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        vehiculos = leer_vehiculos(cursor)
        mensajeros = leer_mensajeros(cursor)
        tramos = ordenes_con_tramos(cursor, hasta, vehiculo_f)
        calculadas = {o["id"]: o for lista in tramos.values() for o in lista}
        filtro, params = "", [desde, hasta]
        if vehiculo_f:
            filtro, params = " AND vehiculo_id = %s", [desde, hasta, vehiculo_f]
        cursor.execute("SELECT * FROM log_combustible WHERE fecha BETWEEN %s AND %s" + filtro + " ORDER BY fecha DESC, id DESC", params)
        lista = [calculadas.get(o["id"], o) for o in cursor.fetchall()]
        editar = None
        if request.args.get("editar", type=int):
            cursor.execute("SELECT * FROM log_combustible WHERE id = %s", (request.args.get("editar", type=int),))
            editar = cursor.fetchone()
        # Para el formulario: último km de cada vehículo, último precio por producto y la última gasolinera
        cursor.execute("SELECT vehiculo_id, MAX(km) AS km FROM log_combustible WHERE anulado = 0 GROUP BY vehiculo_id")
        ultimo_km = {r["vehiculo_id"]: r["km"] for r in cursor.fetchall()}
        cursor.execute("SELECT producto, precio_litro FROM log_combustible WHERE anulado = 0 AND precio_litro IS NOT NULL "
                       "ORDER BY fecha DESC, id DESC LIMIT 50")
        precios = {}
        for r in cursor.fetchall():
            precios.setdefault(r["producto"], float(r["precio_litro"]))
        cursor.execute("SELECT gasolinera FROM log_combustible ORDER BY id DESC LIMIT 1")
        r = cursor.fetchone()
        gasolinera = r["gasolinera"] if r else GASOLINERA_DEFECTO
    finally:
        cursor.close()
        conn.close()
    por_id = {v["id"]: v for v in vehiculos}
    for o in lista:
        o["veh"] = por_id.get(o["vehiculo_id"])
    vivas = [o for o in lista if not o["anulado"]]
    total = {"ordenes": len(vivas), "monto": sum(float(o["monto"]) for o in vivas),
             "litros": sum(float(o["litros"] or 0) for o in vivas), "avisos": sum(1 for o in vivas if o.get("aviso"))}
    datos_js = {v["id"]: {"mensajero": v["mensajero"] or "", "producto": v["producto"], "odometro": bool(v["odometro_funciona"]),
                          "ultimo_km": ultimo_km.get(v["id"])} for v in vehiculos}
    return render_template("logistica_combustible.html", activo="ordenes", lista=lista, total=total, editar=editar,
                           vehiculos=vehiculos, mensajeros=mensajeros, datos_js=datos_js, precios=precios,
                           gasolinera=gasolinera, productos=PRODUCTOS, desde=desde, hasta=hasta, vehiculo_f=vehiculo_f,
                           rangos=rangos_rapidos(), hoy=date.today())


@logistica_comb_bp.route("/logistica/combustible/guardar", methods=["POST"])
@requiere_acceso("log_combustible")
def orden_guardar():
    f = request.form
    id_ = f.get("id", type=int)
    volver = redirect(url_for("logistica_comb.ordenes", editar=id_) if id_ else url_for("logistica_comb.ordenes"))
    numero_orden = re.sub(r"^(N[º°O]\.?|#)\s*", "", texto(f.get("numero_orden"), 20).upper()).strip()
    fecha = fecha_param(f.get("fecha"), None)
    vehiculo_id = f.get("vehiculo_id", type=int)
    mensajero = texto(f.get("mensajero"), 80)
    producto = f.get("producto") if f.get("producto") in PRODUCTOS else None
    gasolinera = texto(f.get("gasolinera"), 80) or GASOLINERA_DEFECTO
    litros, precio, monto = numero(f.get("litros")), numero(f.get("precio_litro")), numero(f.get("monto"))
    if monto is None and litros and precio:
        monto = round(litros * precio, 2)
    km_txt = (f.get("km") or "").replace(",", "").strip()
    km = int(float(km_txt)) if km_txt and numero(km_txt) is not None else None
    faltan = [n for n, v in (("número de orden", numero_orden), ("fecha", fecha), ("vehículo", vehiculo_id),
                             ("mensajero", mensajero), ("producto", producto), ("monto", monto)) if not v]
    if faltan:
        flash("Falta: " + ", ".join(faltan) + ".", "warning")
        return volver
    if fecha > date.today():
        flash("La fecha no puede ser futura.", "warning")
        return volver
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT * FROM log_vehiculos WHERE id = %s", (vehiculo_id,))
        veh = cursor.fetchone()
        if not veh:
            flash("El vehículo no existe.", "warning")
            return volver
        if not veh["odometro_funciona"]:
            km = None
        try:
            foto = guardar_foto(request.files.get("foto"))
        except ValueError as e:
            flash(str(e), "warning")
            return volver
        valores = [numero_orden, fecha, gasolinera, vehiculo_id, mensajero, producto, litros, precio, monto, km,
                   texto(f.get("nota"), 200) or None]
        try:
            if id_:
                cursor.execute("UPDATE log_combustible SET numero_orden=%s, fecha=%s, gasolinera=%s, vehiculo_id=%s, mensajero=%s, "
                               "producto=%s, litros=%s, precio_litro=%s, monto=%s, km=%s, nota=%s"
                               + (", foto=%s" if foto else "") + " WHERE id=%s", valores + ([foto] if foto else []) + [id_])
            else:
                cursor.execute("INSERT INTO log_combustible (numero_orden, fecha, gasolinera, vehiculo_id, mensajero, producto, litros, "
                               "precio_litro, monto, km, nota, foto, registrado_por) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                               valores + [foto, usuario()])
            conn.commit()
        except IntegrityError:
            conn.rollback()
            flash(f"La orden Nº {numero_orden} de {gasolinera} ya está registrada.", "warning")
            return volver
    finally:
        cursor.close()
        conn.close()
    flash(f"Orden Nº {numero_orden} guardada: C$ {monto:,.2f}.", "success")
    return redirect(url_for("logistica_comb.ordenes"))


@logistica_comb_bp.route("/logistica/combustible/<int:id_>/anular", methods=["POST"])
@requiere_acceso("log_combustible")
def orden_anular(id_):
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT numero_orden, anulado FROM log_combustible WHERE id = %s", (id_,))
        o = cursor.fetchone()
        if not o:
            abort(404)
        cursor.execute("UPDATE log_combustible SET anulado = %s WHERE id = %s", (0 if o["anulado"] else 1, id_))
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    flash(f"Orden Nº {o['numero_orden']} " + ("restaurada." if o["anulado"] else "anulada: no cuenta en el gasto ni en los km."), "success")
    return redirect(request.referrer or url_for("logistica_comb.ordenes"))


@logistica_comb_bp.route("/logistica/combustible/<int:id_>/foto")
@requiere_acceso("log_combustible")
def orden_foto(id_):
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT foto FROM log_combustible WHERE id = %s", (id_,))
        o = cursor.fetchone()
    finally:
        cursor.close()
        conn.close()
    ruta = ruta_foto(o["foto"]) if o else None
    if not ruta:
        abort(404)
    return send_file(ruta, mimetype="image/jpeg")


# -----------------------------
# Gestiones del día
# -----------------------------
@logistica_comb_bp.route("/logistica/combustible/recorridos")
@requiere_acceso("log_combustible")
def recorridos():
    hoy = date.today()
    fecha = min(fecha_param(request.args.get("fecha"), hoy), hoy + timedelta(days=DIAS_PROGRAMAR))
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        vehiculos = leer_vehiculos(cursor)
        mensajeros = leer_mensajeros(cursor)
        cursor.execute("SELECT * FROM log_recorridos WHERE fecha = %s ORDER BY vehiculo_id, id", (fecha,))
        lista = cursor.fetchall()
        cursor.execute("SELECT fecha, COUNT(*) AS n FROM log_recorridos WHERE fecha >= %s GROUP BY fecha ORDER BY fecha DESC",
                       (min(fecha, hoy) - timedelta(days=30),))
        recientes = cursor.fetchall()
        cursor.execute("SELECT COUNT(*) AS n, COALESCE(SUM(bultos), 0) AS b FROM log_ser_envios WHERE fecha = %s AND anulado = 0", (fecha,))
        ser = cursor.fetchone()
    finally:
        cursor.close()
        conn.close()
    por_id = {v["id"]: v for v in vehiculos}
    grupos = defaultdict(list)
    for r in lista:
        grupos[r["vehiculo_id"]].append(r)
    grupos = [(por_id.get(k), v) for k, v in grupos.items()]
    datos_js = {v["id"]: v["mensajero"] or "" for v in vehiculos}
    return render_template("logistica_combustible_recorridos.html", activo="recorridos", fecha=fecha, grupos=grupos,
                           total=len(lista), vehiculos=[v for v in vehiculos if v["activo"]], mensajeros=mensajeros,
                           datos_js=datos_js, tipos=TIPOS_GESTION, areas=AREAS, recientes=recientes, ser=ser,
                           ultimo={"vehiculo_id": request.args.get("vehiculo", type=int), "mensajero": request.args.get("mensajero", "")},
                           anterior=fecha - timedelta(days=1), siguiente=fecha + timedelta(days=1), hoy=hoy,
                           maximo=hoy + timedelta(days=DIAS_PROGRAMAR))


@logistica_comb_bp.route("/logistica/combustible/recorridos/guardar", methods=["POST"])
@requiere_acceso("log_combustible")
def recorrido_guardar():
    f = request.form
    fecha = fecha_param(f.get("fecha"), date.today())
    vehiculo_id = f.get("vehiculo_id", type=int)
    mensajero = texto(f.get("mensajero"), 80)
    tipo = f.get("tipo") if f.get("tipo") in TIPOS_GESTION else None
    area = f.get("area") if f.get("area") in AREAS else None
    faltan = [n for n, v in (("vehículo", vehiculo_id), ("mensajero", mensajero), ("tipo de gestión", tipo), ("área", area)) if not v]
    if faltan:
        flash("Falta: " + ", ".join(faltan) + ".", "warning")
        return redirect(url_for("logistica_comb.recorridos", fecha=fecha.isoformat()))
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("INSERT INTO log_recorridos (fecha, vehiculo_id, mensajero, tipo, area, lugar, nota, registrado_por) "
                       "VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
                       (fecha, vehiculo_id, mensajero, tipo, area, texto(f.get("lugar"), 120) or None,
                        texto(f.get("nota"), 200) or None, usuario()))
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    flash(f"Gestión agregada: {TIPOS_GESTION[tipo]} · {mensajero}.", "success")
    # Se queda en el mismo vehículo y mensajero para anotar la siguiente gestión rápido
    return redirect(url_for("logistica_comb.recorridos", fecha=fecha.isoformat(), vehiculo=vehiculo_id, mensajero=mensajero))


@logistica_comb_bp.route("/logistica/combustible/recorridos/pasar", methods=["POST"])
@requiere_acceso("log_combustible")
def recorridos_pasar():
    """Las gestiones programadas que no se hicieron pasan a otro día (por defecto el siguiente) sin volver a digitarlas."""
    origen = fecha_param(request.form.get("fecha"), date.today())
    destino = fecha_param(request.form.get("nueva_fecha"), origen + timedelta(days=1))
    ids = [int(i) for i in request.form.getlist("ids") if i.isdigit()]
    if not ids:
        flash("Marque las gestiones que pasan a otro día.", "warning")
        return redirect(url_for("logistica_comb.recorridos", fecha=origen.isoformat()))
    if destino == origen or destino > date.today() + timedelta(days=DIAS_PROGRAMAR):
        flash("Escoja otro día para pasarlas.", "warning")
        return redirect(url_for("logistica_comb.recorridos", fecha=origen.isoformat()))
    marcas = ",".join(["%s"] * len(ids))
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("UPDATE log_recorridos SET fecha = %s, nota = LEFT(CONCAT_WS(' · ', %s, nota), 200) "
                       f"WHERE fecha = %s AND id IN ({marcas})",
                       [destino, f"Pasó del {origen.strftime('%d/%m')}", origen] + ids)
        n = cursor.rowcount
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    flash(f"{n} gestión(es) pasaron al {destino.strftime('%d/%m/%Y')}.", "success")
    return redirect(url_for("logistica_comb.recorridos", fecha=destino.isoformat()))


@logistica_comb_bp.route("/logistica/combustible/recorridos/<int:id_>/borrar", methods=["POST"])
@requiere_acceso("log_combustible")
def recorrido_borrar(id_):
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT fecha FROM log_recorridos WHERE id = %s", (id_,))
        r = cursor.fetchone()
        if not r:
            abort(404)
        cursor.execute("DELETE FROM log_recorridos WHERE id = %s", (id_,))
        conn.commit()
    finally:
        cursor.close()
        conn.close()
    flash("Gestión borrada.", "success")
    return redirect(url_for("logistica_comb.recorridos", fecha=r["fecha"].isoformat()))


# -----------------------------
# Vehículos
# -----------------------------
@logistica_comb_bp.route("/logistica/combustible/vehiculos")
@requiere_acceso("log_combustible")
def vehiculos():
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        lista = leer_vehiculos(cursor)
        mensajeros = leer_mensajeros(cursor)
        cursor.execute("SELECT vehiculo_id, MAX(km) AS km, MAX(fecha) AS fecha FROM log_combustible WHERE anulado = 0 GROUP BY vehiculo_id")
        ultimo = {r["vehiculo_id"]: r for r in cursor.fetchall()}
    finally:
        cursor.close()
        conn.close()
    editar = next((v for v in lista if v["id"] == request.args.get("editar", type=int)), None)
    return render_template("logistica_combustible_vehiculos.html", activo="vehiculos", lista=lista, editar=editar,
                           ultimo=ultimo, mensajeros=mensajeros, tipos=TIPOS_VEHICULO, productos=PRODUCTOS)


@logistica_comb_bp.route("/logistica/combustible/vehiculos/guardar", methods=["POST"])
@requiere_acceso("log_combustible")
def vehiculo_guardar():
    f = request.form
    id_ = f.get("id", type=int)
    nombre, placa = texto(f.get("nombre"), 60), texto(f.get("placa"), 20).upper()
    tipo = f.get("tipo") if f.get("tipo") in TIPOS_VEHICULO else "OTRO"
    producto = f.get("producto") if f.get("producto") in PRODUCTOS else "PLUS_91"
    if not nombre or not placa:
        flash("Escriba el nombre y la placa del vehículo.", "warning")
        return redirect(url_for("logistica_comb.vehiculos", editar=id_))
    valores = [nombre, tipo, placa, texto(f.get("mensajero"), 80) or None, producto,
               1 if f.get("odometro_funciona") else 0, 1 if f.get("activo") or not id_ else 0, usuario()]
    conn = get_connection()
    cursor = conn.cursor()
    try:
        try:
            if id_:
                cursor.execute("UPDATE log_vehiculos SET nombre=%s, tipo=%s, placa=%s, mensajero=%s, producto=%s, odometro_funciona=%s, "
                               "activo=%s, actualizado_por=%s WHERE id=%s", valores + [id_])
            else:
                cursor.execute("INSERT INTO log_vehiculos (nombre, tipo, placa, mensajero, producto, odometro_funciona, activo, "
                               "actualizado_por) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)", valores)
            conn.commit()
        except IntegrityError:
            conn.rollback()
            flash(f"Ya hay un vehículo con la placa {placa}.", "warning")
            return redirect(url_for("logistica_comb.vehiculos", editar=id_))
    finally:
        cursor.close()
        conn.close()
    flash(f"Vehículo {nombre} guardado.", "success")
    return redirect(url_for("logistica_comb.vehiculos"))


# -----------------------------
# Informe
# -----------------------------
def datos_reporte(desde, hasta):
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        vehiculos = {v["id"]: v for v in leer_vehiculos(cursor)}
        tramos = ordenes_con_tramos(cursor, hasta)
        cursor.execute("SELECT * FROM log_recorridos WHERE fecha BETWEEN %s AND %s", (desde, hasta))
        gestiones = cursor.fetchall()
    finally:
        cursor.close()
        conn.close()
    ordenes = [o for lista in tramos.values() for o in lista if desde <= o["fecha"] <= hasta]
    inicio_normal = desde - timedelta(days=DIAS_NORMAL)
    gest_veh = defaultdict(list)
    for g in gestiones:
        gest_veh[g["vehiculo_id"]].append(g)

    filas = []
    for vid in sorted(set(o["vehiculo_id"] for o in ordenes) | set(gest_veh), key=lambda i: vehiculos[i]["nombre"].lower()):
        v = vehiculos[vid]
        os_ = [o for o in ordenes if o["vehiculo_id"] == vid]
        con_tramo = [o for o in os_ if o["tramo_km"]]
        km = sum(o["tramo_km"] for o in con_tramo)
        km_litro = rendimiento(con_tramo)
        normal = rendimiento([o for o in tramos.get(vid, []) if inicio_normal <= o["fecha"] < desde])
        monto_tramo = sum(o["tramo_monto"] for o in con_tramo)
        gasto = sum(float(o["monto"]) for o in os_)
        n_gest = len(gest_veh.get(vid, []))
        filas.append({
            "vehiculo": v, "ordenes": len(os_), "litros": sum(float(o["litros"] or 0) for o in os_), "gasto": gasto,
            "km": km if con_tramo else None,
            "km_litro": km_litro, "normal": normal,
            "rinde_menos": bool(km_litro and normal and km_litro < normal * RINDE_MENOS),
            "costo_km": monto_tramo / km if km else None,
            "gestiones": n_gest, "costo_gestion": gasto / n_gest if n_gest else None,
            "mensajeros": sorted({o["mensajero"] for o in os_}),
        })

    # Reparto del gasto de cada vehículo entre sus gestiones del período
    por_area, por_tipo = defaultdict(lambda: [0, 0.0]), defaultdict(lambda: [0, 0.0])
    sin_gestiones = 0.0
    for fila in filas:
        lista = gest_veh.get(fila["vehiculo"]["id"], [])
        if not lista:
            sin_gestiones += fila["gasto"]
            continue
        parte = fila["gasto"] / len(lista)
        for g in lista:
            for clave, d in ((g["area"], por_area), (g["tipo"], por_tipo)):
                d[clave][0] += 1
                d[clave][1] += parte
    gasto_total = sum(f["gasto"] for f in filas)
    area = sorted(({"nombre": AREAS[k], "gestiones": n, "costo": c, "pct": c / gasto_total if gasto_total else None}
                   for k, (n, c) in por_area.items()), key=lambda x: -x["costo"])
    tipo = sorted(({"nombre": TIPOS_GESTION[k], "gestiones": n, "costo": c, "pct": c / gasto_total if gasto_total else None}
                   for k, (n, c) in por_tipo.items()), key=lambda x: -x["costo"])

    por_mensajero = defaultdict(lambda: {"ordenes": 0, "litros": 0.0, "gasto": 0.0, "gestiones": 0})
    for o in ordenes:
        m = por_mensajero[o["mensajero"]]
        m["ordenes"] += 1
        m["litros"] += float(o["litros"] or 0)
        m["gasto"] += float(o["monto"])
    for g in gestiones:
        por_mensajero[g["mensajero"]]["gestiones"] += 1
    mensajeros = sorted(({"nombre": k, **v} for k, v in por_mensajero.items()), key=lambda x: -x["gasto"])

    avisos = [dict(o, veh=vehiculos[o["vehiculo_id"]]) for o in ordenes if o.get("aviso")]
    km_total = sum(f["km"] or 0 for f in filas)
    tot = {"ordenes": len(ordenes), "gasto": gasto_total, "litros": sum(f["litros"] for f in filas),
           "km": km_total, "gestiones": len(gestiones), "sin_gestiones": sin_gestiones}
    return {"filas": filas, "area": area, "tipo": tipo, "mensajeros": mensajeros, "avisos": avisos, "tot": tot,
            "ordenes": sorted(ordenes, key=lambda o: (o["fecha"], o["id"])), "vehiculos": vehiculos}


@logistica_comb_bp.route("/logistica/combustible/reporte")
@requiere_acceso("log_combustible_reporte")
def reporte():
    desde, hasta = leer_periodo(request.args)
    return render_template("logistica_combustible_reporte.html", activo="reporte", desde=desde, hasta=hasta,
                           rangos=rangos_rapidos(), productos=PRODUCTOS, **datos_reporte(desde, hasta))


@logistica_comb_bp.route("/logistica/combustible/reporte/excel")
@requiere_acceso("log_combustible_reporte")
def reporte_excel():
    desde, hasta = leer_periodo(request.args)
    d = datos_reporte(desde, hasta)
    wb = Workbook()
    encabezado = PatternFill("solid", fgColor=VERDE)
    total_fill = PatternFill("solid", fgColor="F6F5F1")
    MONEDA, ENTERO, DEC, PCT = "#,##0.00", "#,##0", "#,##0.0", "0.0%"

    def hoja(ws, titulo, columnas, filas, formatos, total=None):
        ws.append([f"{titulo} · {desde.strftime('%d/%m/%Y')} al {hasta.strftime('%d/%m/%Y')}"])
        ws["A1"].font = Font(bold=True, size=13, color=VERDE)
        ws.append([])
        ws.append(columnas)
        for c in ws[3]:
            c.fill, c.font, c.alignment = encabezado, Font(bold=True, color="FFFFFF"), Alignment(wrap_text=True, vertical="center")
        for fila in filas:
            ws.append(fila)
        if total:
            ws.append(total)
            for c in ws[ws.max_row]:
                c.font, c.fill = Font(bold=True), total_fill
        for i, fmt in enumerate(formatos, start=1):
            if fmt:
                for r in range(4, ws.max_row + 1):
                    ws.cell(r, i).number_format = fmt
        for i, col in enumerate(columnas, start=1):
            largo = max([len(str(col))] + [len(str(ws.cell(r, i).value or "")) for r in range(4, ws.max_row + 1)])
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, largo + 2), 45)
        ws.freeze_panes = "A4"

    t = d["tot"]
    hoja(wb.active, "Combustible por vehículo",
         ["Vehículo", "Placa", "Tipo", "Mensajero(s)", "Órdenes", "Litros", "Gasto C$", "Km recorridos", "Km por litro",
          f"Km por litro ({DIAS_NORMAL} días antes)", "Costo por km C$", "Gestiones", "Costo por gestión C$"],
         [[f["vehiculo"]["nombre"], f["vehiculo"]["placa"], TIPOS_VEHICULO[f["vehiculo"]["tipo"]], ", ".join(f["mensajeros"]),
           f["ordenes"], f["litros"], f["gasto"], f["km"] if f["km"] is not None else ("Odómetro dañado" if not f["vehiculo"]["odometro_funciona"] else None),
           f["km_litro"], f["normal"], f["costo_km"], f["gestiones"], f["costo_gestion"]] for f in d["filas"]],
         [None, None, None, None, ENTERO, DEC, MONEDA, ENTERO, DEC, DEC, MONEDA, ENTERO, MONEDA],
         ["Total", None, None, None, t["ordenes"], t["litros"], t["gasto"], t["km"], None, None, None, t["gestiones"], None])
    wb.active.title = "Por vehículo"
    for nombre, clave in (("Por área", "area"), ("Por tipo de gestión", "tipo")):
        hoja(wb.create_sheet(nombre), f"Combustible {nombre.lower()}", ["Nombre", "Gestiones", "Costo C$", "% del gasto"],
             [[x["nombre"], x["gestiones"], x["costo"], x["pct"]] for x in d[clave]]
             + ([["Sin gestiones anotadas", None, t["sin_gestiones"], t["sin_gestiones"] / t["gasto"] if t["gasto"] else None]]
                if t["sin_gestiones"] else []),
             [None, ENTERO, MONEDA, PCT], ["Total", t["gestiones"], t["gasto"], 1 if t["gasto"] else None])
    hoja(wb.create_sheet("Por mensajero"), "Combustible por mensajero", ["Mensajero", "Órdenes", "Litros", "Gasto C$", "Gestiones"],
         [[m["nombre"], m["ordenes"], m["litros"], m["gasto"], m["gestiones"]] for m in d["mensajeros"]],
         [None, ENTERO, DEC, MONEDA, ENTERO])
    hoja(wb.create_sheet("Órdenes"), "Órdenes de combustible",
         ["Fecha", "Nº orden", "Gasolinera", "Vehículo", "Placa", "Mensajero", "Producto", "Litros", "Precio C$", "Total C$",
          "Km", "Km desde la anterior", "Aviso", "Nota"],
         [[o["fecha"], o["numero_orden"], o["gasolinera"], d["vehiculos"][o["vehiculo_id"]]["nombre"],
           d["vehiculos"][o["vehiculo_id"]]["placa"], o["mensajero"], PRODUCTOS[o["producto"]],
           float(o["litros"]) if o["litros"] is not None else None, float(o["precio_litro"]) if o["precio_litro"] is not None else None,
           float(o["monto"]), o["km"], o["tramo_km"], o.get("aviso"), o["nota"]] for o in d["ordenes"]],
         ["DD/MM/YYYY", None, None, None, None, None, None, "#,##0.000", MONEDA, MONEDA, ENTERO, ENTERO, None, None])
    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"combustible_{desde.isoformat()}_{hasta.isoformat()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
