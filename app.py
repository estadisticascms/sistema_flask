
from flask import Flask, render_template, request, abort, redirect, url_for, Response, flash, session, g
import logging
import mysql.connector
from datetime import datetime
from datetime import date
from collections import defaultdict
import csv
import pandas as pd
import os
from werkzeug.utils import secure_filename
from decimal import Decimal
from router.recibos import recibos_bp
from router.devoluciones import devoluciones_bp
from router.reporte_facturas import reporte_facturas_bp
from router.reporte_ventas_mes import reporte_ventas_mes_bp
from router.ventas_zonas_mes import ventas_zonas_mes_bp
from router.reporte_top_marcas import top_marcas_bp
from router.resumen import resumen_bp
from router.accesos import accesos_bp
from router.usuarios import usuarios_bp
from router.login import login_bp
from router.accesos import requiere_acceso
from router.ventas_perdidas import ventas_perdidas_bp
from router.productos_agotarse import productos_agotarse_bp
from router.ventas_bodegas import ventas_bodega_bp
from router.clase_prod import clase_prod_bp
from router.dashboard import dashboard_bp
from router.dashboard import ultima_fecha_con_ventas, ranking_marcas, con_cache
import router.ventas_vendedor as vv
from router.cargar_ventas import cargar_ventas_bp
from router.cargar_ventas_producto import cargar_ventas_producto_bp
from router.cargar_inventario import cargar_inventario_bp
from router.cargar_catalogo import cargar_catalogo_bp
from router.cargar_existencias import cargar_existencias_bp
from router.sugerido_compras import sugerido_bp
from router.top_clientes import top_clientes_bp
from router.productos_incompletos import productos_incompletos_bp
from router.productos_sin_movimiento import productos_sin_movimiento_bp
from router.seguimiento_ingresos import seguimiento_ingresos_bp
from router.estrategia_productos import estrategia_bp
from router.revision_precios_venta import revision_precios_venta_bp
from router.revision_ingreso import revision_ingreso_bp
from router.revision_ingresos import revision_ingresos_bp
from router.revision_precios import revision_precios_bp
from router.cargar_clientes import cargar_clientes_bp
from router.top_clientes_marca import top_clientes_marca_bp
from router.ventas_departamento import ventas_departamento_bp
from router.ventas_departamento_mes import ventas_depto_mes_bp
from router.cargar_recuperacion import cargar_recuperacion_bp
from router.analisis_cartera import analisis_cartera_bp
from router.cheques import cheques_bp
from router.cargar_armados import cargar_armados_bp
from router.reporte_armados import reporte_armados_bp, armados_del_dia, calcular as calcular_armados
from router.cierre_inventario import cierre_inventario_bp
from router.anular_facturas import anular_facturas_bp
from router.anulaciones_vendedor import anulaciones_vendedor_bp
from router.cantidades_minimas import cantidades_minimas_bp
from router.pedidos_importacion import pedidos_importacion_bp
from router.ventas_producto_cliente import ventas_producto_cliente_bp
from router.entregas import entregas_bp
from router.entregas_catalogos import entregas_catalogos_bp
from router.entregas_orden import entregas_orden_bp
from router.entregas_operacion import entregas_operacion_bp
from router.entregas_vendedor import entregas_vendedor_bp
from router.entregas_paqueteria import entregas_paqueteria_bp
from router.entregas_rutas import entregas_rutas_bp
from router.entregas_reportes import entregas_reportes_bp
from router.analisis_proveedor import analisis_proveedor_bp
from router.validacion_facturas import validacion_facturas_bp
from router.logistica_ser import logistica_ser_bp
from router.logistica_combustible import logistica_comb_bp
from router.menu import contexto_menu, menu_bp
from utils.db import get_connection
from router.bitacora import bitacora_bp, iniciar_bitacora
from router.reporte_ventas_dia import ventas_dia_bp
from router.reporte_detalle_facturas import detalle_facturas_bp
from router.anuladas_nhe import anuladas_nhe_bp
from router.borrar_datos import borrar_datos_bp
from router.listado_existencias import listado_existencias_bp
from router.existencias_bodegas import existencias_bodegas_bp

app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = "uploads"
os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
app.secret_key = "clave_secreta_segura"

# Configuración del logger para intentos sospechosos
logger = logging.getLogger("sospechosos")
handler = logging.FileHandler("sospechosos.log")
formatter = logging.Formatter("%(asctime)s - %(message)s")
handler.setFormatter(formatter)
logger.addHandler(handler)
logger.setLevel(logging.INFO)

# Lista de rutas prohibidas
rutas_prohibidas = ["/.git", "/git/config", "/env", "/config", "/etc"]

@app.before_request
def bloquear_y_loggear():
    for ruta in rutas_prohibidas:
        if request.path.startswith(ruta):
            logger.info(
                f"Intento bloqueado: IP={request.remote_addr}, "
                f"Ruta={request.path}, "
                f"User-Agent={request.headers.get('User-Agent')}"
            )
            abort(404)


app.register_blueprint(recibos_bp)
app.register_blueprint(devoluciones_bp)
app.register_blueprint(reporte_facturas_bp)
app.register_blueprint(reporte_ventas_mes_bp) 
app.register_blueprint(ventas_zonas_mes_bp)
app.register_blueprint(top_marcas_bp)
app.register_blueprint(resumen_bp)
app.register_blueprint(accesos_bp)
app.register_blueprint(usuarios_bp)
app.register_blueprint(login_bp)
app.register_blueprint(bitacora_bp)
app.register_blueprint(ventas_dia_bp)
app.register_blueprint(detalle_facturas_bp)
app.register_blueprint(anuladas_nhe_bp)
app.register_blueprint(borrar_datos_bp)
app.register_blueprint(listado_existencias_bp)
app.register_blueprint(existencias_bodegas_bp)
iniciar_bitacora(app)
app.register_blueprint(ventas_perdidas_bp)
app.register_blueprint(productos_agotarse_bp)
app.register_blueprint(ventas_bodega_bp)
app.register_blueprint(clase_prod_bp)
app.register_blueprint(dashboard_bp)
app.register_blueprint(cargar_ventas_bp)
app.register_blueprint(cargar_ventas_producto_bp)
app.register_blueprint(cargar_inventario_bp)
app.register_blueprint(cargar_catalogo_bp)
app.register_blueprint(cargar_existencias_bp)
app.register_blueprint(sugerido_bp)
app.register_blueprint(top_clientes_bp)
app.register_blueprint(productos_incompletos_bp)
app.register_blueprint(productos_sin_movimiento_bp)
app.register_blueprint(seguimiento_ingresos_bp)
app.register_blueprint(estrategia_bp)
app.register_blueprint(revision_precios_venta_bp)
app.register_blueprint(revision_ingreso_bp)
app.register_blueprint(revision_ingresos_bp)
app.register_blueprint(revision_precios_bp)
app.register_blueprint(cargar_clientes_bp)
app.register_blueprint(top_clientes_marca_bp)
app.register_blueprint(ventas_departamento_bp)
app.register_blueprint(ventas_depto_mes_bp)
app.register_blueprint(cargar_recuperacion_bp)
app.register_blueprint(analisis_cartera_bp)
app.register_blueprint(cheques_bp)
app.register_blueprint(cargar_armados_bp)
app.register_blueprint(reporte_armados_bp)
app.register_blueprint(cierre_inventario_bp)
app.register_blueprint(anular_facturas_bp)
app.register_blueprint(anulaciones_vendedor_bp)
app.register_blueprint(cantidades_minimas_bp)
app.register_blueprint(pedidos_importacion_bp)
app.register_blueprint(ventas_producto_cliente_bp)
app.register_blueprint(entregas_bp)
app.register_blueprint(entregas_catalogos_bp)
app.register_blueprint(entregas_orden_bp)
app.register_blueprint(entregas_operacion_bp)
app.register_blueprint(entregas_vendedor_bp)
app.register_blueprint(entregas_paqueteria_bp)
app.register_blueprint(entregas_rutas_bp)
app.register_blueprint(entregas_reportes_bp)
app.register_blueprint(analisis_proveedor_bp)
app.register_blueprint(validacion_facturas_bp)
app.register_blueprint(logistica_ser_bp)
app.register_blueprint(logistica_comb_bp)
app.register_blueprint(menu_bp)
app.context_processor(contexto_menu)  # menú único para inicio y barra superior

# -----------------------------
# Configuración de la base de datos
# -----------------------------
# Conexión a MySQL: una por petición (se abre al usarla y se cierra al terminar).
# Antes había una sola conexión global para toda la app: MySQL la cierra tras 8 horas sin uso (wait_timeout) y desde
# ahí todas las pantallas fallaban con "MySQL Connection not available" hasta reiniciar; además no es segura con varios usuarios.
def conexion():
    if "db" not in g:
        g.db = get_connection()
    return g.db


def get_cursor():
    """Devuelve un cursor con resultados como diccionarios"""
    return conexion().cursor(dictionary=True)


@app.teardown_appcontext
def cerrar_conexion(_error):
    db = g.pop("db", None)
    if db is not None:
        try:
            db.close()
        except Exception:
            pass


# -----------------------------
# Función para agrupar datos
# -----------------------------
def agrupar_por_zona(data):
    resultado = []
    zonas = {}

    for row in data:
        zona = row["nombre_zona"]
        cliente = row["Cliente"]

        if zona not in zonas:
            zonas[zona] = {"nombre": zona, "clientes": [], "total": 0}
            resultado.append(zonas[zona])

        zona_obj = zonas[zona]
        zona_obj["total"] += float(row["Total"])

        cliente_obj = next((c for c in zona_obj["clientes"] if c["nombre"] == cliente), None)
        if not cliente_obj:
            cliente_obj = {"nombre": cliente, "filas": [], "total": 0}
            zona_obj["clientes"].append(cliente_obj)

        cliente_obj["filas"].append(row)
        cliente_obj["total"] += float(row["Total"])

    return resultado


# -----------------------------
# Filtros y utilidades
# -----------------------------
@app.template_filter("cordobas")
def cordobas_format(value):
    try:
        return f"C$ {float(value):,.2f}"
    except (ValueError, TypeError):
        return value

def calcular_totales(data):
    """Agrega zona_total y cliente_total a cada fila"""
    zona_totales = defaultdict(float)
    cliente_totales = defaultdict(float)

    for row in data:
        zona = row["nombre_zona"]
        cliente = row["Cliente"]
        total = float(row["Total"]) if row["Total"] is not None else 0.0
        zona_totales[zona] += total
        cliente_totales[(zona, cliente)] += total

    for row in data:
        zona = row["nombre_zona"]
        cliente = row["Cliente"]
        row["zona_total"] = zona_totales[zona]
        row["cliente_total"] = cliente_totales[(zona, cliente)]

    return data

# -----------------------------
# formateo de valores
# -----------------------------

@app.template_filter('cordobas')
def cordobas(value):
    try:
        return "C$ " + "{:,.2f}".format(float(value))
    except:
        return "C$ 0.00"

@app.template_filter('dolares')
def dolares(value):
    try:
        return "$ " + "{:,.2f}".format(float(value))
    except:
        return "$ 0.00"



# -----------------------------
# Funciones de construcción de queries
# -----------------------------
def build_query_detalle(years,order_by="zona_total"):
    select_parts = [
        "d.vendedor",
        "(case when c.direccion is null then 'CASUAL' ELSE z.nombre_zona END) AS nombre_zona",
        "d.Cliente",
        "UPPER(c.municipio) AS Dto_Munic",
        "c.direccion",
        "REPLACE(d.Numero_parte, '\"', '') AS NParte",
        "REPLACE(d.`Descrip Prod.`, '\"', '') AS Descripcion",
        "d.Marca"
    ]

    for year in years:
        select_parts.append(
            f"COALESCE(SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (1,2,3) "
            f"THEN d.`Sub-Total 2` ELSE 0 END),0) AS `1T {year}`"
        )
        select_parts.append(
            f"COALESCE(SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (4,5,6) "
            f"THEN d.`Sub-Total 2` ELSE 0 END),0) AS `2T {year}`"
        )
        select_parts.append(
            f"COALESCE(SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (7,8,9) "
            f"THEN d.`Sub-Total 2` ELSE 0 END),0) AS `3T {year}`"
        )
        select_parts.append(
            f"COALESCE(SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (10,11,12) "
            f"THEN d.`Sub-Total 2` ELSE 0 END),0) AS `4T {year}`"
        )

    select_parts.append("SUM(d.`Sub-Total 2`) AS Total")

       # lógica condicional para el ORDER BY
    if order_by == "zona_total":
        order_clause = "ORDER BY zona_total DESC"
    elif order_by == "Total":
        order_clause = "ORDER BY Total DESC"
    elif order_by == "SUBSTRING(z.grupozona,1,1)":
        order_clause = "ORDER BY SUBSTRING(z.grupozona,1,1) ASC"
    else:
        # valor por defecto
        order_clause = "ORDER BY zona_total DESC"

    return f"""
    SELECT {", ".join(select_parts)},
    SUM(SUM(d.`Sub-Total 2`)) OVER (PARTITION BY z.nombre_zona) AS zona_total,
    SUM(SUM(d.`Sub-Total 2`)) OVER (PARTITION BY z.nombre_zona, d.Cliente) AS cliente_total
    FROM ventas_por_producto d
    LEFT JOIN clientes c ON d.Cliente=c.nombre
    LEFT JOIN zona_cliente z ON c.municipio=z.departamento
    WHERE d.vendedor=%s AND d.fecha BETWEEN %s AND %s AND Estatus!='Anulado'
    GROUP BY d.vendedor, d.Cliente, c.municipio, d.Numero_parte, z.nombre_zona, c.direccion, d.`Descrip Prod.`, d.Marca,z.grupozona
    {order_clause};
    """


def build_query_resumen(years,order_by="zona_total"):
    select_parts = [
        "(case when c.direccion is null then 'CASUAL' ELSE z.nombre_zona END) AS nombre_zona",
        "d.Cliente",
        "UPPER(c.municipio) AS Dto_Munic",
    ]

    for year in years:
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (1,2,3) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `1T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (4,5,6) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `2T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (7,8,9) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `3T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (10,11,12) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `4T {year}`"
        )

    select_parts.append("SUM(d.`Sub-Total 2`) AS Total")

       # columna calculada para zona_total
    select_parts.append(
        "SUM(SUM(d.`Sub-Total 2`)) OVER (PARTITION BY SUBSTRING(z.grupozona,1,1),d.cliente) AS zona_total"
    )
    select_parts.append(
        "SUM(SUM(d.`Sub-Total 2`)) OVER (PARTITION BY d.cliente) AS cliente_total"
    )
   # lógica condicional para el ORDER BY
    if order_by == "zona_total":
        order_clause = "ORDER BY zona_total DESC"
    elif order_by == "Total":
        order_clause = "ORDER BY Total DESC"
    elif order_by == "SUBSTRING(z.grupozona,1,1)":
        order_clause = "ORDER BY SUBSTRING(z.grupozona,1,1) ASC"
    else:
        # valor por defecto
        order_clause = "ORDER BY zona_total DESC"


    return f"""
    SELECT {", ".join(select_parts)}
    FROM ventas_por_producto d
    LEFT JOIN clientes c ON d.Cliente=c.nombre
    LEFT JOIN zona_cliente z ON c.municipio=z.departamento
    WHERE d.vendedor=%s AND d.fecha BETWEEN %s AND %s AND Estatus!='Anulado'
    GROUP BY  SUBSTRING(z.grupozona,1,1),z.nombre_zona,d.Cliente,c.direccion,c.municipio
    {order_clause};
    """


def build_query_totales(years,order_by="zona_total"):
    select_parts = [
        "(case when c.direccion is null then 'CASUAL' ELSE z.nombre_zona END) AS nombre_zona",
        "d.Cliente",
        "UPPER(c.municipio) AS Dto_Munic",
        "d.Marca"
    ]

    for year in years:
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (1,2,3) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `1T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (4,5,6) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `2T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (7,8,9) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `3T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (10,11,12) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `4T {year}`"
        )

    select_parts.append("SUM(d.`Sub-Total 2`) AS Total")
           # columna calculada para zona_total
    select_parts.append(
        "SUM(SUM(d.`Sub-Total 2`)) OVER (PARTITION BY SUBSTRING(z.grupozona,1,1),d.cliente) AS zona_total"
    )
    select_parts.append(
        "SUM(SUM(d.`Sub-Total 2`)) OVER (PARTITION BY d.cliente) AS cliente_total"
    )

           # lógica condicional para el ORDER BY
    if order_by == "zona_total":
        order_clause = "ORDER BY zona_total DESC"
    elif order_by == "Total":
        order_clause = "ORDER BY Total DESC"
    elif order_by == "SUBSTRING(z.grupozona,1,1)":
        order_clause = "ORDER BY SUBSTRING(z.grupozona,1,1) ASC"
    else:
        # valor por defecto
        order_clause = "ORDER BY zona_total DESC"

    return f"""
    SELECT {", ".join(select_parts)}
    FROM ventas_por_producto d
    LEFT JOIN clientes c ON d.Cliente=c.nombre
    LEFT JOIN zona_cliente z ON c.municipio=z.departamento
    WHERE d.vendedor=%s AND d.fecha BETWEEN %s AND %s AND Estatus!='Anulado'
    GROUP BY SUBSTRING(z.grupozona,1,1),z.nombre_zona, d.Cliente,c.direccion,c.municipio, d.Marca
    {order_clause};
    """

def build_query_zonas_marcas(years, order_by="zona_total"):
    select_parts = ["(case when c.direccion is null then 'CASUAL' ELSE z.nombre_zona END) AS nombre_zona", "d.Marca"]
    for year in years:
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (1,2,3) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `1T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (4,5,6) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `2T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (7,8,9) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `3T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (10,11,12) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `4T {year}`"
        )
        select_parts.append("SUM(d.`Sub-Total 2`) AS Total")
            # columna calculada para zona_total

        select_parts.append("SUM(SUM(d.`Sub-Total 2`)) OVER (PARTITION BY z.nombre_zona) AS zona_total")


               # lógica condicional para el ORDER BY
    if order_by == "zona_total":
        order_clause = "ORDER BY zona_total DESC, Total desc"
    elif order_by == "Total":
        order_clause = "ORDER BY Total DESC"
    elif order_by == "SUBSTRING(z.grupozona,1,1)":
        order_clause = "ORDER BY SUBSTRING(z.grupozona,1,1) ASC, Total desc"
    else:
        # valor por defecto
        order_clause = "ORDER BY zona_total DESC"

    return f"""
    SELECT {", ".join(select_parts)}
    FROM ventas_por_producto d
    LEFT JOIN clientes c ON d.Cliente=c.nombre
    LEFT JOIN zona_cliente z ON c.municipio=z.departamento
    WHERE d.vendedor=%s AND d.fecha BETWEEN %s AND %s AND Estatus!='Anulado'
    GROUP BY SUBSTRING(z.grupozona,1,1), z.nombre_zona, c.direccion,d.Marca
     {order_clause};
    """



def build_query_zonas_totales(years, order_by="zona_total"):
    select_parts = ["(case when c.direccion is null then 'CASUAL' ELSE z.nombre_zona END) AS nombre_zona"]
    for year in years:
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (1,2,3) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `1T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (4,5,6) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `2T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (7,8,9) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `3T {year}`"
        )
        select_parts.append(
            f"SUM(CASE WHEN YEAR(d.fecha)={year} AND MONTH(d.fecha) IN (10,11,12) "
            f"THEN d.`Sub-Total 2` ELSE 0 END) AS `4T {year}`"
        )
    select_parts.append("SUM(d.`Sub-Total 2`) AS Total")

    return f"""
    SELECT {", ".join(select_parts)},
           SUM(SUM(d.`Sub-Total 2`)) OVER (PARTITION BY SUBSTRING(z.grupozona,1,1)) AS zona_total
    FROM ventas_por_producto d
    LEFT JOIN clientes c ON d.Cliente=c.nombre
    LEFT JOIN zona_cliente z ON c.municipio=z.departamento
    WHERE d.vendedor=%s AND d.fecha BETWEEN %s AND %s AND Estatus!='Anulado'
    GROUP BY d.Cliente,c.direccion,SUBSTRING(z.grupozona,1,1), z.nombre_zona
    ORDER BY SUBSTRING(z.grupozona,1,1) ASC, {order_by} DESC, Total DESC;
    """

# -----------------------------
# Menu de reportes
# -----------------------------
@app.route("/reportes")
@requiere_acceso("reportes")
def reportes():
    return render_template("reportes.html")
# -----------------------------
# Reporte de ventas
# -----------------------------
from collections import defaultdict
from decimal import Decimal
from datetime import datetime
from flask import render_template, request


def obtener_reporte_ventas(fecha_inicio, fecha_fin):
    
    cursor = get_cursor()

    query = """
        SELECT Mes,
              e.tipo AS Tipo_Vendedor,
               datos.Vendedor,
               datos.Venta,
               SUM(datos.Subtotal) AS Subtotal,
               SUM(datos.Descuento) AS Descuento,
               SUM(datos.Venta_Neta) AS Venta_Neta,
               SUM(datos.Iva) AS Iva,
               SUM(datos.Total) AS Total,
               SUM(datos.DevTotal) AS DevTotal
        FROM (
            -- Ventas
            SELECT 
                DATE_FORMAT(v.fecha, '%Y-%m') AS Mes,
                CASE 
					WHEN v.cliente = 'EJERCITO DE NICARAGUA' THEN 'EJERCITO DE NICARAGUA'
					ELSE v.Vendedor
				END AS Vendedor,
                v.tipo_venta AS Venta,
                SUM(v.SubTotal) AS Subtotal,
                SUM(v.Descuento) AS Descuento,
                SUM(v.neto) AS Venta_Neta,
                SUM(v.iva) AS Iva,
                SUM(v.total) AS Total,
                0 AS DevTotal
            FROM ventas_historicas v
            WHERE v.fecha BETWEEN %s AND %s
            GROUP BY Mes, v.vendedor, v.cliente, v.tipo_venta

            UNION ALL

            -- Devoluciones
            SELECT
                DATE_FORMAT(r.fechadv, '%Y-%m') AS Mes,
                CASE 
                    WHEN r.cliente = 'EJERCITO DE NICARAGUA' THEN 'EJERCITO DE NICARAGUA'
                ELSE r.Vendedor END AS Vendedor,
                r.tipofact AS Venta,
                0 AS Subtotal,
                0 AS Descuento,
                0 AS Venta_Neta,
                0 AS Iva,
                0 AS Total,
                SUM(r.totaldv)/1.15 AS DevTotal
            FROM devoluciones r
            WHERE r.fechadv BETWEEN %s AND %s and r.estado='Cerrado'
            GROUP BY Mes, r.vendedor, r.cliente, r.tipofact
        ) datos
        LEFT JOIN (
            SELECT tipo, nombre FROM cat_vendedor GROUP BY tipo, nombre
        ) e ON datos.Vendedor = e.nombre
        GROUP BY e.tipo, datos.Mes, datos.Vendedor, datos.Venta
        ORDER BY datos.Mes, e.tipo, datos.Vendedor;
    """


    cursor.execute(query, (fecha_inicio, fecha_fin, fecha_inicio, fecha_fin))
    rows = cursor.fetchall()
    cursor.close()

    # Totales generales
    total_subtotal = sum(Decimal(r["Subtotal"]) for r in rows)
    total_descuento = sum(Decimal(r["Descuento"]) for r in rows)
    total_dev = sum(Decimal(r["DevTotal"]) for r in rows)
    total_neto = sum(Decimal(r["Venta_Neta"]) - Decimal(r["DevTotal"]) for r in rows)
    total_iva = sum(Decimal(r["Iva"]) for r in rows)
    total_general = sum(Decimal(r["Total"]) for r in rows)

    # Calcular neto ajustado y porcentaje por fila
    for r in rows:
        dev = Decimal(r["DevTotal"])
        venta_neta = Decimal(r["Venta_Neta"])
        neto_ajustado = venta_neta - dev
        r["Neto_Ajustado"] = neto_ajustado
        r["Porcentaje"] = (neto_ajustado / total_neto * Decimal(100)) if total_neto else Decimal(0)

    # Agrupar por tipo y vendedor
    grupos = {}
    for r in rows:
        tipo = r["Tipo_Vendedor"]
        vendedor = r["Vendedor"]

        if tipo not in grupos:
            grupos[tipo] = {
                "vendedores": {},
                "subtotal": Decimal(0),
                "descuento": Decimal(0),
                "devoluciones": Decimal(0),
                "neto": Decimal(0),
                "iva": Decimal(0),
                "total": Decimal(0)
            }

        grupos[tipo]["subtotal"] += Decimal(r["Subtotal"])
        grupos[tipo]["descuento"] += Decimal(r["Descuento"])
        grupos[tipo]["devoluciones"] += Decimal(r["DevTotal"])
        grupos[tipo]["neto"] += r["Neto_Ajustado"]
        grupos[tipo]["iva"] += Decimal(r["Iva"])
        grupos[tipo]["total"] += Decimal(r["Total"])

        if vendedor not in grupos[tipo]["vendedores"]:
            grupos[tipo]["vendedores"][vendedor] = {
                "filas": [],
                "subtotal": Decimal(0),
                "descuento": Decimal(0),
                "devoluciones": Decimal(0),
                "neto": Decimal(0),
                "iva": Decimal(0),
                "total": Decimal(0)
            }

        grupos[tipo]["vendedores"][vendedor]["filas"].append(r)
        grupos[tipo]["vendedores"][vendedor]["subtotal"] += Decimal(r["Subtotal"])
        grupos[tipo]["vendedores"][vendedor]["descuento"] += Decimal(r["Descuento"])
        grupos[tipo]["vendedores"][vendedor]["devoluciones"] += Decimal(r["DevTotal"])
        grupos[tipo]["vendedores"][vendedor]["neto"] += r["Neto_Ajustado"]
        grupos[tipo]["vendedores"][vendedor]["iva"] += Decimal(r["Iva"])
        grupos[tipo]["vendedores"][vendedor]["total"] += Decimal(r["Total"])

    # Porcentaje por grupo y vendedor
    for tipo, g in grupos.items():
        g["porcentaje"] = (g["neto"] / total_neto * Decimal(100)) if total_neto else Decimal(0)
        for vendedor, data in g["vendedores"].items():
            data["porcentaje"] = (data["neto"] / total_neto * Decimal(100)) if total_neto else Decimal(0)

    # Ordenar grupos y vendedores
    grupos = dict(sorted(grupos.items(), key=lambda x: x[1]["neto"], reverse=True))
    for tipo, g in grupos.items():
        g["vendedores"] = dict(
            sorted(g["vendedores"].items(), key=lambda x: x[1]["neto"], reverse=True)
        )

    # Datos para gráficos
    chart_labels = list(grupos.keys())
    chart_values = [float(grupos[t]["neto"]) for t in chart_labels]

    vendedores_totales = []
    for tipo, g in grupos.items():
        for v, data in g["vendedores"].items():
            vendedores_totales.append((v, data["neto"], tipo))

    vendedores_ordenados = sorted(vendedores_totales, key=lambda x: x[1], reverse=True)
    bar_labels = [v[0] for v in vendedores_ordenados]
    bar_contado, bar_credito, bar_grupos = [], [], [v[2] for v in vendedores_ordenados]

    for v, _, tipo in vendedores_ordenados:
        ventas_vendedor = grupos[tipo]["vendedores"][v]["filas"]
        contado = sum(Decimal(r["Neto_Ajustado"]) for r in ventas_vendedor if r["Venta"].upper() == "CONTADO")
        credito = sum(Decimal(r["Neto_Ajustado"]) for r in ventas_vendedor if r["Venta"].upper() == "CREDITO")
        bar_contado.append(float(contado))
        bar_credito.append(float(credito))

    for tipo, g in grupos.items():
        for vendedor, data in g["vendedores"].items():
            # Crear un diccionario con neto por mes
            netos_por_mes = {}
            for fila in data["filas"]:
                mes = fila["Mes"]
                netos_por_mes[mes] = netos_por_mes.get(mes, Decimal(0)) + fila["Neto_Ajustado"]
            data["netos_por_mes"] = netos_por_mes


    # Resultado final
    resultado = {
        "grupos": grupos,
        "fecha_inicio": fecha_inicio,
        "fecha_fin": fecha_fin,
        "total_subtotal": total_subtotal,
        "total_descuento": total_descuento,
        "total_dev": total_dev,
        "total_neto": total_neto,
        "total_iva": total_iva,
        "total_general": total_general,
        "chart_labels": chart_labels,
        "chart_values": chart_values,
        "bar_labels": bar_labels,
        "bar_contado": bar_contado,
        "bar_credito": bar_credito,
        "bar_grupos": bar_grupos
    }
    return resultado


@app.route("/reporte_ventas", methods=["GET"])
@requiere_acceso("reporte_ventas")
def reporte_ventas():
    fecha_inicio = request.args.get("fecha_inicio", datetime.today().strftime("%Y-%m-%d"))
    fecha_fin = request.args.get("fecha_fin", datetime.today().strftime("%Y-%m-%d"))
    datos = obtener_reporte_ventas(fecha_inicio, fecha_fin)
    return render_template("reporte_ventas.html", **datos)


@app.route("/reporte_ventas/excel", methods=["GET"])
@requiere_acceso("reporte_ventas")
def reporte_ventas_excel():
    """Mismo detalle de la pantalla (grupo › vendedor › mes y tipo de venta, con subtotales) + hoja de neto por vendedor y mes."""
    import io
    from flask import send_file
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    fecha_inicio = request.args.get("fecha_inicio", datetime.today().strftime("%Y-%m-%d"))
    fecha_fin = request.args.get("fecha_fin", datetime.today().strftime("%Y-%m-%d"))
    d = obtener_reporte_ventas(fecha_inicio, fecha_fin)
    verde, naranja = "027266", "FE6412"
    fmt_c = '"C$" #,##0.00;[Red]-"C$" #,##0.00;"C$" -'
    fmt_p = '0.00"%"'
    linea = Side(style="thin", color="BFBFBF")
    borde = Border(left=linea, right=linea, top=linea, bottom=linea)
    blanco = Font(bold=True, color="FFFFFF")

    def periodo_txt():
        try:
            a, b = (datetime.strptime(x, "%Y-%m-%d") for x in (fecha_inicio, fecha_fin))
            return f"del {a:%d/%m/%Y} al {b:%d/%m/%Y}"
        except ValueError:
            return f"del {fecha_inicio} al {fecha_fin}"

    def titulo(ws, texto, ancho):
        ws.cell(row=1, column=1, value=texto).font = Font(bold=True, size=13, color=verde)
        ws.cell(row=2, column=1, value=f"Período {periodo_txt()} · Neto = venta neta − devoluciones (sin IVA)").font = Font(size=9, color="52514E")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ancho)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ancho)

    def encabezado(ws, fila, textos):
        for i, t in enumerate(textos, start=1):
            c = ws.cell(row=fila, column=i, value=t)
            c.font, c.fill, c.border = blanco, PatternFill("solid", fgColor=verde), borde
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def numeros(ws, fila, ini, valores, fuente=None, relleno=None):
        for j, v in enumerate(valores):
            c = ws.cell(row=fila, column=ini + j, value=round(float(v or 0), 2))
            c.number_format = fmt_p if j == 4 else fmt_c
            c.border = borde
            if fuente:
                c.font = fuente
            if relleno:
                c.fill = relleno

    def montos(x, pct):
        return [x["subtotal"], x["descuento"], x["devoluciones"], x["neto"], pct, x["iva"], x["total"]]

    wb = Workbook()
    ws = wb.active
    ws.title = "Detalle"
    cols = ["Grupo", "Vendedor", "Mes", "Venta", "Sub-Total", "Descuento", "Devoluciones", "Neto", "% Neto", "IVA", "Total"]
    titulo(ws, "VENTAS POR VENDEDOR (DETALLE)", len(cols))
    encabezado(ws, 4, cols)
    fila = 5
    gris, gris2 = PatternFill("solid", fgColor="F3F2EF"), PatternFill("solid", fgColor="E9F4F2")
    for tipo, g in d["grupos"].items():
        tipo_txt = tipo or "SIN GRUPO"
        for vendedor, data in g["vendedores"].items():
            for r in data["filas"]:
                for i, v in enumerate([tipo_txt, vendedor, r["Mes"], (r["Venta"] or "").upper()], start=1):
                    ws.cell(row=fila, column=i, value=v).border = borde
                numeros(ws, fila, 5, [r["Subtotal"], r["Descuento"], r["DevTotal"], r["Neto_Ajustado"], r["Porcentaje"], r["Iva"], r["Total"]])
                fila += 1
            ws.cell(row=fila, column=1, value=tipo_txt).font = Font(bold=True)
            ws.cell(row=fila, column=2, value=f"Total {vendedor}").font = Font(bold=True)
            for i in range(1, 5):
                ws.cell(row=fila, column=i).fill = gris
                ws.cell(row=fila, column=i).border = borde
            numeros(ws, fila, 5, montos(data, data["porcentaje"]), Font(bold=True), gris)
            fila += 1
        ws.cell(row=fila, column=1, value=f"TOTAL {tipo_txt}").font = Font(bold=True, color=verde)
        for i in range(1, 5):
            ws.cell(row=fila, column=i).fill = gris2
            ws.cell(row=fila, column=i).border = borde
        numeros(ws, fila, 5, montos(g, g.get("porcentaje", 0)), Font(bold=True, color=verde), gris2)
        fila += 2
    ws.cell(row=fila, column=1, value="TOTAL GENERAL").font = Font(bold=True, size=12, color=naranja)
    numeros(ws, fila, 5, [d["total_subtotal"], d["total_descuento"], d["total_dev"], d["total_neto"], 100 if d["total_neto"] else 0,
                          d["total_iva"], d["total_general"]], Font(bold=True, size=12, color=naranja))
    for letra, ancho in zip("ABCDEFGHIJK", (22, 34, 9, 10, 17, 15, 15, 17, 9, 15, 17)):
        ws.column_dimensions[letra].width = ancho
    ws.freeze_panes = "E5"
    ws.auto_filter.ref = f"A4:K{fila - 2}"

    # Hoja 2: neto por vendedor y mes
    meses = sorted({r["Mes"] for g in d["grupos"].values() for v in g["vendedores"].values() for r in v["filas"]})
    ws2 = wb.create_sheet("Neto por mes")
    cols2 = ["Grupo", "Vendedor"] + meses + ["Total", "% Neto"]
    titulo(ws2, "NETO POR VENDEDOR Y MES", len(cols2))
    encabezado(ws2, 4, cols2)
    fila = 5
    por_mes = {}
    for tipo, g in d["grupos"].items():
        for vendedor, data in g["vendedores"].items():
            ws2.cell(row=fila, column=1, value=tipo or "SIN GRUPO").border = borde
            ws2.cell(row=fila, column=2, value=vendedor).border = borde
            for j, m in enumerate(meses):
                v = data["netos_por_mes"].get(m, 0)
                por_mes[m] = por_mes.get(m, 0) + v
                c = ws2.cell(row=fila, column=3 + j, value=round(float(v), 2))
                c.number_format, c.border = fmt_c, borde
            c = ws2.cell(row=fila, column=3 + len(meses), value=round(float(data["neto"]), 2))
            c.number_format, c.border, c.font = fmt_c, borde, Font(bold=True)
            c = ws2.cell(row=fila, column=4 + len(meses), value=round(float(data["porcentaje"]), 2))
            c.number_format, c.border = fmt_p, borde
            fila += 1
    ws2.cell(row=fila, column=2, value="TOTAL").font = Font(bold=True, color=naranja)
    for j, v in enumerate([por_mes.get(m, 0) for m in meses] + [d["total_neto"]]):
        c = ws2.cell(row=fila, column=3 + j, value=round(float(v), 2))
        c.number_format, c.font = fmt_c, Font(bold=True, color=naranja)
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 34
    for j in range(len(meses) + 2):
        ws2.column_dimensions[ws2.cell(row=4, column=3 + j).column_letter].width = 17
    ws2.freeze_panes = "C5"

    for hoja in (ws, ws2):
        hoja.page_setup.orientation = "landscape"
        hoja.page_setup.fitToWidth, hoja.page_setup.fitToHeight = 1, 0
        hoja.sheet_properties.pageSetUpPr.fitToPage = True
    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"ventas_vendedor_detalle_{fecha_inicio}_a_{fecha_fin}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/rep_vend_totales", methods=["GET"])
@requiere_acceso("rep_vend_totales")
def rep_vend_totales():
    # Por defecto: mes en curso hasta el último día con ventas cargadas
    ultima = ultima_fecha_con_ventas() or datetime.today().date()
    def fecha_param(nombre, defecto):
        try:
            return datetime.strptime(request.args.get(nombre) or "", "%Y-%m-%d").date()
        except ValueError:
            return defecto
    fecha_fin = fecha_param("fecha_fin", ultima)
    fecha_inicio = min(fecha_param("fecha_inicio", fecha_fin.replace(day=1)), fecha_fin)
    vendedor = (request.args.get("vendedor") or "").strip() or None

    # Vista compacta (por defecto): venta del día + acumulado del mes, pensada para compartir por WhatsApp
    if request.args.get("vista") != "detalle":
        dia = fecha_param("dia", fecha_fin if request.args.get("fecha_fin") else ultima)
        anterior, siguiente = vv.dias_vecinos(dia)
        return render_template("RepVendDia.html", dia=dia, ultima_fecha=ultima, vendedor=vendedor,
                               anterior=anterior, siguiente=siguiente, r=vv.resumen_dia(dia, obtener_reporte_ventas),
                               armados=armados_del_dia(dia))

    datos = obtener_reporte_ventas(fecha_inicio.isoformat(), fecha_fin.isoformat())
    vendedores = vv.ranking_vendedores(datos)
    seleccionado = next((v for v in vendedores if v["vendedor"] == vendedor), None)
    if vendedor and not seleccionado:
        vendedor = None  # sin ventas en el período: se muestra el reporte general

    productos = vv.productos_periodo(fecha_inicio, fecha_fin, vendedor)
    marcas, top_marcas, otras_marcas = ranking_marcas(productos)
    facturas, dias = vv.facturas_periodo(fecha_inicio, fecha_fin, vendedor)
    base = seleccionado or {"credito": sum(v["credito"] for v in vendedores),
                            "contado": sum(v["contado"] for v in vendedores),
                            "total": sum(v["total"] for v in vendedores)}

    return render_template(
        "RepVendTotales.html",
        fecha_inicio=fecha_inicio, fecha_fin=fecha_fin, ultima_fecha=ultima,
        rangos=vv.rangos_rapidos(ultima), vendedor=vendedor, seleccionado=seleccionado,
        vendedores=vendedores, grupos=vv.resumen_grupos(vendedores),
        indice_resaltado=(seleccionado["posicion"] - 1) if seleccionado else None,
        base=base, devoluciones=seleccionado["devoluciones"] if seleccionado else float(datos["total_dev"]),
        facturas=facturas, dias=dias,
        top_productos=productos[:10], total_productos=len(productos),
        venta_productos=sum(p["venta"] for p in productos),
        top_marcas=top_marcas, otras_marcas=otras_marcas, total_marcas=len(marcas),
    )

@app.route("/rep_vend_netocreco", methods=["GET"])
@requiere_acceso("rep_vend_netocreco")
def rep_vend_netocreco():
    # Vista por defecto: cierre del mes por vendedor (tarjeta para compartir, como la del día)
    if request.args.get("vista") != "detalle":
        ultima = ultima_fecha_con_ventas() or datetime.today().date()
        try:
            inicio = datetime.strptime(request.args.get("mes") or "", "%Y-%m").date()
        except ValueError:
            inicio = vv.mes_cerrado_por_defecto(ultima)
        inicio = min(inicio, ultima.replace(day=1))
        anterior, siguiente = vv.meses_vecinos(inicio)
        def calcular():
            r = vv.resumen_mes(inicio, ultima, obtener_reporte_ventas)
            return r, calcular_armados({"desde": inicio, "hasta": r["fin"]})
        r, armados = con_cache(f"cierre_mes_{inicio}_{ultima}", calcular)   # ventas_por_producto es lenta (sin índice)
        return render_template("RepVendMes.html", r=r, ultima_fecha=ultima, anterior=anterior, siguiente=siguiente,
                               vendedor=(request.args.get("vendedor") or "").strip() or None,
                               armados=armados if armados["total"]["facturas"] else None)

    fecha_inicio = request.args.get("fecha_inicio", datetime.today().strftime("%Y-%m-%d"))
    fecha_fin = request.args.get("fecha_fin", datetime.today().strftime("%Y-%m-%d"))
    datos = obtener_reporte_ventas(fecha_inicio, fecha_fin)
    return render_template("RepVentasVendedor.html", **datos)

# -----------------------------
# Reporte de zonas: ahora es "Ventas por departamento" mensual (router/ventas_departamento_mes.py, misma URL /reporteZona)
# -----------------------------

@app.route("/exportar", methods=["GET"])
@requiere_acceso("reporte_ventas")
def exportar():
    vendedor = request.args.get("vendedor", "ROGER . COLLADO .")
    fecha_inicio = request.args.get("fecha_inicio", "2020-01-01")
    fecha_fin = request.args.get("fecha_fin", "2026-12-31")
    tipo = request.args.get("tipo", "detalle")

    start_year = datetime.strptime(fecha_inicio, "%Y-%m-%d").year
    end_year = datetime.strptime(fecha_fin, "%Y-%m-%d").year
    years = list(range(start_year, end_year + 1))

    if tipo == "detalle":
        query = build_query_detalle(years)
    elif tipo == "resumen":
        query = build_query_resumen(years)
    else:
        query = build_query_totales(years)

    cursor = get_cursor()
    cursor.execute(query, (vendedor, fecha_inicio, fecha_fin))
    data = cursor.fetchall()

    def generate():
        if tipo == "detalle":
            headers = ["Vendedor","Zona","Departamento","Cliente","Dirección","N° Parte","Descripción","Marca"]
        elif tipo == "resumen":
            headers = ["Zona","Cliente"]
        else:
            headers = ["Zona","Cliente","Marca"]

        for year in years:
            headers += [f"1T {year}", f"2T {year}", f"3T {year}", f"4T {year}"]
        headers.append("Total")

        yield ",".join(headers) + "\n"

        for row in data:
            fila = [str(row.get(h, "")) for h in headers]
            yield ",".join(fila) + "\n"

    return Response(generate(), mimetype="text/csv",
                    headers={"Content-Disposition": f"attachment;filename=reporte_{tipo}.csv"})

# -----------------------------
# Rutas de clientes y zonas
# -----------------------------
@app.route('/clientes', methods=['GET'])
@requiere_acceso("clientes")
def clientes():
    cursor = get_cursor()
    nombre_busqueda = request.args.get('nombre', '')
    if nombre_busqueda:
        cursor.execute("SELECT id, nombre, departamento, municipio FROM clientes WHERE nombre LIKE %s", (f"%{nombre_busqueda}%",))
    else:
        cursor.execute("SELECT id, nombre, departamento, municipio FROM clientes")
    clientes = cursor.fetchall()
    return render_template('clientes_list.html', clientes=clientes, nombre_busqueda=nombre_busqueda)


@app.route('/editar_cliente/<int:id>', methods=['POST'])
@requiere_acceso("clientes")
def editar_cliente(id):
    nuevo_departamento = request.form['departamento']
    nuevo_municipio = request.form['municipio']
    cursor = conexion().cursor()
    cursor.execute(
        "UPDATE clientes SET departamento=%s, municipio=%s WHERE id=%s",
        (nuevo_departamento, nuevo_municipio, id)
    )
    conexion().commit()
    return redirect('/clientes')

@app.route('/eliminar_cliente/<int:id>', methods=['POST'])
@requiere_acceso("clientes")
def eliminar_cliente(id):
    cursor = conexion().cursor()
    cursor.execute("DELETE FROM clientes WHERE id=%s", (id,))
    conexion().commit()
    return redirect('/clientes')

@app.route('/newzonas', methods=['GET', 'POST'])
@requiere_acceso("newzonas")
def newzonas():
    if request.method == 'POST':
        nombre_zona = request.form['nombre_zona']
        departamento = request.form['departamento']
        grupozona = request.form['grupozona']
        cursor = conexion().cursor()
        cursor.execute("INSERT INTO zona_cliente (nombre_zona, municipio, grupozona) VALUES (%s, %s, %s)",
                       (nombre_zona, departamento, grupozona))
        conexion().commit()

    cursor = get_cursor()
    cursor.execute("SELECT idzona, nombre_zona, municipio AS departamento, grupozona FROM zona_cliente ORDER BY idzona DESC")
    zonas = cursor.fetchall()
    return render_template('zona_cliente_form.html', zonas=zonas)

@app.route('/zonas')
@requiere_acceso("zonas")
def listar_zonas():
    cursor = get_cursor()
    cursor.execute("SELECT idzona, nombre_zona, municipio AS departamento, grupozona FROM zona_cliente ORDER BY nombre_zona")
    zonas = cursor.fetchall()

    consecutivos = {}
    for zona in zonas:
        nombre = zona['nombre_zona']
        consecutivos[nombre] = consecutivos.get(nombre, 0) + 1
        zona['consecutivo'] = consecutivos[nombre]

    return render_template('zona_cliente_list.html', zonas=zonas)

@app.route('/editar/<int:idzona>', methods=['GET', 'POST'])
@requiere_acceso("zonas")
def editar_zona(idzona):
    cursor = get_cursor()
    if request.method == 'POST':
        nombre_zona = request.form['nombre_zona']
        departamento = request.form['departamento']
        grupozona = request.form['grupozona']
        cursor.execute("UPDATE zona_cliente SET nombre_zona=%s, municipio=%s, grupozona=%s WHERE idzona=%s",
                       (nombre_zona, departamento, grupozona, idzona))
        conexion().commit()
        return redirect('/zonas')
    else:
        cursor.execute("SELECT idzona, nombre_zona, municipio AS departamento, grupozona FROM zona_cliente WHERE idzona=%s", (idzona,))
        zona = cursor.fetchone()
        return render_template('zona_cliente_edit.html', zona=zona)

@app.route('/eliminar/<int:idzona>')
@requiere_acceso("zonas")
def eliminar_zona(idzona):
    cursor = conexion().cursor()
    cursor.execute("DELETE FROM zona_cliente WHERE idzona=%s", (idzona,))
    conexion().commit()
    return redirect('/zonas')

@app.route("/")
def inicio():
    """Tablero de inicio: el Resumen general (si la persona tiene ese permiso); las pantallas están en el menú lateral."""
    if "usuario" not in session:
        return redirect(url_for("login.login"))   # si no está logueado → login
    from router.menu import permisos_del_usuario
    from router.resumen import contexto_resumen
    try:
        ve_resumen = "resumen" in permisos_del_usuario(session["usuario"])
    except Exception:
        ve_resumen = False
    contexto, error = {}, None
    if ve_resumen:
        try:
            # Para que abra rápido: por defecto los últimos tres meses (del día 1 de hace dos meses a hoy)
            args = request.args.to_dict()
            if not args.get("fecha_inicio"):
                hoy = date.today()
                m = hoy.month - 2
                args["fecha_inicio"] = date(hoy.year + (m - 1) // 12, (m - 1) % 12 + 1, 1).isoformat()
            contexto = contexto_resumen(args)
        except Exception as e:   # el inicio siempre abre, aunque falle una consulta
            app.logger.exception("No se pudo armar el resumen del inicio")
            error = str(e)
    return render_template("inicio.html", ve_resumen=ve_resumen and not error, error_resumen=error, **contexto)

# -----------------------------
# Punto de entrada
# -----------------------------
if __name__ == '__main__':
  app.run(host="0.0.0.0", port=8000,debug=True)

