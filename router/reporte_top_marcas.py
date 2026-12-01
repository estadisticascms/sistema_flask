import io

from flask import Blueprint, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from utils.db import get_connection
from datetime import datetime
from router.accesos import requiere_acceso

top_marcas_bp = Blueprint("top_marcas", __name__)

def obtener_top_marcas(fecha_inicio, fecha_fin):
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)

    # Todas las marcas con detalle
    query_detalle = """
        SELECT Marca,
               SUM(`Sub-Total 2`) AS VentasTotales,
               SUM(`Cantidad Vendida`) AS UnidadesVendidas,
               SUM(`Sub-Total 2`) AS Ingreso,
               SUM(`Cantidad Vendida` * `Costo Unit.`) AS CostoTotal,
               (SUM(`Sub-Total 2`) - SUM(`Cantidad Vendida` * `Costo Unit.`)) AS Ganancia,
               ROUND(((SUM(`Sub-Total 2`) - SUM(`Cantidad Vendida` * `Costo Unit.`)) / 
                      SUM(`Sub-Total 2`)) * 100, 2) AS MargenPorcentaje
        FROM ventas_por_producto
        WHERE Estatus != 'Anulado'
          AND Fecha BETWEEN %s AND %s  
          GROUP BY Marca
        ORDER BY VentasTotales DESC;
    """
    cursor.execute(query_detalle, (fecha_inicio, fecha_fin))
    detalle = cursor.fetchall()

        # Top 15 mayor margen
    query_top_mayor = query_detalle.replace("ORDER BY VentasTotales DESC;", "ORDER BY MargenPorcentaje DESC LIMIT 15;")
    cursor.execute(query_top_mayor, (fecha_inicio, fecha_fin))
    top_mayor = cursor.fetchall()

    # Top 15 menor margen
    query_top_menor = query_detalle.replace("ORDER BY VentasTotales DESC;", "ORDER BY MargenPorcentaje ASC LIMIT 15;")
    cursor.execute(query_top_menor, (fecha_inicio, fecha_fin))
    top_menor = cursor.fetchall()

    # Totales generales
    query_totales = """
        SELECT 
               SUM(`Sub-Total 2`) AS VentasTotales,
               SUM(`Cantidad Vendida`) AS UnidadesVendidas,
               SUM(`Sub-Total 2`) AS Ingreso,
               SUM(`Cantidad Vendida` * `Costo Unit.`) AS CostoTotal,
               (SUM(`Sub-Total 2`) - SUM(`Cantidad Vendida` * `Costo Unit.`)) AS Ganancia,
               ROUND(((SUM(`Sub-Total 2`) - SUM(`Cantidad Vendida` * `Costo Unit.`)) / 
                      SUM(`Sub-Total 2`)) * 100, 2) AS MargenPorcentaje
        FROM ventas_por_producto
        WHERE Estatus != 'Anulado'
          AND Fecha BETWEEN %s AND %s;
    """
    cursor.execute(query_totales, (fecha_inicio, fecha_fin))
    totales = cursor.fetchone()

    cursor.close()
    conn.close()

    return {"detalle": detalle, "totales": totales, "top_mayor": top_mayor, "top_menor": top_menor}

@top_marcas_bp.route("/top_marcas", methods=["GET", "POST"])
@requiere_acceso("top_marcas")
def reporte_top_marcas():
    if request.method == "POST":
        fecha_inicio = request.form.get("fecha_inicio", datetime.today().strftime("%Y-%m-01"))
        fecha_fin = request.form.get("fecha_fin", datetime.today().strftime("%Y-%m-%d"))
    else:
        fecha_inicio = request.args.get("fecha_inicio", datetime.today().strftime("%Y-%m-01"))
        fecha_fin = request.args.get("fecha_fin", datetime.today().strftime("%Y-%m-%d"))

    datos = obtener_top_marcas(fecha_inicio, fecha_fin)

    return render_template("reporte_top_marcas.html",
                           fecha_inicio=fecha_inicio,
                           fecha_fin=fecha_fin,
                           **datos)



@top_marcas_bp.route("/top_marcas/excel")
@requiere_acceso("top_marcas")
def excel_top_marcas():
    """Todas las marcas del período (ventas, unidades, costo, ganancia, margen y participación) + hojas Top 15 mayor y menor margen."""
    fecha_inicio = request.args.get("fecha_inicio", datetime.today().strftime("%Y-%m-01"))
    fecha_fin = request.args.get("fecha_fin", datetime.today().strftime("%Y-%m-%d"))
    d = obtener_top_marcas(fecha_inicio, fecha_fin)
    verde, naranja = "027266", "FE6412"
    fmt_c, fmt_n, fmt_p = '"C$" #,##0.00;[Red]-"C$" #,##0.00;"C$" -', '#,##0;[Red]-#,##0', '0.00"%";[Red]-0.00"%"'
    linea = Side(style="thin", color="BFBFBF")
    borde = Border(left=linea, right=linea, top=linea, bottom=linea)
    try:
        periodo = "del {:%d/%m/%Y} al {:%d/%m/%Y}".format(*(datetime.strptime(x, "%Y-%m-%d") for x in (fecha_inicio, fecha_fin)))
    except ValueError:
        periodo = f"del {fecha_inicio} al {fecha_fin}"
    cols = ["#", "Marca", "Ventas", "Unidades", "Costo", "Ganancia", "Margen %", "% de la venta"]

    def hoja(ws, titulo, filas, con_total):
        ws.cell(row=1, column=1, value=titulo).font = Font(bold=True, size=13, color=verde)
        ws.cell(row=2, column=1, value=f"Período {periodo} · Ventas = subtotal sin IVA, sin facturas anuladas · "
                                         "Margen = ganancia ÷ ventas").font = Font(size=9, color="52514E")
        for r in (1, 2):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(cols))
        for i, t in enumerate(cols, start=1):
            c = ws.cell(row=4, column=i, value=t)
            c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=verde), borde
            c.alignment = Alignment(horizontal="center")
        total_ventas = float((d["totales"] or {}).get("VentasTotales") or 0)
        fila = 5
        for n, m in enumerate(filas, start=1):
            ventas = float(m["VentasTotales"] or 0)
            valores = [n, m["Marca"] or "SIN MARCA", ventas, float(m["UnidadesVendidas"] or 0), float(m["CostoTotal"] or 0),
                       f"=C{fila}-E{fila}", f"=IF(C{fila}=0,0,F{fila}/C{fila}*100)", (ventas / total_ventas * 100) if total_ventas else 0]
            for i, (v, fmt) in enumerate(zip(valores, [None, None, fmt_c, fmt_n, fmt_c, fmt_c, fmt_p, fmt_p]), start=1):
                c = ws.cell(row=fila, column=i, value=round(v, 4) if isinstance(v, float) else v)
                c.border = borde
                if fmt:
                    c.number_format = fmt
            fila += 1
        if con_total and filas:
            ws.cell(row=fila, column=2, value="TOTAL").font = Font(bold=True, color=naranja)
            for i, (v, fmt) in enumerate([(f"=SUM(C5:C{fila - 1})", fmt_c), (f"=SUM(D5:D{fila - 1})", fmt_n), (f"=SUM(E5:E{fila - 1})", fmt_c),
                                          (f"=C{fila}-E{fila}", fmt_c), (f"=IF(C{fila}=0,0,F{fila}/C{fila}*100)", fmt_p),
                                          (f"=SUM(H5:H{fila - 1})", fmt_p)], start=3):
                c = ws.cell(row=fila, column=i, value=v)
                c.number_format, c.font = fmt, Font(bold=True, color=naranja)
                c.fill, c.border = PatternFill("solid", fgColor="FFF1E8"), borde
            ws.auto_filter.ref = f"A4:H{fila - 1}"
        for letra, ancho in zip("ABCDEFGH", (6, 30, 18, 12, 18, 18, 11, 13)):
            ws.column_dimensions[letra].width = ancho
        ws.freeze_panes = "C5"

    wb = Workbook()
    hoja(wb.active, "VENTAS POR MARCA", d["detalle"], True)
    wb.active.title = "Marcas"
    hoja(wb.create_sheet("Top 15 mayor margen"), "TOP 15 MARCAS CON MAYOR MARGEN", d["top_mayor"], False)
    hoja(wb.create_sheet("Top 15 menor margen"), "TOP 15 MARCAS CON MENOR MARGEN", d["top_menor"], False)
    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"top_marcas_{fecha_inicio}_a_{fecha_fin}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
