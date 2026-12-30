"""Top de clientes por marca: cuánto compró cada cliente de una o varias marcas, mes a mes, y su vendedor.
Fuente: ventas_por_producto (detalle por producto), venta neta sin IVA y sin facturas anuladas."""
import io
from datetime import date, datetime

from flask import Blueprint, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from utils.db import get_connection
from router.accesos import requiere_acceso
from router.dashboard import ultima_fecha_con_ventas
from router.ventas_bodegas import en_cache
from router.ventas_vendedor import rangos_rapidos
from router.ventas_producto_cliente import es_credito, ficha_de, leer_fichas

top_clientes_marca_bp = Blueprint("top_clientes_marca", __name__)

TAMANOS = [10, 20, 50, 100, 0]   # 0 = todos
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
VERDE, NARANJA = "027266", "FE6412"


def fecha_param(valor, defecto):
    try:
        return datetime.strptime(valor or "", "%Y-%m-%d").date()
    except ValueError:
        return defecto


def leer_filtros(args):
    ultima = ultima_fecha_con_ventas() or date.today()
    if isinstance(ultima, datetime):
        ultima = ultima.date()
    hasta = fecha_param(args.get("hasta"), ultima)
    desde = min(fecha_param(args.get("desde"), date(hasta.year, 1, 1)), hasta)
    try:
        top = int(args.get("top", 20))
    except ValueError:
        top = 20
    return {"desde": desde, "hasta": hasta, "ultima": ultima,
            "marcas": sorted({m.strip() for m in args.getlist("marca") if m.strip()}),
            "vendedor": (args.get("vendedor") or "").strip(), "q": (args.get("q") or "").strip(),
            "top": top if top in TAMANOS else 20}


def meses_entre(desde, hasta):
    meses, a, m = [], desde.year, desde.month
    while (a, m) <= (hasta.year, hasta.month):
        meses.append((f"{a}-{m:02d}", f"{MESES[m - 1]} {str(a)[2:]}"))
        a, m = (a + 1, 1) if m == 12 else (a, m + 1)
    return meses


def calcular(f):
    where = ["Fecha BETWEEN %s AND %s", "Estatus <> 'Anulado'"]
    params = [f["desde"].isoformat(), f["hasta"].isoformat()]   # Fecha es texto 'YYYY-MM-DD'
    if f["marcas"]:
        where.append(f"Marca IN ({', '.join(['%s'] * len(f['marcas']))})")
        params += f["marcas"]
    conn = get_connection()
    cursor = conn.cursor()
    try:
        # Una sola lectura de ventas_por_producto (no tiene índices); se agrupa por cliente, vendedor y mes
        cursor.execute(f"""
            SELECT `Cod. CLiente`, TRIM(Cliente), TRIM(Vendedor), LEFT(Fecha, 7), SUM(`Sub-Total 2`),
                   SUM(`Cantidad Vendida`), COUNT(DISTINCT `No. Factura`), MAX(Fecha), `Contado/Credito`
            FROM ventas_por_producto WHERE {' AND '.join(where)}
            GROUP BY `Cod. CLiente`, TRIM(Cliente), TRIM(Vendedor), LEFT(Fecha, 7), `Contado/Credito`
        """, params)
        filas = cursor.fetchall()
    finally:
        cursor.close()
        conn.close()

    def montos_vacios():
        return {"meses": {}, "total": 0.0, "unidades": 0.0, "facturas": 0, "ultima": None,
                "contado_mes": {}, "credito_mes": {}, "contado": 0.0, "credito": 0.0}

    def sumar(x, mes, monto, unidades, facturas, ultima, lado):
        x["meses"][mes] = x["meses"].get(mes, 0.0) + monto
        x["total"] += monto
        x[lado + "_mes"][mes] = x[lado + "_mes"].get(mes, 0.0) + monto
        x[lado] += monto
        x["unidades"] += float(unidades or 0)
        x["facturas"] += int(facturas or 0)
        if ultima and (x["ultima"] is None or str(ultima) > str(x["ultima"])):
            x["ultima"] = str(ultima)[:10]

    clientes = {}
    for cod, nombre, vendedor, mes, monto, unidades, facturas, ultima, tipo in filas:
        clave = cod if cod not in (None, "", 0) else nombre
        c = clientes.setdefault(clave, {"codigo": cod, "cliente": nombre, "vendedores": {}, "nombres": set(), "por_vendedor": {},
                                        **montos_vacios()})
        monto = float(monto or 0)
        lado = "credito" if es_credito(tipo) else "contado"
        sumar(c, mes, monto, unidades, facturas, ultima, lado)
        if nombre:
            c["nombres"].add(nombre)
        if vendedor:
            c["vendedores"][vendedor] = c["vendedores"].get(vendedor, 0.0) + monto
            # lo que le facturó cada vendedor (para los clientes ocasionales al filtrar por vendedor)
            sumar(c["por_vendedor"].setdefault(vendedor, montos_vacios()), mes, monto, unidades, facturas, ultima, lado)

    fichas = fichas_clientes()
    lista = []
    for c in clientes.values():
        vend = sorted(c["vendedores"].items(), key=lambda x: -x[1])
        c["vendedor"] = vend[0][0] if vend else ""          # el que más le vendió (facturación)
        c["otros_vendedores"] = [v for v, _ in vend[1:]]
        # vendedor asignado actualmente en la ficha de la tabla clientes (los ocasionales no tienen)
        c["ficha"] = ficha_de(fichas, [c["cliente"]] + sorted(c["nombres"] - {c["cliente"]}))
        c["vendedor_asignado"] = c["ficha"].get("vendedor") or ""
        # para el Excel: el vendedor asignado en la ficha (ocasional: el que más le vendió) y los demás que le facturaron
        c["vendedor_excel"] = (c["vendedor_asignado"] or "Sin asignar") if c["ficha"] else (c["vendedor"] or None)
        c["otros_excel"] = [v for v, _ in vend if v != c["vendedor_excel"]]
        lista.append(c)
    total_marca = sum(c["total"] for c in lista)
    # vendedores del filtro: los que tienen clientes asignados y los que le facturaron a clientes ocasionales
    vendedores = sorted({c["vendedor_asignado"] for c in lista if c["vendedor_asignado"]}
                        | {v for c in lista if not c["ficha"] for v in c["vendedores"]})

    # Filtros que no cambian el total de la marca (para que el % siga siendo sobre toda la marca)
    if f["vendedor"]:
        # los clientes que ese vendedor tiene asignados hoy en la tabla clientes (con todas sus compras) y los ocasionales
        # (no están en la tabla) a los que él les facturó, solo con sus facturas
        filtrada = []
        for c in lista:
            if c["vendedor_asignado"] == f["vendedor"]:
                filtrada.append(c)
            elif not c["ficha"] and f["vendedor"] in c["por_vendedor"]:
                filtrada.append({**c, **c["por_vendedor"][f["vendedor"]], "vendedor": f["vendedor"], "vendedor_excel": f["vendedor"],
                                 "otros_excel": [v for v in c["otros_excel"] + [c["vendedor_excel"]] if v and v != f["vendedor"]]})
        lista = filtrada
    for palabra in f["q"].upper().split():
        lista = [c for c in lista if palabra in (c["cliente"] or "").upper()]
    lista.sort(key=lambda c: -c["total"])
    for i, c in enumerate(lista, start=1):
        c["posicion"] = i
        c["pct"] = c["total"] / total_marca * 100 if total_marca else 0
    seleccion = lista[:f["top"]] if f["top"] else lista
    meses = meses_entre(f["desde"], f["hasta"])
    return {
        "clientes": seleccion, "total_clientes": len(lista), "total_marca": total_marca, "fichas": fichas,
        "total_top": sum(c["total"] for c in seleccion), "meses": meses, "vendedores": vendedores,
        "por_mes": {m: sum(c["meses"].get(m, 0) for c in seleccion) for m, _ in meses},
        "maximo_celda": max((v for c in seleccion for v in c["meses"].values()), default=0),
    }


def lista_marcas():
    def leer():
        conn = get_connection()
        cursor = conn.cursor()
        try:
            cursor.execute("SELECT DISTINCT Marca FROM catalogo_productos WHERE Marca IS NOT NULL AND Marca <> '' ORDER BY Marca")
            return [r[0] for r in cursor.fetchall()]
        finally:
            cursor.close()
            conn.close()
    return en_cache("marcas_catalogo", leer)


@top_clientes_marca_bp.route("/top_clientes_marca")
@requiere_acceso("top_clientes_marca")
def reporte():
    f = leer_filtros(request.args)
    datos = calcular(f)
    return render_template("top_clientes_marca.html", f=f, d=datos, marcas=lista_marcas(), tamanos=TAMANOS,
                           rangos=rangos_rapidos(f["ultima"]))


def fichas_clientes():
    """Fichas de la tabla clientes (departamento, municipio y dirección), unidas por nombre como en Clientes A, B y C."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        return leer_fichas(cursor)
    finally:
        cursor.close()
        conn.close()


def tipo_en_tabla(ficha):
    """Contado / Crédito según la ficha del cliente (términos de pago; si no tiene, el tipo de cliente) u Ocasional si no
    está creado en la tabla clientes. Devuelve (texto, relleno, color de letra)."""
    if not ficha:
        return "Ocasional", "ECEAE4", "52514E"
    terminos = (ficha.get("terminos") or "").strip().upper()
    if terminos:
        if not ficha.get("plazo"):
            tipo = "Contado"
        elif ficha.get("tipo_cliente", "").upper() == "CONTADO":
            # tenía crédito y momentáneamente lo pasaron a contado: contado con los días que tenía
            tipo = f"Contado {ficha['plazo']} días"
        else:
            tipo = f"Crédito {ficha['plazo']} días"
    else:
        tipo = {"CREDITO": "Crédito", "CONTADO": "Contado", "CONTRA-ENTREGA": "Contado"}.get(ficha.get("tipo_cliente", "").upper(),
                                                                                         "Sin términos")
    relleno, letra = {"Crédito": ("E3F3F1", VERDE), "Contado": ("FFE8DA", NARANJA)}.get(tipo.split()[0], ("FFFFFF", "52514E"))
    return (tipo if ficha.get("activo") else f"{tipo} (inactivo)"), relleno, letra


def hoja_contado_credito(wb, f, d, marcas, fichas):
    """Hoja con la venta de cada cliente separada en contado y crédito por mes, con departamento y dirección de su ficha."""
    ws = wb.create_sheet("Contado y crédito por mes")
    ws["A1"] = f"Top de clientes · {marcas} · contado y crédito por mes"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    ws["A2"] = (f"Del {f['desde']:%d/%m/%Y} al {f['hasta']:%d/%m/%Y} · Venta neta sin IVA, sin facturas anuladas · "
                "Departamento, municipio y dirección de la ficha del cliente (tabla clientes, unida por nombre)")
    ws["A2"].font = Font(size=9, color="52514E")
    fijas = [("#", 5), ("Cód. cliente", 10), ("Cliente", 40), ("Tabla clientes", 13), ("Departamento", 16), ("Municipio", 16), ("Dirección", 45),
             ("Vendedor asignado", 28), ("Otros vendedores", 28)]
    finales = [("Total contado C$", 14), ("Total crédito C$", 14), ("Total C$", 14), ("% de la marca", 10),
               ("Facturas", 9), ("Última compra", 12)]
    f1, f2 = 4, 5   # fila del mes y fila de contado / crédito
    blanco = Font(bold=True, color="FFFFFF")
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def encabezado(fila, col, texto, color, ancho=None):
        c = ws.cell(row=fila, column=col, value=texto)
        c.font, c.alignment, c.fill = blanco, centro, PatternFill("solid", fgColor=color)
        if ancho:
            ws.column_dimensions[get_column_letter(col)].width = ancho

    col = 1
    for nombre, ancho in fijas:
        encabezado(f1, col, nombre, VERDE, ancho)
        encabezado(f2, col, None, VERDE)
        ws.merge_cells(start_row=f1, start_column=col, end_row=f2, end_column=col)
        col += 1
    primera_mes = col
    for _, etiqueta in d["meses"]:
        encabezado(f1, col, etiqueta, "52514E")
        ws.merge_cells(start_row=f1, start_column=col, end_row=f1, end_column=col + 1)
        encabezado(f2, col, "Contado", NARANJA, 12)
        encabezado(f2, col + 1, "Crédito", VERDE, 12)
        col += 2
    col_finales = col
    for nombre, ancho in finales:
        color = NARANJA if "contado" in nombre else VERDE
        encabezado(f1, col, nombre, color, ancho)
        encabezado(f2, col, None, color)
        ws.merge_cells(start_row=f1, start_column=col, end_row=f2, end_column=col)
        col += 1
    ultima_col = col - 1

    conteo = {}
    for n, c in enumerate(d["clientes"], start=f2 + 1):
        ficha = ficha_de(fichas, [c["cliente"]] + sorted(c["nombres"] - {c["cliente"]}))
        en_tabla, relleno, letra = tipo_en_tabla(ficha)
        conteo[en_tabla] = conteo.get(en_tabla, 0) + 1
        valores = [c["posicion"], c["codigo"], c["cliente"], en_tabla, ficha.get("departamento") or None,
                   ficha.get("municipio") or None, ficha.get("direccion") or None, c["vendedor_excel"], ", ".join(c["otros_excel"]) or None]
        for m, _ in d["meses"]:
            valores += [round(c["contado_mes"].get(m, 0), 2) or None, round(c["credito_mes"].get(m, 0), 2) or None]
        valores += [round(c["contado"], 2), round(c["credito"], 2), round(c["total"], 2), c["pct"] / 100, c["facturas"],
                    datetime.strptime(c["ultima"], "%Y-%m-%d").date() if c["ultima"] else None]
        for i, v in enumerate(valores, start=1):
            ws.cell(row=n, column=i, value=v)
        celda = ws.cell(row=n, column=4)
        celda.fill, celda.font = PatternFill("solid", fgColor=relleno), Font(bold=True, color=letra)
        celda.alignment = Alignment(horizontal="center")
        for i in range(primera_mes, col_finales + 3):
            ws.cell(row=n, column=i).number_format = "#,##0.00"
        ws.cell(row=n, column=col_finales + 2).font = Font(bold=True)
        ws.cell(row=n, column=col_finales + 3).number_format = "0.0%"
        ws.cell(row=n, column=col_finales + 5).number_format = "dd/mm/yyyy"
    if d["clientes"]:
        partes = [f"{v} {k.lower()}" for k, v in sorted(conteo.items(), key=lambda x: -x[1])]
        ws["A3"] = (f"De {len(d['clientes'])} clientes: " + " · ".join(partes) + " · Contado / Crédito según los términos de pago "
                    "de su ficha en la tabla clientes (unida por nombre); Ocasional = no está creado en la tabla clientes")
        ws["A3"].font = Font(size=10, bold=True, color="52514E")
        tot = f2 + len(d["clientes"]) + 1
        ws.cell(row=tot, column=3, value=f"TOTAL ({len(d['clientes'])} clientes)").font = Font(bold=True)
        for i in list(range(primera_mes, col_finales + 3)) + [col_finales + 4]:
            l = get_column_letter(i)
            c = ws.cell(row=tot, column=i, value=f"=SUM({l}{f2 + 1}:{l}{tot - 1})")
            c.font = Font(bold=True)
            c.number_format = "#,##0.00" if i < col_finales + 3 else "#,##0"
    ws.freeze_panes = ws.cell(row=f2 + 1, column=4)
    ws.auto_filter.ref = f"A{f2}:{get_column_letter(ultima_col)}{f2 + max(len(d['clientes']), 1)}"


def dos_meses_antes(dia):
    """El mismo día dos meses antes (si ese mes no tiene ese día, el último del mes)."""
    a, m = (dia.year, dia.month - 2) if dia.month > 2 else (dia.year - 1, dia.month + 10)
    for d in (dia.day, 30, 29, 28):
        try:
            return date(a, m, min(dia.day, d))
        except ValueError:
            continue


def hoja_resumen_mensual(wb, f, d, marcas, fichas):
    """Venta total por mes de cada cliente con total contado, total crédito y total del período. Tabla clientes = contado,
    crédito con sus días u ocasional (como en la hoja de contado y crédito); vendedor = el asignado en la ficha (en los
    ocasionales, el de sus ventas) y en otros vendedores los demás que le facturaron. Última compra en negrita si tiene más
    de dos meses sin comprar (al corte del reporte)."""
    ws = wb.create_sheet("Resumen mensual")
    ws["A1"] = f"Top de clientes · {marcas} · venta mensual por cliente"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    limite = dos_meses_antes(f["hasta"])
    ws["A2"] = (f"Del {f['desde']:%d/%m/%Y} al {f['hasta']:%d/%m/%Y} · Venta neta sin IVA, sin facturas anuladas · Tabla clientes "
                "y vendedor de la ficha del cliente (unida por nombre); Ocasional = no está en la tabla clientes, con el vendedor "
                f"de sus ventas · Última compra en negrita: más de dos meses sin comprar (antes del {limite:%d/%m/%Y})")
    ws["A2"].font = Font(size=9, color="52514E")
    un_anio = f["desde"] == date(f["desde"].year, 1, 1) and f["hasta"].year == f["desde"].year
    columnas = ([("#", 5), ("Cliente", 42), ("Tabla clientes", 15), ("Vendedor asignado", 26), ("Otros vendedores", 28)]
                + [(etiqueta, 10) for _, etiqueta in d["meses"]]
                + [("Total Contado", 12), ("Total Crédito", 12), ("TOTAL AÑO" if un_anio else "TOTAL", 12), ("Última compra", 12)])
    ft = 4
    negro, blanco = PatternFill("solid", fgColor="000000"), Font(bold=True, color="FFFFFF")
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, (nombre, ancho) in enumerate(columnas, start=1):
        c = ws.cell(row=ft, column=i, value=nombre)
        c.font, c.fill, c.alignment = blanco, negro, centro
        ws.column_dimensions[get_column_letter(i)].width = ancho
    ws.row_dimensions[ft].height = 30
    primera_mes = 6
    col_contado = primera_mes + len(d["meses"])
    numero = '#,##0;-#,##0;"-"'
    separador = Border(left=Side(style="medium", color="000000"))
    for n, c in enumerate(d["clientes"], start=ft + 1):
        ficha = ficha_de(fichas, [c["cliente"]] + sorted(c["nombres"] - {c["cliente"]}))
        en_tabla, relleno, letra = tipo_en_tabla(ficha)
        # vendedor asignado en la ficha (ocasional: el que más le vendió); otros = los demás que le facturaron, de más a menos
        vendedor, otros = c["vendedor_excel"], c["otros_excel"]
        ultima = datetime.strptime(c["ultima"], "%Y-%m-%d").date() if c["ultima"] else None
        valores = ([c["posicion"], c["cliente"], en_tabla, vendedor, ", ".join(otros) or None]
                   + [round(c["meses"].get(m, 0), 2) for m, _ in d["meses"]]
                   + [round(c["contado"], 2), round(c["credito"], 2), round(c["total"], 2), ultima])
        for i, v in enumerate(valores, start=1):
            celda = ws.cell(row=n, column=i, value=v)
            if primera_mes <= i < col_contado + 3:
                celda.number_format = numero
        celda = ws.cell(row=n, column=3)
        celda.fill, celda.font = PatternFill("solid", fgColor=relleno), Font(bold=True, color=letra)
        celda.alignment = Alignment(horizontal="center")
        ws.cell(row=n, column=col_contado).border = separador
        ws.cell(row=n, column=col_contado + 2).font = Font(bold=True)
        celda = ws.cell(row=n, column=col_contado + 3)
        celda.number_format = "dd/mm/yyyy"
        if ultima and ultima < limite:
            celda.font = Font(bold=True)
    if d["clientes"]:
        tot = ft + len(d["clientes"]) + 1
        ws.cell(row=tot, column=2, value=f"TOTAL ({len(d['clientes'])} clientes)").font = Font(bold=True)
        for i in range(primera_mes, col_contado + 3):
            l = get_column_letter(i)
            c = ws.cell(row=tot, column=i, value=f"=SUM({l}{ft + 1}:{l}{tot - 1})")
            c.font, c.number_format = Font(bold=True), numero
        ws.cell(row=tot, column=col_contado).border = separador
    for fila in range(ft, ft + 1):
        ws.cell(row=fila, column=col_contado).border = separador
    ws.freeze_panes = ws.cell(row=ft + 1, column=3)
    ws.auto_filter.ref = f"A{ft}:{get_column_letter(len(columnas))}{ft + max(len(d['clientes']), 1)}"


def hoja_meses_por_tipo(wb, f, d, marcas):
    """Venta de cada mes por tipo de cliente (contado, crédito con sus días, ocasional, inactivo), de mayor a menor, para
    filtrar por tipo; el total de arriba suma solo lo filtrado."""
    ws = wb.create_sheet("Meses por tipo de cliente")
    ws["A1"] = f"Top de clientes · {marcas} · venta por mes y tipo de cliente"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    ws["A2"] = (f"Del {f['desde']:%d/%m/%Y} al {f['hasta']:%d/%m/%Y} · Venta neta sin IVA de los {len(d['clientes'])} clientes del reporte · "
                "Filtre por tipo de clientes: el total de arriba suma solo lo filtrado")
    ws["A2"].font = Font(size=9, color="52514E")
    etiquetas = dict(d["meses"])
    montos = {}
    for c in d["clientes"]:
        tipo, relleno, letra = tipo_en_tabla(c["ficha"])
        for mes, monto in c["meses"].items():
            k = (mes, tipo)
            montos[k] = (montos.get(k, (0.0,))[0] + monto, relleno, letra)
    filas = sorted(((mes, tipo, total, relleno, letra) for (mes, tipo), (total, relleno, letra) in montos.items() if round(total, 2)),
                   key=lambda x: -x[2])
    ft = 5
    for i, (nombre, ancho) in enumerate([("Mes", 12), ("Tipo clientes", 22), ("Total C$", 16)], start=1):
        c = ws.cell(row=ft, column=i, value=nombre)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="000000")
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = ancho
    numero = '#,##0;-#,##0;"-"'
    for n, (mes, tipo, total, relleno, letra) in enumerate(filas, start=ft + 1):
        ws.cell(row=n, column=1, value=etiquetas.get(mes, mes)).alignment = Alignment(horizontal="center")
        c = ws.cell(row=n, column=2, value=tipo)
        c.fill, c.font, c.alignment = PatternFill("solid", fgColor=relleno), Font(bold=True, color=letra), Alignment(horizontal="center")
        ws.cell(row=n, column=3, value=round(total, 2)).number_format = numero
    ultima = ft + max(len(filas), 1)
    ws.cell(row=3, column=2, value="Total de lo filtrado").font = Font(bold=True)
    c = ws.cell(row=3, column=3, value=f"=SUBTOTAL(9,C{ft + 1}:C{ultima})")
    c.font, c.number_format = Font(bold=True), numero
    ws.freeze_panes = ws.cell(row=ft + 1, column=1)
    ws.auto_filter.ref = f"A{ft}:C{ultima}"


@top_clientes_marca_bp.route("/top_clientes_marca/excel")
@requiere_acceso("top_clientes_marca")
def descargar_excel():
    f = leer_filtros(request.args)
    d = calcular(f)
    wb = Workbook()
    ws = wb.active
    ws.title = "Top clientes"
    marcas = ", ".join(f["marcas"]) if f["marcas"] else "Todas las marcas"
    ws["A1"] = f"Top de clientes · {marcas}"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    ws["A2"] = (f"Del {f['desde']:%d/%m/%Y} al {f['hasta']:%d/%m/%Y} · Venta neta sin IVA (después de descuentos, sin facturas "
                f"anuladas) · {'Clientes asignados a: ' + f['vendedor'] + ' · ' if f['vendedor'] else ''}Generado {datetime.now():%d/%m/%Y %H:%M}")
    ws["A2"].font = Font(size=9, color="52514E")
    columnas = ([("#", 5), ("Cód. cliente", 10), ("Cliente", 40), ("Vendedor asignado", 28), ("Otros vendedores", 28)]
                + [(etiqueta, 12) for _, etiqueta in d["meses"]]
                + [("Total C$", 14), ("% de la marca", 10), ("Facturas", 9), ("Unidades", 10), ("Última compra", 12)])
    ft = 4
    for i, (nombre, ancho) in enumerate(columnas, start=1):
        c = ws.cell(row=ft, column=i, value=nombre)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NARANJA if nombre == "Total C$" else VERDE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = ancho
    n_meses = len(d["meses"])
    col_total = 6 + n_meses
    for n, c in enumerate(d["clientes"], start=ft + 1):
        valores = ([c["posicion"], c["codigo"], c["cliente"], c["vendedor_excel"], ", ".join(c["otros_excel"]) or None]
                   + [round(c["meses"].get(m, 0), 2) or None for m, _ in d["meses"]]
                   + [round(c["total"], 2), c["pct"] / 100, c["facturas"], c["unidades"],
                      datetime.strptime(c["ultima"], "%Y-%m-%d").date() if c["ultima"] else None])
        for i, v in enumerate(valores, start=1):
            ws.cell(row=n, column=i, value=v)
        for i in range(6, col_total + 1):
            ws.cell(row=n, column=i).number_format = "#,##0.00"
        ws.cell(row=n, column=col_total).font = Font(bold=True)
        ws.cell(row=n, column=col_total + 1).number_format = "0.0%"
        ws.cell(row=n, column=col_total + 4).number_format = "dd/mm/yyyy"
    if d["clientes"]:
        tot = ft + len(d["clientes"]) + 1
        ws.cell(row=tot, column=3, value=f"TOTAL ({len(d['clientes'])} clientes)").font = Font(bold=True)
        for i in list(range(6, col_total + 1)) + [col_total + 2, col_total + 3]:
            l = get_column_letter(i)
            c = ws.cell(row=tot, column=i, value=f"=SUM({l}{ft + 1}:{l}{tot - 1})")
            c.font = Font(bold=True)
            c.number_format = "#,##0.00" if i <= col_total else "#,##0"
        ws.cell(row=tot + 1, column=3, value="Total de la marca en el período (todos los clientes)")
        ws.cell(row=tot + 1, column=col_total, value=round(d["total_marca"], 2)).number_format = "#,##0.00"
    ws.freeze_panes = ws.cell(row=ft + 1, column=4)
    ws.auto_filter.ref = f"A{ft}:{get_column_letter(len(columnas))}{ft + max(len(d['clientes']), 1)}"
    hoja_contado_credito(wb, f, d, marcas, d["fichas"])
    hoja_resumen_mensual(wb, f, d, marcas, d["fichas"])
    hoja_meses_por_tipo(wb, f, d, marcas)
    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    nombre = ("_".join(f["marcas"])[:40] if f["marcas"] else "todas").replace(" ", "_").replace("/", "-")
    return send_file(salida, as_attachment=True, download_name=f"top_clientes_{nombre}_{f['desde']}_al_{f['hasta']}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
