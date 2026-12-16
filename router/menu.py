"""Estructura única del menú: la usan la página de inicio, la barra superior (layout.html) y la pantalla de Accesos.
Está organizada por ÁREA de trabajo y, dentro de cada área, por TIPO (reportes, control, herramientas).
Para agregar una pantalla nueva, agréguela en el grupo que corresponda y aparecerá en los tres lugares.

Cada opción: (título, url, icono, descripción, palabras de búsqueda opcionales).
Las secciones con "acceso_rapido" repiten pantallas de otras áreas (atajos para Gerencia); no definen permisos propios.
Las secciones con "pantalla": True se abren también como pantalla de botones (/area/<id>): primero un botón por grupo y, al
escoger uno, un botón por opción. Cada grupo puede llevar "icono" y "descripcion" para su botón.
El menú de cada usuario solo muestra las pantallas que tiene habilitadas en Accesos."""
import re
import unicodedata

from flask import Blueprint, abort, current_app, g, redirect, render_template, request, session, url_for

from utils.db import get_connection

menu_bp = Blueprint("menu", __name__)

# color: "naranja" (#FE6412) o "verde" (#027266), colores corporativos; "gris" para administración
SECCIONES = [
    {
        "id": "gerencia", "titulo": "Gerencia", "menu": "Gerencia", "icono": "bi-speedometer", "color": "verde", "acceso_rapido": True, "pantalla": True,
        "descripcion": "Lo que gerencia general revisa: ventas del mes, recuperación, cartera, compras e inventario lento.",
        "grupos": [
            {"titulo": "Tableros", "icono": "bi-speedometer2", "descripcion": "Ventas del mes, resumen general y mapa por departamento", "items": [
                ("Resumen de ventas", "/dashboard", "bi-speedometer2", "Mes en curso: ventas, recuperación, cartera e ingresos", "gerencia indicadores kpi mes"),
                ("Resumen general", "/resumen", "bi-collection", "Ventas y recuperación", "gerencia"),
                ("Ventas por departamento (mapa)", "/ventas_departamento", "bi-map", "Mapa, segmento, familia y subfamilia", "gerencia"),
            ]},
            {"titulo": "Riesgo y oportunidades", "icono": "bi-shield-exclamation", "descripcion": "Cartera, lo que ingresó y el inventario lento", "items": [
                ("Análisis de cartera", "/analisis_cartera", "bi-wallet2", "Crédito vs. recuperación, límites y recomendación", "gerencia mora vencido"),
                ("Seguimiento de ingresos", "/seguimiento_ingresos", "bi-box-arrow-in-down", "Lo que ingresó: cuánto se vendió y a quién", "gerencia compras"),
                ("Poco movimiento y marketing", "/productos_poco_movimiento", "bi-megaphone", "Inventario lento, precios y estrategia", "gerencia"),
            ]},
        ],
    },
    {
        "id": "ventas", "titulo": "Ventas", "menu": "Ventas", "icono": "bi-graph-up-arrow", "color": "verde", "pantalla": True,
        "descripcion": "Reportes de venta, desempeño de vendedores y control de precios.",
        "grupos": [
            {"titulo": "Reportes de ventas", "icono": "bi-bar-chart-line", "descripcion": "Del día y del mes, facturas, bodegas, taller y clientes por producto", "items": [
                ("Resumen de ventas", "/dashboard", "bi-speedometer2", "Mes en curso: ventas, recuperación, cartera e ingresos", "dashboard tablero"),
                ("Ventas y recibos de caja por día", "/reporte_ventas_dia", "bi-calendar3", "Ventas, IVA y recuperación del día", "diario recibos caja recuperacion cobro"),
                ("Detalle de facturas", "/detalle_facturas", "bi-receipt", "Cada factura del período: bodega, vendedor, cliente, subtotal, descuento, IVA y total", "facturas listado detalle factura cliente facturador iva descuento"),
                ("Ventas mensuales", "/reporte_ventas_mes", "bi-calendar-month", "Comparativo de meses: vendedores, top 10 productos y marcas", "mes neta contado credito devoluciones ranking comparativo"),
                ("Trabajos de taller", "/reporte_armados", "bi-tools", "Armado de mangueras, trabajos y armado de fricción: venta, margen y mano de obra", "armados mangueras friccion fricciones mixtas bienes taller hidraulica"),
                ("Clientes por producto", "/ventas_producto_cliente", "bi-person-check", "Quién compró cada producto, en cuántas facturas y en qué meses; lista de clientes A, B y C con su marca preferida y cómo pagan", "clientes producto marca proveedor suplidor bodega facturas meses estacionalidad existencia abc a b c clasificacion pago credito"),
                ("Ventas por bodega", "/ventas_bodega", "bi-shop", "Unidades vendidas por bodega", "sucursal"),
            ]},
            {"titulo": "Por zona y departamento", "icono": "bi-map", "descripcion": "Mapa y comparativos por departamento y vendedor", "items": [
                ("Ventas por departamento (mapa)", "/ventas_departamento", "bi-map", "Mapa, segmento, familia y subfamilia", "zona geografia"),
                ("Departamentos por mes", "/reporteZona", "bi-geo-alt-fill", "Comparativo mensual, clientes, productos y vendedor", "zona"),
                ("Ventas por vendedor y departamento", "/ventas_zonas_mes", "bi-map-fill", "Mapa, meses, vendedor, segmentos, clientes y productos", "zona departamento vendedor segmento"),
            ]},
            {"titulo": "Vendedores", "icono": "bi-people", "descripcion": "Rankings, cierre de mes, mejores clientes y listado para clientes", "items": [
                ("Totales por vendedor", "/rep_vend_totales", "bi-trophy-fill", "Ranking para compartir con vendedores", "ranking comision"),
                ("Cierre de mes por vendedor", "/rep_vend_netocreco", "bi-calendar-check", "Crédito y contado del mes, para compartir por WhatsApp", "credito contado cierre mes whatsapp"),
                ("Ventas por vendedor (detalle)", "/reporte_ventas", "bi-bar-chart-fill", "Detalle por vendedor y mes", ""),
                ("Top clientes por vendedor", "/top_clientes_vendedor", "bi-person-lines-fill", "Mejores clientes del período", "ranking"),
                ("Top clientes por marca", "/top_clientes_marca", "bi-person-badge", "Compras por cliente, mes y vendedor", "ranking"),
                ("Listado de existencias para clientes", "/listado_existencias", "bi-card-checklist", "Por marca, segmento y familia, con aplicación; Excel y PDF", "inventario stock disponible catalogo lista precios cliente"),
            ]},
            {"titulo": "Control", "icono": "bi-clipboard-check", "descripcion": "Precios de comisionistas, ventas perdidas, anulaciones y validación de facturas", "items": [
                ("Revisión de precios para comisionistas", "/revision_precios_venta", "bi-tags", "¿Se respetó el precio del cliente? Para pagar su comisión", "comision comisionista precio venta descuento factura recibo auditoria"),
                ("Ventas perdidas", "/ventas_perdidas", "bi-graph-down-arrow", "Registrar y ver oportunidades no concretadas", "faltante"),
                ("Anulaciones por vendedor", "/anulaciones_vendedor", "bi-file-earmark-x", "Facturas anuladas por vendedor y motivo (NHE, PMF…), por día o mes", "anuladas anulacion nhe pmf existencia mal facturado"),
                ("Anuladas del mes (WhatsApp)", "/anulaciones_vendedor/imagen", "bi-whatsapp", "Imagen del mes para compartir: por vendedor, cuántas facturas anuladas y por qué motivo", "anuladas imagen whatsapp mes vendedor motivo"),
                ("Anuladas NHE del mes (WhatsApp)", "/anuladas_nhe/imagen", "bi-whatsapp", "Imagen del mes solo de anuladas por NHE: vendedor, bodega y productos que faltaron", "anuladas nhe imagen whatsapp mes vendedor bodega existencia"),
                ("Anulaciones por NHE", "/anuladas_nhe", "bi-box-seam", "Productos de las facturas anuladas por no hay existencia: último ingreso y existencia por bodega", "anuladas nhe existencia producto ingreso bodega faltante"),
                ("Validación de facturas y transacciones", "/validacion_facturas", "bi-shield-check", "Costo y cantidades: transacciones, facturas por producto e históricas; facturas que faltan", "validacion cuadre costo transacciones historicas detalle faltante duplicada auditoria"),
            ]},
        ],
    },
    {
        "id": "compras", "titulo": "Compras e inventario", "menu": "Compras", "icono": "bi-box-seam", "color": "naranja", "pantalla": True,
        "descripcion": "Qué pedir, revisar lo que ingresa y controlar el inventario y los precios.",
        "grupos": [
            {"titulo": "Qué pedir", "icono": "bi-cart-plus", "descripcion": "Sugerido de compras, cuándo pedir, lo que se está agotando y cantidades mínimas", "items": [
                ("Sugerido de compras", "/sugerido_compras", "bi-cart-plus-fill", "Pedido por marca o proveedor, editable y en Excel", "pedido fob proveedor"),
                ("Pedido sugerido por tiempo de entrega", "/pedidos_importacion/sugerido", "bi-calendar-check", "Cuándo cotizar, cuándo pedir y cuánto, según el historial del proveedor", "importacion reorden lead time seguridad cuando pedir"),
                ("Próximos a agotarse", "/productos_agotarse", "bi-hourglass-split", "Cobertura de existencias", "agotado reorden"),
                ("Cantidades mínimas de compra", "/cantidades_minimas", "bi-boxes", "Mínimo por producto; el sugerido se ajusta a múltiplos", "minimo moq empaque caja lote subir excel"),
            ]},
            {"titulo": "Importaciones", "icono": "bi-globe-americas", "descripcion": "Pedidos de importación con sus etapas y los tiempos de cada proveedor", "items": [
                ("Pedidos de importación", "/pedidos_importacion", "bi-globe-americas", "Registrar pedidos, fechas de cada etapa y tiempos", "importacion orden compra proveedor embarque transito aduana cotizacion factura llegada"),
                ("Tiempos de importación", "/pedidos_importacion/reportes", "bi-stopwatch", "Promedio por proveedor y transporte, abiertos y atrasados; Excel", "importacion tiempos atraso transito aduana proveedor"),
            ]},
            {"titulo": "Ingresos y proveedores", "icono": "bi-box-arrow-in-down", "descripcion": "Cómo se vende lo que ingresó y el análisis de cada proveedor", "items": [
                ("Revisión de ingresos", "/revision_ingresos", "bi-clipboard-check", "Existencia antes y después del ingreso y cómo va la venta", "factura ingreso arancel importacion proveedor marca"),
                ("Seguimiento de ingresos", "/seguimiento_ingresos", "bi-box-arrow-in-down", "Lo que ingresó: cuánto se vendió y a quién", "orden de compra"),
                ("Análisis de proveedor", "/analisis_proveedor", "bi-truck", "Ingresado, ventas, rotación, tendencia, desde cuándo está lento, qué no recomprar y qué reponer", "proveedor marca fob inventario nhe temporada sin venta ingreso rotacion gmroi tendencia lento reponer recomprar"),
            ]},
            {"titulo": "Inventario y precios", "icono": "bi-boxes", "descripcion": "Cierre de mes, existencias por bodega, productos sin movimiento, precios y clasificación", "items": [
                ("Cierre de mes de inventario", "/cierre_inventario", "bi-archive", "Saldo por bodega de los últimos meses, en C$ y U$", "inventario cierre saldo bodega mensual costo"),
                ("Existencias y costo por bodega", "/existencias_bodegas", "bi-boxes", "Una o varias bodegas, con total al costo y orden por montos", "inventario valor stock costo monto"),
                ("Productos sin movimiento", "/productos_sin_movimiento", "bi-moon-stars", "Con existencia y sin ventas en meses", "lento obsoleto"),
                ("Revisión de precios", "/revision_precios", "bi-percent", "Margen bajo y sin movimiento con margen alto", "margen costo"),
                ("Top marcas", "/top_marcas", "bi-award-fill", "Marcas más vendidas", "ranking"),
                ("Clasificación y fichas", "/clase_prod", "bi-tags-fill", "Segmento, familia, equivalencias y ficha incompleta", "catalogo"),
            ]},
            {"titulo": "Marketing", "icono": "bi-megaphone", "descripcion": "Inventario lento para promover y el seguimiento de campañas", "items": [
                ("Poco movimiento y marketing", "/productos_poco_movimiento", "bi-megaphone", "Existencias lentas, precios y estrategia", "promocion descuento liquidacion"),
                ("Seguimiento de campañas", "/campanas_mkt", "bi-graph-up-arrow", "Ventas de los productos en campaña", "promocion"),
            ]},
        ],
    },
    {
        "id": "cobranza", "titulo": "Clientes y cobranza", "menu": "Cobranza", "icono": "bi-people-fill", "color": "verde", "pantalla": True,
        "descripcion": "Cartera de crédito, recuperación y datos de clientes y zonas.",
        "grupos": [
            {"titulo": "Cartera y recuperación", "icono": "bi-wallet2", "descripcion": "Análisis de cartera, recibos de caja del día y resumen de ventas y recuperación", "items": [
                ("Análisis de cartera", "/analisis_cartera", "bi-wallet2", "Crédito vs. recuperación, límites y recomendación", "mora vencido limite credito"),
                ("Recibos de caja por día", "/reporte_recibos", "bi-list-check", "Recuperación diaria", "cobro pagos"),
                ("Resumen general", "/resumen", "bi-collection", "Ventas y recuperación", ""),
            ]},
            {"titulo": "Clientes y zonas", "icono": "bi-pin-map", "descripcion": "Datos y zona de cada cliente, listado de zonas y crear una nueva", "items": [
                ("Clientes", "/clientes", "bi-people", "Datos y zona de cada cliente", ""),
                ("Zonas", "/zonas", "bi-pin-map-fill", "Listado de zonas", ""),
                ("Crear zona", "/newzonas", "bi-plus-circle-fill", "Registrar una zona nueva", ""),
            ]},
        ],
    },
    {
        "id": "finanzas", "titulo": "Finanzas", "menu": "Finanzas", "icono": "bi-bank", "color": "verde", "pantalla": True,
        "descripcion": "Emisión e impresión de cheques con su partida contable.",
        "grupos": [
            {"titulo": "Cheques", "icono": "bi-journal-check", "descripcion": "Emitir un cheque nuevo, buscar, imprimir y anular", "items": [
                ("Cheques", "/cheques", "bi-journal-check", "Buscar, imprimir y anular cheques", "pago banco"),
                ("Nuevo cheque", "/cheques/nuevo", "bi-plus-circle", "Emitir un cheque con su partida", "pago"),
            ]},
            {"titulo": "Configuración", "icono": "bi-gear", "descripcion": "Bancos, consecutivos de cheque, ajuste de impresión y cuentas contables", "items": [
                ("Bancos y consecutivos", "/cheques/bancos", "bi-bank", "Cuentas, números de cheque y ajuste de impresión", ""),
                ("Cuentas contables", "/cheques/cuentas", "bi-diagram-3", "Catálogo para la partida del cheque", "contabilidad"),
            ]},
        ],
    },
    {
        "id": "cargas", "titulo": "Carga diaria de datos", "menu": "Cargas", "icono": "bi-cloud-arrow-up-fill", "color": "naranja", "pantalla": True,
        "descripcion": "Suba los reportes del sistema, de preferencia en este orden.",
        "grupos": [
            # "orden": en la pantalla de botones se numeran (el orden en que conviene cargarlos)
            {"titulo": "Cada día", "icono": "bi-calendar-check", "orden": True, "descripcion": "Ventas, productos, inventario, recibos, recuperación, taller, devoluciones y anuladas, en este orden", "items": [
                ("Ventas del día", "/cargar_ventas", "bi-cash-coin", "Facturas de crédito y contado", "subir excel"),
                ("Ventas por producto", "/cargar_ventas_producto", "bi-cart-check-fill", "Detalle de productos vendidos", "subir excel"),
                ("Transacciones de inventario", "/cargar_inventario", "bi-arrow-left-right", "Entradas, salidas y ajustes", "subir excel"),
                ("Recibos de caja", "/cargar_recibos", "bi-receipt-cutoff", "Recuperación del día", "subir excel"),
                ("Recuperación (comisiones)", "/cargar_recuperacion", "bi-cash-stack", "Pagos de crédito por vendedor", "subir excel"),
                ("Trabajos de taller (armados)", "/cargar_armados", "bi-tools", "Reporte Factura de Armados: mangueras, trabajos y fricciones", "subir excel mangueras friccion taller"),
                ("Devoluciones", "/devoluciones", "bi-arrow-return-left", "Devoluciones de clientes", "subir excel"),
                ("Facturas anuladas (sistema)", "/cargar_anuladas_sistema", "bi-file-earmark-x", "Reporte de anuladas del sistema, para Anulaciones por vendedor", "subir excel csv anuladas"),
            ]},
            {"titulo": "Cuando cambian", "icono": "bi-arrow-repeat", "descripcion": "Cierre de mes, existencias, catálogo de productos y clientes", "items": [
                ("Cierre de mes de inventario", "/cargar_cierre_inventario", "bi-archive", "Análisis de Inventario al fin de mes", "subir excel cierre"),
                ("Existencias por bodega", "/cargar_existencias", "bi-boxes", "Reemplaza la existencia actual", "subir excel"),
                ("Catálogo de productos", "/cargar_catalogo", "bi-journal-bookmark-fill", "Existencias, costos y precios", "subir excel"),
                ("Clientes", "/cargar_clientes", "bi-person-vcard", "Actualiza la lista de clientes", "subir excel"),
            ]},
            {"titulo": "Correcciones", "icono": "bi-eraser", "descripcion": "Anular una factura ya cargada o borrar un día o un mes para volver a cargarlo", "items": [
                ("Anular facturas", "/anular_facturas", "bi-x-octagon", "Quitar de los reportes una factura ya cargada", "anulada anular borrar corregir restaurar"),
                ("Borrar datos por fecha", "/borrar_datos", "bi-eraser", "Borrar un día o un mes de ventas, transacciones, recibos, recuperación o anuladas para volver a cargarlo", "borrar eliminar recargar cuadrar corregir mes dia"),
            ]},
        ],
    },
    {
        # Módulo de Logística: Entregas (router/entregas.py); después, envíos por SER y combustible de los mensajeros.
        # El id sigue siendo "entregas" para no tocar permisos ni enlaces.
        # Entregas: cada opción la ven solo los usuarios con el rol que la usa: al guardar los
        # roles en «Usuarios y roles» se habilitan sus pantallas, y cada pantalla vuelve a validar el rol en el servidor.
        "id": "entregas", "titulo": "Logística", "menu": "Logística", "icono": "bi-truck", "color": "naranja", "pantalla": True,
        "descripcion": "Entregas de cada orden (del vendedor a la entrega), envíos por SER y combustible de los mensajeros.",
        "grupos": [
            {"titulo": "Vendedor", "icono": "bi-person-badge", "descripcion": "Subir la orden del cliente y ver cómo van mis envíos", "items": [
                ("Subir orden", "/entregas/subir_orden", "bi-file-earmark-arrow-up", "PDF de la orden → vista previa → transporte y hora → enviar", "entregas pedido orden pdf envio"),
                ("Mis envíos", "/entregas/mis_envios", "bi-send-check", "Estado de mis envíos, faltantes por decidir y listos para facturar", "entregas faltantes facturar"),
            ]},
            {"titulo": "Bodega", "icono": "bi-box-seam", "descripcion": "Preparar las líneas de mi bodega y los traslados entre bodegas", "items": [
                ("Mi bodega", "/entregas/bodega", "bi-box-seam", "Líneas de mi bodega: existencias y preparación", "entregas bodeguero existencia preparar"),
                ("Bodegas con traslado", "/entregas/coordinador", "bi-arrow-left-right", "Existencias de bodegas con traslado; traslados por aplicar, en camino y por recibir", "entregas coordinador traslado"),
            ]},
            {"titulo": "Paquetería", "icono": "bi-kanban", "descripcion": "Seguimiento de las órdenes, retiro y empaque, y rutas del día", "items": [
                ("Seguimiento de órdenes", "/entregas/seguimiento", "bi-kanban", "Tablero de todas las órdenes abiertas y la preparación por bodega", "entregas paqueteria tablero"),
                ("Bodegas que aplican traslado", "/entregas/bodegas_traslado", "bi-signpost-split", "Qué bodegas requieren traslado y hacia qué bodega", "entregas traslado bodega"),
                ("Retiro y empaque", "/entregas/empaque", "bi-box2-heart", "Retiro por bodega, bultos, peso y etiqueta", "entregas etiqueta bultos"),
                ("Rutas", "/entregas/rutas", "bi-signpost-2", "Armar las rutas del día y asignarlas al mensajero", "entregas ruta mensajero"),
            ]},
            {"titulo": "Mensajero", "icono": "bi-geo-alt", "descripcion": "Mis paradas del día y el registro de cada entrega con fotos", "items": [
                ("Mis rutas", "/entregas/mis_rutas", "bi-geo-alt", "Paradas del día, «Salí» y registro de la entrega con fotos", "entregas mensajero parada foto"),
            ]},
            {"titulo": "Envíos SER", "icono": "bi-box2", "descripcion": "Registro y formato de envíos, directorio de clientes, tarifas y costo por vendedor", "items": [
                ("Registro de envíos SER", "/logistica/ser", "bi-box-seam", "Envíos del día a SER, costo por tarifa y formato para entregar los bultos", "ser encomiendas paqueteria formato bultos destino tarifa"),
                ("Directorio de clientes", "/logistica/clientes", "bi-person-lines-fill", "Direcciones y teléfonos corregidos por mensajería (varias tiendas por cliente)", "mensajeria clientes direccion telefono destino"),
                ("Tarifas SER", "/logistica/ser/tarifas", "bi-cash-coin", "C$ por bulto según destino y tipo de paquete", "ser tarifas precio envio destino"),
                ("Costo SER por vendedor", "/logistica/ser/reporte", "bi-graph-up-arrow", "Lo facturado contra lo que costó enviarlo por SER, por vendedor", "ser costo envio vendedor facturado flete"),
            ]},
            {"titulo": "Combustible", "icono": "bi-fuel-pump", "descripcion": "Órdenes de combustible, gestiones del día, vehículos e informe", "items": [
                ("Órdenes de combustible", "/logistica/combustible", "bi-fuel-pump", "Cada orden del talonario de la gasolinera con el vehículo, el mensajero y el km", "combustible gasolina orden talonario vehiculo km"),
                ("Gestiones del día", "/logistica/combustible/recorridos", "bi-signpost-split", "A dónde anduvo cada mensajero: clientes, SER, banco, aduana, compras", "mensajero gestiones banco aduana cheques compras recorrido"),
                ("Vehículos", "/logistica/combustible/vehiculos", "bi-truck", "Motos y vehículos con su mensajero asignado y si funciona el odómetro", "vehiculos moto placa odometro mensajero"),
                ("Informe de combustible", "/logistica/combustible/reporte", "bi-bar-chart-line", "Gasto, km por litro y costo por km de cada vehículo; costo por área y por gestión", "combustible informe rendimiento costo km area"),
            ]},
            {"titulo": "Administración del módulo", "icono": "bi-sliders", "descripcion": "Catálogos, usuarios y roles de Entregas, tablero y reportes", "items": [
                ("Catálogos y configuración", "/entregas/catalogos", "bi-sliders", "Bodegas, transportistas, horarios y tiempos de la alerta", "entregas transportistas horarios configuracion"),
                ("Usuarios y roles", "/entregas/usuarios", "bi-people", "Roles de cada usuario en Entregas y la bodega del bodeguero", "entregas roles permisos bodeguero"),
                ("Tablero y reportes", "/entregas/reportes", "bi-bar-chart-line", "Tiempos por etapa, entregas a tiempo, faltantes y fletes", "entregas reportes"),
            ]},
        ],
    },
    {
        "id": "admin", "titulo": "Administración", "menu": "Admin", "icono": "bi-shield-lock-fill", "color": "gris", "pantalla": True,
        "descripcion": "Usuarios del sistema, permisos por pantalla y bitácora de accesos.",
        "grupos": [
            {"titulo": "Usuarios", "icono": "bi-person-gear", "descripcion": "Crear usuarios, darles permisos y ver quién entró", "items": [
                ("Usuarios", "/usuarios", "bi-person-gear", "Crear y editar usuarios", "contraseña clave"),
                ("Accesos", "/accesos", "bi-shield-check", "Permisos de cada usuario", "permisos"),
                ("Bitácora de accesos", "/bitacora_accesos", "bi-clock-history", "Quién entró, qué módulo usó, fecha y hora", "auditoria log historial ingresos usuarios"),
            ]},
        ],
    },
]

# Formato plano (título, url, icono, descripción) por sección, para quien recorre todas las opciones
for _s in SECCIONES:
    _s["items"] = [i[:4] for _g in _s["grupos"] for i in _g["items"]]


def vista_por_url():
    """URL del menú -> nombre del permiso (lo deja @requiere_acceso en la función de la ruta)."""
    mapa = current_app.config.get("_MENU_VISTAS")
    if mapa is None:
        mapa = {}
        for regla in current_app.url_map.iter_rules():
            vista = getattr(current_app.view_functions.get(regla.endpoint), "vista_acceso", None)
            if vista:
                mapa.setdefault(regla.rule, vista)
        current_app.config["_MENU_VISTAS"] = mapa
    return mapa


def permisos_del_usuario(usuario):
    if "menu_permisos" not in g:
        conn = get_connection()
        cursor = conn.cursor()
        try:
            cursor.execute("SELECT vista FROM accesos_vistas WHERE usuario = %s AND permitido = 1", (usuario,))
            g.menu_permisos = {r[0] for r in cursor.fetchall()}
        finally:
            cursor.close()
            conn.close()
    return g.menu_permisos


def contexto_menu():
    """Context processor: el menú de la persona (solo lo que puede abrir) disponible en todas las plantillas."""
    usuario = session.get("usuario")
    if not usuario:
        return {"menu_secciones": [], "menu_buscar": []}
    try:
        permitidas = permisos_del_usuario(usuario)
        mapa = vista_por_url()
    except Exception:   # sin base de datos: menú completo (cada pantalla igual valida su permiso)
        permitidas, mapa = None, {}
    secciones, buscar, vistos = [], [], set()
    # El buscador recorre primero las áreas propias: cada pantalla aparece con su área real, no con el atajo de Gerencia
    for s in sorted(SECCIONES, key=lambda x: bool(x.get("acceso_rapido"))):
        grupos = []
        for grupo in s["grupos"]:
            items = [i for i in grupo["items"] if permitidas is None or mapa.get(i[1]) is None or mapa[i[1]] in permitidas]
            if items:
                grupos.append({**grupo, "slug": slug(grupo["titulo"]), "items": [i[:4] for i in items]})
                for titulo, url, icono, desc, *extra in items:
                    if url not in vistos:
                        vistos.add(url)
                        buscar.append({"t": titulo, "u": url, "i": icono, "d": desc, "a": s["menu"], "k": (extra[0] if extra else "")})
        if grupos:
            secciones.append({**s, "grupos": grupos, "items": [i for gr in grupos for i in gr["items"]]})
    orden = {s["id"]: n for n, s in enumerate(SECCIONES)}
    secciones.sort(key=lambda x: orden[x["id"]])   # en el menú se respeta el orden original (Gerencia primero)
    return {"menu_secciones": secciones, "menu_buscar": buscar}


def slug(texto):
    t = "".join(c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn").lower()
    return re.sub(r"[^a-z0-9]+", "-", t).strip("-")


@menu_bp.route("/area/<id_>")
def area(id_):
    """Pantalla de botones de un área: un botón por grupo; con ?grupo=, los botones de sus opciones."""
    if "usuario" not in session:
        return redirect(url_for("login.login"))
    seccion = next((s for s in contexto_menu()["menu_secciones"] if s["id"] == id_), None)
    if seccion is None:
        if any(s["id"] == id_ for s in SECCIONES):
            return render_template("area.html", seccion=None, grupo=None)   # existe pero no tiene pantallas habilitadas
        abort(404)
    grupos = seccion["grupos"]
    grupo = next((gr for gr in grupos if gr["slug"] == request.args.get("grupo")), None)
    if grupo is None and len(grupos) == 1:
        grupo = grupos[0]
    return render_template("area.html", seccion=seccion, grupo=grupo)
