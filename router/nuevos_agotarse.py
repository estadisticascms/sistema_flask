"""Mercadería nueva que ya se agotó o está por agotarse (tarjeta de Ventas por bodega).

Nueva = ingresó por orden de compra en los últimos DIAS_NUEVO días. De esos productos quedan los que:
- ya no tienen existencia, o vendieron al menos la mitad de lo disponible (existencia previa + ingreso) y, al ritmo de
  venta desde el ingreso, lo que queda alcanza para menos de DIAS_COBERTURA días;
- los compraron al menos MIN_CLIENTES clientes distintos (si no, normalmente es mercadería traída por encargo).
Se ordenan por unidades vendidas desde el ingreso. La existencia no cuenta las bodegas de EXCLUIDAS.
Con ocultar_pedidos se quitan los que ya están pedidos (pedido de importación en estado Pedido, En producción, En tránsito o
En aduana) para dar lugar a los que aún no se han pedido; los que solo están cotizados se siguen mostrando."""
from datetime import timedelta

from utils.db import get_connection
from router.revision_ingresos import calcular
from router.seguimiento_ingresos import en_lista

DIAS_NUEVO = 90
DIAS_COBERTURA = 30
PCT_VENDIDO = 0.5
MIN_CLIENTES = 3
DIAS_RITMO_MIN = 7     # con menos días desde el ingreso el ritmo saldría inflado
EXCLUIDAS = ("NHE", "EJERCITO", "PUBLICIDAD")   # faltantes o mercadería que no está disponible para la venta


def nuevos_por_agotarse(ultima, limite=5, ocultar_pedidos=False):
    """ultima = último día con ventas cargadas. La existencia es la actual.
    Devuelve (productos, cuántos se ocultaron por estar ya pedidos)."""
    lineas = calcular({"desde": ultima - timedelta(days=DIAS_NUEVO), "hasta": ultima, "proveedor": "", "marca": "", "q": "",
                       "meses_antes": 6})
    lineas = [x for x in lineas if x["vendido"] > 0 and x["clientes"] >= MIN_CLIENTES]
    if not lineas:
        return [], 0

    codigos = {x["codigo"] for x in lineas}
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        bodegas = {}
        for r in en_lista(cursor, "SELECT Codigo_producto AS codigo, Bodega AS bodega, SUM(Cant_Final) AS e FROM existencias_bodega "
                                  "WHERE Codigo_producto IN ({IN}) GROUP BY Codigo_producto, Bodega", codigos):
            nombre = (r["bodega"] or "").strip()
            if float(r["e"] or 0) > 0 and not any(e in nombre.upper() for e in EXCLUIDAS):
                bodegas.setdefault(r["codigo"], []).append((nombre, float(r["e"])))
        # Con compras anteriores al período no es la primera vez que se trae
        previos = {r["codigo"] for r in en_lista(
            cursor, "SELECT DISTINCT codigo_producto AS codigo FROM transacciones_inventario WHERE codigo_producto IN ({IN}) "
                    "AND fecha < %s", codigos, (ultima - timedelta(days=DIAS_NUEVO),))}
    finally:
        cursor.close()
        conn.close()

    filas = []
    for x in lineas:
        donde = sorted(bodegas.get(x["codigo"], []), key=lambda b: -b[1])
        queda = sum(c for _, c in donde)
        dias = max((ultima - x["fecha"]).days, DIAS_RITMO_MIN)
        alcanza = queda / (x["vendido"] / dias)
        if queda > 0 and (x["pct"] < PCT_VENDIDO or alcanza >= DIAS_COBERTURA):
            continue
        filas.append({"codigo": x["codigo"], "descripcion": x["nombre"], "numero_parte": x["parte"], "marca": x["marca"],
                      "ingreso": x["fecha"], "ingresado": x["cantidad"], "vendido": x["vendido"], "clientes": x["clientes"],
                      "queda": queda, "bodegas": donde, "dias": max(round(alcanza), 1) if queda > 0 else 0,
                      "primera_vez": x["codigo"] not in previos})
    filas.sort(key=lambda x: (-x["vendido"], x["descripcion"]))
    from router.importacion_camino import pedidos_por_producto
    pedidos = pedidos_por_producto(filas)
    for x in filas:
        x["pedido"] = pedidos.get(x["codigo"])
    ocultos = 0
    if ocultar_pedidos:
        quedan = [x for x in filas if not (x["pedido"] and x["pedido"]["camino"] > 0)]
        ocultos, filas = len(filas) - len(quedan), quedan
    return filas[:limite], ocultos
