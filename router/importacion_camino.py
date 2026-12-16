"""Lo que ya está cotizado o viene en camino según los pedidos de importación (imp_pedidos / imp_pedido_detalle).

Se usa como nota en los productos por agotarse (Ventas por bodega, Próximos a agotarse y el Dashboard).
- Cotizado: pedidos en estado «Cotizando» (cantidad de la línea).
- En camino: Pedido, En producción, En tránsito y En aduana (pedido − recibido de la línea).
- Los recibidos y cancelados no cuentan.
Una línea sin código (producto nuevo que aún no está en el catálogo) se reconoce por número de parte + marca."""
import re

from utils.db import get_connection

EN_CAMINO = ("Pedido", "En producción", "En tránsito", "En aduana")
COTIZADO = "Cotizando"
AVANCE = {e: i for i, e in enumerate(("Cotizando",) + EN_CAMINO)}


def _clave(texto):
    return re.sub(r"[^0-9A-Z]", "", str(texto or "").upper())


def pedidos_por_producto(productos):
    """productos: lista de dicts con codigo, numero_parte y marca.
    Devuelve {codigo: {"camino": unid, "cotizado": unid, "estado": el más avanzado, "llega": fecha estimada más próxima,
    "ordenes": [texto por pedido], "nota": texto corto}} solo de los que tienen algo."""
    if not productos:
        return {}
    por_parte = {(_clave(p.get("numero_parte")), _clave(p.get("marca"))): p["codigo"] for p in productos if p.get("numero_parte")}
    codigos = {p["codigo"] for p in productos}
    estados = EN_CAMINO + (COTIZADO,)
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT d.codigo, d.numero_parte, d.marca, d.cantidad_pedida, d.cantidad_recibida, p.estado, p.orden_compra, "
                       "p.f_llegada_estimada FROM imp_pedido_detalle d JOIN imp_pedidos p ON p.id = d.pedido_id "
                       f"WHERE p.estado IN ({', '.join(['%s'] * len(estados))})", estados)
        lineas = cursor.fetchall()
    finally:
        cursor.close()
        conn.close()
    res = {}
    for l in lineas:
        cod = l["codigo"] if l["codigo"] in codigos else (None if l["codigo"] else por_parte.get((_clave(l["numero_parte"]), _clave(l["marca"]))))
        if not cod:
            continue
        pedida, recibida = float(l["cantidad_pedida"] or 0), float(l["cantidad_recibida"] or 0)
        cant = pedida if l["estado"] == COTIZADO else max(pedida - recibida, 0)
        if cant <= 0:
            continue
        r = res.setdefault(cod, {"camino": 0.0, "cotizado": 0.0, "estado": None, "llega": None, "ordenes": []})
        if l["estado"] == COTIZADO:
            r["cotizado"] += cant
        else:
            r["camino"] += cant
            if r["estado"] is None or AVANCE[l["estado"]] > AVANCE.get(r["estado"], -1):
                r["estado"] = l["estado"]
            if l["f_llegada_estimada"] and (r["llega"] is None or l["f_llegada_estimada"] < r["llega"]):
                r["llega"] = l["f_llegada_estimada"]
        llega = f", llega {l['f_llegada_estimada'].strftime('%d/%m/%Y')}" if l["f_llegada_estimada"] and l["estado"] != COTIZADO else ""
        r["ordenes"].append(f"OC {l['orden_compra'] or 's/n'}: {cant:,.0f} ({l['estado'].lower()}{llega})")
    for r in res.values():
        partes = []
        if r["camino"]:
            partes.append(f"En camino {r['camino']:,.0f} ({r['estado'].lower()}"
                          + (f", llega {r['llega'].strftime('%d/%m')}" if r["llega"] else "") + ")")
        if r["cotizado"]:
            partes.append(f"Cotizado {r['cotizado']:,.0f}")
        r["nota"] = " · ".join(partes)
    return res
