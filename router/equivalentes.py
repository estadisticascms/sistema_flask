"""Equivalentes dentro del catálogo: qué otros códigos nuestros son el mismo repuesto, según el campo Equivalencias.

Dos productos son equivalentes si el número de parte de uno aparece en las Equivalencias del otro (en cualquier sentido)
o si tienen el mismo número de parte. Equivalencias es texto libre y un mismo número puede ser de repuestos distintos
(A113 es un filtro y también una correa), por eso además la descripción de ambos debe tener en común el tipo de repuesto."""
import re
from collections import defaultdict

from utils.db import get_connection

NO_SIRVEN = re.compile(r"REUSAR|NO USAR|DUPLICAD|NO UTILIZAR")
SINONIMOS = {"BALIN": "RODAM", "COJIN": "RODAM", "ROLIN": "RODAM", "FAJA": "CORRE", "BANDA": "CORRE", "TERMI": "ROTUL",
             "BUJE": "BUSHI", "ZAPAT": "FRICC", "FOCO": "BOMBI", "AMORT": "SHOCK", "MANIT": "MANOP"}
# Palabras que no dicen qué repuesto es (se comparan por sus primeras 5 letras)
VACIAS = {p[:5] for p in ("PARA CON SIN DEL TRAS LOS LAS UNA TIPO STD KIT JUEGO JGO UNIDAD UNID PAR REP REPARACION REPUESTO SOLO SOLAMENTE COMPLETO "
                          "COMPLETA DELANTERO DELANTERA TRASERO TRASERA IZQUIERDO IZQUIERDA DERECHO DERECHA SUPERIOR INFERIOR INTERIOR EXTERIOR "
                          "INTERNO EXTERNO NEGRO ROJO AZUL BLANCO METALICO METALICA HULE PLASTICO ACERO DOBLE SENCILLO SENCILLA CARRIL CARRILES "
                          "RUEDA CAJA MOTOR FRONTAL LADO DIENTES FULLER MACK VOLVO INTER INTERNATIONAL FREIGHTLINER KENWORTH TOYOTA NISSAN ISUZU "
                          "HYUNDAI KIA MITSUBISHI MERCEDES CUMMINS CATERPILLAR DETROIT EATON MERITOR BENDIX").split()}


def limpio(texto):
    return re.sub(r"[^A-Z0-9]", "", (texto or "").upper())


def es_numero_parte(t):
    return len(t) >= 4 and any(ch.isdigit() for ch in t)


def numeros(equivalencias):
    """Números de parte escritos en Equivalencias, sin guiones ni espacios («VKHB 2068/33210-Q» -> VKHB2068, 33210Q)."""
    salida = set()
    for parte in re.split(r"[/,;|\n]+", (equivalencias or "").upper()):
        if "TRABAJA CON" in parte:                 # no es equivalente: es la pieza con la que hace juego
            continue
        salida.add(limpio(parte))
        salida.update(limpio(p) for p in parte.split())
    return {t for t in salida if es_numero_parte(t)}


def tipo_repuesto(nombre):
    palabras = {p[:5] for p in re.findall(r"[A-ZÑ]{3,}", (nombre or "").upper())}
    return {SINONIMOS.get(p, p) for p in palabras - VACIAS}


def es_cono_o_cuna(nombre):
    """"cono" o "cuna" si el producto es solo una de las dos piezas (van juntas, no se sustituyen)."""
    n = (nombre or "").upper()
    cono, cuna = "CONO" in n, "CUNA" in n
    return "cono" if cono and not cuna else "cuna" if cuna and not cono else None


def equivalentes_catalogo(tc):
    """{código: [(código equivalente, marca, Precio 1 en C$ o None), …]}, del precio menor al mayor (sin precio al final)."""
    conn = get_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT `Codigo Producto`, `Numero Parte`, Marca, Equivalencias, Nombre, Moneda, `Precio 1` FROM catalogo_productos")
        productos = {str(r[0]).strip(): r for r in cursor.fetchall() if r[0] and not NO_SIRVEN.search((r[4] or "").upper())}
    finally:
        cursor.close()
        conn.close()
    por_parte = defaultdict(set)
    for codigo, r in productos.items():
        n = limpio(r[1])
        if es_numero_parte(n):
            por_parte[n].add(codigo)
    tipos = {codigo: tipo_repuesto(r[4]) for codigo, r in productos.items()}
    pares = set()
    for codigo, r in productos.items():
        for n in numeros(r[3]) | {limpio(r[1])}:
            for otro in por_parte.get(n, ()):
                if otro == codigo or not tipos[codigo] & tipos[otro]:
                    continue
                a, b = es_cono_o_cuna(r[4]), es_cono_o_cuna(productos[otro][4])
                if a and b and a != b:
                    continue
                pares.update(((codigo, otro), (otro, codigo)))
    salida = defaultdict(list)
    for codigo, otro in pares:
        r = productos[otro]
        precio = float(r[6] or 0) * (1.0 if (r[5] or "U$") == "C$" else tc)
        salida[codigo].append((otro, (r[2] or "").strip() or "Sin marca", precio or None))
    for lista in salida.values():
        lista.sort(key=lambda e: (e[2] is None, e[2] or 0, e[0]))
    return dict(salida)


def texto_equivalentes(lista):
    """«COM123 SKF-GENA: 500.12 · COM456 PFI: 320.00»"""
    return " · ".join(f"{codigo} {marca}: {f'{precio:,.2f}' if precio else 'sin precio'}" for codigo, marca, precio in lista or [])
