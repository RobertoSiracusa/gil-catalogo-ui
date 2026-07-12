#!/usr/bin/env python3
"""API determinista del catálogo GIL (Lista de Precios Gil.xlsm) — módulo importable.

Copia vendored (2026-07-12) de AC/tools/catalogo-gil/catalogo.py — fuente de verdad del parser.
ÚNICO cambio respecto del original: la resolución de la ruta del archivo (ver abajo).

Cero I/O de consola: funciones puras que reciben parámetros y devuelven list[dict]/dict
JSON-serializables. Pensado para que una UI (u otro programa) lo importe directo:

    from catalogo import buscar, item, variantes, familias, resumen

SOLO LECTURA: el archivo es .xlsm con macros y es input del usuario. Se abre SIEMPRE con
openpyxl(read_only=True, data_only=True). Este módulo JAMÁS escribe ni guarda el archivo.

Resolución de la ruta del catálogo (en orden, se usa la primera que aplica):
1. Env var GIL_CATALOGO_FILE, si está definida.
2. data/Lista de Precios Gil.xlsm relativa a este proyecto, si el archivo existe.
3. Fallback: la ruta del toolkit WAT
   /Users/robertosiracusa/Documents/AC/inputs/Lista de Precios Gil.xlsm
Se resuelve al importar el módulo; todas las funciones aceptan file= para override puntual.

Fuente de verdad (confirmada por el usuario, 2026-07-10): ÚNICAMENTE la hoja 'Lista'.
Cada llamada re-lee el archivo (sin cache): el stock cambia entre versiones de la lista
y nunca hay que servir datos viejos.

Reglas de precio por unidad de venta (usuario, 2026-07-12):
- UND   → precio_unitario = precio_x1000 / 1000 (confirmada).
- KILO  → si 'Arandelas Und x Kgs.' tiene valor: se expone piezas_por_kilo.
          Si no: precio_por_kilo = precio_x1000/1000 + flag precio_provisional=True
          (regla NO confirmada al 100% — está en revisión; el flag lo grita).
- METRO/CAJA/BOLSA → precio_unitario = None + flag precio_pendiente=True
          (tratamiento sin definir; solo se da el precio_x1000 crudo).
Los campos piezas_por_kilo / precio_por_kilo / precio_provisional / precio_pendiente
aparecen SOLO cuando aplican (claves condicionales).
"""
import datetime
import os

import openpyxl

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
TOOLKIT_FILE = "/Users/robertosiracusa/Documents/AC/inputs/Lista de Precios Gil.xlsm"


def _resolve_default_file():
    """Cadena de resolución documentada en el docstring del módulo."""
    env = os.environ.get("GIL_CATALOGO_FILE")
    if env:
        return env
    local = os.path.join(PROJECT_ROOT, "data", "Lista de Precios Gil.xlsm")
    if os.path.exists(local):
        return local
    return TOOLKIT_FILE


DEFAULT_FILE = _resolve_default_file()

# Hoja 'Lista': header en fila 2, datos desde fila 3.
LISTA_HEADER_ROW = 2
LISTA_DATA_START = 3
COL = {
    "codigo": 0,           # Código
    "descripcion": 1,      # Descripción
    "oo": 2,               # OO (familia, 4 dígitos = prefijo del código)
    "medida": 3,           # Medida
    "acabado": 4,          # Acabado
    "und_x_kg_vzla": 5,    # Arandelas Und x Kgs. Vzla.
    "und_x_kg_usa": 6,     # Arandelas Und x Kgs. USA
    "equivalencia": 7,     # Equivalencia (números de parte OEM)
    "tuerca_asignada": 8,  # Tuerca Asignada
    "uso": 9,              # Uso (aplicación vehicular)
    "peso_kg": 10,         # Peso Kg. c/u
    "precio_x1000": 11,    # Precio US$ x 1000
    "unidad": 12,          # Unidad (UND/KILO/METRO/CAJA/BOLSA)
    "empaque": 13,         # Empaque
    "cant_bulto": 14,      # Cant. x Bulto
    "stock_caracas": 15,   # Stock Caracas
    "stock_victoria": 16,  # Stock Victoria
    "oferta": 17,          # Oferta (descuento vigente si tiene valor)
}

# Código GIL: FFFF-DDDLLL-A (familia 4 + diámetro 3 + largo mm 3 + acabado).
# Verificado 2026-07-12: los 8110 códigos cumplen el patrón 4-6-1 y el diámetro son
# SIEMPRE los primeros 3 dígitos del segmento medio (ej. 060 = 1/4", 040 = M4).
# "Mismo producto, otro largo/acabado" = mismo prefijo familia+diámetro = codigo[:8].
VARIANTES_PREFIX_LEN = 8  # "FFFF-DDD"


class CatalogError(Exception):
    """Error de negocio con mensaje claro para el consumidor."""


def _norm(v):
    """Normaliza a str stripeado; None -> ''."""
    if v is None:
        return ""
    return str(v).strip()


def _cell(row, key):
    """Valor crudo de la columna `key`; None si la fila viene corta."""
    idx = COL[key]
    return row[idx] if idx < len(row) else None


def _row_to_item(row):
    """Fila de 'Lista' -> dict JSON-serializable con las reglas de precio por unidad."""
    codigo = _norm(_cell(row, "codigo"))
    precio_x1000 = _cell(row, "precio_x1000")
    try:
        base = round(precio_x1000 / 1000, 6) if precio_x1000 is not None else None
    except TypeError:
        base = None

    stock_caracas = _cell(row, "stock_caracas")
    stock_victoria = _cell(row, "stock_victoria")
    try:
        stock_total = (stock_caracas or 0) + (stock_victoria or 0)
    except TypeError:
        stock_total = None

    oferta = _cell(row, "oferta")
    # 0, None o '' = sin oferta vigente.
    if oferta in (0, "0", "", None):
        oferta = None

    unidad = _norm(_cell(row, "unidad")).upper() or None
    und_x_kg_vzla = _cell(row, "und_x_kg_vzla")
    und_x_kg_usa = _cell(row, "und_x_kg_usa")

    item = {
        "codigo": codigo,
        "familia": _norm(_cell(row, "oo")),
        "descripcion": _norm(_cell(row, "descripcion")),
        "medida": _norm(_cell(row, "medida")),
        "acabado": _norm(_cell(row, "acabado")),
        "tuerca_asignada": _norm(_cell(row, "tuerca_asignada")) or None,
        "uso": _norm(_cell(row, "uso")) or None,
        "equivalencia": _norm(_cell(row, "equivalencia")) or None,
        "peso_kg": _cell(row, "peso_kg"),
        "unidad": unidad,
        "empaque": _norm(_cell(row, "empaque")) or None,
        "und_x_kg_vzla": und_x_kg_vzla,
        "und_x_kg_usa": und_x_kg_usa,
        "precio_x1000": precio_x1000,   # precio de 1000 unidades — único precio de venta
        "precio_unitario": None,
        "stock_caracas": stock_caracas,
        "stock_victoria": stock_victoria,
        "stock_total": stock_total,
        "cant_bulto": _cell(row, "cant_bulto"),
        "oferta": oferta,
    }

    # Reglas de precio por unidad de venta (ver docstring del módulo).
    if unidad == "UND":
        item["precio_unitario"] = base
    elif unidad == "KILO":
        piezas = und_x_kg_vzla if und_x_kg_vzla is not None else und_x_kg_usa
        if piezas is not None:
            item["piezas_por_kilo"] = piezas
        else:
            item["precio_por_kilo"] = base
            item["precio_provisional"] = True  # regla x1000/1000 por kilo EN REVISIÓN
    else:  # METRO, CAJA, BOLSA o unidad desconocida: tratamiento sin definir
        item["precio_pendiente"] = True

    return item


def _iter_items(file=None):
    """Carga/parseo único de la hoja 'Lista'. Genera un dict por ítem (filas con código)."""
    path = file or DEFAULT_FILE
    if not os.path.exists(path):
        raise CatalogError(
            f"No se encontró el catálogo GIL en:\n  {path}\n"
            f"Colocá el archivo en data/, definí GIL_CATALOGO_FILE o pasá otra ruta (file=)."
        )
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if "Lista" not in wb.sheetnames:
            raise CatalogError("El catálogo no tiene la hoja 'Lista' esperada (formato GIL cambió).")
        ws = wb["Lista"]
        for row in ws.iter_rows(min_row=LISTA_DATA_START, values_only=True):
            if _norm(_cell(row, "codigo")) == "":
                continue
            yield _row_to_item(row)
    finally:
        wb.close()


def buscar(codigo=None, medida=None, texto=None, familia=None, uso=None,
           equivalencia=None, solo_stock=False, limit=None, file=None):
    """Búsqueda con filtros combinables. Devuelve list[dict].

    - codigo: match EXACTO por código.
    - medida: substring case-insensitive en Medida.
    - texto: substring case-insensitive en Descripción + Acabado.
    - familia: match exacto contra col OO (= prefijo de 4 dígitos del código).
    - uso: substring case-insensitive en Uso.
    - equivalencia: substring case-insensitive en Equivalencia.
    - solo_stock: solo ítems con stock_total > 0.
    - limit: máximo de resultados (None = sin tope).
    Sin filtros devuelve el catálogo completo (respetando limit).
    """
    cod = codigo.strip() if codigo else None
    m = medida.lower() if medida else None
    t = texto.lower() if texto else None
    fam = familia.strip() if familia else None
    u = uso.lower() if uso else None
    e = equivalencia.lower() if equivalencia else None

    results = []
    for it in _iter_items(file):
        if cod and it["codigo"] != cod:
            continue
        if fam and it["familia"] != fam:
            continue
        if m and m not in it["medida"].lower():
            continue
        if t and t not in (it["descripcion"] + " " + it["acabado"]).lower():
            continue
        if u and u not in (it["uso"] or "").lower():
            continue
        if e and e not in (it["equivalencia"] or "").lower():
            continue
        if solo_stock and not ((it["stock_total"] or 0) > 0):
            continue
        results.append(it)
        if limit is not None and len(results) >= limit:
            break
    return results


def item(codigo, file=None):
    """Un ítem por código exacto, o None si no existe."""
    res = buscar(codigo=codigo, limit=1, file=file)
    return res[0] if res else None


def familias(file=None):
    """Las familias (col OO) con conteo de ítems y una descripción de ejemplo.

    Devuelve list[dict] ordenada por código de familia:
    [{"familia": "0301", "items": 123, "descripcion_ejemplo": "TOR HEX G2 UNC"}, ...]
    """
    acc = {}
    for it in _iter_items(file):
        f = it["familia"]
        if not f:
            continue
        if f not in acc:
            acc[f] = {"familia": f, "items": 0, "descripcion_ejemplo": it["descripcion"]}
        acc[f]["items"] += 1
    return sorted(acc.values(), key=lambda d: d["familia"])


def variantes(codigo, file=None):
    """Variantes de un producto: ítems con el mismo prefijo familia+diámetro (codigo[:8]).

    Devuelve {"codigo", "prefijo", "base" (dict del ítem pedido o None),
    "variantes" (list[dict] de hermanos — otros largos/acabados — con su stock)}.
    """
    cod = codigo.strip()
    prefijo = cod[:VARIANTES_PREFIX_LEN]
    base = None
    hermanos = []
    for it in _iter_items(file):
        if it["codigo"] == cod:
            base = it
        elif it["codigo"].startswith(prefijo):
            hermanos.append(it)
    return {"codigo": cod, "prefijo": prefijo, "base": base, "variantes": hermanos}


def resumen(file=None):
    """Metadata del catálogo: total de ítems, familias, fecha de modificación, conteo por unidad."""
    path = file or DEFAULT_FILE
    total = 0
    fams = set()
    por_unidad = {}
    for it in _iter_items(file):
        total += 1
        if it["familia"]:
            fams.add(it["familia"])
        u = it["unidad"] or "(sin unidad)"
        por_unidad[u] = por_unidad.get(u, 0) + 1
    modificado = datetime.datetime.fromtimestamp(os.path.getmtime(path)).isoformat(timespec="seconds")
    return {
        "archivo": path,
        "modificado": modificado,
        "total_items": total,
        "familias": len(fams),
        "por_unidad": por_unidad,
    }


if __name__ == "__main__":
    # Smoke mínimo (el contrato completo vive en selfcheck.py).
    r = resumen()
    assert r["total_items"] > 1000, r
    assert r["familias"] > 400, r
    primeros = buscar(limit=1)
    assert primeros and primeros[0]["codigo"], primeros
    print(f"catalogo.py OK — {r['total_items']} ítems, {r['familias']} familias, "
          f"modificado {r['modificado']}")
