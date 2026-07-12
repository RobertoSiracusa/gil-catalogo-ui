#!/usr/bin/env python3
"""Selfcheck de la capa de datos: valida el CONTRATO del .xlsm de GIL y del API catalogo.py,
no valores de negocio (el archivo se actualiza seguido).

Copia adaptada (2026-07-12) del selfcheck del toolkit (AC/tools/catalogo-gil/selfcheck.py):
mismos checks de estructura, API y reglas de precio; sin los checks del CLI query.py
(este proyecto no lo vendorea) y con la resolución de ruta propia de este proyecto.

Fuente de verdad: únicamente la hoja 'Lista' (decisión del usuario, 2026-07-10).
Si el proveedor cambia el formato, esto falla con un mensaje útil (qué esperaba, qué encontró).
Corré:  python3 selfcheck.py
"""
import json
import os
import sys

import openpyxl

import catalogo as c


def fail(msg):
    print(f"SELFCHECK FAIL: {msg}", file=sys.stderr)
    sys.exit(1)


def check_estructura(path):
    """Contrato de estructura del .xlsm (headers, filas, cálculos base)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    if "Lista" not in wb.sheetnames:
        fail(f"falta la hoja 'Lista' (hojas presentes: {wb.sheetnames})")
    ws = wb["Lista"]

    # Headers esperados en las posiciones esperadas (fila 2 de Lista).
    header_row = None
    for r in ws.iter_rows(min_row=c.LISTA_HEADER_ROW, max_row=c.LISTA_HEADER_ROW, values_only=True):
        header_row = r
    expected = {
        c.COL["codigo"]: "Código",
        c.COL["descripcion"]: "Descripción",
        c.COL["oo"]: "OO",
        c.COL["medida"]: "Medida",
        c.COL["acabado"]: "Acabado",
        c.COL["und_x_kg_vzla"]: "Arandelas Und x Kgs. Vzla.",
        c.COL["und_x_kg_usa"]: "Arandelas Und x Kgs. USA",
        c.COL["equivalencia"]: "Equivalencia",
        c.COL["tuerca_asignada"]: "Tuerca Asignada",
        c.COL["uso"]: "Uso",
        c.COL["precio_x1000"]: "Precio US$ x 1000",
        c.COL["unidad"]: "Unidad",
        c.COL["empaque"]: "Empaque",
        c.COL["cant_bulto"]: "Cant. x Bulto",
        c.COL["stock_caracas"]: "Stock Caracas",
        c.COL["stock_victoria"]: "Stock Victoria",
        c.COL["oferta"]: "Oferta",
    }
    for idx, exp in expected.items():
        got = header_row[idx] if header_row and idx < len(header_row) else None
        if got != exp:
            fail(f"header Lista col {idx+1}: esperaba {exp!r}, encontró {got!r}")

    n = sum(
        1 for row in ws.iter_rows(min_row=c.LISTA_DATA_START, values_only=True)
        if c._norm(row[c.COL["codigo"]])
    )
    wb.close()
    if n <= 1000:
        fail(f"esperaba >1000 filas de datos en Lista, encontró {n}")
    return n


def check_api():
    """Contrato del API importable (catalogo.py)."""
    # familias() > 400 y con la forma esperada.
    fams = c.familias()
    if len(fams) <= 400:
        fail(f"familias(): esperaba >400 familias, encontró {len(fams)}")
    f0 = fams[0]
    for k in ("familia", "items", "descripcion_ejemplo"):
        if k not in f0:
            fail(f"familias(): falta la clave {k!r} en {f0}")

    # buscar() con un código real devuelve exactamente ese ítem, JSON-serializable.
    primero = c.buscar(limit=1)[0]
    cod = primero["codigo"]
    res = c.buscar(codigo=cod)
    if len(res) != 1 or res[0]["codigo"] != cod:
        fail(f"buscar(codigo={cod!r}): esperaba 1 ítem con ese código, obtuvo {len(res)}")
    try:
        json.dumps(res[0], ensure_ascii=False)
    except TypeError as e:
        fail(f"el ítem de buscar() no es JSON-serializable: {e}")
    if c.item(cod) is None:
        fail(f"item({cod!r}) devolvió None para un código existente")
    if c.item("XXXX-NO-EXISTE") is not None:
        fail("item() de un código inexistente debería devolver None")

    # variantes(): un ítem con hermanos (elegimos una familia con >=2 ítems del mismo prefijo).
    con_hermanos = None
    vistos = {}
    for it in c.buscar(limit=500):
        pref = it["codigo"][:c.VARIANTES_PREFIX_LEN]
        if pref in vistos:
            con_hermanos = vistos[pref]
            break
        vistos[pref] = it["codigo"]
    if con_hermanos is None:
        fail("no encontré ningún prefijo familia+diámetro con >=2 ítems en los primeros 500")
    v = c.variantes(con_hermanos)
    if v["base"] is None or v["base"]["codigo"] != con_hermanos:
        fail(f"variantes({con_hermanos!r}): base incorrecta: {v['base']}")
    if len(v["variantes"]) < 1:
        fail(f"variantes({con_hermanos!r}): esperaba >=1 hermano, obtuvo 0")
    if any(x["codigo"] == con_hermanos for x in v["variantes"]):
        fail("variantes() no debe incluir al propio ítem en la lista de hermanos")

    # resumen(): metadata coherente.
    r = c.resumen()
    for k in ("archivo", "modificado", "total_items", "familias", "por_unidad"):
        if k not in r:
            fail(f"resumen(): falta la clave {k!r}")
    if r["total_items"] <= 1000 or r["familias"] != len(fams):
        fail(f"resumen() inconsistente: {r['total_items']} ítems, {r['familias']} familias vs {len(fams)}")

    # Reglas de precio por unidad — en ítems reales.
    und = kilo_con = kilo_sin = otro = None
    for it in c._iter_items():
        u = it["unidad"]
        if u == "UND" and und is None and it["precio_x1000"] is not None:
            und = it
        elif u == "KILO":
            if "piezas_por_kilo" in it and kilo_con is None:
                kilo_con = it
            elif "precio_por_kilo" in it and kilo_sin is None:
                kilo_sin = it
        elif u not in ("UND", "KILO") and otro is None:
            otro = it
        if und and kilo_con and kilo_sin and otro:
            break

    if und is None:
        fail("no encontré ningún ítem UND con precio para validar la regla unitaria")
    esperado = round(und["precio_x1000"] / 1000, 6)
    if und["precio_unitario"] != esperado:
        fail(f"UND {und['codigo']}: precio_unitario esperaba {esperado}, obtuvo {und['precio_unitario']}")
    expected_total = (und["stock_caracas"] or 0) + (und["stock_victoria"] or 0)
    if und["stock_total"] != expected_total:
        fail(f"stock_total mal calculado para {und['codigo']}: esperaba {expected_total}")

    if kilo_con is not None:
        if kilo_con["precio_unitario"] is not None:
            fail(f"KILO {kilo_con['codigo']} con piezas_por_kilo: precio_unitario debe ser None")
        piezas = kilo_con["und_x_kg_vzla"] if kilo_con["und_x_kg_vzla"] is not None else kilo_con["und_x_kg_usa"]
        if kilo_con["piezas_por_kilo"] != piezas:
            fail(f"KILO {kilo_con['codigo']}: piezas_por_kilo no coincide con Und x Kgs")
    if kilo_sin is not None:
        if kilo_sin.get("precio_provisional") is not True:
            fail(f"KILO {kilo_sin['codigo']} sin Und x Kgs: falta el flag precio_provisional=True")
        esperado = round(kilo_sin["precio_x1000"] / 1000, 6) if kilo_sin["precio_x1000"] is not None else None
        if kilo_sin["precio_por_kilo"] != esperado:
            fail(f"KILO {kilo_sin['codigo']}: precio_por_kilo esperaba {esperado}")
    if otro is not None:
        if otro.get("precio_pendiente") is not True or otro["precio_unitario"] is not None:
            fail(f"{otro['unidad']} {otro['codigo']}: esperaba precio_unitario=None + precio_pendiente=True")

    kilos = [x for x in (kilo_con, kilo_sin) if x]
    return cod, len(fams), len(v["variantes"]), [k["codigo"] for k in kilos]


def main():
    path = c.DEFAULT_FILE
    if not os.path.exists(path):
        fail(
            f"no existe el catálogo en {path} — colocalo en data/, definí GIL_CATALOGO_FILE "
            f"o verificá el fallback del toolkit (ver README.md)"
        )

    n = check_estructura(path)
    cod, n_fams, n_vars, kilos = check_api()

    print(
        f"SELFCHECK OK — {n} ítems en Lista; estructura, API (buscar/item/variantes/"
        f"familias/resumen) y reglas de precio por unidad verificadas.\n"
        f"  archivo: {path}\n"
        f"  familias: {n_fams} | variantes de {cod[:c.VARIANTES_PREFIX_LEN]}*: {n_vars} "
        f"| ítems KILO validados: {kilos or 'ninguno en el archivo'}"
    )


if __name__ == "__main__":
    main()
