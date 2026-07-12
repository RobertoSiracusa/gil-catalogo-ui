# gil-catalogo-ui

App con UI para operar el catálogo del proveedor **GIL** (tornillería). Las operaciones de la UI
aún no están decididas; el stack tampoco (no hay framework scaffoldeado a propósito).

## Estado actual
Solo la **capa de datos determinista**: `catalogo.py` (parser + API de consulta del
`Lista de Precios Gil.xlsm`, hoja `Lista`, solo lectura) y su `selfcheck.py`. La UI viene después
y consumirá esta API por import directo.

> Fuente de verdad del parser: `AC/tools/catalogo-gil/catalogo.py` (lo mantiene el toolkit).
> Este proyecto lleva una copia vendored — si el selfcheck falla tras una lista nueva de GIL,
> re-sincronizar desde el toolkit.
>
> Fecha de la copia: **2026-07-12**.

## API disponible (`catalogo.py`)

```python
from catalogo import buscar, item, variantes, familias, resumen, CatalogError

items = buscar(medida="1/4", texto="HEX G2", solo_stock=True, limit=10)  # list[dict]
uno   = item("0301-060019-0")            # dict | None
vs    = variantes("0301-060019-0")       # {"codigo", "prefijo", "base", "variantes": [...]}
fams  = familias()                       # [{"familia", "items", "descripcion_ejemplo"}, ...]
meta  = resumen()                        # {"archivo", "modificado", "total_items", "familias", "por_unidad"}
```

- Funciones puras, cero I/O de consola; errores como `CatalogError`. Todo JSON-serializable.
- `buscar(...)`: filtros combinables — `codigo` exacto; `medida`/`texto`/`uso`/`equivalencia`
  substring case-insensitive; `familia` exacto (col OO); `solo_stock`; `limit`. Todas aceptan `file=`.
- **Sin cache**: cada llamada re-lee el `.xlsm` (el stock cambia entre versiones de la lista).
  Si la UI cachea, invalidar por `resumen()["modificado"]`.
- **SOLO LECTURA**: el `.xlsm` (con macros) se abre con `read_only=True, data_only=True` y jamás
  se escribe.

### Campos por ítem
Siempre presentes: `codigo`, `familia`, `descripcion`, `medida`, `acabado`, `tuerca_asignada`,
`uso`, `equivalencia`, `peso_kg`, `unidad` (UND/KILO/METRO/CAJA/BOLSA), `empaque`,
`und_x_kg_vzla`, `und_x_kg_usa`, `precio_x1000` (precio de 1000 unidades — único precio de venta),
`precio_unitario`, `stock_caracas`, `stock_victoria`, `stock_total`, `cant_bulto`,
`oferta` (None = sin descuento vigente).

**Precio según `unidad` — claves condicionales (aparecen solo cuando aplican):**
| unidad | comportamiento |
|--------|----------------|
| `UND` | `precio_unitario = precio_x1000/1000` (regla confirmada). |
| `KILO` con `Und x Kgs.` | `precio_unitario = None` + **`piezas_por_kilo`** (Vzla si existe, si no USA). |
| `KILO` sin `Und x Kgs.` | `precio_unitario = None` + **`precio_por_kilo`** (= x1000/1000) + **`precio_provisional: true`** — regla KILO EN REVISIÓN, no confirmada al 100%; la UI DEBE mostrar el aviso. |
| `METRO`/`CAJA`/`BOLSA` | `precio_unitario = None` + **`precio_pendiente: true`** — tratamiento sin definir; solo usar el `precio_x1000` crudo. |

## Resolución de ruta del catálogo
`catalogo.py` resuelve el archivo en este orden (al importar; `file=` overridea por llamada):
1. Env var `GIL_CATALOGO_FILE`, si está definida.
2. `data/Lista de Precios Gil.xlsm` (copia local en este proyecto), si existe.
3. Fallback: `/Users/robertosiracusa/Documents/AC/inputs/Lista de Precios Gil.xlsm` (el toolkit).

En `data/` va la copia local del `.xlsm` si no se quiere depender del toolkit (gitignored — es
data privada del proveedor).

## Selfcheck
```bash
pip install -r requirements.txt   # openpyxl>=3.1
python3 selfcheck.py
```
Valida el contrato (no valores de negocio): estructura del `.xlsm` (hoja `Lista`, 17 headers,
>1000 filas), API (`buscar`/`item`/`variantes`/`familias`/`resumen`) y las reglas de precio por
unidad en ítems reales. Si GIL cambia el formato, falla con mensaje útil.
