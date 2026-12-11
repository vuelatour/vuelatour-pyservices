"""La tabla genérica como LIBRO EN PANTALLA (11-dic-2026, `/pdf/tabla-libro`).

Pedido del cliente sobre el Balance de Air Shop: «falta la vista como en
excel como se ve en los otros balances». Su Excel lo arma el export genérico
`/pdf/tabla-xlsx` (hojas Resumen, Ventas, Gastos e Inventario), así que la
vista en pantalla sale del MISMO libro openpyxl (`construir_tabla`): lo que
se ve es lo que se descargaría. Aquí se congela esa paridad, que el .xlsx de
siempre no cambia y que la ruta nueva responde con el contrato de
`libro_json` (versión 1).
"""

from __future__ import annotations

import json
from io import BytesIO

from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app.config import get_settings
from app.main import app
from app.schemas.tabla import TablaLibroRequest, TablaXlsxRequest
from app.services.tabla_xlsx import construir_tabla, libro_tabla, render_tabla_xlsx

ARCHIVO = "balance-air-shop.xlsx"
HOJAS = ["Resumen", "Ventas", "Gastos", "Inventario"]
GENERADO = "2026-12-11T15:00:00.000Z"


def _payload_tienda() -> dict:
    """La forma REAL del payload que arma el API para el Balance de Air Shop
    (`tienda-balance.service.ts#balanceXlsx`): cuatro hojas, pesos y dólares
    en columnas aparte y celdas vacías (null) donde no hay dato."""
    columnas_resumen = [
        {"label": "Concepto"},
        {"label": "MXN", "tipo": "money"},
        {"label": "USD (aparte)", "tipo": "money"},
    ]
    return {
        "titulo": "Balance Air Shop",
        "subtitulo": "Todo el historial",
        "columnas": columnas_resumen,
        "filas": [],
        "hojas": [
            {
                "titulo": "Resumen",
                "subtitulo": "Air Shop · Todo el historial",
                "columnas": columnas_resumen,
                "filas": [
                    ["(+) Ventas a los aviones", 147616.03, 0],
                    ["(−) Costo de lo vendido", 118042.13, 0],
                    ["(=) Utilidad de ventas", 29573.9, 0],
                    ["(−) Gastos de la tienda", 0, None],
                    ["(=) RESULTADO", 29573.9, None],
                    ["", None, None],
                    ["Inventario a costo, hoy", 412300.55, 120.5],
                    ["Aviso: Hay 9 refacciones capturadas como gasto", None, None],
                ],
            },
            {
                "titulo": "Ventas",
                "subtitulo": "Lo que la tienda le cargó a cada avión",
                "columnas": [
                    {"label": "Fecha"},
                    {"label": "Avión"},
                    {"label": "Producto"},
                    {"label": "Cantidad", "tipo": "numero"},
                    {"label": "Monto", "tipo": "money"},
                    {"label": "Moneda"},
                    {"label": "En pesos", "tipo": "money"},
                ],
                "filas": [
                    ["26/11/2026", "XA-VGV", "Aceite 15W-50", 2, 890, "MXN", 890],
                    ["27/11/2026", "N990GG", "Filtro CH48110", None, 35.5, "USD", 648.12],
                ],
            },
            {
                "titulo": "Gastos",
                "subtitulo": "Lo que salió por la tienda",
                "columnas": [{"label": "Fecha"}, {"label": "Monto", "tipo": "money"}],
                "filas": [],
            },
            {
                "titulo": "Inventario",
                "subtitulo": "Existencia de hoy y movimiento del periodo",
                "columnas": [
                    {"label": "Producto"},
                    {"label": "Existencia", "tipo": "numero"},
                    {"label": "Valor a costo MXN", "tipo": "money"},
                ],
                "filas": [["Aceite 15W-50", 66, 24786.3], ["Filtro CH48110", 4, 2592.48]],
                "totales": ["TOTALES", 70, 27378.78],
            },
        ],
    }


def _sin_vacio(valor):
    """Un texto vacío («» del renglón en blanco del Resumen) se guarda en el
    .xlsx como celda SIN valor: para comparar, los dos son «nada»."""
    return None if valor == "" else valor


def _celda(hoja: dict, r: int, c: int) -> dict | None:
    return next((x for x in hoja["celdas"] if x["r"] == r and x["c"] == c), None)


def _hoja(libro: dict, nombre: str) -> dict:
    return next(h for h in libro["hojas"] if h["nombre"] == nombre)


# ---------------------------------------------------------------------------
# 1) Un solo armado: el .xlsx de siempre y el JSON salen del mismo libro.
# ---------------------------------------------------------------------------


def test_render_sigue_saliendo_de_construir_tabla() -> None:
    """`render_tabla_xlsx` = guardar `construir_tabla`: mismas hojas, mismos
    valores, formatos, combinadas, anchos y paneles que el libro en memoria."""
    req = TablaXlsxRequest.model_validate(_payload_tienda())
    en_memoria = construir_tabla(req)
    guardado = load_workbook(BytesIO(render_tabla_xlsx(req)))
    assert guardado.sheetnames == en_memoria.sheetnames == HOJAS
    for ws_m in en_memoria.worksheets:
        ws_g = guardado[ws_m.title]
        assert ws_g.freeze_panes == ws_m.freeze_panes
        assert sorted(str(r) for r in ws_g.merged_cells.ranges) == sorted(
            str(r) for r in ws_m.merged_cells.ranges
        )
        for fila in ws_m.iter_rows():
            for cell in fila:
                otra = ws_g[cell.coordinate]
                assert otra.value == _sin_vacio(cell.value), cell.coordinate
                assert otra.number_format == cell.number_format, cell.coordinate


def test_libro_json_es_el_mismo_libro_que_el_xlsx() -> None:
    """Regla de la vista en pantalla: lo que se ve es lo que se descargaría."""
    req = TablaXlsxRequest.model_validate(_payload_tienda())
    libro = libro_tabla(req, archivo=ARCHIVO, generado=GENERADO)
    wb = load_workbook(BytesIO(render_tabla_xlsx(req)))

    assert [h["nombre"] for h in libro["hojas"]] == wb.sheetnames
    celdas_comparadas = 0
    for hoja in libro["hojas"]:
        ws = wb[hoja["nombre"]]
        # Toda celda con valor del .xlsx viaja con ESE valor (y ninguna de más).
        con_valor = {
            (c.row, c.column): c.value
            for fila in ws.iter_rows()
            for c in fila
            if c.value is not None
        }
        en_json = {
            (x["r"], x["c"]): x["v"] for x in hoja["celdas"] if _sin_vacio(x["v"]) is not None
        }
        assert en_json == con_valor, hoja["nombre"]
        celdas_comparadas += len(con_valor)
        assert sorted(
            (m["r1"], m["c1"], m["r2"], m["c2"]) for m in hoja["combinadas"]
        ) == sorted(
            (rg.min_row, rg.min_col, rg.max_row, rg.max_col) for rg in ws.merged_cells.ranges
        )
        # Paneles inmovilizados bajo el encabezado, como en el Excel.
        fila_enc = ws[ws.freeze_panes].row - 1
        assert hoja["inmovilizar"] == {"filas": fila_enc, "columnas": 0}
    assert celdas_comparadas > 40
    # Serializable tal cual (FastAPI lo manda como JSON).
    json.dumps(libro)


# ---------------------------------------------------------------------------
# 2) Contrato de `libro_json`: raíz, textos «como Excel» y estilos.
# ---------------------------------------------------------------------------


def test_raiz_del_libro_y_metadatos() -> None:
    req = TablaXlsxRequest.model_validate(_payload_tienda())
    libro = libro_tabla(req, archivo=ARCHIVO, generado=GENERADO)
    # Las 8 llaves de siempre: una tabla no marca gastos ni lleva cierre.
    assert list(libro) == [
        "version",
        "titulo",
        "archivo",
        "generado",
        "ancho_columna_default",
        "alto_fila_default",
        "estilos",
        "hojas",
    ]
    assert libro["version"] == 1
    assert libro["titulo"] == "Balance Air Shop"
    assert libro["archivo"] == ARCHIVO and libro["generado"] == GENERADO
    # Sin `archivo` ni `generado` (otro caller): null, no un texto inventado.
    pelon = libro_tabla(req)
    assert pelon["archivo"] is None and pelon["generado"] is None


def test_dinero_con_el_texto_de_excel_y_vacios_sin_cero() -> None:
    libro = libro_tabla(TablaXlsxRequest.model_validate(_payload_tienda()))
    resumen = _hoja(libro, "Resumen")
    estilos = libro["estilos"]

    # Título fila 1, subtítulo fila 2, blanco fila 3, encabezado fila 4.
    assert _celda(resumen, 1, 1)["v"] == "Resumen"
    assert _celda(resumen, 2, 1)["v"] == "Air Shop · Todo el historial"
    encabezado = _celda(resumen, 4, 2)
    assert encabezado["v"] == "MXN"
    assert estilos[encabezado["s"]]["bg"] == "0F4C81" and estilos[encabezado["s"]]["b"] is True

    ventas = _celda(resumen, 5, 2)
    assert ventas["v"] == 147616.03 and ventas["t"] == "$147,616.03"
    assert estilos[ventas["s"]]["nf"] == '"$"#,##0.00'
    assert _celda(resumen, 9, 2)["t"] == "$29,573.90"
    # Un 0 REAL se ve «$0.00»; un null es celda vacía, jamás un cero inventado
    # (los dólares de «Gastos de la tienda» y del RESULTADO no existen).
    assert _celda(resumen, 8, 2)["t"] == "$0.00"
    for r in (8, 9):
        vacia = _celda(resumen, r, 3)
        assert vacia is None or (vacia["v"] is None and vacia["t"] == "")

    # Cantidad sin dato en una venta repartida: vacía; con dato, «2.00».
    hoja_ventas = _hoja(libro, "Ventas")
    assert _celda(hoja_ventas, 5, 4)["t"] == "2.00"
    sin_cantidad = _celda(hoja_ventas, 6, 4)
    assert sin_cantidad is None or sin_cantidad["t"] == ""
    assert _celda(hoja_ventas, 6, 7)["t"] == "$648.12"

    # Fila de totales en negrita con su relleno.
    inventario = _hoja(libro, "Inventario")
    total = _celda(inventario, 7, 3)
    assert total["v"] == 27378.78 and total["t"] == "$27,378.78"
    assert estilos[total["s"]]["b"] is True and estilos[total["s"]]["bg"] == "EEF2F7"

    # Una hoja sin filas (Gastos) trae solo título, subtítulo y encabezado.
    gastos = _hoja(libro, "Gastos")
    assert {x["r"] for x in gastos["celdas"]} == {1, 2, 4}
    # Ningún texto es una fórmula cruda.
    assert all(not str(x["t"]).startswith("=") for h in libro["hojas"] for x in h["celdas"])


def test_tabla_de_una_sola_hoja_tambien_se_ve() -> None:
    """Sin `hojas` (los demás exports del genérico) el libro trae su única hoja."""
    req = TablaXlsxRequest(
        titulo="Gastos por avión / categoría",
        columnas=[{"label": "Avión"}, {"label": "Total", "tipo": "money"}],
        filas=[["XA-VGV", 1500.5]],
        totales=["Totales", 1500.5],
    )
    libro = libro_tabla(req)
    # El nombre de la pestaña es el de Excel (sin «/»), el título el del payload.
    assert [h["nombre"] for h in libro["hojas"]] == ["Gastos por avión - categoría"]
    assert libro["titulo"] == "Gastos por avión / categoría"
    assert _celda(libro["hojas"][0], 4, 2)["t"] == "$1,500.50"


# ---------------------------------------------------------------------------
# 3) Rutas: la nueva responde el libro; la de siempre sigue bajando el .xlsx.
# ---------------------------------------------------------------------------

TOKEN = "secreto-de-prueba"
client = TestClient(app)


def test_rutas_tabla_libro_y_tabla_xlsx(monkeypatch, request) -> None:
    monkeypatch.setenv("INTERNAL_SHARED_TOKEN", TOKEN)
    get_settings.cache_clear()
    request.addfinalizer(get_settings.cache_clear)
    headers = {"X-Internal-Token": TOKEN}
    payload = _payload_tienda()

    res = client.post(
        "/pdf/tabla-libro",
        json={**payload, "archivo": ARCHIVO, "generado": GENERADO},
        headers=headers,
    )
    assert res.status_code == 200, res.text
    libro = res.json()
    assert libro["version"] == 1 and libro["archivo"] == ARCHIVO and libro["generado"] == GENERADO
    assert [h["nombre"] for h in libro["hojas"]] == HOJAS
    # El JSON de la ruta es el del servicio (nada se pierde en el camino).
    esperado = libro_tabla(
        TablaXlsxRequest.model_validate(payload), archivo=ARCHIVO, generado=GENERADO
    )
    assert libro == json.loads(json.dumps(esperado))

    # Sin `archivo` ni `generado` (aditivos): 200 y null.
    res = client.post("/pdf/tabla-libro", json=payload, headers=headers)
    assert res.status_code == 200, res.text
    assert res.json()["archivo"] is None

    # La descarga de siempre no cambia de forma y tolera las llaves nuevas
    # (un API que mande el MISMO payload a las dos rutas no recibe 422).
    res = client.post(
        "/pdf/tabla-xlsx",
        json={**payload, "archivo": ARCHIVO, "generado": GENERADO},
        headers=headers,
    )
    assert res.status_code == 200, res.text
    assert load_workbook(BytesIO(res.content)).sheetnames == HOJAS

    # Sin token, como toda ruta funcional.
    assert client.post("/pdf/tabla-libro", json=payload).status_code in (401, 403)


def test_esquema_del_libro_es_aditivo() -> None:
    req = TablaLibroRequest.model_validate(_payload_tienda())
    assert req.archivo is None and req.generado is None
    assert isinstance(req, TablaXlsxRequest)
