"""Balance general: la tienda (Air Shop) lleva su propio balance
(10-dic-2026). Pedido del cliente: llevar la tienda de refacciones «como si
fuera otra empresa».

El API deja de mandar `inventario` en el Balance general y manda la bandera
ADITIVA `empresa.tienda_aparte: true` (con `resultado_*` ya sin la tienda).
Con ella el bloque «VUELATOUR (empresa)» de la hoja 'balance' —en dólares y en
pesos— no pinta la fila de la utilidad de la tienda (ni deja el renglón
vacío), el RESULTADO va sin ese término y el pie abre con la nota que lo dice;
el libro trae la hoja de respaldo 'refacciones' (sin las columnas de costo /
venta / ganancia, que ya no viajan) en lugar de 'inventario', y ni el pie fijo
del bloque ni el RESUMEN nombran la tienda.

Sin la bandera (ausente, false, null o cualquier cosa que no sea un `true`
JSON) el libro es el de siempre, byte a byte.
"""

from __future__ import annotations

import copy
from io import BytesIO

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app.config import get_settings
from app.main import app
from app.schemas.reportes import (
    BalanceAvionRequest,
    BalanceEmpresaBloque,
    BalanceGeneralRequest,
)
from app.services import xlsx_formulas
from app.services.balance_avion_xlsx import (
    _EMPRESA_EXTERNOS,
    _EMPRESA_OTROS,
    _EMPRESA_PARTICIPACION,
    _EMPRESA_RESULTADO,
    _EMPRESA_TIENDA,
    _EMPRESA_TITULO,
    _FRASE_TIENDA_PIE_EMPRESA,
    _NOTA_BALANCE_PESOS,
    _NOTA_BLOQUE_EMPRESA,
    _NOTA_EMPRESA_BASE,
    _NOTA_EMPRESA_TIENDA_APARTE,
    _NOTA_REFACCIONES,
    _NOTA_REFACCIONES_GENERAL,
    _PREFIJO_NOTA_EMPRESA_USD,
    _RESUMEN_BLOQUE_EMPRESA,
    _RESUMEN_BLOQUE_EMPRESA_TIENDA_APARTE,
    _RESUMEN_HOJA_REFACCIONES_TIENDA_APARTE,
    _etiqueta_pesos,
    libro_balance_general,
    render_balance_general_xlsx,
)
from tests import _pesos_payloads as pp
from tests import test_balance_empresa_externos as tx
from tests import test_balance_empresa_vuelatour as te
from tests import test_balance_inventario_xlsx as ti
from tests._evaluador_formulas import verificar_libro

_TIENDA_PESOS = _etiqueta_pesos(_EMPRESA_TIENDA)

# ---------------------------------------------------------------------------
# Payloads. `aparte` = como lo manda el API con la tienda aparte: sin
# `inventario`, el bloque `empresa` con la bandera y su RESULTADO sin la
# tienda (los espejos del API de los tests del bloque ya lo calculan así
# cuando el payload no trae `inventario`).
# ---------------------------------------------------------------------------


def _usd(*, aparte: bool) -> dict:
    """Balance general en dólares (el de `test_balance_empresa_vuelatour`)."""
    p = te._payload(inventario=not aparte)
    if aparte:
        assert p["empresa"]["tienda_utilidad_usd"] is None
        p["empresa"]["tienda_aparte"] = True
    return p


def _pesos(*, aparte: bool) -> dict:
    """Balance general en pesos de forma real (`_pesos_payloads.general`)."""
    p = pp.general("mensual")
    if aparte:
        p.pop("inventario")
        p["empresa"] = te._empresa_api(p)
        p = pp.con_empresa_mxn(p)
        assert p["empresa"]["tienda_utilidad_mxn"] is None
        p["empresa"]["tienda_aparte"] = True
    return p


_LIBROS = {"usd": _usd, "pesos": _pesos}


def _sin_nota(p: dict) -> dict:
    """El payload sin la `nota` del API: el bloque pinta su pie fijo."""
    p["empresa"]["nota"] = None
    return p


def _render(p: dict) -> bytes:
    return render_balance_general_xlsx(BalanceGeneralRequest.model_validate(p))


def _fila(ws, texto: str) -> int | None:
    filas = [c.row for c in ws["A"] if c.value == texto]
    assert len(filas) <= 1, (texto, filas)
    return filas[0] if filas else None


def _fila_que_empieza(ws, prefijo: str) -> int:
    return next(c.row for c in ws["A"] if isinstance(c.value, str) and c.value.startswith(prefijo))


def _bloque(ws, *, pesos: bool) -> dict[str, int | None]:
    """Fila de cada renglón del bloque «VUELATOUR (empresa)» (None = no está)."""
    moneda = "MXN" if pesos else "USD"

    def rotulo(texto: str) -> str:
        return _etiqueta_pesos(texto) if pesos else texto

    return {
        "titulo": _fila(ws, _EMPRESA_TITULO),
        "part": _fila(ws, rotulo(_EMPRESA_PARTICIPACION)),
        "ing": _fila_que_empieza(ws, f"(+) INGRESOS PROPIOS {moneda} ("),
        "pag": _fila_que_empieza(ws, f"(−) EGRESOS PROPIOS {moneda} ("),
        "otros": _fila(ws, rotulo(_EMPRESA_OTROS)),
        "tienda": _fila(ws, rotulo(_EMPRESA_TIENDA)),
        "ext": _fila(ws, rotulo(_EMPRESA_EXTERNOS)),
        "res": _fila(ws, rotulo(_EMPRESA_RESULTADO)),
    }


def _textos(ws) -> list[str]:
    return [c.value for fila in ws.iter_rows() for c in fila if isinstance(c.value, str)]


def _textos_y_notas_desde(ws, desde: int) -> list[str]:
    """Todo lo que se lee de la fila `desde` hacia abajo: celdas de texto y
    notas de celda."""
    out: list[str] = []
    for fila in ws.iter_rows(min_row=desde):
        for c in fila:
            if isinstance(c.value, str):
                out.append(c.value)
            if c.comment is not None:
                out.append(c.comment.text)
    return out


@pytest.fixture
def registros(monkeypatch) -> list[xlsx_formulas.RegistroFormulas]:
    """Registro de fórmulas de cada libro que se cierra (cuáles volvieron a
    valor): una fórmula degradada deja el mismo número en la celda."""
    capturados: list[xlsx_formulas.RegistroFormulas] = []
    original = xlsx_formulas.finalizar

    def espia(wb):
        cache = original(wb)
        capturados.append(xlsx_formulas.registro(wb))
        return cache

    monkeypatch.setattr(xlsx_formulas, "finalizar", espia)
    return capturados


# ---------------------------------------------------------------------------
# 1) Esquema: aditivo, al final, liberal.
# ---------------------------------------------------------------------------


def test_esquema_aditivo_al_final_y_liberal() -> None:
    assert list(BalanceEmpresaBloque.model_fields)[-1] == "tienda_aparte"
    assert BalanceEmpresaBloque.model_validate({}).tienda_aparte is False
    assert BalanceEmpresaBloque.model_validate({"tienda_aparte": True}).tienda_aparte is True
    # Solo un `true` JSON la enciende: jamás un 422 por una bandera.
    for valor in (False, None, "true", 1, 0, "", {}):
        assert BalanceEmpresaBloque.model_validate({"tienda_aparte": valor}).tienda_aparte is False


# ---------------------------------------------------------------------------
# 2) Sin la bandera: el libro de hoy, byte a byte.
# ---------------------------------------------------------------------------

# Huellas de layout (`te._firma_libro`: valores o fórmulas, formatos, fuentes,
# rellenos, notas, merges, anchos y altos de TODAS las hojas) calculadas con el
# código ANTERIOR a la bandera (HEAD abc8a03) sobre estos mismos payloads. Con
# ese código y con este se compararon además los .xlsx miembro a miembro (todo
# salvo docProps/core.xml) y la vista en pantalla: idénticos. Si una cambia, un
# API que no manda la bandera ya no ve su libro de siempre.
_FIRMAS_SIN_BANDERA = {
    "usd": (
        lambda: _usd(aparte=False),
        "700406d4f8638acf48dba2aceaa57da6c88e476eb09881e447887e8daf8dd3b1",
    ),
    "usd sin nota del API (pie fijo)": (
        lambda: _sin_nota(_usd(aparte=False)),
        "24f14dfc042a7fee38a6b98a38afec28d614d0ecaf03b7e1eaa50d96e427cba7",
    ),
    "usd sin inventario (hoja refacciones de respaldo)": (
        lambda: te._payload(inventario=False),
        "9256603ba3851330996f6769ac53b1125785286b1e9eceb4b60ee27f0894c412",
    ),
    "pesos": (
        lambda: _pesos(aparte=False),
        "9cd0c953f6b2f09e0087c4a98d040e1bb84e61f630eb3ae9cbc7220a1232aa60",
    ),
}


@pytest.mark.parametrize("caso", list(_FIRMAS_SIN_BANDERA))
def test_sin_bandera_el_libro_es_el_de_antes(caso: str) -> None:
    armar, firma = _FIRMAS_SIN_BANDERA[caso]
    assert te._firma_libro(_render(armar())) == firma


@pytest.mark.parametrize("libro", list(_LIBROS))
def test_bandera_apagada_no_cambia_un_byte(libro: str) -> None:
    """`tienda_aparte` en false, en null o en algo que no es un `true` JSON da
    el MISMO .xlsx que el payload sin el campo."""
    sin_campo = _LIBROS[libro](aparte=False)
    assert "tienda_aparte" not in sin_campo["empresa"]
    base = te._miembros(_render(sin_campo))
    for valor in (False, None, "true"):
        p = copy.deepcopy(sin_campo)
        p["empresa"]["tienda_aparte"] = valor
        assert te._miembros(_render(p)) == base, valor


def test_sin_bandera_la_fila_y_el_termino_de_la_tienda_siguen_usd() -> None:
    p = _usd(aparte=False)
    wb = load_workbook(BytesIO(_render(p)))
    ws = wb["balance"]
    b = _bloque(ws, pesos=False)
    assert b["tienda"] == b["otros"] + 1 and b["res"] == b["tienda"] + 1
    assert ws[f"B{b['tienda']}"].value == p["empresa"]["tienda_utilidad_usd"]
    assert ws[f"B{b['res']}"].value == (
        f"=ROUND(B{b['part']}+B{b['ing']}-B{b['pag']}-B{b['otros']}+B{b['tienda']},2)"
    )
    assert _NOTA_EMPRESA_TIENDA_APARTE not in _textos(ws)
    resumen = _textos(wb["RESUMEN flota"])
    assert _RESUMEN_BLOQUE_EMPRESA in resumen
    assert _RESUMEN_BLOQUE_EMPRESA_TIENDA_APARTE not in resumen
    assert "inventario" in wb.sheetnames and "refacciones" not in wb.sheetnames


def test_sin_bandera_la_fila_y_el_termino_de_la_tienda_siguen_pesos() -> None:
    p = _pesos(aparte=False)
    ws = load_workbook(BytesIO(_render(p)))["balance"]
    b = _bloque(ws, pesos=True)
    assert b["tienda"] == b["otros"] + 1 and b["res"] == b["tienda"] + 1
    assert ws[f"B{b['tienda']}"].value == p["empresa"]["tienda_utilidad_mxn"]
    for letra in "BC":
        assert ws[f"{letra}{b['res']}"].value == (
            f"=ROUND({letra}{b['part']}+{letra}{b['ing']}-{letra}{b['pag']}"
            f"-{letra}{b['otros']}+{letra}{b['tienda']},2)"
        )
    assert _NOTA_EMPRESA_TIENDA_APARTE not in _textos(ws)


# ---------------------------------------------------------------------------
# 3) Con la bandera: sin la fila de la tienda, el RESULTADO sin su término y
#    la nota bajo el RESULTADO. En dólares y en pesos.
# ---------------------------------------------------------------------------


def test_con_bandera_bloque_en_dolares_sin_tienda(registros) -> None:
    p = _usd(aparte=True)
    emp = p["empresa"]
    data = _render(p)
    wb = load_workbook(BytesIO(data))
    wv = load_workbook(BytesIO(data), data_only=True)
    ws, wsv = wb["balance"], wv["balance"]
    b = _bloque(ws, pesos=False)

    # La etiqueta de la tienda no existe en la hoja y no quedó renglón vacío:
    # el RESULTADO va pegado a OTROS GASTOS.
    assert b["tienda"] is None
    assert _EMPRESA_TIENDA not in _textos(ws)
    assert b["res"] == b["otros"] + 1

    # RESULTADO sin el término de la tienda, con el número del API.
    assert ws[f"B{b['res']}"].value == (
        f"=ROUND(B{b['part']}+B{b['ing']}-B{b['pag']}-B{b['otros']},2)"
    )
    assert wsv[f"B{b['res']}"].value == emp["resultado_usd"]
    assert emp["resultado_usd"] == te.r2(
        emp["participacion_usd"]
        + emp["ingresos_propios_usd"]
        - emp["pagos_vendedor_usd"]
        - emp["otros_gastos_empresa_usd"]
    )
    # Ninguna fórmula del bloque se degradó a valor y el evaluador
    # independiente reproduce el RESULTADO.
    assert not any(te._formulas_balance(registros[-1], b["titulo"]).values())
    assert f"B{b['res']}" in te._verificadas_del_bloque(data, b["titulo"])

    # Pie: PRIMERO la nota de la tienda (el renglón que dejó su fila); debajo,
    # el pie de siempre en su orden.
    assert ws[f"A{b['res'] + 1}"].value is None
    assert ws[f"A{b['res'] + 2}"].value == _NOTA_EMPRESA_TIENDA_APARTE
    assert ws[f"A{b['res'] + 3}"].value == emp["nota"]
    assert ws[f"A{b['res'] + 4}"].value == _NOTA_EMPRESA_BASE
    assert ws[f"A{b['res'] + 5}"].value is None
    nota = ws[f"A{b['res'] + 2}"]
    assert nota.font.i and nota.alignment.wrap_text
    assert f"A{b['res'] + 2}:C{b['res'] + 2}" in {str(r) for r in ws.merged_cells.ranges}

    # Fuera de esa nota, nada del bloque (celdas ni notas de celda) nombra la
    # tienda ni la hoja 'inventario'.
    resto = [t for t in _textos_y_notas_desde(ws, b["titulo"]) if t != _NOTA_EMPRESA_TIENDA_APARTE]
    assert not any("tienda" in t.lower() or "inventario" in t.lower() for t in resto)


def test_con_bandera_bloque_en_pesos_sin_tienda(registros) -> None:
    p = _pesos(aparte=True)
    emp = p["empresa"]
    data = _render(p)
    assert [d for d in registros[-1].degradadas() if d[0] == "balance"] == []
    verificar_libro(data)
    wb = load_workbook(BytesIO(data))
    wv = load_workbook(BytesIO(data), data_only=True)
    ws, wsv = wb["balance"], wv["balance"]
    b = _bloque(ws, pesos=True)

    assert b["tienda"] is None
    assert _TIENDA_PESOS not in _textos(ws) and _EMPRESA_TIENDA not in _textos(ws)
    assert b["res"] == b["otros"] + 1

    # RESULTADO sin el término de la tienda en las DOS columnas (pesos y
    # dólares informativos), con los números del API.
    for letra in "BC":
        assert ws[f"{letra}{b['res']}"].value == (
            f"=ROUND({letra}{b['part']}+{letra}{b['ing']}-{letra}{b['pag']}"
            f"-{letra}{b['otros']},2)"
        )
    assert wsv[f"B{b['res']}"].value == emp["resultado_mxn"]
    assert wsv[f"C{b['res']}"].value == emp["resultado_usd"]

    # Pie: la nota de la tienda primero; luego el de siempre y, al final, el
    # pie general de la hoja.
    assert ws[f"A{b['res'] + 2}"].value == _NOTA_EMPRESA_TIENDA_APARTE
    assert ws[f"A{b['res'] + 3}"].value == emp["nota_pesos"]
    assert ws[f"A{b['res'] + 4}"].value == _PREFIJO_NOTA_EMPRESA_USD + emp["nota"]
    textos_a = [c.value for c in ws["A"] if isinstance(c.value, str)]
    assert textos_a[-1] == _NOTA_BALANCE_PESOS
    assert f"A{b['res'] + 2}:D{b['res'] + 2}" in {str(r) for r in ws.merged_cells.ranges}

    resto = [t for t in _textos_y_notas_desde(ws, b["titulo"]) if t != _NOTA_EMPRESA_TIENDA_APARTE]
    assert not any("tienda" in t.lower() or "inventario" in t.lower() for t in resto)


@pytest.mark.parametrize("libro", list(_LIBROS))
def test_con_bandera_y_vuelos_externos_el_resultado_solo_suma_los_externos(
    registros, libro: str
) -> None:
    pesos = libro == "pesos"
    p = tx._con_externos(_LIBROS[libro](aparte=True))
    emp = p["empresa"]
    data = _render(p)
    wb = load_workbook(BytesIO(data))
    wv = load_workbook(BytesIO(data), data_only=True)
    ws, wsv = wb["balance"], wv["balance"]
    b = _bloque(ws, pesos=pesos)
    assert b["tienda"] is None
    # La fila de los vuelos externos ocupa el lugar de la tienda.
    assert b["ext"] == b["otros"] + 1
    for letra in "BC" if pesos else "B":
        assert ws[f"{letra}{b['res']}"].value == (
            f"=ROUND({letra}{b['part']}+{letra}{b['ing']}-{letra}{b['pag']}"
            f"-{letra}{b['otros']}+{letra}{b['ext']},2)"
        )
    assert wsv[f"B{b['res']}"].value == emp["resultado_mxn" if pesos else "resultado_usd"]
    assert not any(te._formulas_balance(registros[-1], b["titulo"]).values())
    # La nota de la tienda sigue justo bajo el RESULTADO y la de los externos
    # del API se conserva.
    assert ws[f"A{b['res'] + 2}"].value == _NOTA_EMPRESA_TIENDA_APARTE
    assert emp["externos"]["nota"] in [c.value for c in ws["A"]]


@pytest.mark.parametrize("libro", list(_LIBROS))
def test_con_bandera_el_pie_fijo_de_respaldo_no_nombra_la_tienda(libro: str) -> None:
    """Payload sin `nota` del API: el pie fijo va sin «Tienda = margen…» y
    todo lo demás igual que sin la bandera (la base de 'otros movimientos'
    depende de las banderas de cada payload)."""
    assert _FRASE_TIENDA_PIE_EMPRESA in _NOTA_BLOQUE_EMPRESA
    inicio = _NOTA_BLOQUE_EMPRESA.split(_NOTA_EMPRESA_BASE)[0]

    def textos_de(bandera: bool) -> list[str]:
        p = _sin_nota(_LIBROS[libro](aparte=True))
        p["empresa"]["tienda_aparte"] = bandera
        ws = load_workbook(BytesIO(_render(p)))["balance"]
        return [c.value for c in ws["A"] if isinstance(c.value, str)]

    textos = textos_de(True)
    pie = next(t for t in textos if t.startswith(inicio))
    pie_hoy = next(t for t in textos_de(False) if t.startswith(inicio))
    assert _FRASE_TIENDA_PIE_EMPRESA in pie_hoy
    assert pie == pie_hoy.replace(_FRASE_TIENDA_PIE_EMPRESA, "")
    assert "tienda" not in pie.lower() and "inventario" not in pie.lower()
    assert pie.endswith(
        "Otros gastos = hoja 'otros gastos'. Los gastos personales del dueño no entran."
    )
    assert textos.index(_NOTA_EMPRESA_TIENDA_APARTE) < textos.index(pie)


def test_con_bandera_el_resumen_no_nombra_la_tienda_ni_la_hoja_inventario() -> None:
    wb = load_workbook(BytesIO(_render(_usd(aparte=True))))
    resumen = _textos(wb["RESUMEN flota"])
    assert _RESUMEN_BLOQUE_EMPRESA_TIENDA_APARTE in resumen
    assert _RESUMEN_BLOQUE_EMPRESA not in resumen
    indice = next(t for t in resumen if "Hojas propias de este libro" in t)
    assert (
        f"Hojas propias de este libro: {_RESUMEN_HOJA_REFACCIONES_TIENDA_APARTE}, 'otros gastos' ("
    ) in indice
    assert not any("tienda" in t.lower() or "'inventario'" in t for t in resumen)


def test_con_bandera_e_inventario_en_el_payload_la_hoja_se_pinta() -> None:
    """Desfase (no debería pasar: el API manda la bandera y quita `inventario`
    en el mismo cambio): manda el payload. La hoja 'inventario' se pinta y el
    índice del RESUMEN la sigue nombrando; el bloque va sin la tienda."""
    p = _usd(aparte=False)
    p["empresa"]["tienda_aparte"] = True
    wb = load_workbook(BytesIO(_render(p)))
    assert "inventario" in wb.sheetnames and "refacciones" not in wb.sheetnames
    indice = next(t for t in _textos(wb["RESUMEN flota"]) if "Hojas propias" in t)
    assert "'inventario' (tiendita:" in indice
    assert _bloque(wb["balance"], pesos=False)["tienda"] is None


# ---------------------------------------------------------------------------
# 4) General SIN `inventario` + bandera: hoja 'refacciones' de respaldo, sin
#    columnas de costo / venta / ganancia y con una nota que no las promete.
# ---------------------------------------------------------------------------

_ENCABEZADOS_REFACCIONES = [
    "FECHA",
    "CATEGORÍA",
    "DETALLE",
    "MONTO MXN",
    "MONEDA ORIGINAL",
    "MONTO ORIGINAL",
]


@pytest.mark.parametrize("libro", list(_LIBROS))
def test_general_sin_inventario_trae_refacciones_y_no_inventario(libro: str) -> None:
    p = _LIBROS[libro](aparte=True)
    assert "inventario" not in p
    filas = p["consolidado"]["refacciones"]["filas"]
    assert filas and all("costo_mxn" not in f and "venta_mxn" not in f for f in filas)
    data = _render(p)
    verificar_libro(data)
    wb = load_workbook(BytesIO(data))
    assert "refacciones" in wb.sheetnames and "inventario" not in wb.sheetnames
    # En el lugar que tenía 'inventario': justo antes de 'balance'.
    assert wb.sheetnames.index("refacciones") == wb.sheetnames.index("balance") - 1
    ws = wb["refacciones"]
    assert [c.value for c in ws[7] if c.value is not None] == _ENCABEZADOS_REFACCIONES
    assert ws.cell(row=7, column=7).value is None
    assert ws["A5"].value == f"=ROUND(SUM(D8:D{7 + len(filas)}),2)"
    assert [ws.cell(row=8 + i, column=4).value for i in range(len(filas))] == [
        f["monto_mxn"] for f in filas
    ]
    textos = _textos(ws)
    assert _NOTA_REFACCIONES in textos and _NOTA_REFACCIONES_GENERAL not in textos
    assert not any(
        palabra in t
        for t in textos
        for palabra in ("COSTO VUELATOUR", "VENTA AL AVIÓN", "GANANCIA", "FIFO")
    )


def _general_minimo(refacciones: dict, **extra) -> BalanceGeneralRequest:
    """El general mínimo de `test_balance_inventario_xlsx` con SUS filas de
    refacciones (forma real: matrícula, color, detalle con la salida)."""
    return BalanceGeneralRequest(
        periodo_desde="2026-08-01",
        periodo_hasta="2026-08-31",
        consolidado=BalanceAvionRequest(
            matricula="FLOTA",
            periodo_desde="2026-08-01",
            periodo_hasta="2026-08-31",
            refacciones=refacciones,
        ),
        **extra,
    )


def _refacciones_sin_costo() -> dict:
    """`ti._REFACCIONES` como las manda el API con la tienda aparte: sin
    `costo_mxn` ni `venta_mxn` (como las del libro individual)."""
    hoja = copy.deepcopy(ti._REFACCIONES)
    for f in hoja["filas"]:
        del f["costo_mxn"], f["venta_mxn"]
    return hoja


def test_refacciones_sin_columnas_de_costo_no_truena_y_la_nota_no_las_promete() -> None:
    hoja = _refacciones_sin_costo()
    data = render_balance_general_xlsx(_general_minimo(hoja, empresa={"tienda_aparte": True}))
    verificar_libro(data)
    wb = load_workbook(BytesIO(data), data_only=True)
    assert "refacciones" in wb.sheetnames and "inventario" not in wb.sheetnames
    ws = wb["refacciones"]
    assert [c.value for c in ws[7] if c.value is not None] == _ENCABEZADOS_REFACCIONES
    assert [ws.cell(row=r, column=4).value for r in (8, 9)] == [1600.0, 500.0]
    assert ws["A5"].value == hoja["total_mxn"]
    # Ninguna celda a la derecha de MONTO ORIGINAL.
    assert all(c.value is None for fila in ws.iter_rows(min_col=7) for c in fila)
    assert ws["A11"].value == _NOTA_REFACCIONES
    assert "A11:F11" in {str(r) for r in ws.merged_cells.ranges}
    # Sin la bandera, las MISMAS filas llevan la nota de siempre.
    ws_hoy = load_workbook(BytesIO(render_balance_general_xlsx(_general_minimo(hoja))))[
        "refacciones"
    ]
    assert ws_hoy["A11"].value == _NOTA_REFACCIONES_GENERAL


def test_refacciones_con_costo_y_bandera_pinta_las_columnas_que_llegan() -> None:
    """Desfase: si las filas todavía traen costo y venta, la hoja las pinta
    como siempre (manda el payload); solo cambia la nota."""
    data = render_balance_general_xlsx(
        _general_minimo(ti._REFACCIONES, empresa={"tienda_aparte": True})
    )
    verificar_libro(data)
    ws = load_workbook(BytesIO(data), data_only=True)["refacciones"]
    assert ws.cell(row=7, column=9).value == "GANANCIA\nMXN"
    assert ws.cell(row=8, column=9).value == 600.0
    assert ws["A11"].value == _NOTA_REFACCIONES


# ---------------------------------------------------------------------------
# 5) Vista en pantalla (el MISMO libro) y rutas.
# ---------------------------------------------------------------------------


def _hoja_json(libro: dict, nombre: str) -> dict:
    return next(h for h in libro["hojas"] if h["nombre"] == nombre)


def _textos_json(hoja: dict) -> set[str]:
    return {c.get("t") for c in hoja["celdas"] if c.get("t")}


@pytest.mark.parametrize("libro", list(_LIBROS))
def test_vista_en_pantalla_hereda_el_bloque_sin_tienda(libro: str) -> None:
    p = _LIBROS[libro](aparte=True)
    vista = libro_balance_general(BalanceGeneralRequest.model_validate(p))
    nombres = [h["nombre"] for h in vista["hojas"]]
    assert "refacciones" in nombres and "inventario" not in nombres
    textos = _textos_json(_hoja_json(vista, "balance"))
    assert _NOTA_EMPRESA_TIENDA_APARTE in textos
    assert _EMPRESA_TIENDA not in textos and _TIENDA_PESOS not in textos


TOKEN = "tok-tienda-aparte"
client = TestClient(app)


def test_rutas_aceptan_el_payload_con_la_tienda_aparte(monkeypatch, request) -> None:
    monkeypatch.setenv("INTERNAL_SHARED_TOKEN", TOKEN)
    get_settings.cache_clear()
    request.addfinalizer(get_settings.cache_clear)
    headers = {"X-Internal-Token": TOKEN}
    for libro, tienda in (("usd", _EMPRESA_TIENDA), ("pesos", _TIENDA_PESOS)):
        p = _LIBROS[libro](aparte=True)
        res = client.post("/pdf/balance-general-xlsx", json=p, headers=headers)
        assert res.status_code == 200, res.text
        wb = load_workbook(BytesIO(res.content))
        assert "refacciones" in wb.sheetnames and "inventario" not in wb.sheetnames
        textos = _textos(wb["balance"])
        assert _NOTA_EMPRESA_TIENDA_APARTE in textos and tienda not in textos
        res = client.post("/pdf/balance-general-libro", json=p, headers=headers)
        assert res.status_code == 200, res.text
        assert _NOTA_EMPRESA_TIENDA_APARTE in _textos_json(_hoja_json(res.json(), "balance"))
