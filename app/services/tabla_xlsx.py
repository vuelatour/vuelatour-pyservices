"""Generador genérico de Excel a partir de una tabla (titulo + columnas + filas).

Lo usan los exports del sistema (inventario valorizado, cardex, horas por
piloto, gastos por avión/categoría, etc.) para no duplicar formato.
"""

from __future__ import annotations

from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.schemas.tabla import TablaColumna, TablaHoja, TablaXlsxRequest
from app.services import libro_json

# Excel prohíbe estos caracteres en el NOMBRE de la hoja (no en las celdas):
# un titulo como "Gastos por avión / categoría" tronaba el export completo.
_SHEET_ILEGALES = str.maketrans({c: "-" for c in "\\/*?:[]"})


def sheet_title(nombre: str, respaldo: str = "Reporte") -> str:
    """Nombre de hoja válido para Excel (sin caracteres ilegales, máx 31)."""
    limpio = (nombre or respaldo).translate(_SHEET_ILEGALES).strip()
    return (limpio or respaldo)[:31]

BRAND = "0F4C81"
LIGHT = "EEF2F7"
WHITE = "FFFFFF"
MONEY = '"$"#,##0.00'
# Fondo suave de las celdas resaltadas (el texto lleva el color del resalte).
RESALTE_FILL = "FFF3E6"

_thin = Side(style="thin", color="D5DBE3")
_border = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def _fmt_for(tipo: str) -> str | None:
    return {
        "money": MONEY,
        "numero": "#,##0.00",
        "entero": "#,##0",
        "pct": "0.00%",
    }.get(tipo)


# Tope del ancho automático de una columna de TEXTO (caracteres): una nota de
# 300 caracteres no debe volver la hoja kilométrica.
ANCHO_TEXTO_MAX = 40


def _ancho_columna(c: TablaColumna, col_idx: int,
                   req: TablaHoja | TablaXlsxRequest) -> float:
    """Ancho de una columna: el de su ENCABEZADO (mínimo 12, como siempre) y,
    si es de TEXTO, además el de su celda más larga (+2, tope
    `ANCHO_TEXTO_MAX`). Solo CRECE: ninguna columna queda más angosta que
    antes. Revisión adversaria 25-sep-2026: con el ancho del encabezado la
    columna «Ubicación» del Excel del inventario medía 13 y «Bodega Cancún
    (anterior)» se cortaba justo en «(anterior)» —la marca de que falta
    elegir la ubicación nueva—, igual que tres de las cinco ubicaciones del
    catálogo y casi todos los nombres de producto (la columna vecina siempre
    trae número, así que el texto no se desborda: se corta)."""
    ancho = max(12, len(c.label) + 4)
    if c.tipo != "texto":
        return ancho
    largo = 0
    for fila in [*req.filas, *([req.totales] if req.totales else [])]:
        if col_idx < len(fila) and fila[col_idx] is not None:
            texto = str(fila[col_idx])
            largo = max(largo, *(len(linea) for linea in texto.split("\n")))
    return max(ancho, min(largo + 2, ANCHO_TEXTO_MAX))


def construir_tabla(req: TablaXlsxRequest) -> Workbook:
    """El libro openpyxl de la tabla, SIN guardar (11-dic-2026): lo comparten
    `render_tabla_xlsx` (el .xlsx que se descarga) y `libro_tabla` (el JSON de
    la vista en pantalla). Un solo armado: lo que se ve en pantalla es lo que
    se descargaría."""
    wb = Workbook()
    ws = wb.active
    if req.hojas:
        # Varias hojas (ADITIVO): la primera reutiliza la hoja activa, el
        # resto se crean. Nombres de pestaña únicos (Excel los exige).
        vistos: set[str] = set()
        for i, hoja in enumerate(req.hojas):
            nombre = sheet_title(hoja.titulo, f"Hoja {i + 1}")
            base = nombre
            n = 2
            while nombre in vistos:
                sufijo = f" ({n})"
                nombre = base[: 31 - len(sufijo)] + sufijo
                n += 1
            vistos.add(nombre)
            target = ws if i == 0 else wb.create_sheet()
            target.title = nombre
            _render_hoja(target, hoja)
    else:
        ws.title = sheet_title(req.titulo)
        _render_hoja(ws, req)
    return wb


def render_tabla_xlsx(req: TablaXlsxRequest) -> bytes:
    buf = BytesIO()
    construir_tabla(req).save(buf)
    return buf.getvalue()


def libro_tabla(
    req: TablaXlsxRequest, *, archivo: str | None = None, generado: str | None = None
) -> dict:
    """La MISMA tabla como JSON para verla en pantalla (11-dic-2026; primer
    uso: el Balance de Air Shop). Sale del mismo libro que `render_tabla_xlsx`
    (`construir_tabla`): mismas hojas, mismos números, mismos formatos.
    Contrato en `libro_json` (versión 1); aquí no se calcula nada."""
    return libro_json.exportar_libro(
        construir_tabla(req),
        titulo=req.titulo,
        archivo=archivo,
        generado=generado,
    )


def _render_hoja(ws, req: TablaHoja | TablaXlsxRequest) -> None:
    ncols = max(len(req.columnas), 1)

    # Título.
    t = ws.cell(row=1, column=1, value=req.titulo)
    t.font = Font(bold=True, size=14, color=BRAND)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    hrow = 2
    if req.subtitulo:
        s = ws.cell(row=2, column=1, value=req.subtitulo)
        s.font = Font(italic=True, size=10, color="5B6470")
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
        hrow = 3

    # Bloque RESUMEN (opcional) arriba de la tabla: pares etiqueta → valor,
    # p. ej. el total del periodo por categoría de gasto.
    if req.resumen:
        hrow += 1
        if req.resumen_titulo:
            rt = ws.cell(row=hrow, column=1, value=req.resumen_titulo)
            rt.font = Font(bold=True, size=11, color=BRAND)
            hrow += 1
        for par in req.resumen:
            etiqueta = par[0] if len(par) > 0 else None
            valor = par[1] if len(par) > 1 else None
            e = ws.cell(row=hrow, column=1, value=etiqueta)
            e.fill = PatternFill("solid", fgColor=LIGHT)
            e.border = _border
            v = ws.cell(row=hrow, column=2, value=valor)
            v.border = _border
            if isinstance(valor, (int, float)):
                v.number_format = MONEY
            # Celdas extra del par (p. ej. conteo) tal cual.
            for col in range(3, len(par) + 1):
                x = ws.cell(row=hrow, column=col, value=par[col - 1])
                x.border = _border
            hrow += 1

    hrow += 1  # una fila en blanco antes del encabezado

    # Encabezado.
    for col, c in enumerate(req.columnas, start=1):
        cell = ws.cell(row=hrow, column=col, value=c.label)
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BRAND)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _border
        ws.column_dimensions[get_column_letter(col)].width = _ancho_columna(c, col - 1, req)

    # Filas.
    r = hrow + 1
    for fila in req.filas:
        # strict=False: una fila corta/larga se pinta hasta donde alcance.
        for col, (c, v) in enumerate(zip(req.columnas, fila, strict=False), start=1):
            cell = ws.cell(row=r, column=col, value=v)
            cell.border = _border
            fmt = _fmt_for(c.tipo)
            if fmt and v is not None:
                cell.number_format = fmt
        r += 1

    # Resaltes (opcional, ADITIVO): celdas de `filas` en color (p. ej. montos
    # SIN conciliar en naranja). Índices 0-based relativos a `filas`; los
    # fuera de rango se ignoran. El formato numérico y el borde se conservan.
    if req.resaltes:
        for res in req.resaltes:
            if 0 <= res.fila < len(req.filas) and 0 <= res.col < ncols:
                cell = ws.cell(row=hrow + 1 + res.fila, column=res.col + 1)
                cell.font = Font(bold=True, color=res.color)
                cell.fill = PatternFill("solid", fgColor=RESALTE_FILL)

    # Totales (opcional).
    if req.totales:
        for col, (c, v) in enumerate(zip(req.columnas, req.totales, strict=False), start=1):
            cell = ws.cell(row=r, column=col, value=v)
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor=LIGHT)
            cell.border = _border
            fmt = _fmt_for(c.tipo)
            if fmt and v is not None:
                cell.number_format = fmt

    ws.freeze_panes = ws.cell(row=hrow + 1, column=1)
