"""Endpoints de generacion de PDF. Protegidos con el token interno (X-Internal-Token)."""

from fastapi import APIRouter, Depends, HTTPException, Response, status

from app.schemas.cardex_libro import CardexLibroRequest
from app.schemas.reparto import RepartoPdfRequest
from app.schemas.reportes import (
    BalanceAvionRequest,
    BalanceGeneralRequest,
    BitacoraTacoRequest,
    DineroXlsxRequest,
    ReciboPdfRequest,
    ReporteVueloRequest,
)
from app.schemas.tabla import TablaLibroRequest, TablaXlsxRequest
from app.schemas.zip import ZipRequest
from app.security import require_internal_token
from app.services.balance_avion_xlsx import (
    libro_balance_avion,
    libro_balance_general,
    render_balance_avion_xlsx,
    render_balance_general_xlsx,
)
from app.services.bitacora_taco_pdf import render_bitacora_taco_pdf
from app.services.cardex_libro_xlsx import render_cardex_libro_xlsx
from app.services.dinero_xlsx import render_dinero_xlsx
from app.services.recibo_pdf import render_recibo_pdf
from app.services.reparto_pdf import render_reparto_pdf
from app.services.reparto_xlsx import render_reparto_xlsx
from app.services.reporte_vuelo_pdf import render_reporte_vuelo_pdf
from app.services.reporte_vuelo_xlsx import render_reporte_vuelo_xlsx
from app.services.tabla_xlsx import libro_tabla, render_tabla_xlsx
from app.services.zip_service import render_zip

router = APIRouter(
    prefix="/pdf",
    tags=["pdf"],
    dependencies=[Depends(require_internal_token)],
)

XLSX_MEDIA = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@router.post("/reparto")
def reparto_pdf(payload: RepartoPdfRequest) -> Response:
    """Genera el PDF del reparto de utilidades del periodo."""
    pdf_bytes = render_reparto_pdf(payload)
    filename = f"reparto-{payload.periodo_desde}-a-{payload.periodo_hasta}.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'inline; filename="{filename}"'},
    )


@router.post("/reparto-xlsx")
def reparto_xlsx(payload: RepartoPdfRequest) -> Response:
    """Reporte mensual por avión en Excel (mismos datos del reparto)."""
    xlsx_bytes = render_reparto_xlsx(payload)
    filename = f"reporte-mensual-{payload.periodo_desde}-a-{payload.periodo_hasta}.xlsx"
    return Response(
        content=xlsx_bytes,
        media_type=XLSX_MEDIA,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.post("/tabla-xlsx")
def tabla_xlsx(payload: TablaXlsxRequest) -> Response:
    """Export genérico de cualquier tabla a Excel (inventario, cardex, horas...)."""
    xlsx_bytes = render_tabla_xlsx(payload)
    return Response(
        content=xlsx_bytes,
        media_type=XLSX_MEDIA,
        headers={"Content-Disposition": 'attachment; filename="reporte.xlsx"'},
    )


@router.post("/tabla-libro")
def tabla_libro(payload: TablaLibroRequest) -> dict:
    """La MISMA tabla de `/tabla-xlsx` como JSON para verla EN PANTALLA como
    hoja de cálculo (11-dic-2026; primer uso: el Balance de Air Shop). Mismo
    payload más `archivo` (el nombre de la descarga) y `generado`; contrato
    en `libro_json`. Aquí SOLO se pinta: los números son los del API."""
    return libro_tabla(payload, archivo=payload.archivo, generado=payload.generado)


@router.post("/cardex-libro-xlsx")
def cardex_libro_xlsx(payload: CardexLibroRequest) -> Response:
    """Cardex de un ítem en formato LIBRO (ENTRADAS | SALIDAS con venta y ganancia).

    El API manda todo precalculado; aquí SOLO se renderiza el libro.
    """
    xlsx_bytes = render_cardex_libro_xlsx(payload)
    return Response(
        content=xlsx_bytes,
        media_type=XLSX_MEDIA,
        headers={"Content-Disposition": 'attachment; filename="cardex-libro.xlsx"'},
    )


@router.post("/dinero-xlsx")
def dinero_xlsx(payload: DineroXlsxRequest) -> Response:
    """Libro «Dinero» del periodo (réplica del control manual del equipo)."""
    xlsx_bytes = render_dinero_xlsx(payload)
    filename = f"dinero-{payload.periodo_desde}-a-{payload.periodo_hasta}.xlsx"
    return Response(
        content=xlsx_bytes,
        media_type=XLSX_MEDIA,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.post("/bitacora-taco")
def bitacora_taco_pdf(payload: BitacoraTacoRequest) -> Response:
    """Bitácoras de vuelo por componente (planeador, motor, hélice).

    Una tira por página, una fila por vuelo, para recortar y pegar en cada
    libro. Los tiempos de cada componente llegan YA derivados por el API
    (``tiras``); el payload LEGADO (``formato`` + ``filas`` planas) sigue
    aceptándose y se pinta como una sola tira.
    """
    pdf_bytes = render_bitacora_taco_pdf(payload)
    filename = f"bitacora-{payload.matricula or 'avion'}.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'inline; filename="{filename}"'},
    )


@router.post("/recibo")
def recibo_pdf(payload: ReciboPdfRequest) -> Response:
    """Recibo de pago de UN cobro (documento NO fiscal, no sustituye al CFDI).

    El API manda todo precalculado; aquí SOLO se renderiza el recibo.
    """
    pdf_bytes = render_recibo_pdf(payload)
    filename = f"recibo-{payload.folio_recibo or 'pago'}.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'inline; filename="{filename}"'},
    )


@router.post("/reporte-vuelo")
def reporte_vuelo_pdf(payload: ReporteVueloRequest) -> Response:
    """Reporte consolidado de un vuelo (cotización, ingreso, tacómetro, gastos)."""
    pdf_bytes = render_reporte_vuelo_pdf(payload)
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'inline; filename="vuelo-{payload.folio}.pdf"'},
    )


@router.post("/reporte-vuelo-xlsx")
def reporte_vuelo_xlsx(payload: ReporteVueloRequest) -> Response:
    """Reporte consolidado de un vuelo en Excel."""
    xlsx_bytes = render_reporte_vuelo_xlsx(payload)
    return Response(
        content=xlsx_bytes,
        media_type=XLSX_MEDIA,
        headers={"Content-Disposition": f'attachment; filename="vuelo-{payload.folio}.xlsx"'},
    )


def _archivo_balance_avion(payload: BalanceAvionRequest) -> str:
    return (
        f"balance-{payload.matricula or 'avion'}-"
        f"{payload.periodo_desde or 's-f'}-{payload.periodo_hasta or 's-f'}.xlsx"
    )


def _archivo_balance_general(payload: BalanceGeneralRequest) -> str:
    return (
        f"balance-{payload.variante}-vuelatour-"
        f"{payload.periodo_desde or 's-f'}-{payload.periodo_hasta or 's-f'}.xlsx"
    )


@router.post("/balance-avion-libro")
def balance_avion_libro(payload: BalanceAvionRequest) -> dict:
    """Balance por avión como LIBRO JSON para la vista en pantalla del panel
    (12-oct-2026): el MISMO libro de `/balance-avion-xlsx`, hoja por hoja y
    celda por celda (números del API, texto formateado, fórmulas visibles,
    estilos, notas), sin descargar nada. Contrato en `libro_json`."""
    return libro_balance_avion(payload, archivo=_archivo_balance_avion(payload))


@router.post("/balance-general-libro")
def balance_general_libro(payload: BalanceGeneralRequest) -> dict:
    """Balance mensual / general VuelaTour como LIBRO JSON para la vista en
    pantalla (12-oct-2026): el MISMO libro de `/balance-general-xlsx`."""
    return libro_balance_general(payload, archivo=_archivo_balance_general(payload))


@router.post("/balance-avion-xlsx")
def balance_avion_xlsx(payload: BalanceAvionRequest) -> Response:
    """Balance mensual por avión en Excel (réplica del control del equipo).

    El API manda todo precalculado; aquí SOLO se renderiza el libro.
    """
    xlsx_bytes = render_balance_avion_xlsx(payload)
    filename = _archivo_balance_avion(payload)
    return Response(
        content=xlsx_bytes,
        media_type=XLSX_MEDIA,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.post("/balance-general-xlsx")
def balance_general_xlsx(payload: BalanceGeneralRequest) -> Response:
    """Balance general VuelaTour (2-sep-2026: apartado propio en Reportes,
    antes la opción "Toda la flota" del balance por avión): hoja RESUMEN de
    flota al frente + los datos de TODOS los aviones juntos en un solo
    workbook (reporte de horas, otros movimientos, cobranza, otros gastos
    de empresa, repartidos a aviones, inventario, balance por avión con
    socios y pendientes de captura).

    El API manda todo precalculado; aquí SOLO se renderiza. Desde el
    6-oct-2026 (API 0.0.64) el libro sale en dos variantes y el nombre del
    archivo dice cuál es (`balance-mensual-…` / `balance-general-…`, como el
    del API; él pone el suyo al descargar).
    """
    xlsx_bytes = render_balance_general_xlsx(payload)
    filename = _archivo_balance_general(payload)
    return Response(
        content=xlsx_bytes,
        media_type=XLSX_MEDIA,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.post("/zip")
def zip_archivos(payload: ZipRequest) -> Response:
    """Ensambla archivos (base64) en un .zip. Usado por el cierre mensual."""
    try:
        zip_bytes = render_zip(payload)
    except ValueError as e:
        # Archivos ilegibles: mejor un error claro que un cierre incompleto.
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY, detail=str(e)
        ) from e
    return Response(
        content=zip_bytes,
        media_type="application/zip",
        headers={"Content-Disposition": 'attachment; filename="cierre.zip"'},
    )
