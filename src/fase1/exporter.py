"""Exportación profesional de la tabla comparativa y resumen a Excel (.xlsx)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Dict, List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .comparator import (
    ESTADO_ANULADO,
    ESTADO_DISCREPANCIA,
    ESTADO_PENDIENTE,
    ESTADO_TRASLADADA,
    ComparisonResult,
    ComparisonRow,
    UnmatchedTargetRow,
)
from .filters import format_date_range_description

STATUS_FILLS: Dict[str, PatternFill] = {
    ESTADO_PENDIENTE: PatternFill("solid", fgColor="FFF3CD"),
    ESTADO_TRASLADADA: PatternFill("solid", fgColor="D1E7DD"),
    ESTADO_DISCREPANCIA: PatternFill("solid", fgColor="F8D7DA"),
    ESTADO_ANULADO: PatternFill("solid", fgColor="E2E3E5"),
}

STATUS_FONTS: Dict[str, Font] = {
    ESTADO_PENDIENTE: Font(bold=True, color="856404"),
    ESTADO_TRASLADADA: Font(bold=True, color="0F5132"),
    ESTADO_DISCREPANCIA: Font(bold=True, color="842029"),
    ESTADO_ANULADO: Font(bold=True, color="41464B"),
}

HEADER_FILL = PatternFill("solid", fgColor="1E3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
THIN_BORDER = Border(
    left=Side(style="thin", color="D0D7DE"),
    right=Side(style="thin", color="D0D7DE"),
    top=Side(style="thin", color="D0D7DE"),
    bottom=Side(style="thin", color="D0D7DE"),
)


def _style_header_row(ws, headers: List[str]) -> None:
    """Aplica estilo estándar de encabezado a la primera fila de una hoja."""
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 26


def _auto_fit_columns(ws, headers: List[str], num_rows: int, min_widths: Dict[int, int]) -> None:
    """Ajusta automáticamente el ancho de columnas dentro de límites legibles."""
    for col_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = len(headers[col_idx - 1])
        for row_idx in range(2, num_rows + 2):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, min(len(str(val)), 55))
        width = max(min_widths.get(col_idx, 14), min(max_len + 4, 52))
        ws.column_dimensions[col_letter].width = width


def export_comparison_to_excel(
    result: ComparisonResult,
    output_path: Path | str,
    rows_to_export: List[ComparisonRow] | None = None,
    unmatched_to_export: List[UnmatchedTargetRow] | None = None,
) -> Path:
    """Exporta los resultados de comparación, sin cruce en origen y resumen a un .xlsx."""
    dest = Path(output_path)
    rows = rows_to_export if rows_to_export is not None else result.rows
    unmatched = unmatched_to_export if unmatched_to_export is not None else result.unmatched_targets

    wb = openpyxl.Workbook()

    # --- Hoja 1: Comparación ---
    ws = wb.active
    ws.title = "Comparación"
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "Estado",
        "Contexto Origen",
        "Contexto(s) Cruce",
        "Código",
        "Fecha Creación",
        "RIF / ID Original",
        "RIF Normalizado",
        "Cliente",
        "Canal de Venta",
        "Estatus",
        "Razón",
        "Total",
        "Comentario @ / Ref",
        "Comentario Original",
        "Referencia",
        "Número de Control",
        "Detalle Comparación",
    ]
    ws.append(headers)

    _style_header_row(ws, headers)

    for row_idx, item in enumerate(rows, start=2):
        values = [
            item.estado,
            item.contexto_origen,
            item.contextos_cruce,
            item.codigo,
            item.fecha_creacion,
            item.rif_original,
            item.rif_norm,
            item.cliente_nombre,
            item.canal_venta,
            item.estatus,
            item.razon,
            item.total,
            item.comentario_limpio,
            item.comentario_original,
            item.referencia,
            item.numero_control,
            item.detalle,
        ]
        ws.append(values)

        row_fill = STATUS_FILLS.get(item.estado)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=(col_idx in {13, 14, 17}))
            if row_fill:
                cell.fill = row_fill
            if col_idx == 1 and item.estado in STATUS_FONTS:
                cell.font = STATUS_FONTS[item.estado]
            if col_idx == 12:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, len(rows) + 1)}"

    _auto_fit_columns(
        ws,
        headers,
        len(rows),
        {1: 24, 2: 18, 3: 24, 8: 26, 12: 14, 13: 32, 17: 40},
    )

    # --- Hoja 2: Sin cruce en origen (Agrofer / Roco 2013) ---
    ws_unmatched = wb.create_sheet(title="Sin cruce en origen")
    ws_unmatched.views.sheetView[0].showGridLines = True
    unmatched_headers = [
        "Contexto Destino",
        "Código",
        "Fecha Creación",
        "RIF / ID Original",
        "RIF Normalizado",
        "Cliente",
        "Canal de Venta",
        "Estatus",
        "Razón",
        "Total",
        "Comentario @ / Ref",
        "Comentario Original",
        "Referencia",
        "Número de Control",
        "Motivo",
    ]
    ws_unmatched.append(unmatched_headers)
    _style_header_row(ws_unmatched, unmatched_headers)

    unmatched_fill = PatternFill("solid", fgColor="E0F2FE")
    for row_idx, item in enumerate(unmatched, start=2):
        ws_unmatched.append(
            [
                item.contexto_nombre,
                item.codigo,
                item.fecha_creacion,
                item.rif_original,
                item.rif_norm,
                item.cliente_nombre,
                item.canal_venta,
                item.estatus,
                item.razon,
                item.total,
                item.comentario_limpio,
                item.comentario_original,
                item.referencia,
                item.numero_control,
                item.motivo,
            ]
        )
        for col_idx in range(1, len(unmatched_headers) + 1):
            cell = ws_unmatched.cell(row=row_idx, column=col_idx)
            cell.border = THIN_BORDER
            cell.fill = unmatched_fill
            cell.alignment = Alignment(vertical="center", wrap_text=(col_idx in {11, 12, 15}))
            if col_idx == 10:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    ws_unmatched.freeze_panes = "A2"
    ws_unmatched.auto_filter.ref = (
        f"A1:{get_column_letter(len(unmatched_headers))}{max(1, len(unmatched) + 1)}"
    )
    _auto_fit_columns(
        ws_unmatched,
        unmatched_headers,
        len(unmatched),
        {1: 18, 6: 26, 10: 14, 11: 32, 15: 38},
    )

    # --- Hoja 3: Resumen ---
    ws_res = wb.create_sheet(title="Resumen")
    s = result.summary
    rango_texto = format_date_range_description(
        s.date_range_mode, s.fecha_inicio, s.fecha_fin, s.fecha_hoy
    )
    destinos_texto = ", ".join(s.contextos_destino_nombres) if s.contextos_destino_nombres else "—"
    resumen_rows = [
        ("Indicador", "Valor"),
        ("Fecha de ejecución", datetime.now().strftime("%d/%m/%Y %H:%M:%S")),
        ("Dirección de comparación", f"{s.contexto_origen_nombre or 'Origen'} -> {destinos_texto}"),
        ("Rango evaluado", rango_texto),
        ("Registros totales en los 3 archivos", s.total_leidos_archivo),
        ("Total leídos en rango", s.total_leidos_semana),
        ("Descuentos descartados (en rango)", s.descuentos_descartados),
        ("Otras razones descartadas (en rango)", s.otras_razones_descartadas),
        ("Devoluciones válidas origen (comparadas)", s.devoluciones_validas),
        ("Pendientes por trasladar", s.pendientes_por_trasladar),
        ("Ya trasladadas", s.ya_trasladadas),
        ("Discrepancias", s.discrepancias),
        ("Anulados en origen", s.anulados_en_origen),
        ("Sin cruce en origen (destinos)", s.sin_cruce_destinos),
    ]
    for r_idx, pair in enumerate(resumen_rows, start=1):
        ws_res.append(list(pair))
        for c_idx in (1, 2):
            cell = ws_res.cell(row=r_idx, column=c_idx)
            cell.border = THIN_BORDER
            if r_idx == 1:
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT

    ws_res.append([])
    ctx_header_row = len(resumen_rows) + 2
    ctx_headers = [
        "Contexto",
        "Archivo",
        "Total Archivo",
        "Leídos en Rango",
        "Descuentos Descartados",
        "Otras Razones Desc.",
        "Devoluciones Válidas",
    ]
    ws_res.append(ctx_headers)
    for c_idx in range(1, len(ctx_headers) + 1):
        cell = ws_res.cell(row=ctx_header_row, column=c_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = THIN_BORDER

    for offset, ctx_stat in enumerate(s.por_contexto, start=1):
        r_idx = ctx_header_row + offset
        ws_res.append(
            [
                ctx_stat.contexto_nombre,
                ctx_stat.archivo_nombre,
                ctx_stat.total_leidos_archivo,
                ctx_stat.total_en_rango,
                ctx_stat.descuentos_descartados,
                ctx_stat.otras_razones_descartadas,
                ctx_stat.devoluciones_validas,
            ]
        )
        for c_idx in range(1, len(ctx_headers) + 1):
            ws_res.cell(row=r_idx, column=c_idx).border = THIN_BORDER

    ws_res.column_dimensions["A"].width = 36
    ws_res.column_dimensions["B"].width = 32
    for col_letter in ("C", "D", "E", "F", "G"):
        ws_res.column_dimensions[col_letter].width = 22

    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest
