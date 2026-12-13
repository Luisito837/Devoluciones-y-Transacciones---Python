"""Lectura robusta y detección dinámica de encabezados para reportes Excel de Mobilvendor."""

from __future__ import annotations

import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
import pandas as pd


class ExcelFormatError(ValueError):
    """Error lanzado cuando un archivo Excel no coincide con la estructura esperada."""


REQUIRED_HEADER_MARKERS = {"id", "codigo", "cliente", "total"}
REQUIRED_PROCESS_COLUMNS = ("Id", "Código", "Fecha de creación", "Estatus", "Cliente", "Total")

# Mapeo canónico de nombres esperados en el reporte RefundModel.xlsx de Mobilvendor
CANONICAL_COLUMNS: Dict[str, str] = {
    "id": "Id",
    "concept code": "Concept code",
    "concept origin": "Concept origin",
    "concepto": "Concepto",
    "codigo": "Código",
    "comentario": "Comentario",
    "fecha de creacion": "Fecha de creación",
    "tipo": "Tipo",
    "estatus": "Estatus",
    "cliente": "Cliente",
    "cliente (nombre)": "Cliente (Nombre)",
    "cliente (identificacion)": "Cliente (Identificación)",
    "direccion": "Dirección",
    "lista de precios": "Lista de precios",
    "lista de precios (nombre)": "Lista de precios (Nombre)",
    "bodega de destino": "Bodega de destino",
    "bodega de destino (nombre)": "Bodega de destino (Nombre)",
    "canal de venta": "Canal de venta",
    "canal de venta (nombre)": "Canal de venta (Nombre)",
    "usuario": "Usuario",
    "usuario (nombre)": "Usuario (Nombre)",
    "oficina": "Oficina",
    "oficina (nombre)": "Oficina (Nombre)",
    "base de iva 16%": "Base de IVA 16%",
    "valor de iva 16%": "Valor de IVA 16%",
    "subtotal": "Subtotal",
    "descuento, %": "Descuento, %",
    "descuento": "Descuento",
    "impuestos": "Impuestos",
    "total": "Total",
    "numero de control": "Numero de Control",
    "referencia": "Referencia",
    "fecha de ingreso": "Fecha de ingreso",
    "caracteristicas": "Características",
    "razon": "Razón",
    "reporte tributario": "Reporte Tributario",
    "ruta": "Ruta",
    "referencia (datos)": "Referencia (Datos)",
    "estatus de proceso": "Estatus de proceso",
}


def normalize_label(value: Any) -> str:
    """Normaliza etiquetas de encabezados eliminando tildes, espacios múltiples y mayúsculas."""
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return " ".join(text.lower().split())


def cell_to_clean_str(value: Any) -> str:
    """Convierte valores de celda a texto preservando identificadores sin sufijo '.0'."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if pd.isna(value):
            return ""
        if value.is_integer():
            return str(int(value))
        return str(value)
    text = str(value).strip()
    if text.lower() in {"nan", "none", "nat"}:
        return ""
    return text


def detect_header_row(rows: List[Tuple[Any, ...]], max_scan_rows: int = 40) -> int:
    """Detecta dinámicamente el índice (0-based) de la fila de encabezados."""
    for idx, row in enumerate(rows[:max_scan_rows]):
        normalized_cells = {normalize_label(cell) for cell in row if cell is not None}
        if REQUIRED_HEADER_MARKERS.issubset(normalized_cells):
            return idx
    raise ExcelFormatError(
        "No se detectó la fila de encabezados con las columnas clave "
        "('Id', 'Código', 'Cliente', 'Total'). Verifica que sea un reporte de Mobilvendor."
    )


def _deduplicate_headers(raw_headers: List[Any]) -> List[str]:
    """Asigna nombres canónicos y evita colisiones por encabezados repetidos o vacíos."""
    seen: Dict[str, int] = {}
    headers: List[str] = []
    for idx, raw in enumerate(raw_headers):
        norm = normalize_label(raw)
        if not norm:
            base = f"Columna_{idx + 1}"
        else:
            base = CANONICAL_COLUMNS.get(norm, str(raw).strip())

        count = seen.get(base, 0) + 1
        seen[base] = count
        headers.append(base if count == 1 else f"{base}_{count}")
    return headers


def read_mobilvendor_excel(file_path: Path | str) -> Tuple[pd.DataFrame, int]:
    """Lee un Excel exportado por Mobilvendor detectando su encabezado dinámicamente.

    Retorna:
        (DataFrame con los registros limpios, índice 0-based de la fila de encabezado)
    """
    path = Path(file_path)
    if not path.is_file():
        raise FileNotFoundError(f"No se encontró el archivo: {path}")

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = wb.active
        all_rows = list(sheet.iter_rows(values_only=True))
    finally:
        wb.close()

    if not all_rows:
        raise ExcelFormatError(f"El archivo '{path.name}' está vacío.")

    header_idx = detect_header_row(all_rows)
    raw_header_row = list(all_rows[header_idx])

    # Recortar columnas vacías al final del encabezado
    last_non_empty = len(raw_header_row) - 1
    while last_non_empty >= 0 and not normalize_label(raw_header_row[last_non_empty]):
        last_non_empty -= 1

    if last_non_empty < 0:
        raise ExcelFormatError(f"La fila de encabezados en '{path.name}' está vacía.")

    headers = _deduplicate_headers(raw_header_row[: last_non_empty + 1])
    width = len(headers)

    data_rows: List[List[Any]] = []
    for row in all_rows[header_idx + 1 :]:
        sliced = list(row[:width])
        if len(sliced) < width:
            sliced.extend([None] * (width - len(sliced)))
        if any(cell is not None and str(cell).strip() != "" for cell in sliced):
            data_rows.append(sliced)

    df = pd.DataFrame(data_rows, columns=headers)

    # Validar columnas mínimas de negocio
    missing = [col for col in REQUIRED_PROCESS_COLUMNS if col not in df.columns]
    if missing:
        raise ExcelFormatError(
            f"Al archivo '{path.name}' le faltan columnas obligatorias: {', '.join(missing)}."
        )

    # Descartar filas de totales/pie sin Id ni Código
    id_series = df["Id"].map(cell_to_clean_str)
    cod_series = df["Código"].map(cell_to_clean_str)
    valid_mask = (id_series != "") | (cod_series != "")
    df = df.loc[valid_mask].reset_index(drop=True)

    return df, header_idx
