"""Reglas estrictas de filtrado: rango de fechas configurable (sin HOY, o todos) y exclusión de descuentos."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Any, Optional

import pandas as pd

from .excel_reader import cell_to_clean_str

RANGO_AYER = "ayer"
RANGO_SEMANA = "semana"
RANGO_MES = "mes"
RANGO_TODOS = "todos"

DATE_RANGE_OPTIONS: tuple[tuple[str, str], ...] = (
    (RANGO_AYER, "Hasta ayer (solo ayer)"),
    (RANGO_SEMANA, "Hasta la semana (semana actual)"),
    (RANGO_MES, "Hasta el mes completo (30 días)"),
    (RANGO_TODOS, "Revisar todos (sin límite)"),
)
VALID_DATE_RANGE_MODES = {mode for mode, _ in DATE_RANGE_OPTIONS}

# Palabras clave de descuentos financieros/comerciales en Comentario o Concepto
DISCOUNT_KEYWORDS_PATTERN = re.compile(
    r"\b(?:DSCTO|PRONTO\s+PAGO|PAGO\s+OPORTUNO|DESCFINANCIERO|DESCUENTO\s+FINANCIERO|DESCUENTO\s+COMERCIAL)\b",
    flags=re.IGNORECASE,
)


@dataclass
class FilteredContextResult:
    """Resultado del filtrado estricto aplicado a un contexto."""

    df: pd.DataFrame
    fecha_inicio: Optional[date]
    fecha_fin: Optional[date]
    fecha_hoy: date
    total_leidos_archivo: int
    total_en_rango: int
    descuentos_descartados: int
    otras_razones_descartadas: int
    devoluciones_validas: int
    date_range_mode: str = RANGO_SEMANA


def get_date_range(
    mode: str = RANGO_SEMANA,
    reference_today: Optional[date] = None,
) -> tuple[Optional[date], Optional[date], date]:
    """Devuelve (fecha_inicio, fecha_fin, hoy) según el modo elegido.

    Los modos acotados ('ayer', 'semana', 'mes') excluyen el día de HOY (cierran en ayer).
    El modo 'todos' retorna (None, None, hoy) para no aplicar filtro por fecha.
    """
    if mode not in VALID_DATE_RANGE_MODES:
        raise ValueError(
            f"Modo de rango de fechas inválido: {mode!r}. "
            f"Opciones válidas: {', '.join(sorted(VALID_DATE_RANGE_MODES))}."
        )

    hoy = reference_today if reference_today is not None else date.today()
    ayer = hoy - timedelta(days=1)

    if mode == RANGO_AYER:
        return ayer, ayer, hoy
    if mode == RANGO_SEMANA:
        inicio_semana = hoy - timedelta(days=hoy.weekday())
        return inicio_semana, ayer, hoy
    if mode == RANGO_MES:
        inicio_30_dias = hoy - timedelta(days=30)
        return inicio_30_dias, ayer, hoy
    return None, None, hoy


def get_current_week_range_excluding_today(
    reference_today: Optional[date] = None,
) -> tuple[date, date, date]:
    """Devuelve (inicio_semana_lunes, fin_ayer, hoy) para la semana actual excluyendo hoy."""
    inicio, fin, hoy = get_date_range(RANGO_SEMANA, reference_today=reference_today)
    assert inicio is not None and fin is not None
    return inicio, fin, hoy


def format_date_range_description(
    mode: str,
    fecha_inicio: Optional[date],
    fecha_fin: Optional[date],
    fecha_hoy: date,
) -> str:
    """Genera una descripción legible del rango de fechas evaluado."""
    if mode == RANGO_TODOS or fecha_inicio is None or fecha_fin is None:
        return "Todos los registros del Excel (sin filtro de fecha)"
    if mode == RANGO_AYER:
        return (
            f"Hasta ayer ({fecha_inicio.strftime('%d/%m/%Y')}, "
            f"excluye hoy {fecha_hoy.strftime('%d/%m/%Y')})"
        )
    if mode == RANGO_MES:
        return (
            f"Últimos 30 días sin hoy ({fecha_inicio.strftime('%d/%m/%Y')} al "
            f"{fecha_fin.strftime('%d/%m/%Y')}, excluye hoy {fecha_hoy.strftime('%d/%m/%Y')})"
        )
    if fecha_fin >= fecha_inicio:
        return (
            f"Semana actual sin hoy ({fecha_inicio.strftime('%d/%m/%Y')} al "
            f"{fecha_fin.strftime('%d/%m/%Y')}, excluye hoy {fecha_hoy.strftime('%d/%m/%Y')})"
        )
    return (
        f"Semana actual sin hoy (hoy es lunes {fecha_hoy.strftime('%d/%m/%Y')}, "
        "sin días cerrados previos)"
    )


def strip_accents_upper(value: Any) -> str:
    """Convierte a mayúsculas sin tildes y con espacios colapsados."""
    text = cell_to_clean_str(value)
    if not text:
        return ""
    norm = unicodedata.normalize("NFKD", text)
    norm = "".join(ch for ch in norm if not unicodedata.combining(ch))
    return " ".join(norm.upper().split())


def extract_creation_date(value: Any) -> Optional[date]:
    """Extrae únicamente la fecha (date) de 'Fecha de creación' respetando DD/MM/YYYY."""
    if value is None:
        return None
    if isinstance(value, pd.Timestamp):
        return None if pd.isna(value) else value.date()
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = cell_to_clean_str(value)
    if not text:
        return None

    for fmt in (
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%d/%m/%Y",
        "%d-%m-%Y %H:%M:%S",
        "%d-%m-%Y %H:%M",
        "%d-%m-%Y",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d",
    ):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue

    parsed = pd.to_datetime(text, dayfirst=True, errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.date()


def is_discount_row(razon: Any, comentario: Any, concepto: Any) -> tuple[bool, bool]:
    """Evalúa si un registro corresponde a descuento o a una razón distinta de DEVOLUCION.

    Retorna:
        (es_descuento, es_devolucion_valida)
    """
    razon_norm = strip_accents_upper(razon)
    comentario_norm = strip_accents_upper(comentario)
    concepto_norm = strip_accents_upper(concepto)

    # 1. Cualquier Razón con DESCFINANCIERO o DESC / DESCUENTO se descarta como descuento
    if "DESC" in razon_norm:
        return True, False

    # 2. Solo se conservan registros con Razón == DEVOLUCION
    if razon_norm != "DEVOLUCION":
        return False, False

    # 3. Descartar descuentos financieros/comerciales aunque vengan marcados como DEVOLUCION
    if DISCOUNT_KEYWORDS_PATTERN.search(comentario_norm) or DISCOUNT_KEYWORDS_PATTERN.search(concepto_norm):
        return True, False

    # Si el Concepto menciona explícitamente DESCUENTO (pero no error de facturación), descartar
    if "DESCUENTO" in concepto_norm:
        return True, False

    return False, True


def apply_strict_filters(
    df: pd.DataFrame,
    reference_today: Optional[date] = None,
    date_range_mode: str = RANGO_SEMANA,
) -> FilteredContextResult:
    """Aplica filtros de rango de fechas (o todos) y exclusión de descuentos."""
    fecha_inicio, fecha_fin, hoy = get_date_range(date_range_mode, reference_today)
    total_leidos_archivo = len(df)

    empty_range = (
        fecha_inicio is not None
        and fecha_fin is not None
        and fecha_fin < fecha_inicio
    )
    if total_leidos_archivo == 0 or empty_range:
        return FilteredContextResult(
            df=df.iloc[0:0].copy(),
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
            fecha_hoy=hoy,
            date_range_mode=date_range_mode,
            total_leidos_archivo=total_leidos_archivo,
            total_en_rango=0,
            descuentos_descartados=0,
            otras_razones_descartadas=0,
            devoluciones_validas=0,
        )

    if fecha_inicio is None or fecha_fin is None:
        df_rango = df.copy()
    else:
        dates = df["Fecha de creación"].map(extract_creation_date)
        range_mask = dates.map(
            lambda d: d is not None and fecha_inicio <= d <= fecha_fin
        )
        df_rango = df.loc[range_mask].copy()

    total_en_rango = len(df_rango)

    if total_en_rango == 0:
        return FilteredContextResult(
            df=df_rango,
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
            fecha_hoy=hoy,
            date_range_mode=date_range_mode,
            total_leidos_archivo=total_leidos_archivo,
            total_en_rango=0,
            descuentos_descartados=0,
            otras_razones_descartadas=0,
            devoluciones_validas=0,
        )

    razon_col = df_rango["Razón"] if "Razón" in df_rango.columns else pd.Series([""] * total_en_rango, index=df_rango.index)
    comentario_col = (
        df_rango["Comentario"]
        if "Comentario" in df_rango.columns
        else pd.Series([""] * total_en_rango, index=df_rango.index)
    )
    concepto_col = (
        df_rango["Concepto"]
        if "Concepto" in df_rango.columns
        else pd.Series([""] * total_en_rango, index=df_rango.index)
    )

    descuentos_descartados = 0
    otras_razones_descartadas = 0
    keep_indices = []

    for idx in df_rango.index:
        es_descuento, es_valida = is_discount_row(
            razon_col.loc[idx],
            comentario_col.loc[idx],
            concepto_col.loc[idx],
        )
        if es_descuento:
            descuentos_descartados += 1
        elif es_valida:
            keep_indices.append(idx)
        else:
            otras_razones_descartadas += 1

    df_valid = df_rango.loc[keep_indices].reset_index(drop=True)

    return FilteredContextResult(
        df=df_valid,
        fecha_inicio=fecha_inicio,
        fecha_fin=fecha_fin,
        fecha_hoy=hoy,
        date_range_mode=date_range_mode,
        total_leidos_archivo=total_leidos_archivo,
        total_en_rango=total_en_rango,
        descuentos_descartados=descuentos_descartados,
        otras_razones_descartadas=otras_razones_descartadas,
        devoluciones_validas=len(df_valid),
    )
