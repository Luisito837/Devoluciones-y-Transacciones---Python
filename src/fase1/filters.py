"""Reglas estrictas de filtrado: semana actual excluyendo HOY y exclusión de descuentos."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Any, Optional

import pandas as pd

from .excel_reader import cell_to_clean_str

# Palabras clave de descuentos financieros/comerciales en Comentario o Concepto
DISCOUNT_KEYWORDS_PATTERN = re.compile(
    r"\b(?:DSCTO|PRONTO\s+PAGO|PAGO\s+OPORTUNO|DESCFINANCIERO|DESCUENTO\s+FINANCIERO|DESCUENTO\s+COMERCIAL)\b",
    flags=re.IGNORECASE,
)


@dataclass
class FilteredContextResult:
    """Resultado del filtrado estricto aplicado a un contexto."""

    df: pd.DataFrame
    fecha_inicio: date
    fecha_fin: date
    fecha_hoy: date
    total_leidos_archivo: int
    total_en_rango: int
    descuentos_descartados: int
    otras_razones_descartadas: int
    devoluciones_validas: int


def get_current_week_range_excluding_today(
    reference_today: Optional[date] = None,
) -> tuple[date, date, date]:
    """Devuelve (inicio_semana_lunes, fin_ayer, hoy) para la semana actual excluyendo hoy."""
    hoy = reference_today if reference_today is not None else date.today()
    inicio_semana = hoy - timedelta(days=hoy.weekday())
    fin_semana = hoy - timedelta(days=1)
    return inicio_semana, fin_semana, hoy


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
) -> FilteredContextResult:
    """Aplica filtros estrictos de semana actual (excluyendo HOY) y exclusión de descuentos."""
    inicio_semana, fin_semana, hoy = get_current_week_range_excluding_today(reference_today)
    total_leidos_archivo = len(df)

    if total_leidos_archivo == 0 or fin_semana < inicio_semana:
        return FilteredContextResult(
            df=df.iloc[0:0].copy(),
            fecha_inicio=inicio_semana,
            fecha_fin=fin_semana,
            fecha_hoy=hoy,
            total_leidos_archivo=total_leidos_archivo,
            total_en_rango=0,
            descuentos_descartados=0,
            otras_razones_descartadas=0,
            devoluciones_validas=0,
        )

    work = df.copy()
    work["_fecha_creacion_date"] = work["Fecha de creación"].map(extract_creation_date)

    # Regla 1: Semana actual completa (desde el lunes) excluyendo el día de HOY y semanas anteriores
    range_mask = work["_fecha_creacion_date"].map(
        lambda d: d is not None and inicio_semana <= d <= fin_semana
    )
    df_rango = work.loc[range_mask].copy()
    total_en_rango = len(df_rango)

    if total_en_rango == 0:
        return FilteredContextResult(
            df=df_rango.drop(columns=["_fecha_creacion_date"]),
            fecha_inicio=inicio_semana,
            fecha_fin=fin_semana,
            fecha_hoy=hoy,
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

    df_valid = df_rango.loc[keep_indices].drop(columns=["_fecha_creacion_date"]).reset_index(drop=True)

    return FilteredContextResult(
        df=df_valid,
        fecha_inicio=inicio_semana,
        fecha_fin=fin_semana,
        fecha_hoy=hoy,
        total_leidos_archivo=total_leidos_archivo,
        total_en_rango=total_en_rango,
        descuentos_descartados=descuentos_descartados,
        otras_razones_descartadas=otras_razones_descartadas,
        devoluciones_validas=len(df_valid),
    )
