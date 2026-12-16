"""Lógica de normalización y cruce comparativo entre los 3 contextos de Mobilvendor."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from .config_manager import ContextConfig
from .excel_reader import cell_to_clean_str, read_mobilvendor_excel
from .filters import (
    RANGO_SEMANA,
    apply_strict_filters,
    extract_creation_date,
    get_date_range,
    strip_accents_upper,
)

ESTADO_PENDIENTE = "PENDIENTE POR TRASLADAR"
ESTADO_TRASLADADA = "YA TRASLADADA"
ESTADO_DISCREPANCIA = "REVISAR DISCREPANCIA"
ESTADO_ANULADO = "ANULADO EN ORIGEN"

AMOUNT_TOLERANCE = 0.05


@dataclass
class ContextProcessingStats:
    """Métricas de lectura y filtrado por contexto."""

    contexto_id: int
    contexto_nombre: str
    archivo_nombre: str
    total_leidos_archivo: int
    total_en_rango: int
    descuentos_descartados: int
    otras_razones_descartadas: int
    devoluciones_validas: int


@dataclass
class ComparisonSummary:
    """Resumen numérico global de la comparación."""

    fecha_inicio: Optional[date]
    fecha_fin: Optional[date]
    fecha_hoy: date
    total_leidos_archivo: int
    total_leidos_semana: int
    descuentos_descartados: int
    otras_razones_descartadas: int
    devoluciones_validas: int
    pendientes_por_trasladar: int
    ya_trasladadas: int
    discrepancias: int
    anulados_en_origen: int
    por_contexto: List[ContextProcessingStats] = field(default_factory=list)
    contexto_origen_nombre: str = ""
    contextos_destino_nombres: List[str] = field(default_factory=list)
    sin_cruce_destinos: int = 0
    date_range_mode: str = RANGO_SEMANA


@dataclass
class NormalizedRefund:
    """Representación normalizada de una devolución válida en el rango de la semana."""

    contexto_id: int
    contexto_nombre: str
    codigo: str
    fecha_creacion_str: str
    rif_original: str
    rif_norm: str
    cliente_codigo: str
    cliente_nombre: str
    canal_display: str
    es_canal_app: bool
    estatus_raw: str
    estatus_norm: str
    razon_raw: str
    razon_norm: str
    total: Optional[float]
    referencia_raw: str
    comentario_original: str
    comentario_limpio: str
    comentario_key: str
    numero_control: str
    raw_data: Dict[str, Any] = field(default_factory=dict)


@dataclass
class ComparisonRow:
    """Fila resultado del cruce comparativo lista para UI y exportación."""

    estado: str
    contexto_origen: str
    contexto_id: int
    contextos_cruce: str
    codigo: str
    fecha_creacion: str
    rif_original: str
    rif_norm: str
    cliente_nombre: str
    canal_venta: str
    estatus: str
    razon: str
    total: float
    comentario_limpio: str
    comentario_original: str
    referencia: str
    numero_control: str
    detalle: str


@dataclass
class UnmatchedTargetRow:
    """Devolución válida de un contexto destino (Agrofer / Roco 2013) sin cruce en origen."""

    contexto_nombre: str
    contexto_id: int
    codigo: str
    fecha_creacion: str
    rif_original: str
    rif_norm: str
    cliente_nombre: str
    canal_venta: str
    estatus: str
    razon: str
    total: float
    comentario_limpio: str
    comentario_original: str
    referencia: str
    numero_control: str
    motivo: str


@dataclass
class UnmatchedOriginRow:
    """Devolución del contexto origen ('flores') sin coincidencia en los contextos destino."""

    estado: str
    contexto_origen: str
    contexto_id: int
    codigo: str
    fecha_creacion: str
    rif_original: str
    rif_norm: str
    cliente_codigo: str
    cliente_nombre: str
    canal_venta: str
    estatus: str
    razon: str
    total: float
    comentario_limpio: str
    comentario_original: str
    comentario_key: str
    referencia: str
    numero_control: str
    detalle: str
    datos_excel: Dict[str, Any] = field(default_factory=dict)


@dataclass
class ComparisonResult:
    """Resultado completo de procesar y comparar los 3 archivos."""

    rows: List[ComparisonRow]
    summary: ComparisonSummary
    unmatched_targets: List[UnmatchedTargetRow] = field(default_factory=list)
    unmatched_origin: List[UnmatchedOriginRow] = field(default_factory=list)


def normalize_rif(value: Any) -> str:
    """Normaliza RIF/identificación quitando guiones, letras iniciales (V,J,E,G) y ceros a la izquierda."""
    raw = cell_to_clean_str(value).upper()
    if not raw:
        return ""
    cleaned = re.sub(r"[\s\-\./]+", "", raw)
    cleaned = re.sub(r"^[VJEG]+", "", cleaned)
    stripped = cleaned.lstrip("0")
    return stripped if stripped else ("0" if cleaned else "")


def extract_comment_display_and_key(comentario: Any, referencia: Any) -> Tuple[str, str]:
    """Extrae subcadena desde '@' en adelante o usa comentario limpio / Referencia."""
    com_str = cell_to_clean_str(comentario)
    ref_str = cell_to_clean_str(referencia)

    if "@" in com_str:
        display = com_str[com_str.index("@") :].strip()
    elif com_str:
        display = com_str
    else:
        display = ref_str

    if not display:
        return "", ""

    norm = unicodedata.normalize("NFKD", display)
    norm = "".join(ch for ch in norm if not unicodedata.combining(ch))
    norm = re.sub(r"\s+", " ", norm.lower()).strip()
    norm = re.sub(r"^@\s+", "@", norm)
    norm = norm.rstrip(" .")
    return display, norm


def parse_amount(value: Any) -> Optional[float]:
    """Convierte montos numéricos o con separadores locales a float."""
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if pd.isna(value):
            return None
        return float(value)

    text = cell_to_clean_str(value)
    if not text:
        return None

    cleaned = re.sub(r"[^\d,.\-]", "", text)
    if not cleaned or cleaned in {"-", ".", ","}:
        return None

    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        if re.search(r",\d{1,2}$", cleaned):
            cleaned = cleaned.replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")

    try:
        return float(cleaned)
    except ValueError:
        return None


def _format_datetime_display(value: Any) -> str:
    if isinstance(value, (datetime, pd.Timestamp)):
        if pd.isna(value):
            return ""
        return value.strftime("%d/%m/%Y %H:%M:%S")
    d = extract_creation_date(value)
    text = cell_to_clean_str(value)
    if text:
        return text
    return d.strftime("%d/%m/%Y") if d else ""


def _serialize_excel_row(row: pd.Series) -> Dict[str, Any]:
    """Convierte una fila del Excel en un diccionario serializable a JSON."""
    serialized: Dict[str, Any] = {}
    for col_name, value in row.items():
        key = str(col_name)
        if value is None:
            serialized[key] = ""
            continue
        try:
            if pd.isna(value):
                serialized[key] = ""
                continue
        except (TypeError, ValueError):
            pass

        if isinstance(value, (datetime, pd.Timestamp)):
            serialized[key] = value.strftime("%d/%m/%Y %H:%M:%S")
        elif isinstance(value, date):
            serialized[key] = value.strftime("%d/%m/%Y")
        elif isinstance(value, bool):
            serialized[key] = value
        elif isinstance(value, (int, float)):
            serialized[key] = int(value) if isinstance(value, float) and value.is_integer() else value
        else:
            serialized[key] = cell_to_clean_str(value)
    return serialized


def _build_normalized_refund(row: pd.Series, ctx: ContextConfig) -> NormalizedRefund:
    identificacion = cell_to_clean_str(row.get("Cliente (Identificación)", ""))
    cliente_cod = cell_to_clean_str(row.get("Cliente", ""))
    rif_original = identificacion or cliente_cod
    rif_norm = normalize_rif(rif_original)

    cliente_nombre = cell_to_clean_str(row.get("Cliente (Nombre)", "")) or cliente_cod

    canal_code = cell_to_clean_str(row.get("Canal de venta", ""))
    canal_name = cell_to_clean_str(row.get("Canal de venta (Nombre)", ""))
    canal_display = canal_name or canal_code
    es_canal_app = (
        strip_accents_upper(canal_code) == "APP"
        or strip_accents_upper(canal_name) == "APP"
    )

    estatus_raw = cell_to_clean_str(row.get("Estatus", ""))
    estatus_norm = strip_accents_upper(estatus_raw)

    razon_raw = cell_to_clean_str(row.get("Razón", ""))
    razon_norm = strip_accents_upper(razon_raw)

    comentario_original = cell_to_clean_str(row.get("Comentario", ""))
    referencia_raw = cell_to_clean_str(row.get("Referencia", ""))
    comentario_limpio, comentario_key = extract_comment_display_and_key(
        comentario_original, referencia_raw
    )

    return NormalizedRefund(
        contexto_id=ctx.id,
        contexto_nombre=ctx.nombre,
        codigo=cell_to_clean_str(row.get("Código", "")) or cell_to_clean_str(row.get("Id", "")),
        fecha_creacion_str=_format_datetime_display(row.get("Fecha de creación", "")),
        rif_original=rif_original,
        rif_norm=rif_norm,
        cliente_codigo=cliente_cod,
        cliente_nombre=cliente_nombre,
        canal_display=canal_display,
        es_canal_app=es_canal_app,
        estatus_raw=estatus_raw,
        estatus_norm=estatus_norm,
        razon_raw=razon_raw,
        razon_norm=razon_norm,
        total=parse_amount(row.get("Total", None)),
        referencia_raw=referencia_raw,
        comentario_original=comentario_original,
        comentario_limpio=comentario_limpio,
        comentario_key=comentario_key,
        numero_control=cell_to_clean_str(row.get("Numero de Control", "")),
        raw_data=_serialize_excel_row(row),
    )


def _find_target_candidates(
    rec: NormalizedRefund,
    others_by_key: Dict[Tuple[str, str], List[NormalizedRefund]],
) -> List[NormalizedRefund]:
    """Busca registros candidatos en otros contextos con igual RIF normalizado y comentario/ref."""
    if not (rec.rif_norm and rec.comentario_key):
        return []
    return [
        cand
        for cand in others_by_key.get((rec.rif_norm, rec.comentario_key), [])
        if cand.contexto_id != rec.contexto_id
    ]


def _classify_record(
    rec: NormalizedRefund,
    others_by_key: Dict[Tuple[str, str], List[NormalizedRefund]],
    candidates: Optional[List[NormalizedRefund]] = None,
) -> ComparisonRow:
    """Clasifica una devolución frente a los registros de los otros contextos."""
    if candidates is None:
        candidates = _find_target_candidates(rec, others_by_key)

    total_num = rec.total if rec.total is not None else 0.0

    # 1. ANULADO EN ORIGEN
    if rec.estatus_norm == "ANULADO":
        if candidates:
            cruce = ", ".join(f"{c.contexto_nombre} ({c.codigo})" for c in candidates)
            detalle = f"Documento con estatus Anulado en origen; coincide cliente/ref con: {cruce}."
        else:
            cruce = "—"
            detalle = "Documento con estatus Anulado en el contexto de origen."
        return ComparisonRow(
            estado=ESTADO_ANULADO,
            contexto_origen=rec.contexto_nombre,
            contexto_id=rec.contexto_id,
            contextos_cruce=cruce,
            codigo=rec.codigo,
            fecha_creacion=rec.fecha_creacion_str,
            rif_original=rec.rif_original,
            rif_norm=rec.rif_norm,
            cliente_nombre=rec.cliente_nombre,
            canal_venta=rec.canal_display,
            estatus=rec.estatus_raw,
            razon=rec.razon_raw,
            total=total_num,
            comentario_limpio=rec.comentario_limpio,
            comentario_original=rec.comentario_original,
            referencia=rec.referencia_raw,
            numero_control=rec.numero_control,
            detalle=detalle,
        )

    # 2. Existen candidatos en otros contextos con mismo cliente y comentario/referencia
    if candidates:
        exact_matches: List[NormalizedRefund] = []
        discrepancies: List[str] = []
        matched_contexts: List[str] = []

        for cand in candidates:
            matched_contexts.append(f"{cand.contexto_nombre} ({cand.codigo})")
            reasons: List[str] = []

            if rec.total is None or cand.total is None:
                reasons.append("Total no numérico")
            elif abs(rec.total - cand.total) > AMOUNT_TOLERANCE:
                reasons.append(
                    f"Total difiere ({rec.total:.2f} vs {cand.total:.2f})"
                )

            if rec.estatus_norm != cand.estatus_norm:
                reasons.append(
                    f"Estatus difiere ({rec.estatus_raw or 'N/D'} vs {cand.estatus_raw or 'N/D'})"
                )

            if reasons:
                discrepancies.append(f"{cand.contexto_nombre} [{cand.codigo}]: {'; '.join(reasons)}")
            else:
                exact_matches.append(cand)

        cruce_str = ", ".join(matched_contexts)

        if exact_matches and not discrepancies:
            return ComparisonRow(
                estado=ESTADO_TRASLADADA,
                contexto_origen=rec.contexto_nombre,
                contexto_id=rec.contexto_id,
                contextos_cruce=cruce_str,
                codigo=rec.codigo,
                fecha_creacion=rec.fecha_creacion_str,
                rif_original=rec.rif_original,
                rif_norm=rec.rif_norm,
                cliente_nombre=rec.cliente_nombre,
                canal_venta=rec.canal_display,
                estatus=rec.estatus_raw,
                razon=rec.razon_raw,
                total=total_num,
                comentario_limpio=rec.comentario_limpio,
                comentario_original=rec.comentario_original,
                referencia=rec.referencia_raw,
                numero_control=rec.numero_control,
                detalle=f"Coincide cliente, referencia/comentario y monto en: {cruce_str}.",
            )

        return ComparisonRow(
            estado=ESTADO_DISCREPANCIA,
            contexto_origen=rec.contexto_nombre,
            contexto_id=rec.contexto_id,
            contextos_cruce=cruce_str,
            codigo=rec.codigo,
            fecha_creacion=rec.fecha_creacion_str,
            rif_original=rec.rif_original,
            rif_norm=rec.rif_norm,
            cliente_nombre=rec.cliente_nombre,
            canal_venta=rec.canal_display,
            estatus=rec.estatus_raw,
            razon=rec.razon_raw,
            total=total_num,
            comentario_limpio=rec.comentario_limpio,
            comentario_original=rec.comentario_original,
            referencia=rec.referencia_raw,
            numero_control=rec.numero_control,
            detalle=" | ".join(discrepancies),
        )

    # 3. Sin equivalente en otros contextos
    if rec.es_canal_app and rec.razon_norm == "DEVOLUCION" and rec.estatus_norm == "COMPLETO":
        estado = ESTADO_PENDIENTE
        detalle = "Devolución APP Completa sin equivalente registrado en los otros contextos."
    else:
        estado = ESTADO_DISCREPANCIA
        motivos = []
        if not rec.rif_norm or not rec.comentario_key:
            motivos.append("Falta RIF o comentario/referencia para cruce")
        else:
            motivos.append("Sin equivalente en otros contextos")
        motivos.append(f"Canal: {rec.canal_display or 'N/D'}")
        motivos.append(f"Estatus: {rec.estatus_raw or 'N/D'}")
        detalle = "; ".join(motivos) + "."

    return ComparisonRow(
        estado=estado,
        contexto_origen=rec.contexto_nombre,
        contexto_id=rec.contexto_id,
        contextos_cruce="—",
        codigo=rec.codigo,
        fecha_creacion=rec.fecha_creacion_str,
        rif_original=rec.rif_original,
        rif_norm=rec.rif_norm,
        cliente_nombre=rec.cliente_nombre,
        canal_venta=rec.canal_display,
        estatus=rec.estatus_raw,
        razon=rec.razon_raw,
        total=total_num,
        comentario_limpio=rec.comentario_limpio,
        comentario_original=rec.comentario_original,
        referencia=rec.referencia_raw,
        numero_control=rec.numero_control,
        detalle=detalle,
    )


def resolve_origin_context(contexts: List[ContextConfig]) -> ContextConfig:
    """Determina el contexto origen base ('flores' si existe; si no, el primer contexto)."""
    if not contexts:
        raise ValueError("Se requiere al menos un contexto configurado.")
    for ctx in contexts:
        if strip_accents_upper(ctx.nombre) == "FLORES":
            return ctx
    return contexts[0]


def compare_three_excels(
    contexts: List[ContextConfig],
    file_paths: List[Path | str],
    reference_today: Optional[date] = None,
    date_range_mode: str = RANGO_SEMANA,
) -> ComparisonResult:
    """Lee, filtra y compara las devoluciones del contexto origen ('flores') contra los otros 2."""
    if len(contexts) != 3 or len(file_paths) != 3:
        raise ValueError("Se requieren exactamente 3 contextos y 3 archivos Excel.")

    origin_ctx = resolve_origin_context(contexts)
    target_names = [ctx.nombre for ctx in contexts if ctx.id != origin_ctx.id]

    origin_records: List[NormalizedRefund] = []
    target_records: List[NormalizedRefund] = []
    per_context_stats: List[ContextProcessingStats] = []
    inicio_sem, fin_sem, hoy = get_date_range(date_range_mode, reference_today)

    for ctx, path in zip(contexts, file_paths):
        path_obj = Path(path)
        df_raw, _ = read_mobilvendor_excel(path_obj)
        filtered = apply_strict_filters(
            df_raw,
            reference_today=reference_today,
            date_range_mode=date_range_mode,
        )
        inicio_sem = filtered.fecha_inicio
        fin_sem = filtered.fecha_fin
        hoy = filtered.fecha_hoy

        per_context_stats.append(
            ContextProcessingStats(
                contexto_id=ctx.id,
                contexto_nombre=ctx.nombre,
                archivo_nombre=path_obj.name,
                total_leidos_archivo=filtered.total_leidos_archivo,
                total_en_rango=filtered.total_en_rango,
                descuentos_descartados=filtered.descuentos_descartados,
                otras_razones_descartadas=filtered.otras_razones_descartadas,
                devoluciones_validas=filtered.devoluciones_validas,
            )
        )

        bucket = origin_records if ctx.id == origin_ctx.id else target_records
        for _, row in filtered.df.iterrows():
            bucket.append(_build_normalized_refund(row, ctx))

    # Indexar solo los contextos destino por (rif_norm, comentario_key) para cruzar contra origen
    targets_by_key: Dict[Tuple[str, str], List[NormalizedRefund]] = {}
    for rec in target_records:
        if rec.rif_norm and rec.comentario_key:
            targets_by_key.setdefault((rec.rif_norm, rec.comentario_key), []).append(rec)

    comparison_rows: List[ComparisonRow] = []
    unmatched_origin: List[UnmatchedOriginRow] = []
    for rec in origin_records:
        candidates = _find_target_candidates(rec, targets_by_key)
        comp_row = _classify_record(rec, targets_by_key, candidates=candidates)
        comparison_rows.append(comp_row)

        if not candidates and rec.estatus_norm != "ANULADO":
            unmatched_origin.append(
                UnmatchedOriginRow(
                    estado=comp_row.estado,
                    contexto_origen=rec.contexto_nombre,
                    contexto_id=rec.contexto_id,
                    codigo=rec.codigo,
                    fecha_creacion=rec.fecha_creacion_str,
                    rif_original=rec.rif_original,
                    rif_norm=rec.rif_norm,
                    cliente_codigo=rec.cliente_codigo,
                    cliente_nombre=rec.cliente_nombre,
                    canal_venta=rec.canal_display,
                    estatus=rec.estatus_raw,
                    razon=rec.razon_raw,
                    total=comp_row.total,
                    comentario_limpio=rec.comentario_limpio,
                    comentario_original=rec.comentario_original,
                    comentario_key=rec.comentario_key,
                    referencia=rec.referencia_raw,
                    numero_control=rec.numero_control,
                    detalle=comp_row.detalle,
                    datos_excel=dict(rec.raw_data),
                )
            )

    # Detectar devoluciones de los contextos destino (Agrofer / Roco 2013) sin cruce en origen
    origin_keys = {
        (rec.rif_norm, rec.comentario_key)
        for rec in origin_records
        if rec.rif_norm and rec.comentario_key
    }
    unmatched_targets: List[UnmatchedTargetRow] = []
    for rec in target_records:
        has_key = bool(rec.rif_norm and rec.comentario_key)
        if has_key and (rec.rif_norm, rec.comentario_key) in origin_keys:
            continue
        motivo = (
            f"Sin equivalente encontrado en {origin_ctx.nombre}."
            if has_key
            else f"Falta RIF o comentario/referencia para cruzar con {origin_ctx.nombre}."
        )
        unmatched_targets.append(
            UnmatchedTargetRow(
                contexto_nombre=rec.contexto_nombre,
                contexto_id=rec.contexto_id,
                codigo=rec.codigo,
                fecha_creacion=rec.fecha_creacion_str,
                rif_original=rec.rif_original,
                rif_norm=rec.rif_norm,
                cliente_nombre=rec.cliente_nombre,
                canal_venta=rec.canal_display,
                estatus=rec.estatus_raw,
                razon=rec.razon_raw,
                total=rec.total if rec.total is not None else 0.0,
                comentario_limpio=rec.comentario_limpio,
                comentario_original=rec.comentario_original,
                referencia=rec.referencia_raw,
                numero_control=rec.numero_control,
                motivo=motivo,
            )
        )
    unmatched_targets.sort(key=lambda r: (r.contexto_id, r.cliente_nombre, r.codigo))

    # Ordenar priorizando pendientes y discrepancias primero
    priority = {
        ESTADO_PENDIENTE: 0,
        ESTADO_DISCREPANCIA: 1,
        ESTADO_TRASLADADA: 2,
        ESTADO_ANULADO: 3,
    }
    comparison_rows.sort(
        key=lambda r: (priority.get(r.estado, 9), r.contexto_id, r.cliente_nombre, r.codigo)
    )
    unmatched_origin.sort(
        key=lambda r: (priority.get(r.estado, 9), r.contexto_id, r.cliente_nombre, r.codigo)
    )

    summary = ComparisonSummary(
        fecha_inicio=inicio_sem,
        fecha_fin=fin_sem,
        fecha_hoy=hoy,
        total_leidos_archivo=sum(s.total_leidos_archivo for s in per_context_stats),
        total_leidos_semana=sum(s.total_en_rango for s in per_context_stats),
        descuentos_descartados=sum(s.descuentos_descartados for s in per_context_stats),
        otras_razones_descartadas=sum(s.otras_razones_descartadas for s in per_context_stats),
        devoluciones_validas=len(origin_records),
        pendientes_por_trasladar=sum(1 for r in comparison_rows if r.estado == ESTADO_PENDIENTE),
        ya_trasladadas=sum(1 for r in comparison_rows if r.estado == ESTADO_TRASLADADA),
        discrepancias=sum(1 for r in comparison_rows if r.estado == ESTADO_DISCREPANCIA),
        anulados_en_origen=sum(1 for r in comparison_rows if r.estado == ESTADO_ANULADO),
        por_contexto=per_context_stats,
        contexto_origen_nombre=origin_ctx.nombre,
        contextos_destino_nombres=target_names,
        sin_cruce_destinos=len(unmatched_targets),
        date_range_mode=date_range_mode,
    )

    return ComparisonResult(
        rows=comparison_rows,
        summary=summary,
        unmatched_targets=unmatched_targets,
        unmatched_origin=unmatched_origin,
    )
