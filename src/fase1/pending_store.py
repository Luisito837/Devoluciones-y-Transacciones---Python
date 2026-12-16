"""Persistencia local de devoluciones de origen (flores) sin coincidencia en destinos."""

from __future__ import annotations

import json
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List

from .comparator import (
    ESTADO_DISCREPANCIA,
    ESTADO_PENDIENTE,
    ComparisonResult,
    UnmatchedOriginRow,
)

DEFAULT_PENDING_ORIGIN_PATH = (
    Path(__file__).resolve().parents[2] / "flores_sin_coincidencia.json"
)


class PendingOriginStore:
    """Guarda y carga los registros de flores que no coinciden en Agrofer ni Roco."""

    def __init__(self, store_path: Path | str | None = None) -> None:
        self.store_path = Path(store_path) if store_path else DEFAULT_PENDING_ORIGIN_PATH

    def exists(self) -> bool:
        return self.store_path.is_file()

    def save(self, result: ComparisonResult) -> Path:
        """Guarda en JSON las devoluciones de origen sin coincidencia en destinos."""
        s = result.summary
        records = result.unmatched_origin
        payload: Dict[str, Any] = {
            "fecha_guardado": datetime.now().isoformat(timespec="seconds"),
            "contexto_origen": s.contexto_origen_nombre,
            "contextos_destino": list(s.contextos_destino_nombres),
            "rango": {
                "modo": s.date_range_mode,
                "fecha_inicio": s.fecha_inicio.isoformat() if s.fecha_inicio else None,
                "fecha_fin": s.fecha_fin.isoformat() if s.fecha_fin else None,
                "fecha_hoy": s.fecha_hoy.isoformat(),
            },
            "total_registros": len(records),
            "total_pendientes": sum(1 for r in records if r.estado == ESTADO_PENDIENTE),
            "total_discrepancias_sin_cruce": sum(
                1 for r in records if r.estado == ESTADO_DISCREPANCIA
            ),
            "registros": [asdict(row) for row in records],
        }
        self.store_path.parent.mkdir(parents=True, exist_ok=True)
        self.store_path.write_text(
            json.dumps(payload, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        return self.store_path

    def load_payload(self) -> Dict[str, Any]:
        """Carga el payload JSON completo si existe; si falta o es inválido, devuelve vacío."""
        if not self.exists():
            return {}
        try:
            data = json.loads(self.store_path.read_text(encoding="utf-8"))
            return data if isinstance(data, dict) else {}
        except (OSError, ValueError, TypeError, json.JSONDecodeError):
            return {}

    def load(self) -> List[UnmatchedOriginRow]:
        """Carga la lista de registros de origen sin coincidencia guardados en disco."""
        payload = self.load_payload()
        raw_records = payload.get("registros", [])
        if not isinstance(raw_records, list):
            return []

        rows: List[UnmatchedOriginRow] = []
        for item in raw_records:
            if not isinstance(item, dict):
                continue
            try:
                rows.append(
                    UnmatchedOriginRow(
                        estado=str(item.get("estado", "")),
                        contexto_origen=str(item.get("contexto_origen", "")),
                        contexto_id=int(item.get("contexto_id", 1)),
                        codigo=str(item.get("codigo", "")),
                        fecha_creacion=str(item.get("fecha_creacion", "")),
                        rif_original=str(item.get("rif_original", "")),
                        rif_norm=str(item.get("rif_norm", "")),
                        cliente_codigo=str(item.get("cliente_codigo", "")),
                        cliente_nombre=str(item.get("cliente_nombre", "")),
                        canal_venta=str(item.get("canal_venta", "")),
                        estatus=str(item.get("estatus", "")),
                        razon=str(item.get("razon", "")),
                        total=float(item.get("total", 0.0)),
                        comentario_limpio=str(item.get("comentario_limpio", "")),
                        comentario_original=str(item.get("comentario_original", "")),
                        comentario_key=str(item.get("comentario_key", "")),
                        referencia=str(item.get("referencia", "")),
                        numero_control=str(item.get("numero_control", "")),
                        detalle=str(item.get("detalle", "")),
                        datos_excel=dict(item.get("datos_excel", {}) or {}),
                    )
                )
            except (TypeError, ValueError):
                continue
        return rows
