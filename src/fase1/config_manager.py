"""Gestión persistente de credenciales y nombres de los 3 contextos de Mobilvendor."""

from __future__ import annotations

import json
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import List


DEFAULT_CONFIG_PATH = Path(__file__).resolve().parents[2] / "config_contextos.json"
NUM_CONTEXTS = 3


@dataclass
class ContextConfig:
    """Representa la configuración de un contexto de Mobilvendor."""

    id: int
    nombre: str
    usuario: str
    clave: str

    def is_valid(self) -> bool:
        return bool(self.nombre.strip() and self.usuario.strip() and self.clave.strip())


def default_contexts() -> List[ContextConfig]:
    """Devuelve la estructura inicial por defecto para los 3 contextos."""
    return [
        ContextConfig(id=i, nombre=f"Contexto {i}", usuario="", clave="")
        for i in range(1, NUM_CONTEXTS + 1)
    ]


class ConfigManager:
    """Administra la lectura y escritura local en JSON de los 3 contextos."""

    def __init__(self, config_path: Path | str | None = None) -> None:
        self.config_path = Path(config_path) if config_path else DEFAULT_CONFIG_PATH

    def exists(self) -> bool:
        return self.config_path.is_file()

    def load(self) -> List[ContextConfig]:
        """Carga los 3 contextos desde JSON; si falta o es inválido, devuelve valores base."""
        if not self.exists():
            return default_contexts()

        try:
            raw = json.loads(self.config_path.read_text(encoding="utf-8"))
            items = raw.get("contextos", [])
            by_id = {}
            for item in items:
                if isinstance(item, dict) and "id" in item:
                    cid = int(item["id"])
                    by_id[cid] = ContextConfig(
                        id=cid,
                        nombre=str(item.get("nombre", f"Contexto {cid}")).strip() or f"Contexto {cid}",
                        usuario=str(item.get("usuario", "")).strip(),
                        clave=str(item.get("clave", "")),
                    )
            result = []
            for i in range(1, NUM_CONTEXTS + 1):
                result.append(by_id.get(i, ContextConfig(id=i, nombre=f"Contexto {i}", usuario="", clave="")))
            return result
        except (OSError, ValueError, TypeError, json.JSONDecodeError):
            return default_contexts()

    def is_configured(self) -> bool:
        """Verifica si existen exactamente 3 contextos con nombre, usuario y clave completos."""
        if not self.exists():
            return False
        contexts = self.load()
        return len(contexts) == NUM_CONTEXTS and all(ctx.is_valid() for ctx in contexts)

    def save(self, contexts: List[ContextConfig]) -> None:
        """Valida y guarda los 3 contextos en disco en formato JSON."""
        if len(contexts) != NUM_CONTEXTS:
            raise ValueError(f"Se requieren exactamente {NUM_CONTEXTS} contextos.")

        cleaned: List[ContextConfig] = []
        for idx, ctx in enumerate(contexts, start=1):
            norm = ContextConfig(
                id=idx,
                nombre=ctx.nombre.strip(),
                usuario=ctx.usuario.strip(),
                clave=ctx.clave.strip(),
            )
            if not norm.is_valid():
                raise ValueError(
                    f"El contexto {idx} debe tener nombre, usuario y clave no vacíos."
                )
            cleaned.append(norm)

        self.config_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {"contextos": [asdict(ctx) for ctx in cleaned]}
        self.config_path.write_text(
            json.dumps(payload, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
