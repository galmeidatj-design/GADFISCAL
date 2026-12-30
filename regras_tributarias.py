from __future__ import annotations
from dataclasses import asdict, dataclass, field
from typing import Any

@dataclass
class RegraTributariaDTO:
    codigo: str = ""
    descricao: str = ""
    aliquota_ibs: float = 0.0
    aliquota_cbs: float = 0.0
    cst: str = ""
    cclass_trib: str = ""
    extra: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "RegraTributariaDTO":
        if not isinstance(data, dict):
            return cls()
        known = {"codigo", "descricao", "aliquota_ibs", "aliquota_cbs", "cst", "cclass_trib"}
        base = {k: data.get(k) for k in known if k in data}
        for k in ("codigo", "descricao", "cst", "cclass_trib"):
            if base.get(k) is None:
                base[k] = ""
        for k in ("aliquota_ibs", "aliquota_cbs"):
            try:
                base[k] = float(base.get(k) or 0.0)
            except (TypeError, ValueError):
                base[k] = 0.0
        extra = {k: v for k, v in data.items() if k not in known and k != "extra"}
        if isinstance(data.get("extra"), dict):
            extra = {**data["extra"], **extra}
        return cls(**base, extra=extra)