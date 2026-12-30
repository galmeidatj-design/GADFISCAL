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
    known = {
        "codigo",
        "descricao",
        "aliquota_ibs",
        "aliquota_cbs",
        "cst",
        "cclass_trib",
    }
    base = {k: data.get(k) for k in known if k in data}
    if base.get("codigo") is None:
        base["codigo"] = ""
    if base.get("descricao") is None:
        base["descricao"] = ""
    if base.get("cst") is None:
        base["cst"] = ""
    if base.get("cclass_trib") is None:
        base["cclass_trib"] = ""
    for num in ("aliquota_ibs", "aliquota_cbs"):
        try:
            base[num] = float(base.get(num) or 0.0)
        except (TypeError, ValueError):
            base[num] = 0.0
    extra = {k: v for k, v in data.items() if k not in known and k != "extra"}
    if isinstance(data.get("extra"), dict):
        extra = {**data["extra"], **extra}
    return cls(**base, extra=extra)