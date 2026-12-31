# -*- coding: utf-8 -*-
"""Tabela oficial de cClassTrib (IBS/CBS) — Referência IT 2025.002.v.1.80 (23/12/2026).

Contém os códigos estruturados para Cesta Básica (Anexo I), Saúde (Anexo XII e planos),
Educação (Anexo II), utilitários de redução/consulta, validação de vínculo e
importação de tabela oficial (CSV/JSON).
"""
import csv
import json
import re
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

VERSAO_TABELA_CCLASSTRIB = "IT 2025.002.v.1.80 (23/12/2026)"

TABELA_CCLASSTRIB_OFICIAL: List[Dict[str, Any]] = [
    {
        "c_class_trib": "200003",
        "cst": "200",
        "categoria": "Cesta Básica (Alimentação Humana)",
        "descricao": "Vendas de produtos destinados à alimentação humana (Anexo I, LC 214/2025)",
        "reducao_ibs_pct": 100.0,
        "reducao_cbs_pct": 100.0,
        "base_legal": "LC 214/2025, Anexo I",
        "documentos_aceitos": "NF-e, NFC-e, CT-e, entre outros",
        "ncm_obs": "Restrito à lista oficial de NCMs do Anexo I da LC 214/2025",
    },
    {
        "c_class_trib": "200004",
        "cst": "200",
        "categoria": "Saúde (Dispositivos Médicos)",
        "descricao": "Fornecimento de dispositivos médicos (Anexo XII, LC 214/2025)",
        "reducao_ibs_pct": 100.0,
        "reducao_cbs_pct": 100.0,
        "base_legal": "LC 214/2025, Anexo XII",
        "documentos_aceitos": "NF-e, NFC-e",
        "ncm_obs": "Conferir enquadramento do NCM no Anexo XII",
    },
    {
        "c_class_trib": "011002",
        "cst": "011",
        "categoria": "Saúde (Planos de Assistência)",
        "descricao": "Planos de assistência à saúde (redução de 60% IBS/CBS)",
        "reducao_ibs_pct": 60.0,
        "reducao_cbs_pct": 60.0,
        "base_legal": "LC 214/2025 (Saúde — redução 60%)",
        "documentos_aceitos": "NFS-e / NF-e",
        "ncm_obs": "Aplicável conforme NBS/classificação do plano de saúde",
    },
    {
        "c_class_trib": "011005",
        "cst": "011",
        "categoria": "Saúde Animal (Planos Pet)",
        "descricao": "Planos de assistência à saúde de animais domésticos (redução de 30% IBS/CBS)",
        "reducao_ibs_pct": 30.0,
        "reducao_cbs_pct": 30.0,
        "base_legal": "LC 214/2025 (Planos veterinários — redução 30%)",
        "documentos_aceitos": "NFS-e / NF-e",
        "ncm_obs": "Aplicável a planos de saúde para animais domésticos",
    },
    {
        "c_class_trib": "2000028",
        "cst": "200",
        "categoria": "Educação",
        "descricao": "Fornecimento dos serviços de educação (Anexo II, LC 214/2025)",
        "reducao_ibs_pct": 100.0,
        "reducao_cbs_pct": 100.0,
        "base_legal": "LC 214/2025, Anexo II",
        "documentos_aceitos": "NFS-e / NF-e",
        "ncm_obs": "Verificar enquadramento do serviço no Anexo II",
    },
]

MAPA_CCLASSTRIB: Dict[str, Dict[str, Any]] = {
    re.sub(r"\D", "", str(item["c_class_trib"])): item
    for item in TABELA_CCLASSTRIB_OFICIAL
}


def normalizar_cclasstrib(codigo: Any) -> str:
    return re.sub(r"\D", "", str(codigo or "")).strip()


def buscar_cclasstrib(codigo: Any) -> Optional[Dict[str, Any]]:
    cod = normalizar_cclasstrib(codigo)
    if not cod:
        return None
    return MAPA_CCLASSTRIB.get(cod)


def aplicar_reducao_cclasstrib(
    ibs_uf_pct: Decimal,
    ibs_mun_pct: Decimal,
    cbs_pct: Decimal,
    c_class_trib: Any,
) -> Tuple[Decimal, Decimal, Decimal, Optional[Dict[str, Any]]]:
    reg = buscar_cclasstrib(c_class_trib)
    if not reg:
        return ibs_uf_pct, ibs_mun_pct, cbs_pct, None
    fator_ibs = Decimal("1") - (Decimal(str(reg.get("reducao_ibs_pct", 0.0))) / Decimal("100"))
    fator_cbs = Decimal("1") - (Decimal(str(reg.get("reducao_cbs_pct", 0.0))) / Decimal("100"))
    fator_ibs = max(fator_ibs, Decimal("0"))
    fator_cbs = max(fator_cbs, Decimal("0"))
    return (
        (ibs_uf_pct * fator_ibs).quantize(Decimal("0.0001")),
        (ibs_mun_pct * fator_ibs).quantize(Decimal("0.0001")),
        (cbs_pct * fator_cbs).quantize(Decimal("0.0001")),
        reg,
    )


def listar_cclasstrib(termo: str = "", categoria: str = "Todas") -> List[Dict[str, Any]]:
    t = str(termo or "").strip().lower()
    out: List[Dict[str, Any]] = []
    for item in TABELA_CCLASSTRIB_OFICIAL:
        if categoria != "Todas" and item["categoria"] != categoria:
            continue
        if t:
            blob = " ".join(
                str(item.get(k, ""))
                for k in ("c_class_trib", "cst", "categoria", "descricao", "base_legal", "ncm_obs")
            ).lower()
            if t not in blob:
                continue
        out.append(item)
    return out


def validar_vinculo_cclasstrib(codigo: Any, cst_xml: Any = "", ncm_xml: Any = "") -> Dict[str, Any]:
    cod = normalizar_cclasstrib(codigo)
    reg = buscar_cclasstrib(cod)
    cst_limpo = re.sub(r"\D", "", str(cst_xml or "")).strip()
    ncm_limpo = re.sub(r"\D", "", str(ncm_xml or "")).strip()

    if not cod:
        return {"valido": False, "motivo": "cClassTrib ausente no item."}
    if reg is None:
        return {"valido": False, "motivo": f"cClassTrib {cod} não consta na tabela carregada."}

    alertas: List[str] = []
    cst_esp = str(reg.get("cst") or "").strip()
    if cst_limpo and cst_esp and cst_limpo != cst_esp:
        alertas.append(f"CST XML ({cst_limpo}) diverge do esperado para {cod} ({cst_esp}).")

    ncm_obs = str(reg.get("ncm_obs") or "").lower()
    if "anexo i" in ncm_obs and not ncm_limpo:
        alertas.append("Item sem NCM para conferir vínculo com o Anexo I.")

    return {
        "valido": len(alertas) == 0,
        "registro": reg,
        "alertas": alertas,
        "motivo": " | ".join(alertas) if alertas else "OK",
    }


def carregar_tabela_cclasstrib_arquivo(caminho_arquivo: Any) -> int:
    caminho = Path(caminho_arquivo)
    if not caminho.exists():
        return 0

    novos: List[Dict[str, Any]] = []
    if caminho.suffix.lower() == ".json":
        payload = json.loads(caminho.read_text(encoding="utf-8"))
        if isinstance(payload, list):
            novos = [x for x in payload if isinstance(x, dict)]
    elif caminho.suffix.lower() == ".csv":
        with caminho.open("r", encoding="utf-8-sig", newline="") as fh:
            for row in csv.DictReader(fh):
                novos.append(dict(row))

    importados = 0
    for item in novos:
        cod = normalizar_cclasstrib(item.get("c_class_trib") or item.get("codigo"))
        if not cod:
            continue
        registro = {
            "c_class_trib": cod,
            "cst": str(item.get("cst") or "").strip(),
            "categoria": str(item.get("categoria") or "Tabela Oficial").strip(),
            "descricao": str(item.get("descricao") or "").strip(),
            "reducao_ibs_pct": float(item.get("reducao_ibs_pct") or 0.0),
            "reducao_cbs_pct": float(item.get("reducao_cbs_pct") or 0.0),
            "base_legal": str(item.get("base_legal") or VERSAO_TABELA_CCLASSTRIB).strip(),
            "documentos_aceitos": str(item.get("documentos_aceitos") or "NF-e / NFS-e").strip(),
            "ncm_obs": str(item.get("ncm_obs") or "").strip(),
        }
        MAPA_CCLASSTRIB[cod] = registro
        if not any(normalizar_cclasstrib(x.get("c_class_trib")) == cod for x in TABELA_CCLASSTRIB_OFICIAL):
            TABELA_CCLASSTRIB_OFICIAL.append(registro)
        importados += 1

    return importados
