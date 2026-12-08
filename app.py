import html as _html
import hashlib
import importlib.util
import inspect
import io
import os
import re
from datetime import datetime, timezone
from decimal import Decimal
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st
from sqlalchemy import (
    Boolean,
    Column,
    DateTime,
    Float,
    ForeignKey,
    Integer,
    String,
    Text,
    UniqueConstraint,
    create_engine,
    or_,
    text as _sa_text,
)
from sqlalchemy.orm import declarative_base, defer, sessionmaker


def _importar_modulo_flexivel(candidatos: List[str]):
    ultimo_erro: Optional[Exception] = None
    for nome_mod in candidatos:
        try:
            return __import__(nome_mod, fromlist=["*"])
        except ModuleNotFoundError as exc:
            ultimo_erro = exc
            continue
    if ultimo_erro is not None:
        raise ultimo_erro
    raise ModuleNotFoundError(", ".join(candidatos))


_mod_auditoria_interna = _importar_modulo_flexivel(
    ["auditoria_interna_empresa_2", "auditoria_interna_empresa"]
)
construir_resumo_executivo_clientes = _mod_auditoria_interna.construir_resumo_executivo_clientes
formatar_diff_permissoes = _mod_auditoria_interna.formatar_diff_permissoes
renderizar_painel_auditoria_por_empresa = _mod_auditoria_interna.renderizar_painel_auditoria_por_empresa
usuario_tem_permissao_acao = _mod_auditoria_interna.usuario_tem_permissao_acao
verificar_duplicidade_sped_ou_1100 = _mod_auditoria_interna.verificar_duplicidade_sped_ou_1100

_mod_escritorios = _importar_modulo_flexivel(["escritorios_2", "escritorios"])
criar_modelo_escritorio = _mod_escritorios.criar_modelo_escritorio
garantir_estrutura_escritorios = _mod_escritorios.garantir_estrutura_escritorios
inicializar_escritorio_padrao = _mod_escritorios.inicializar_escritorio_padrao
obter_contexto_escritorio = _mod_escritorios.obter_contexto_escritorio
renderizar_aba_escritorios_e_equipe = _mod_escritorios.renderizar_aba_escritorios_e_equipe
validar_escritorio_ativo = _mod_escritorios.validar_escritorio_ativo

_mod_passaportes = _importar_modulo_flexivel(["passaportes_2", "passaportes"])
_garantir_colunas_passaporte = _mod_passaportes._garantir_colunas_passaporte
criar_modelos_passaporte = _mod_passaportes.criar_modelos_passaporte
hash_credencial_passaporte = _mod_passaportes.hash_credencial_passaporte
renderizar_aba_passaportes_mensalidades = _mod_passaportes.renderizar_aba_passaportes_mensalidades
renderizar_fluxo_acesso_cliente = _mod_passaportes.renderizar_fluxo_acesso_cliente
renderizar_secao_troca_senha_cliente = _mod_passaportes.renderizar_secao_troca_senha_cliente
verificar_passaporte_cliente = _mod_passaportes.verificar_passaporte_cliente

_mod_portal_cliente = _importar_modulo_flexivel(
    ["portal_cliente_melhorias_4", "portal_cliente_melhorias_3", "portal_cliente_melhorias"]
)
obter_abas_visiveis_cliente = _mod_portal_cliente.obter_abas_visiveis_cliente
renderizar_resumo_rapido_cliente = _mod_portal_cliente.renderizar_resumo_rapido_cliente
renderizar_reset_senha_funcionario_gestor = _mod_portal_cliente.renderizar_reset_senha_funcionario_gestor
resumir_diagnostico_xmls = _mod_portal_cliente.resumir_diagnostico_xmls

_mod_usuarios_cliente = _importar_modulo_flexivel(
    ["usuarios_cliente_3", "usuarios_cliente_2", "usuarios_cliente"]
)
_garantir_tabela_usuario_cliente = _mod_usuarios_cliente._garantir_tabela_usuario_cliente
autenticar_usuario_vinculado = _mod_usuarios_cliente.autenticar_usuario_vinculado
criar_modelo_usuario_cliente = _mod_usuarios_cliente.criar_modelo_usuario_cliente
obter_limite_usuarios_cnpj = _mod_usuarios_cliente.obter_limite_usuarios_cnpj
renderizar_aba_usuarios_empresa = _mod_usuarios_cliente.renderizar_aba_usuarios_empresa
sincronizar_gestor_inicial_cnpj = _mod_usuarios_cliente.sincronizar_gestor_inicial_cnpj

_mod_auditoria_ibs_cbs = _importar_modulo_flexivel(
    ["auditoria_ibs_cbs_48h_2_2", "auditoria_ibs_cbs_48h_2", "auditoria_ibs_cbs_48h"]
)
TABELA_CLASS_TRIB_PADRAO = _mod_auditoria_ibs_cbs.TABELA_CLASS_TRIB_PADRAO
ZERO = _mod_auditoria_ibs_cbs.ZERO
auditar_lote_ou_escritorio = _mod_auditoria_ibs_cbs.auditar_lote_ou_escritorio
avaliar_classificacao_item_ibs_cbs = _mod_auditoria_ibs_cbs.avaliar_classificacao_item_ibs_cbs
consultar_classificacao_ibs_cbs = _mod_auditoria_ibs_cbs.consultar_classificacao_ibs_cbs
cruzar_e_agrupar_xml_sped = _mod_auditoria_ibs_cbs.cruzar_e_agrupar_xml_sped
excluir_lote_escritorio = _mod_auditoria_ibs_cbs.excluir_lote_escritorio
explicar_diferencas_documento = _mod_auditoria_ibs_cbs.explicar_diferencas_documento
extrair_xmls_upload = _mod_auditoria_ibs_cbs.extrair_xmls_upload
fmt_brl = _mod_auditoria_ibs_cbs.fmt_brl
formatar_cnpj_cpf = _mod_auditoria_ibs_cbs.formatar_cnpj_cpf
gerar_cobranca_cliente = _mod_auditoria_ibs_cbs.gerar_cobranca_cliente
limpar_dados_escritorio = _mod_auditoria_ibs_cbs.limpar_dados_escritorio
parsear_sped_efd_contribuicoes = _mod_auditoria_ibs_cbs.parsear_sped_efd_contribuicoes
parsear_xml_nfe = _mod_auditoria_ibs_cbs.parsear_xml_nfe
persistir_lote_e_documentos = _mod_auditoria_ibs_cbs.persistir_lote_e_documentos
q2 = _mod_auditoria_ibs_cbs.q2
somente_digitos = _mod_auditoria_ibs_cbs.somente_digitos
to_decimal = _mod_auditoria_ibs_cbs.to_decimal

_mod_ibs_cbs_monitor = _importar_modulo_flexivel(
    ["ibs_cbs_monitor_48h_3", "ibs_cbs_monitor_48h_2", "ibs_cbs_monitor_48h"]
)
renderizar_painel_ibscbs_48h = _mod_ibs_cbs_monitor.renderizar_painel_ibscbs_48h
sincronizacao_automatica_48h_silenciosa = _mod_ibs_cbs_monitor.sincronizacao_automatica_48h_silenciosa

try:
    from openpyxl import Workbook  # noqa: F401
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal IBS / CBS / PIS / COFINS",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


CSS_GADFISCAL = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        background-color: #f8fafc;
        line-height: 1.5;
    }

    header[data-testid="stHeader"],
    [data-testid="stDecoration"] {
        display: none !important;
        height: 0 !important;
        min-height: 0 !important;
    }

    [data-testid="stAppViewContainer"],
    [data-testid="stAppViewBlockContainer"],
    .main,
    .main .block-container {
        padding-top: 1.1rem !important;
        margin-top: 0 !important;
    }

    .main .block-container {
        padding-bottom: 2.5rem;
        padding-left: 1.6rem;
        padding-right: 1.6rem;
        max-width: 1560px;
    }

    [data-testid="stSidebar"] > div:first-child {
        padding-top: 1.0rem !important;
    }

    [data-testid="stVerticalBlock"] {
        gap: 1.15rem !important;
    }
    [data-testid="stHorizontalBlock"] {
        gap: 1.0rem !important;
        margin-top: 0.25rem !important;
        margin-bottom: 0.35rem !important;
    }

    .gadfiscal-banner {
        background: linear-gradient(120deg, #061326 0%, #0b2545 55%, #0c4a6e 100%);
        color: #f8fafc;
        padding: 1.25rem 1.6rem;
        margin-top: 0 !important;
        margin-bottom: 1.25rem !important;
        border-radius: 12px;
        box-shadow: 0 8px 20px -6px rgba(6, 19, 38, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.08);
    }
    .gadfiscal-pills-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.6rem;
        margin-bottom: 0.7rem;
    }
    .gadfiscal-pill-dark {
        background: rgba(255, 255, 255, 0.10);
        border: 1px solid rgba(255, 255, 255, 0.16);
        color: #e2e8f0;
        padding: 0.24rem 0.68rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 700;
        letter-spacing: 0.03em;
        text-transform: uppercase;
    }
    .gadfiscal-pill-amber {
        background: #b45309;
        border: 1px solid #d97706;
        color: #ffffff;
        padding: 0.24rem 0.68rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 800;
        letter-spacing: 0.03em;
        text-transform: uppercase;
    }
    .gadfiscal-title {
        font-size: 1.4rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin: 0 0 0.35rem 0;
        color: #ffffff;
        line-height: 1.2;
    }
    .gadfiscal-meta {
        font-size: 0.84rem;
        color: #cbd5e1;
        margin: 0;
    }
    .gadfiscal-meta strong {
        color: #ffffff;
        font-weight: 700;
    }

    div.stButton > button[kind="primary"] {
        background-color: #0d7a63;
        border-color: #0d7a63;
        color: #ffffff;
        font-weight: 700;
        border-radius: 8px;
        padding: 0.48rem 1.05rem;
    }
    div.stButton > button[kind="primary"]:hover {
        background-color: #095e4c;
        border-color: #095e4c;
        color: #ffffff;
    }

    .kpi-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-top-width: 3.5px;
        border-radius: 10px;
        padding: 1.0rem 1.1rem;
        margin-top: 0.35rem;
        margin-bottom: 0.5rem;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
        height: 100%;
    }
    .kpi-top-blue { border-top-color: #0284c7; }
    .kpi-top-purple { border-top-color: #7c3aed; }
    .kpi-top-green { border-top-color: #16a34a; }
    .kpi-top-amber { border-top-color: #d97706; }
    .kpi-top-red { border-top-color: #dc2626; background: #fffafb; }

    .kpi-label {
        font-size: 0.78rem;
        font-weight: 600;
        color: #475569;
        margin-bottom: 0.45rem;
    }
    .kpi-value-blue { font-size: 1.15rem; font-weight: 800; color: #0284c7; line-height: 1.3; }
    .kpi-value-purple { font-size: 1.15rem; font-weight: 800; color: #6d28d9; line-height: 1.3; }
    .kpi-value-green { font-size: 1.15rem; font-weight: 800; color: #15803d; line-height: 1.3; }
    .kpi-value-amber { font-size: 1.15rem; font-weight: 800; color: #b45309; line-height: 1.3; }
    .kpi-value-red { font-size: 1.15rem; font-weight: 800; color: #dc2626; line-height: 1.3; }

    .resumo-cli-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 10px;
        padding: 0.9rem 1.05rem;
        margin-top: 0.5rem;
        margin-bottom: 0.5rem;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
    }
    .resumo-cli-label {
        font-size: 0.76rem;
        font-weight: 600;
        color: #64748b;
        margin-bottom: 0.35rem;
    }
    .resumo-cli-value {
        font-size: 1.0rem;
        font-weight: 700;
        color: #0f172a;
        line-height: 1.35;
    }

    .section-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 1.25rem 1.4rem;
        margin-top: 0.75rem;
        margin-bottom: 1.25rem;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
    }

    [data-testid="stMetricLabel"] > div {
        font-size: 0.80rem !important;
        margin-bottom: 0.25rem !important;
    }
    [data-testid="stMetricValue"] > div {
        font-size: 1.06rem !important;
        font-weight: 700 !important;
        line-height: 1.35 !important;
        white-space: nowrap;
    }

    [data-testid="stTabs"] {
        margin-top: 0.95rem;
    }
    [data-testid="stTabs"] [role="tablist"] {
        gap: 0.65rem;
        row-gap: 0.5rem;
        flex-wrap: wrap;
        margin-bottom: 1.15rem;
        padding-bottom: 0.35rem;
    }
    [data-testid="stTabs"] [role="tab"] {
        padding: 0.52rem 0.9rem !important;
        border-radius: 8px !important;
    }

    [data-testid="stDataFrame"],
    [data-testid="stTable"] {
        margin-top: 0.65rem;
        margin-bottom: 1.15rem;
    }

    .section-title {
        font-size: 1.12rem;
        font-weight: 800;
        color: #0f172a;
        margin: 1.15rem 0 0.9rem 0;
        padding-bottom: 0.25rem;
    }

    .resumo-grid-card-ok {
        background: #f0fdf4;
        border: 1.5px solid #86efac;
        border-radius: 10px;
        padding: 1.05rem 1.2rem;
        margin-top: 0.5rem;
        margin-bottom: 0.85rem;
        height: 100%;
    }
    .resumo-grid-title-ok {
        font-size: 0.86rem;
        font-weight: 800;
        color: #166534;
        margin-bottom: 0.5rem;
    }
    .resumo-grid-ok-txt {
        font-size: 0.85rem;
        font-weight: 500;
        color: #15803d;
    }
    .explicacao-box {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-left: 4px solid #0284c7;
        border-radius: 10px;
        padding: 1.0rem 1.2rem;
        margin-top: 0.85rem;
        margin-bottom: 1.1rem;
    }
    .explicacao-item {
        font-size: 0.83rem;
        line-height: 1.55;
        color: #1e293b;
        margin-bottom: 0.8rem;
        padding-bottom: 0.7rem;
        border-bottom: 1px dashed #cbd5e1;
    }
    .explicacao-item:last-child {
        margin-bottom: 0;
        padding-bottom: 0;
        border-bottom: none;
    }
    .badge-tipo {
        display: inline-block;
        padding: 0.14rem 0.52rem;
        border-radius: 5px;
        font-size: 0.70rem;
        font-weight: 700;
        margin-left: 0.4rem;
        text-transform: uppercase;
    }
    .badge-arred {
        background: #fef3c7;
        color: #92400e;
        border: 1px solid #fcd34d;
    }
    .badge-sem-destaque {
        background: #fee2e2;
        color: #991b1b;
        border: 1px solid #fca5a5;
    }
    .badge-material {
        background: #e0e7ff;
        color: #3730a3;
        border: 1px solid #a5b4fc;
    }

    @keyframes gdf-spin {
        0% { transform: rotate(0deg); }
        100% { transform: rotate(360deg); }
    }
    .gdf-proc-inline {
        display: inline-flex;
        align-items: center;
        gap: 0.55rem;
        padding: 0.42rem 0.85rem;
        border-radius: 8px;
        background: #eff6ff;
        border: 1px solid #bfdbfe;
        color: #1e3a8a;
        font-size: 0.85rem;
        font-weight: 600;
    }
    .gdf-proc-done {
        background: #f0fdf4;
        border-color: #86efac;
        color: #166534;
    }
    .gdf-proc-warn {
        background: #fffbeb;
        border-color: #fcd34d;
        color: #92400e;
    }
    .gdf-spinner-ico {
        display: inline-block;
        width: 15px;
        height: 15px;
        border: 2.5px solid #93c5fd;
        border-top-color: #1d4ed8;
        border-radius: 50%;
        animation: gdf-spin 0.8s linear infinite;
    }
</style>
"""
st.markdown(CSS_GADFISCAL, unsafe_allow_html=True)
