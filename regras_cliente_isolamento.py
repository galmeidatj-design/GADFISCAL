from typing import Any, Callable, List, Optional, Tuple
from sqlalchemy import or_
from seguranca_producao import sanitizar_doc


def carregar_regras_escopo(
    db_sess: Any,
    regra_model: Any,
    escritorio_id: int,
    doc_cliente_restrito: str = "",
    apenas_ativas: bool = False,
) -> List[Any]:
    esc_id = int(escritorio_id or 1)
    doc_cli = sanitizar_doc(doc_cliente_restrito)

    q = db_sess.query(regra_model).filter(regra_model.escritorio_id == esc_id)
    if apenas_ativas:
        q = q.filter(regra_model.ativa.is_(True))

    if doc_cli:
        q = q.filter(
            or_(
                regra_model.doc_cliente == "",
                regra_model.doc_cliente.is_(None),
                regra_model.doc_cliente == doc_cli,
            )
        )

    regras = q.order_by(regra_model.prioridade.asc(), regra_model.id.asc()).all()
    if regras or esc_id == 1:
        return regras

    q_base = db_sess.query(regra_model).filter(
        regra_model.escritorio_id == 1,
        regra_model.ativa.is_(True),
        or_(regra_model.doc_cliente == "", regra_model.doc_cliente.is_(None)),
    )
    return q_base.order_by(regra_model.prioridade.asc(), regra_model.id.asc()).all()


def regra_pertence_ao_cliente(regra_obj: Any, doc_cliente_restrito: str) -> bool:
    doc_cli = sanitizar_doc(doc_cliente_restrito)
    if not doc_cli:
        return True
    doc_regra = sanitizar_doc(getattr(regra_obj, "doc_cliente", ""))
    return doc_regra == doc_cli


def criar_regra_isolada(
    session_factory: Callable[[], Any],
    regra_model: Any,
    escritorio_id: int,
    usuario_id: int,
    nome_regra: str,
    prioridade: int,
    crt_emitente: str,
    cnpj_emitente: str,
    cfop: str,
    ncm_prefixo: str,
    aliq_ibs_uf: float,
    aliq_ibs_mun: float,
    aliq_cbs: float,
    aliq_pis: float,
    aliq_cofins: float,
    observacao: str,
    doc_cliente_restrito: str = "",
) -> Tuple[bool, str]:
    nome_limpo = (nome_regra or "").strip()
    if not nome_limpo:
        return False, "Informe o nome da regra."

    doc_cli = sanitizar_doc(doc_cliente_restrito)
    cnpj_em = sanitizar_doc(cnpj_emitente) or doc_cli

    db = session_factory()
    try:
        nova = regra_model(
            escritorio_id=int(escritorio_id or 1),
            usuario_id=int(usuario_id),
            doc_cliente=doc_cli,
            nome_regra=nome_limpo,
            ativa=True,
            prioridade=int(prioridade),
            crt_emitente=(crt_emitente or "").strip(),
            cnpj_emitente=cnpj_em,
            cfop=sanitizar_doc(cfop),
            ncm_prefixo=sanitizar_doc(ncm_prefixo),
            aliq_ibs_uf_esperada=float(aliq_ibs_uf),
            aliq_ibs_mun_esperada=float(aliq_ibs_mun),
            aliq_cbs_esperada=float(aliq_cbs),
            aliq_pis_esperada=float(aliq_pis),
            aliq_cofins_esperada=float(aliq_cofins),
            observacao=(observacao or "").strip(),
        )
        db.add(nova)
        db.commit()
        return True, "Regra salva com sucesso."
    except Exception as exc:
        db.rollback()
        return False, f"Erro ao salvar regra: {exc}"
    finally:
        db.close()


def alternar_status_regra_segura(
    session_factory: Callable[[], Any],
    regra_model: Any,
    escritorio_id: int,
    regra_id: int,
    doc_cliente_restrito: str = "",
) -> Tuple[bool, str]:
    doc_cli = sanitizar_doc(doc_cliente_restrito)
    db = session_factory()
    try:
        q = db.query(regra_model).filter(
            regra_model.id == int(regra_id),
            regra_model.escritorio_id == int(escritorio_id or 1),
        )
        if doc_cli:
            q = q.filter(regra_model.doc_cliente == doc_cli)
        obj = q.first()
        if not obj:
            return False, "Regra não encontrada ou sem permissão de edição."
        obj.ativa = not bool(obj.ativa)
        db.commit()
        return True, "Status da regra atualizado."
    except Exception as exc:
        db.rollback()
        return False, f"Erro ao alterar regra: {exc}"
    finally:
        db.close()


def excluir_regra_segura(
    session_factory: Callable[[], Any],
    regra_model: Any,
    escritorio_id: int,
    regra_id: int,
    doc_cliente_restrito: str = "",
) -> Tuple[bool, str]:
    doc_cli = sanitizar_doc(doc_cliente_restrito)
    db = session_factory()
    try:
        q = db.query(regra_model).filter(
            regra_model.id == int(regra_id),
            regra_model.escritorio_id == int(escritorio_id or 1),
        )
        if doc_cli:
            q = q.filter(regra_model.doc_cliente == doc_cli)
        removidos = q.delete(synchronize_session=False)
        db.commit()
        if not removidos:
            return False, "Regra global do escritório não pode ser excluída pelo cliente."
        return True, "Regra excluída com sucesso."
    except Exception as exc:
        db.rollback()
        return False, f"Erro ao excluir regra: {exc}"
    finally:
        db.close()
