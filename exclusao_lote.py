from sqlalchemy import inspect, text


def _colunas_tabela(insp, tabela: str) -> set[str]:
    if not insp.has_table(tabela):
        return set()
    return {c["name"] for c in insp.get_columns(tabela)}


def excluir_lote_definitivamente(engine, lote_id: int) -> dict[str, int]:
    """
    Exclui de forma permanente e irreversivel um lote em `lotes_importacao`
    e todos os registros dependentes sem deixar residuos orfaos.
    """
    lote_id_int = int(lote_id)
    insp = inspect(engine)
    resumo: dict[str, int] = {}

    if not insp.has_table("lotes_importacao"):
        raise RuntimeError("Tabela lotes_importacao nao encontrada no banco.")

    with engine.begin() as conn:
        # 1. Localiza os IDs dos documentos pertencentes ao lote
        doc_ids: list[int] = []
        if insp.has_table("documentos_fiscais"):
            cols_docs = _colunas_tabela(insp, "documentos_fiscais")
            col_lote_doc = next(
                (c for c in ("lote_id", "lote_importacao_id", "id_lote") if c in cols_docs),
                None,
            )
            if col_lote_doc:
                doc_ids = [
                    row[0]
                    for row in conn.execute(
                        text(f"SELECT id FROM documentos_fiscais WHERE {col_lote_doc} = :lote_id"),
                        {"lote_id": lote_id_int},
                    ).fetchall()
                ]

        # 2. Remove itens fiscais vinculados aos documentos do lote
        if doc_ids and insp.has_table("itens_fiscais"):
            cols_itens = _colunas_tabela(insp, "itens_fiscais")
            col_doc_item = next(
                (c for c in ("documento_id", "doc_fiscal_id", "id_documento") if c in cols_itens),
                None,
            )
            if col_doc_item:
                del_itens = conn.execute(
                    text(f"DELETE FROM itens_fiscais WHERE {col_doc_item} IN :doc_ids").bindparams(
                        doc_ids=tuple(doc_ids)
                    )
                )
                resumo["itens_fiscais"] = del_itens.rowcount or 0

        # 3. Remove tabelas derivadas ligadas a documento_id (quando existirem)
        tabelas_por_documento = [
            ("pendencias_fechamento", ("documento_id", "doc_fiscal_id")),
            ("registros_credito_1100_1500", ("documento_id", "doc_fiscal_id")),
        ]
        if doc_ids:
            for tabela, candidatos_col in tabelas_por_documento:
                if insp.has_table(tabela):
                    cols_t = _colunas_tabela(insp, tabela)
                    col_doc = next((c for c in candidatos_col if c in cols_t), None)
                    if col_doc:
                        r = conn.execute(
                            text(f"DELETE FROM {tabela} WHERE {col_doc} IN :doc_ids").bindparams(
                                doc_ids=tuple(doc_ids)
                            )
                        )
                        resumo[tabela] = (resumo.get(tabela, 0) + (r.rowcount or 0))

        # 4. Remove tabelas derivadas ligadas diretamente ao lote_id (quando existirem)
        tabelas_por_lote = [
            ("pendencias_fechamento", ("lote_id", "lote_importacao_id")),
            ("registros_credito_1100_1500", ("lote_id", "lote_importacao_id")),
            ("logs_auditoria", ("lote_id", "lote_importacao_id")),
        ]
        for tabela, candidatos_col in tabelas_por_lote:
            if insp.has_table(tabela):
                cols_t = _colunas_tabela(insp, tabela)
                col_lote = next((c for c in candidatos_col if c in cols_t), None)
                if col_lote:
                    r = conn.execute(
                        text(f"DELETE FROM {tabela} WHERE {col_lote} = :lote_id"),
                        {"lote_id": lote_id_int},
                    )
                    resumo[tabela] = (resumo.get(tabela, 0) + (r.rowcount or 0))

        # 5. Remove os documentos fiscais do lote
        if insp.has_table("documentos_fiscais"):
            cols_docs = _colunas_tabela(insp, "documentos_fiscais")
            col_lote_doc = next(
                (c for c in ("lote_id", "lote_importacao_id", "id_lote") if c in cols_docs),
                None,
            )
            if col_lote_doc:
                del_docs = conn.execute(
                    text(f"DELETE FROM documentos_fiscais WHERE {col_lote_doc} = :lote_id"),
                    {"lote_id": lote_id_int},
                )
                resumo["documentos_fiscais"] = del_docs.rowcount or 0

        # 6. Por fim, remove o lote em lotes_importacao
        del_lote = conn.execute(
            text("DELETE FROM lotes_importacao WHERE id = :lote_id"),
            {"lote_id": lote_id_int},
        )
        resumo["lotes_importacao"] = del_lote.rowcount or 0

    return resumo