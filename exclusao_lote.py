from sqlalchemy import inspect, text


def _colunas_tabela(insp, tabela: str) -> set[str]:
    if not insp.has_table(tabela):
        return set()
    return {c["name"] for c in insp.get_columns(tabela)}


def _chunks(seq: list[int], tamanho: int = 500):
    for i in range(0, len(seq), tamanho):
        yield tuple(seq[i : i + tamanho])


def excluir_lote_definitivamente(engine, lote_id: int, escritorio_id: int | None = None) -> dict[str, int]:
    """
    Exclui de forma permanente e irreversivel um lote em `lotes_importacao`
    e todos os registros dependentes sem deixar residuos orfaos.
    """
    lote_id_int = int(lote_id)
    insp = inspect(engine)
    resumo: dict[str, int] = {}

    if not insp.has_table("lotes_importacao"):
        raise RuntimeError("Tabela lotes_importacao nao encontrada no banco.")

    cols_lote = _colunas_tabela(insp, "lotes_importacao")
    filtro_esc_lote = " AND escritorio_id = :esc_id" if (escritorio_id is not None and "escritorio_id" in cols_lote) else ""
    params_base = {"lote_id": lote_id_int}
    if filtro_esc_lote:
        params_base["esc_id"] = int(escritorio_id)

    with engine.begin() as conn:
        doc_ids: list[int] = []
        if insp.has_table("documentos_fiscais"):
            cols_docs = _colunas_tabela(insp, "documentos_fiscais")
            col_lote_doc = next(
                (c for c in ("lote_id", "lote_importacao_id", "id_lote") if c in cols_docs),
                None,
            )
            if col_lote_doc:
                filtro_esc_doc = " AND escritorio_id = :esc_id" if (escritorio_id is not None and "escritorio_id" in cols_docs) else ""
                doc_ids = [
                    row[0]
                    for row in conn.execute(
                        text(f"SELECT id FROM documentos_fiscais WHERE {col_lote_doc} = :lote_id{filtro_esc_doc}"),
                        params_base,
                    ).fetchall()
                ]

        if doc_ids and insp.has_table("itens_fiscais"):
            cols_itens = _colunas_tabela(insp, "itens_fiscais")
            col_doc_item = next(
                (c for c in ("documento_id", "doc_fiscal_id", "id_documento") if c in cols_itens),
                None,
            )
            if col_doc_item:
                total_itens = 0
                for chunk in _chunks(doc_ids):
                    del_itens = conn.execute(
                        text(f"DELETE FROM itens_fiscais WHERE {col_doc_item} IN :doc_ids").bindparams(doc_ids=chunk)
                    )
                    total_itens += del_itens.rowcount or 0
                resumo["itens_fiscais"] = total_itens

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
                        total_t = 0
                        for chunk in _chunks(doc_ids):
                            r = conn.execute(
                                text(f"DELETE FROM {tabela} WHERE {col_doc} IN :doc_ids").bindparams(doc_ids=chunk)
                            )
                            total_t += r.rowcount or 0
                        resumo[tabela] = resumo.get(tabela, 0) + total_t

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
                    filtro_esc_t = " AND escritorio_id = :esc_id" if (escritorio_id is not None and "escritorio_id" in cols_t) else ""
                    r = conn.execute(
                        text(f"DELETE FROM {tabela} WHERE {col_lote} = :lote_id{filtro_esc_t}"),
                        params_base,
                    )
                    resumo[tabela] = resumo.get(tabela, 0) + (r.rowcount or 0)

        if insp.has_table("documentos_fiscais"):
            cols_docs = _colunas_tabela(insp, "documentos_fiscais")
            col_lote_doc = next(
                (c for c in ("lote_id", "lote_importacao_id", "id_lote") if c in cols_docs),
                None,
            )
            if col_lote_doc:
                filtro_esc_doc = " AND escritorio_id = :esc_id" if (escritorio_id is not None and "escritorio_id" in cols_docs) else ""
                del_docs = conn.execute(
                    text(f"DELETE FROM documentos_fiscais WHERE {col_lote_doc} = :lote_id{filtro_esc_doc}"),
                    params_base,
                )
                resumo["documentos_fiscais"] = del_docs.rowcount or 0

        del_lote = conn.execute(
            text(f"DELETE FROM lotes_importacao WHERE id = :lote_id{filtro_esc_lote}"),
            params_base,
        )
        resumo["lotes_importacao"] = del_lote.rowcount or 0

    return resumo