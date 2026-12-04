def auditar_cfop_item_e_documento(
    cfop_raw,
    uf_emit="",
    uf_dest="",
    crt_emit="",
    cst_pis="",
    cst_cofins="",
    cst_ibscbs="",
    v_pis_x=Decimal("0.00"),
    v_cof_x=Decimal("0.00"),
    v_ibs_uf_x=Decimal("0.00"),
    v_ibs_mun_x=Decimal("0.00"),
    v_cbs_x=Decimal("0.00"),
    descricao_item="",
):
    dig = "".join(ch for ch in str(cfop_raw or "") if ch.isdigit())
    cfop_fmt = f"{dig[0]}.{dig[1:]}" if len(dig) == 4 else str(cfop_raw or "").strip()
    erros = []

    if len(dig) != 4 or cfop_fmt not in TABELA_CFOP_OFICIAL:
        return {
            "cfop_formatado": cfop_fmt,
            "cfop_valido": False,
            "status_cfop": "ERRO_CFOP",
            "motivo_erro_cfop": (
                f"CFOP '{cfop_raw or 'Vazio'}' inválido ou inexistente na tabela oficial "
                f"(Anexo II do Convênio s/nº de 15/12/1970)."
            ),
        }

    info = TABELA_CFOP_OFICIAL[cfop_fmt]
    primeiro = cfop_fmt[0]
    uf_e = (uf_emit or "").strip().upper()
    uf_d = (uf_dest or "").strip().upper()

    if uf_e and uf_d:
        if primeiro in {"1", "5"} and (uf_e == "EX" or uf_d == "EX"):
            erros.append(
                f"CFOP interno ({cfop_fmt} - {info['titulo']}) utilizado com UF 'EX' ({uf_e} -> {uf_d})."
            )
        elif primeiro in {"1", "5"} and uf_e != uf_d:
            sug = f"{'2' if primeiro == '1' else '6'}{cfop_fmt[1:]}"
            erros.append(
                f"Operação interestadual ({uf_e} -> {uf_d}) com CFOP interno {cfop_fmt} ({info['titulo']}). Sugestão: {sug}."
            )
        elif primeiro in {"2", "6"} and uf_e == uf_d and uf_e != "EX":
            sug = f"{'1' if primeiro == '2' else '5'}{cfop_fmt[1:]}"
            erros.append(
                f"Operação interna ({uf_e} -> {uf_d}) com CFOP interestadual {cfop_fmt} ({info['titulo']}). Sugestão: {sug}."
            )
        elif primeiro in {"3", "7"} and uf_e != "EX" and uf_d != "EX":
            erros.append(
                f"Operação nacional ({uf_e} -> {uf_d}) com CFOP de exterior {cfop_fmt} ({info['titulo']})."
            )

    tem_tributo = any(
        Decimal(str(v or 0)) > Decimal("0.00")
        for v in (v_pis_x, v_cof_x, v_ibs_uf_x, v_ibs_mun_x, v_cbs_x)
    )
    if cfop_fmt in _CFOPS_SEM_TRIBUTACAO_DIRETA and tem_tributo:
        erros.append(
            f"CFOP {cfop_fmt} ({info['titulo']}) é de movimentação/controle, mas há destaque de tributos no item."
        )

    crt_limpo = "".join(ch for ch in str(crt_emit or "") if ch.isdigit())
    if crt_limpo in {"1", "2"} and cfop_fmt in {"5.401", "5.402", "5.403", "6.401", "6.402", "6.403"}:
        erros.append(
            f"Emitente Simples Nacional (CRT {crt_limpo}) usando CFOP de contribuinte substituto ({cfop_fmt})."
        )

    if erros:
        return {
            "cfop_formatado": cfop_fmt,
            "cfop_valido": False,
            "status_cfop": "ERRO_CFOP",
            "motivo_erro_cfop": " // ".join(erros),
        }

    return {
        "cfop_formatado": cfop_fmt,
        "cfop_valido": True,
        "status_cfop": "CONFORME",
        "motivo_erro_cfop": "",
    }
