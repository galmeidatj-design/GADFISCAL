with open("app.py", "r", encoding="utf-8") as f:
    src = f.read()

old_func = '''def _validar_cfop_e_cst(
    nome_trib: str,
    cst: str,
    cfop: str,
    aliq_inf: Decimal,
    val_inf: Decimal,
    regime_tributario: str,
    tp_nf: str = "1",
    id_dest: str = "",
) -> list[str]:
    msgs: list[str] = []
    cst_limpo = (cst or "").strip()
    cfop_limpo = re.sub(r"\\D", "", str(cfop or ""))
    regime_low = (regime_tributario or "").lower()
    tp_nf_limpo = str(tp_nf or "1").strip()
    id_dest_limpo = str(id_dest or "").strip()

    if len(cfop_limpo) != 4 or not cfop_limpo.isdigit():
        msgs.append(f"CFOP '{cfop or 'N/I'}' inválido ou incompleto (esperado 4 dígitos)")
        return msgs

    if cfop_limpo not in CFOPS_VALIDOS_NF:
        msgs.append(f"CFOP '{cfop_limpo}' inexistente ou fora da tabela oficial de NF-e")

    primeiro_dig = cfop_limpo[0]
    if tp_nf_limpo == "0" and primeiro_dig in ("5", "6", "7"):
        msgs.append(
            f"CFOP '{cfop_limpo}' de saída (inicia com {primeiro_dig}) em NF-e de ENTRADA (tpNF=0)"
        )
    elif tp_nf_limpo == "1" and primeiro_dig in ("1", "2", "3"):
        msgs.append(
            f"CFOP '{cfop_limpo}' de entrada (inicia com {primeiro_dig}) em NF-e de SAÍDA (tpNF=1)"
        )

    if id_dest_limpo == "1" and primeiro_dig in ("2", "6"):
        msgs.append(
            f"CFOP '{cfop_limpo}' interestadual (inicia com {primeiro_dig}) para operação INTERNA (idDest=1)"
        )
    elif id_dest_limpo == "2" and primeiro_dig in ("1", "5"):
        msgs.append(
            f"CFOP '{cfop_limpo}' interno (inicia com {primeiro_dig}) para operação INTERESTADUAL (idDest=2)"
        )
    elif id_dest_limpo == "3" and primeiro_dig != "7" and tp_nf_limpo == "1":
        msgs.append(
            f"CFOP '{cfop_limpo}' não é de exterior (esperado início 7) para operação com EXTERIOR (idDest=3)"
        )

    ambito_uf = (
        "Interna (UF)"
        if primeiro_dig in ("1", "5")
        else ("Interestadual" if primeiro_dig in ("2", "6") else ("Exterior" if primeiro_dig in ("3", "7") else "Outro"))
    )

    if cfop_limpo in CFOPS_DEVOLUCAO_RETORNO or cfop_limpo[1:3] == "20":
        if cst_limpo in ("01", "02") and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"operação de devolução/retorno com débito/crédito de venda tributada (CST 01/02)"
            )

    if cfop_limpo in CFOPS_TRANSFERENCIA or cfop_limpo[1:3] == "15":
        if cst_limpo in ("01", "02") and "simples" not in regime_low:
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"transferência com CST de operação comercial tributada ({cst_limpo})"
            )

    if cfop_limpo in CFOPS_BONIFICACAO_BRINDE_DOACAO:
        if cst_limpo in ("01", "02") and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"bonificação/brinde não deve ser tratado como venda tributada padrão"
            )

    if "simples" in regime_low and cst_limpo in ("01", "02") and cfop_limpo in CFOPS_VENDA_COMERCIAL_PADRAO:
        msgs.append(
            f"CFOP x Regime ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo}): "
            f"regime Simples Nacional selecionado, mas item informa CST tributado '{cst_limpo}'"
        )

    return msgs'''

new_func = '''def _validar_cfop_e_cst(
    nome_trib: str,
    cst: str,
    cfop: str,
    aliq_inf: Decimal,
    val_inf: Decimal,
    regime_tributario: str,
    tp_nf: str = "1",
    id_dest: str = "",
) -> list[str]:
    msgs: list[str] = []
    cst_limpo = (cst or "").strip()
    cfop_limpo = re.sub(r"\\D", "", str(cfop or ""))
    regime_low = (regime_tributario or "").lower()
    tp_nf_limpo = str(tp_nf or "1").strip()
    id_dest_limpo = str(id_dest or "").strip()

    if len(cfop_limpo) != 4 or not cfop_limpo.isdigit():
        msgs.append(f"CFOP '{cfop or 'N/I'}' inválido ou incompleto (esperado 4 dígitos)")
        return msgs

    if cfop_limpo not in CFOPS_VALIDOS_NF:
        msgs.append(f"CFOP '{cfop_limpo}' inexistente ou fora da tabela oficial de NF-e")

    primeiro_dig = cfop_limpo[0]
    if tp_nf_limpo == "0" and primeiro_dig in ("5", "6", "7"):
        msgs.append(
            f"CFOP '{cfop_limpo}' de saída (inicia com {primeiro_dig}) em NF-e de ENTRADA (tpNF=0)"
        )
    elif tp_nf_limpo == "1" and primeiro_dig in ("1", "2", "3"):
        msgs.append(
            f"CFOP '{cfop_limpo}' de entrada (inicia com {primeiro_dig}) em NF-e de SAÍDA (tpNF=1)"
        )

    if id_dest_limpo == "1" and primeiro_dig in ("2", "6", "3", "7"):
        msgs.append(
            f"CFOP '{cfop_limpo}' não é interno (inicia com {primeiro_dig}) para operação INTERNA (idDest=1)"
        )
    elif id_dest_limpo == "2" and primeiro_dig in ("1", "5", "3", "7"):
        msgs.append(
            f"CFOP '{cfop_limpo}' não é interestadual (inicia com {primeiro_dig}) para operação INTERESTADUAL (idDest=2)"
        )
    elif id_dest_limpo == "3":
        if tp_nf_limpo == "1" and primeiro_dig != "7":
            msgs.append(
                f"CFOP '{cfop_limpo}' não é de exportação (esperado início 7) para operação com EXTERIOR (idDest=3, tpNF=1)"
            )
        elif tp_nf_limpo == "0" and primeiro_dig != "3":
            msgs.append(
                f"CFOP '{cfop_limpo}' não é de importação do exterior (esperado início 3) para entrada do EXTERIOR (idDest=3, tpNF=0)"
            )

    if primeiro_dig == "3" and id_dest_limpo and id_dest_limpo != "3":
        msgs.append(
            f"CFOP '{cfop_limpo}' de importação/exterior (inicia com 3) com idDest='{id_dest_limpo}' incompatível com exterior (idDest=3)"
        )
    elif primeiro_dig == "7" and id_dest_limpo and id_dest_limpo != "3":
        msgs.append(
            f"CFOP '{cfop_limpo}' de exportação/exterior (inicia com 7) com idDest='{id_dest_limpo}' incompatível com exterior (idDest=3)"
        )

    ambito_uf = (
        "Interna (UF)"
        if primeiro_dig in ("1", "5")
        else ("Interestadual" if primeiro_dig in ("2", "6") else ("Exterior" if primeiro_dig in ("3", "7") else "Outro"))
    )

    if cfop_limpo in CFOPS_DEVOLUCAO_RETORNO or cfop_limpo[1:3] == "20":
        if cst_limpo in ("01", "02") and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"operação de devolução/retorno com débito/crédito de venda tributada (CST 01/02)"
            )

    if cfop_limpo in CFOPS_TRANSFERENCIA or cfop_limpo[1:3] == "15":
        if cst_limpo in ("01", "02") and "simples" not in regime_low:
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"transferência com CST de operação comercial tributada ({cst_limpo})"
            )

    if cfop_limpo in CFOPS_BONIFICACAO_BRINDE_DOACAO:
        if cst_limpo in ("01", "02") and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"bonificação/brinde não deve ser tratado como venda tributada padrão"
            )

    if "simples" in regime_low and cst_limpo in ("01", "02") and cfop_limpo in CFOPS_VENDA_COMERCIAL_PADRAO:
        msgs.append(
            f"CFOP x Regime ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo}): "
            f"regime Simples Nacional selecionado, mas item informa CST tributado '{cst_limpo}'"
        )

    return msgs'''

assert old_func in src, "old_func not found"
src = src.replace(old_func, new_func, 1)

with open("app.py", "w", encoding="utf-8") as f:
    f.write(src)

compile(src, "app.py", "exec")
print("app.py atualizado com as regras vigentes de CFOP x tpNF x idDest x CST.")
