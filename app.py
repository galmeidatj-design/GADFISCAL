import streamlit as st

st.set_page_config(page_title="Motivos de Divergência por Campo", layout="wide")

st.markdown(
    """
    <style>
    .div-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
        gap: 14px;
        align-items: start;
    }
    .div-card {
        border-radius: 10px;
        padding: 12px 14px;
        border: 1px solid rgba(0, 0, 0, 0.08);
        border-left-width: 4px;
        box-sizing: border-box;
    }
    .div-card-ok {
        background-color: #eefaf1;
        border-left-color: #16a34a;
    }
    .div-card-err {
        background-color: #fdf2f2;
        border-left-color: #dc2626;
    }
    .div-card-titulo {
        font-size: 0.78rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.03em;
        margin-bottom: 8px;
    }
    .div-card-ok .div-card-titulo {
        color: #15803d;
    }
    .div-card-err .div-card-titulo {
        color: #b91c1c;
    }
    .div-card-corpo {
        font-size: 0.85rem;
        line-height: 1.45;
        /* Limite de ~10 linhas: entra barra de rolagem vertical automaticamente ao passar */
        max-height: calc(10 * 1.45em);
        overflow-y: auto;
        overflow-x: hidden;
        padding-right: 6px;
        white-space: pre-wrap;
        word-break: break-word;
    }
    .div-card-corpo::-webkit-scrollbar {
        width: 6px;
    }
    .div-card-corpo::-webkit-scrollbar-thumb {
        background-color: rgba(185, 28, 28, 0.35);
        border-radius: 999px;
    }
    .div-card-corpo::-webkit-scrollbar-track {
        background-color: rgba(0, 0, 0, 0.04);
        border-radius: 999px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def render_cards_divergencia(campos: list[dict]):
    """
    Renderiza os cards de divergência limitando o corpo a ~10 linhas com scroll automático.

    Cada item de `campos` deve conter:
      - titulo: str (ex.: "CAMPO PIS")
      - texto: str (descrição das divergências ou mensagem sem divergência)
      - tem_divergencia: bool
    """
    cards_html = []
    for campo in campos:
        classe_status = "div-card-err" if campo.get("tem_divergencia") else "div-card-ok"
        titulo = campo.get("titulo", "")
        texto = campo.get("texto", "")
        cards_html.append(
            f'<div class="div-card {classe_status}">'
            f'<div class="div-card-titulo">{titulo}</div>'
            f'<div class="div-card-corpo">{texto}</div>'
            f"</div>"
        )

    st.markdown(
        f'<div class="div-grid">{"".join(cards_html)}</div>',
        unsafe_allow_html=True,
    )


st.markdown("## 🔍 Motivos de Divergência por Campo")

campos_exemplo = [
    {
        "titulo": "CAMPO CST / CFOP",
        "texto": "Sem divergência de CST/CFOP",
        "tem_divergencia": False,
    },
    {
        "titulo": "NCM / CEST / UF",
        "texto": "Sem divergência de NCM/CEST/UF",
        "tem_divergencia": False,
    },
    {
        "titulo": "CAMPO PIS",
        "texto": (
            "CST PIS não informado no item ; PIS divergente (CST N/I, alíq 0.00%): "
            "informado R$ 0.00, esperado R$ 0.17 (dif: R$ -0.17) / CST PIS não informado no item ; "
            "PIS divergente (CST N/I, alíq 0.00%): informado R$ 0.00, esperado R$ 0.41 (dif: R$ -0.41)"
        ),
        "tem_divergencia": True,
    },
    {
        "titulo": "CAMPO COFINS",
        "texto": (
            "CST COFINS não informado no item ; COFINS divergente (CST N/I, alíq 0.00%): "
            "informado R$ 0.00, esperado R$ 0.76 (dif: R$ -0.76) / CST COFINS não informado no item ; "
            "COFINS divergente (CST N/I, alíq 0.00%): informado R$ 0.00, esperado R$ 1.90 (dif: R$ -1.90)"
        ),
        "tem_divergencia": True,
    },
    {
        "titulo": "IBS / CBS / TOTAIS",
        "texto": (
            "IBS UF divergente (CST N/I, cClassTrib N/I, base R$ 1767.55, alíq 0.10%): "
            "informado R$ 0.00, esperado R$ 1.77 (dif: R$ -1.77) ; CBS divergente (CST N/I, "
            "cClassTrib N/I, base R$ 1767.55, alíq 0.90%): informado R$ 0.00, esperado R$ 15.91 "
            "(dif: R$ -15.91) / IBS UF divergente (CST N/I, cClassTrib N/I, base R$ 188.16, "
            "alíq 0.10%): informado R$ 0.08, esperado R$ 0.19 (dif: R$ -0.11) ; CBS divergente "
            "(CST N/I, cClassTrib N/I, base R$ 188.16, alíq 0.90%): informado R$ 0.68, esperado R$ 1.70 "
            "(dif: R$ -1.02)"
        ),
        "tem_divergencia": True,
    },
]

render_cards_divergencia(campos_exemplo)
