from typing import Dict, List, Tuple
import streamlit as st
import streamlit.components.v1 as components

# (cor_texto, cor_fundo, cor_borda, cor_fundo_ativa)
PALETA_ABAS: Dict[str, Tuple[str, str, str, str]] = {
    "📊 Visão Geral": ("#1d4ed8", "#eff6ff", "#93c5fd", "#bfdbfe"),
    "🧾 Auditoria de Itens": ("#0f766e", "#f0fdfa", "#5eead4", "#99f6e4"),
    "⚠️ Divergências e Checklist": ("#b91c1c", "#fef2f2", "#f87171", "#fecaca"),
    "💳 Cruzamento XML × SPED": ("#6d28d9", "#f5f3ff", "#c4b5fd", "#ddd6fe"),
    "📣 Cobrança e Causa Raiz": ("#c2410c", "#fff7ed", "#fdba74", "#fed7aa"),
    "📂 Importar XMLs / SPED": ("#0369a1", "#f0f9ff", "#7dd3fc", "#bae6fd"),
    "📌 Regras Tributárias": ("#4338ca", "#eef2ff", "#a5b4fc", "#c7d2fe"),
    "📦 Lotes e Exportação": ("#7e22ce", "#faf5ff", "#d8b4fe", "#e9d5ff"),
    "👥 Cadastro de Clientes": ("#15803d", "#f0fdf4", "#86efac", "#bbf7d0"),
    "🌐 Fontes IBS/CBS (48h)": ("#0e7490", "#ecfeff", "#67e8f9", "#a5f3fc"),
    "👥 Cadastro de Funcionários": ("#334155", "#f8fafc", "#94a3b8", "#cbd5e1"),
    "🏢 Equipe do Escritório": ("#334155", "#f8fafc", "#94a3b8", "#cbd5e1"),
    "🕵️ Auditoria do Sistema": ("#374151", "#f9fafb", "#9ca3af", "#e5e7eb"),
    "🎟️ Passaportes e Mensalidades": ("#be185d", "#fdf2f8", "#f9a8d4", "#fbcfe8"),
}


def aplicar_estilo_abas(nomes_abas: List[str], debug: bool = False) -> None:
    if debug:
        st.caption(f"[tema_menu] Aplicado a {len(nomes_abas)} abas.")

    css_regras = [
        """
        [data-baseweb="tab-list"], [role="tablist"] {
            display: flex !important;
            flex-wrap: wrap !important;
            overflow-x: visible !important;
            overflow-y: visible !important;
            max-width: 100% !important;
            gap: 0.4rem !important;
            align-items: center !important;
            border-bottom: none !important;
        }
        [data-baseweb="tab-highlight"], [data-baseweb="tab-border"],
        [data-testid="stTabScrollButton"], button[data-testid="stTabScrollButton"],
        [class*="scrollButton"] {
            display: none !important;
            visibility: hidden !important;
            width: 0 !important;
            min-width: 0 !important;
        }
        [data-baseweb="tab"], button[role="tab"] {
            flex: 0 1 auto !important;
            white-space: nowrap !important;
            border-radius: 0.45rem !important;
            padding: 0.35rem 0.65rem !important;
            margin: 0 !important;
        }
        """
    ]

    itens_js: List[str] = []
    for idx, nome in enumerate(nomes_abas, start=1):
        txt, bg, border, active_bg = PALETA_ABAS.get(
            nome, ("#1e293b", "#f8fafc", "#94a3b8", "#e2e8f0")
        )
        css_regras.append(
            f"""
            [data-baseweb="tab-list"] > div:nth-child({idx}) button[role="tab"],
            [data-baseweb="tab-list"] button[role="tab"]:nth-of-type({idx}) {{
                color: {txt} !important;
                background-color: {bg} !important;
                border: 1px solid {border} !important;
            }}
            [data-baseweb="tab-list"] button[role="tab"]:nth-of-type({idx}) p,
            [data-baseweb="tab-list"] button[role="tab"]:nth-of-type({idx}) span,
            [data-baseweb="tab-list"] button[role="tab"]:nth-of-type({idx}) div {{
                color: {txt} !important;
            }}
            [data-baseweb="tab-list"] button[role="tab"]:nth-of-type({idx})[aria-selected="true"] {{
                color: {txt} !important;
                background-color: {active_bg} !important;
                border: 2px solid {txt} !important;
                font-weight: 700 !important;
            }}
            """
        )
        itens_js.append(
            f'"{nome}": {{"txt": "{txt}", "bg": "{bg}", "border": "{border}", "active": "{active_bg}"}}'
        )

    if hasattr(st, "html"):
        st.html("<style>\n" + "\n".join(css_regras) + "\n</style>")
    else:
        st.markdown("<style>\n" + "\n".join(css_regras) + "\n</style>", unsafe_allow_html=True)

    mapa_js = "{\n  " + ",\n  ".join(itens_js) + "\n}"
    components.html(
        f"""
        <script>
        (function() {{
            let doc = null;
            try {{
                doc = window.parent && window.parent.document ? window.parent.document : document;
                void doc.body;
            }} catch (e) {{
                doc = document;
            }}
            const cores = {mapa_js};
            let timer = null;

            function pintar() {{
                try {{
                    const list = doc.querySelector('[data-baseweb="tab-list"], [role="tablist"]');
                    if (!list) return;
                    list.style.setProperty("display", "flex", "important");
                    list.style.setProperty("flex-wrap", "wrap", "important");
                    list.style.setProperty("overflow-x", "visible", "important");
                    list.style.setProperty("max-width", "100%", "important");
                    list.style.setProperty("gap", "0.4rem", "important");
                    list.style.setProperty("align-items", "center", "important");
                    list.style.setProperty("border-bottom", "none", "important");

                    doc.querySelectorAll('[data-baseweb="tab-highlight"], [data-baseweb="tab-border"], [data-testid="stTabScrollButton"], button[data-testid="stTabScrollButton"], [class*="scrollButton"]').forEach(el => {{
                        el.style.setProperty("display", "none", "important");
                        el.style.setProperty("visibility", "hidden", "important");
                        el.style.setProperty("width", "0", "important");
                    }});

                    list.querySelectorAll('button[role="tab"]').forEach(btn => {{
                        const rotulo = (btn.innerText || "").trim();
                        const cfg = cores[rotulo];
                        if (!cfg) return;
                        const ativa = btn.getAttribute("aria-selected") === "true";
                        btn.style.setProperty("background-color", ativa ? cfg.active : cfg.bg, "important");
                        btn.style.setProperty("color", cfg.txt, "important");
                        btn.style.setProperty("border", ativa ? `2px solid ${{cfg.txt}}` : `1px solid ${{cfg.border}}`, "important");
                        btn.style.setProperty("border-radius", "0.45rem", "important");
                        btn.style.setProperty("padding", "0.35rem 0.65rem", "important");
                        btn.style.setProperty("margin", "0", "important");
                        btn.style.setProperty("font-weight", ativa ? "700" : "500", "important");
                        btn.querySelectorAll("*").forEach(child => {{
                            child.style.setProperty("color", cfg.txt, "important");
                        }});
                    }});
                }} catch (err) {{}}
            }}

            function agendarPintura() {{
                if (timer) clearTimeout(timer);
                timer = setTimeout(pintar, 80);
            }}

            pintar();
            try {{
                if (!doc.__gadfTabsObserver && doc.body) {{
                    doc.__gadfTabsObserver = new MutationObserver(agendarPintura);
                    doc.__gadfTabsObserver.observe(doc.body, {{ childList: true, subtree: true, attributes: true, attributeFilter: ["aria-selected"] }});
                }}
            }} catch (err) {{}}
            [150, 400, 900].forEach(ms => setTimeout(pintar, ms));
        }})();
        </script>
        """,
        height=0,
    )