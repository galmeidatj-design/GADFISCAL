from typing import Dict, List, Tuple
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
    "🏢 Equipe do Escritório": ("#334155", "#f8fafc", "#94a3b8", "#cbd5e1"),
    "🎟️ Passaportes e Mensalidades": ("#be185d", "#fdf2f8", "#f9a8d4", "#fbcfe8"),
}


def aplicar_estilo_abas(nomes_abas: List[str]) -> None:
    itens_js: List[str] = []
    for nome in nomes_abas:
        txt, bg, border, active_bg = PALETA_ABAS.get(
            nome, ("#1e293b", "#f8fafc", "#94a3b8", "#e2e8f0")
        )
        itens_js.append(
            f'"{nome}": {{"txt": "{txt}", "bg": "{bg}", "border": "{border}", "active": "{active_bg}"}}'
        )
    mapa_js = "{\n  " + ",\n  ".join(itens_js) + "\n}"

    components.html(
        f"""
        <script>
        (function() {{
            const doc = window.parent.document;
            const cores = {mapa_js};

            function pintarAbas() {{
                const tablist = doc.querySelector('[data-testid="stTabs"] [role="tablist"], [data-testid="stTabs"] [data-baseweb="tab-list"]');
                if (!tablist) return;

                tablist.style.flexWrap = "wrap";
                tablist.style.gap = "0.35rem";
                tablist.style.borderBottom = "none";

                doc.querySelectorAll('[data-testid="stTabs"] [data-baseweb="tab-highlight"], [data-testid="stTabs"] [data-baseweb="tab-border"]').forEach(el => {{
                    el.style.display = "none";
                }});

                tablist.querySelectorAll('button[role="tab"]').forEach(btn => {{
                    const rotulo = (btn.innerText || "").trim();
                    const cfg = cores[rotulo];
                    if (!cfg) return;

                    const ativa = btn.getAttribute("aria-selected") === "true";
                    btn.style.setProperty("background-color", ativa ? cfg.active : cfg.bg, "important");
                    btn.style.setProperty("color", cfg.txt, "important");
                    btn.style.setProperty("border", ativa ? `2px solid ${{cfg.txt}}` : `1px solid ${{cfg.border}}`, "important");
                    btn.style.setProperty("border-radius", "0.45rem", "important");
                    btn.style.setProperty("padding", "0.35rem 0.65rem", "important");
                    btn.style.setProperty("font-weight", ativa ? "700" : "500", "important");

                    btn.querySelectorAll("*").forEach(el => {{
                        el.style.setProperty("color", cfg.txt, "important");
                    }});
                }});
            }}

            pintarAbas();
            const observer = new MutationObserver(pintarAbas);
            observer.observe(doc.body, {{ childList: true, subtree: true, attributes: true }});
            setTimeout(pintarAbas, 200);
            setTimeout(pintarAbas, 600);
        }})();
        </script>
        """,
        height=0,
    )