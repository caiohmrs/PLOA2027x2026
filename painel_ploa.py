"""Painel PLOA 2027 x 2026 — ações por função (Streamlit).

Regra de valor: usa "Valor SUM"; nas linhas de 2026 em que o valor esta vazio/zero
entra a "Dotacao Autorizada SUM" (mesma regra do notebook loa27.ipynb).

Rodar:  streamlit run painel_ploa.py     (ou duplo clique em abrir_painel.bat)
"""
from datetime import datetime
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

from relatorio import gera_excel, gera_pdf

CSV = Path(__file__).with_name("PLOA2027_Base_Dados_v2.csv")

st.set_page_config(page_title="PLOA 2027 x 2026", layout="wide")


def num_br(v, casas=0):
    s = f"{v:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def brl(v):
    """16785067633 -> 'R$ 16.785.067.633' (padrao pt-BR)."""
    if v is None or pd.isna(v):
        return ""
    s = num_br(abs(v))
    return f"-R$ {s}" if v < 0 else f"R$ {s}"


def brl_curto(v):
    """16785067633 -> 'R$ 16,79 bi' (para o numero grande dos cartoes)."""
    if v is None or pd.isna(v):
        return ""
    a = abs(v)
    sg = "-" if v < 0 else ""
    if a >= 1e9:
        return f"{sg}R$ {num_br(a / 1e9, 2)} bi"
    if a >= 1e6:
        return f"{sg}R$ {num_br(a / 1e6, 1)} mi"
    if a >= 1e3:
        return f"{sg}R$ {num_br(a / 1e3, 1)} mil"
    return f"{sg}R$ {num_br(a)}"


def pct(v):
    if v is None or pd.isna(v):
        return ""
    return f"{v:+.1f}%".replace(".", ",")


@st.cache_data(show_spinner="Lendo a base...")
def carrega():
    """Base crua: Valor SUM e Dotação Autorizada SUM como vieram, só convertidos para número."""
    df = pd.read_csv(CSV, sep=";", encoding="utf-8-sig")
    d = df[["Exercício", "FUN.DESC", "ACAO.DESC", "Valor SUM", "Dotação Autorizada SUM"]].copy()
    d["FUN.DESC"] = d["FUN.DESC"].str.strip()
    d["ACAO.DESC"] = d["ACAO.DESC"].str.strip()
    d["Valor SUM"] = pd.to_numeric(d["Valor SUM"]).astype(float)
    d["Dotação Autorizada SUM"] = pd.to_numeric(d["Dotação Autorizada SUM"], errors="coerce")
    d.loc[d["Exercício"] == 2027, "Dotação Autorizada SUM"] = pd.NA
    return d


base = carrega()

# ---------------------------------------------------------------- visual (identidade do painel PDAF)
st.markdown(
    """
    <style>
    .ploa-header {
        text-align: center;
        padding: 16px 18px;
        background-color: #1f2937;
        border-bottom: 4px solid #ff6a00;
        border-radius: 0 0 10px 10px;
        margin-bottom: 22px;
    }
    .ploa-header .titulo {
        color: #ff6a00; font-weight: 800; font-size: 34px; margin: 0; line-height: 1.15;
    }
    .ploa-header .sub {
        color: #ffffff; font-size: 14px; opacity: .9; letter-spacing: .8px; margin-top: 4px;
    }

    .kpi-row {
        display: grid;
        grid-template-columns: repeat(4, minmax(0, 1fr));
        gap: 14px;
        margin: 4px 0 16px 0;
    }
    @media (max-width: 900px) {
        .kpi-row { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    }
    .kpi {
        background-color: #1f2937;
        border-radius: 8px;
        border-bottom: 4px solid #ff6a00;
        box-shadow: 0 4px 6px rgba(0,0,0,0.3);
        padding: 14px 16px 12px 16px;
        min-width: 0;
    }
    .kpi .rotulo {
        color: #ff6a00; font-weight: 700; font-size: .88rem;
        letter-spacing: .5px; text-transform: uppercase; margin-bottom: 4px;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    }
    .kpi .valor {
        color: #ffffff; font-weight: 800; line-height: 1.15;
        font-size: clamp(1.35rem, 1.85vw, 1.85rem);
        white-space: nowrap;
    }
    .kpi .extra {
        color: #cbd5e1; font-size: .8rem; margin-top: 4px; white-space: normal;
        overflow-wrap: anywhere; line-height: 1.25;
    }
    .kpi .extra.pos { color: #4ade80; }
    .kpi .extra.neg { color: #f87171; }

    [data-testid="stDataFrame"] { border-radius: 8px; overflow: hidden; }
    #MainMenu, footer { visibility: hidden; }
    .block-container { padding-top: 1.6rem; padding-bottom: 2.2rem; }

    /* ---------- barra lateral ---------- */
    section[data-testid="stSidebar"] {
        background: #ffffff;
        border-inline-end: 1px solid #E4E7EC;
    }
    section[data-testid="stSidebar"] > div:first-child { padding-block-start: .7rem; }
    .sb-brand {
        background: #1f2937;
        border-radius: 8px;
        border-block-end: 3px solid #ff6a00;
        padding: 10px 13px 9px 13px;
        margin-block-end: 12px;
    }
    .sb-brand .t1 { color: #ff6a00; font-weight: 800; font-size: 1.02rem; line-height: 1.2; }
    .sb-brand .t2 { color: #ffffff; font-size: .68rem; opacity: .9; letter-spacing: .6px; }
    .sec {
        color: #1f2937; font-weight: 700; font-size: .74rem; letter-spacing: .9px;
        text-transform: uppercase; margin-block: 6px 8px;
        padding-block-end: 5px; border-block-end: 2px solid #ff6a00;
    }
    section[data-testid="stSidebar"] label p {
        font-size: .84rem !important; font-weight: 600 !important; color: #344054 !important;
    }
    section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {
        font-size: .72rem; line-height: 1.35; color: #667085;
    }
    section[data-testid="stSidebar"] [data-testid="stDownloadButton"] button,
    section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"] {
        min-block-size: 44px;
        width: 100%;
        border: 1px solid #D0D5DD;
        font-weight: 600;
    }
    section[data-testid="stSidebar"] [data-testid="stDownloadButton"] button:hover {
        border-color: #ff6a00;
        color: #ff6a00;
    }
    section[data-testid="stSidebar"] [data-testid="stElementContainer"] {
        margin-block-end: .35rem;
    }
    /* ---------- pagina ---------- */
    h3 {
        font-size: 1.02rem !important;
        letter-spacing: .2px;
        color: #1f2937;
        padding-block-end: 4px;
        border-block-end: 2px solid #ff6a00;
        display: inline-block;
        margin-block: 4px 10px !important;
    }
    [data-testid="stCaptionContainer"] p { color: #667085; }
    </style>
    """,
    unsafe_allow_html=True,
)


def card(rotulo, valor, extra="", classe=""):
    return (
        f'<div class="kpi"><div class="rotulo">{rotulo}</div>'
        f'<div class="valor">{valor}</div>'
        f'<div class="extra {classe}">{extra}</div></div>'
    )


st.markdown(
    '<div class="ploa-header">'
    '<div class="titulo">PLOA 2027 × 2026</div>'
    '<div class="sub">PROPOSTA ORÇAMENTÁRIA DO DF — AÇÕES POR FUNÇÃO</div>'
    "</div>",
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- filtros
st.sidebar.markdown(
    '<div class="sb-brand"><div class="t1">PLOA 2027 × 2026</div>'
    '<div class="t2">AÇÕES POR FUNÇÃO · DISTRITO FEDERAL</div></div>',
    unsafe_allow_html=True,
)

st.sidebar.markdown('<div class="sec">Análise</div>', unsafe_allow_html=True)
complementar = st.sidebar.toggle(
    "Completar 2026 com a Dotação Autorizada",
    value=True,
    help=(
        "Ligado: onde o Valor SUM de 2026 está vazio/zero, entra a Dotação Autorizada SUM. "
        "Desligado: usa apenas o Valor SUM, sem nenhum complemento."
    ),
)
st.sidebar.caption(
    "2027: **Anexo V oficial (PDF)** · 11 UOs em que o PDF não detalha o total seguem com a base anterior"
)
st.sidebar.caption(
    f"arquivo: `{CSV.name}` · {datetime.fromtimestamp(CSV.stat().st_mtime):%d/%m/%Y %H:%M}"
)

st.sidebar.markdown('<div class="sec">Filtros</div>', unsafe_allow_html=True)
funcoes = sorted(base["FUN.DESC"].dropna().unique())
funcoes_sel = st.sidebar.multiselect(
    "Função", funcoes, default=["SAÚDE"], placeholder="todas as funções"
)
termo = st.sidebar.text_input("Buscar na ação", placeholder="ex.: medicamentos")
top_n = st.sidebar.slider("Ações no gráfico", 5, 30, 15)
ordem = st.sidebar.selectbox(
    "Ordenar a tabela por",
    [
        "Diferença: maior queda primeiro",
        "Diferença: maior alta primeiro",
        "2027: maior primeiro",
        "2026: maior primeiro",
        "Ação (A-Z)",
    ],
)

# ---------------------------------------------------------------- recorte
d = base.copy()
if complementar:
    preencher = (
        (d["Exercício"] == 2026)
        & (d["Valor SUM"].fillna(0) == 0)
        & d["Dotação Autorizada SUM"].notna()
    )
    d.loc[preencher, "Valor SUM"] = d.loc[preencher, "Dotação Autorizada SUM"]

sel = d[d["FUN.DESC"].isin(funcoes_sel)] if funcoes_sel else d
if termo.strip():
    sel = sel[sel["ACAO.DESC"].str.contains(termo, case=False, na=False)]

tab = (
    sel.groupby(["ACAO.DESC", "Exercício"], dropna=False)["Valor SUM"]
    .sum()
    .unstack("Exercício")
)
tab = tab.reindex(columns=[2026, 2027]).fillna(0)
tab.index = tab.index.fillna("(sem descrição)")

tab["dif"] = tab[2027] - tab[2026]
base26 = tab[2026].where(tab[2026] != 0)
tab["dif_pct"] = (tab[2027] / base26 - 1) * 100
tab["situacao"] = ""
tab.loc[(tab[2026] == 0) & (tab[2027] > 0), "situacao"] = "novo"
tab.loc[(tab[2027] == 0) & (tab[2026] > 0), "situacao"] = "sem previsão p/ 2027"

tab["dif_pct_txt"] = [
    "novo" if sit == "novo" else ("sem previsão" if sit else pct(v))
    for v, sit in zip(tab["dif_pct"], tab["situacao"])
]

# ---------------------------------------------------------------- topo
t26 = tab[2026].sum()
t27 = tab[2027].sum()
dif = t27 - t26
dif_pct = dif / t26 * 100 if t26 else float("nan")

sinal = "queda" if dif < 0 else "alta"
rotulo_2026 = "2026 · valor + dotação" if complementar else "2026 · só valor SUM"
st.markdown(
    '<div class="kpi-row">'
    + card(rotulo_2026, brl_curto(t26), brl(t26))
    + card("2027 · proposta", brl_curto(t27), brl(t27))
    + card(
        "Diferença",
        brl_curto(dif),
        f"{brl(dif)} · {pct(dif_pct)} {sinal}",
        "neg" if dif < 0 else "pos",
    )
    + card("Ações no recorte", f"{len(tab)}", "linhas na tabela")
    + "</div>",
    unsafe_allow_html=True,
)

if not len(tab):
    st.warning("Nenhuma ação encontrada com esses filtros.")
    st.stop()

if complementar:
    st.caption(
        "Valor = `Valor SUM`; onde o valor de 2026 é vazio/zero entra a `Dotação Autorizada SUM` "
        "(complemento **ligado**). Diferença = 2027 (proposta) − 2026."
    )
else:
    st.caption(
        "Valor = `Valor SUM` puro, **sem complemento**: as linhas de 2026 sem valor ficam em zero. "
        "Diferença = 2027 (proposta) − 2026."
    )

# ---------------------------------------------------------------- tabela
st.subheader("Ações")

chave = {
    "Diferença: maior queda primeiro": ("dif", True),
    "Diferença: maior alta primeiro": ("dif", False),
    "2027: maior primeiro": (2027, False),
    "2026: maior primeiro": (2026, False),
    "Ação (A-Z)": (None, False),
}[ordem]

if chave[0] is None:
    tab_ord = tab.sort_index()
else:
    tab_ord = tab.sort_values(chave[0], ascending=chave[1])

vis = pd.DataFrame(
    {
        "Ação": tab_ord.index,
        "2026": [brl(v) for v in tab_ord[2026]],
        "2027": [brl(v) for v in tab_ord[2027]],
        "Diferença R$": [brl(v) for v in tab_ord["dif"]],
        "Dif. %": list(tab_ord["dif_pct_txt"]),
        "Situação": list(tab_ord["situacao"]),
    }
)

st.dataframe(
    vis,
    hide_index=True,
    height=min(700, 40 + 35 * len(vis)),
    column_config={
        "Ação": st.column_config.TextColumn("Ação", width="large"),
        "2026": st.column_config.TextColumn("2026", width="small"),
        "2027": st.column_config.TextColumn("2027", width="small"),
        "Diferença R$": st.column_config.TextColumn("Diferença R$", width="small"),
        "Dif. %": st.column_config.TextColumn("Dif. %", width="small"),
        "Situação": st.column_config.TextColumn("Situação", width="small"),
    },
)

# ---------------------------------------------------------------- exportar relatorio (sidebar)
tab_rel = tab_ord.rename_axis("acao").reset_index().rename(columns={2026: "v2026", 2027: "v2027"})
pf = (sel.pivot_table(index="FUN.DESC", columns="Exercício", values="Valor SUM", aggfunc="sum")
      .reindex(columns=[2026, 2027]).fillna(0))
pf["dif"] = pf[2027] - pf[2026]
por_funcao = pf.reset_index().rename(columns={"FUN.DESC": "funcao", 2026: "v2026", 2027: "v2027"})
por_funcao = por_funcao.sort_values("v2027", ascending=False)

meta_rel = {
    "funcoes": funcoes_sel,
    "termo": termo,
    "ordem": ordem,
    "complemento": complementar,
    "gerado": datetime.now().strftime("%d/%m/%Y %H:%M"),
}


def _slug(*partes):
    texto = "_".join(p for p in partes if p)
    tabela = str.maketrans("áàâãéêíóôõúçÁÀÂÃÉÊÍÓÔÕÚÇ ", "aaaaeeioooucAAAAEEIOOOUC_")
    return "".join(c for c in texto.translate(tabela) if c.isalnum() or c in "_-")[:80]


nome = _slug("PLOA2027", "+".join(f[:14] for f in funcoes_sel) if funcoes_sel else "todas",
             datetime.now().strftime("%Y%m%d_%H%M"))

st.sidebar.markdown('<div class="sec">Exportar relatório</div>', unsafe_allow_html=True)
st.sidebar.caption("sai com os filtros selecionados acima")

st.sidebar.download_button(
    "Excel (.xlsx) · 3 abas",
    gera_excel(tab_rel, por_funcao, meta_rel),
    file_name=f"{nome}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    help="Resumo com os filtros, tabela completa e por função com gráfico",
    width="stretch",
)
st.sidebar.download_button(
    "PDF · pronto para enviar",
    gera_pdf(tab_rel, por_funcao, meta_rel),
    file_name=f"{nome}.pdf",
    mime="application/pdf",
    help="Capa com filtros e totais, todas as ações do recorte e a página por função",
    width="stretch",
)
st.sidebar.download_button(
    "CSV · recorte da tabela",
    tab_rel.rename(columns={"acao": "Ação", "v2026": "2026", "v2027": "2027",
                            "dif": "Diferença", "dif_pct": "Dif. %", "situacao": "Situação"})
    [["Ação", "2026", "2027", "Diferença", "Dif. %", "Situação"]]
    .to_csv(sep=";", index=False, decimal=",", encoding="utf-8-sig"),
    file_name=f"{nome}.csv",
    mime="text/csv",
    help="Separador ';', decimal com vírgula, UTF-8 com BOM (abre no Excel)",
    width="stretch",
)

# ---------------------------------------------------------------- grafico
st.subheader(f"{top_n} maiores diferenças (para cima e para baixo)")
mov = (
    tab.reindex(tab["dif"].abs().sort_values(ascending=False).index)
    .head(top_n)
    .reset_index()
    .rename(columns={"index": "ACAO.DESC"})
)
mov["sinal"] = ["aumenta" if v >= 0 else "cai" for v in mov["dif"]]
# Vega-Lite le ponto como caminho de campo: usar nome simples para desenhar
mov["acao"] = mov["ACAO.DESC"].fillna("(sem descrição)")
mov["dif_bi"] = mov["dif"] / 1e9

chart = (
    alt.Chart(mov[["acao", "dif", "dif_bi", "sinal"]])
    .mark_bar()
    .encode(
        x=alt.X(
            "dif_bi:Q",
            title="diferença 2027 − 2026 (R$ bilhões)",
            axis=alt.Axis(format=".1f"),
        ),
        y=alt.Y(
            "acao:N",
            sort="-x",
            title="Ação",
            axis=alt.Axis(labelLimit=320),
        ),
        color=alt.Color(
            "sinal:N",
            scale=alt.Scale(domain=["aumenta", "cai"], range=["#2e7d32", "#c62828"]),
            legend=None,
        ),
        tooltip=[
            alt.Tooltip("acao:N", title="Ação"),
            alt.Tooltip("dif:Q", format=",.0f", title="diferença R$"),
        ],
    )
    .properties(height=max(320, top_n * 26))
)
st.altair_chart(chart, width="stretch")
