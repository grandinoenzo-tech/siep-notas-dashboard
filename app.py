"""Painel de notas de SIEP (EPR0072): comparativo entre semestres.

Semestre novo: salve a planilha em data/ e acrescente uma linha em SEMESTRES.
O painel compara sempre os dois últimos semestres da lista.

As colunas são localizadas pelo texto do cabeçalho, e as atividades podem vir
em qualquer um dos dois formatos já usados:

- 2026.1: uma nota de 0 a 10 por módulo ("Questionário cap 1-4", "5-8", "9-12");
- 2026.2: 0 (não fez) ou 1 (fez) por capítulo ("cap 1" ... "cap 12"). A nota do
  módulo sai por regra de três: atividades feitas ÷ 4 × 10.

Nenhum nome de aluno entra no painel: a identificação é só pela matrícula.
"""

from __future__ import annotations

import re
import unicodedata
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="SIEP · Painel de notas",
    page_icon=":material/monitoring:",
    layout="wide",
)

# ------------------------------------------------------------------------------
# Parâmetros
# ------------------------------------------------------------------------------

DATA_DIR = Path(__file__).resolve().parent / "data"

# Ordem cronológica.
SEMESTRES = {
    "2026.1": DATA_DIR / "notas_2026-1.xlsx",
    "2026.2": DATA_DIR / "notas_2026-2.xlsx",
}

MODULOS = (1, 2, 3)
CAPS_POR_MODULO = 4
CAPITULOS = list(range(1, len(MODULOS) * CAPS_POR_MODULO + 1))

PESO = {"Provas": 0.50, "Atividades": 0.25, "PCs": 0.25}
NOME = {"Provas": "Provas", "Atividades": "Atividades", "PCs": "Pontos de controle"}
# Quanto uma atividade de capítulo vale na nota final (0,25 × 10 ÷ 3 módulos ÷ 4 capítulos)
VALOR_ATIVIDADE = PESO["Atividades"] * 10 / len(MODULOS) / CAPS_POR_MODULO

MENCOES = ["SS", "MS", "MM", "MI", "II", "SR"]
FAIXA = {
    "SS": "9,0 a 10",
    "MS": "7,0 a 8,9",
    "MM": "5,0 a 6,9",
    "MI": "3,0 a 4,9",
    "II": "0,5 a 2,9",
    "SR": "0 ou 25% de faltas",
}
APROVACAO = {"SS", "MS", "MM"}

# Cor = semestre, no painel inteiro: o de referência no tom claro, o atual no escuro
# (mesma matiz, dois passos; validado como rampa ordinal contra o fundo branco).
COR_REF, COR_FOCO = "#84b9f3", "#1b64be"
INK, INK_2 = "#191919", "#666666"
GRADE, BORDA, LAVADO = "#ececec", "#e7e7e7", "#f5f6f8"
CONECTOR, CELULA_VAZIA = "#cfd5dd", "#edf0f4"
BOM, RUIM = "#006c10", "#b3261e"
FONTE = "Inter, system-ui, -apple-system, 'Segoe UI', Roboto, sans-serif"

def _translucida(hex_cor: str, alfa: float) -> str:
    r, g, b = (int(hex_cor[i:i + 2], 16) for i in (1, 3, 5))
    return f"rgba({r},{g},{b},{alfa})"


PLOTLY = dict(theme=None, width="stretch", config={"displayModeBar": False})


# ------------------------------------------------------------------------------
# Formatação
# ------------------------------------------------------------------------------


def br(x: float, casas: int = 2) -> str:
    """8.333 -> '8,33'. Arredonda meio para cima, como o Excel (0,625 -> 0,63)."""
    if pd.isna(x):
        return "—"
    q = Decimal(repr(float(x))).quantize(Decimal(1).scaleb(-casas), rounding=ROUND_HALF_UP)
    return f"{q:.{casas}f}".replace(".", ",")


def pct(fracao: float) -> str:
    """0.125 -> '13%'."""
    return br(fracao * 100, 0) + "%"


def br_sinal(x: float, casas: int = 2) -> str:
    """Variação com sinal tipográfico: '+1,72', '−0,59'."""
    texto = br(abs(x), casas)
    if texto.strip("0,") == "":
        return texto
    return ("+" if x > 0 else "−") + texto


def pontos(x: float) -> str:
    return f"{br(x)} ponto" if abs(x) < 2 else f"{br(x)} pontos"


def delta_metric(x: float, casas: int = 2, sufixo: str = "") -> dict:
    """Argumentos de st.metric para uma variação (sinal ASCII, que o Streamlit reconhece)."""
    if br(abs(x), casas).strip("0,") == "":
        return dict(delta=f"0{sufixo}", delta_color="off", delta_arrow="off")
    return dict(delta=("+" if x > 0 else "-") + br(abs(x), casas) + sufixo)


# ------------------------------------------------------------------------------
# Dados
# ------------------------------------------------------------------------------


def _chave(texto) -> str:
    """'Questionário cap 1-4' -> 'questionariocap14'."""
    s = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", s.lower())


def mencao_da_nota(nota: float):
    if pd.isna(nota):
        return pd.NA
    for m, minimo in (("SS", 9), ("MS", 7), ("MM", 5), ("MI", 3), ("II", 0.5)):
        if nota >= minimo:
            return m
    return "SR"


@st.cache_data(show_spinner=False)
def carregar_semestre(rotulo: str, caminho: str, mtime: float) -> pd.DataFrame:
    bruto = pd.read_excel(caminho, header=None, sheet_name=0)
    linha = next(
        i for i in range(len(bruto))
        if any(_chave(v).startswith("matr") for v in bruto.iloc[i].dropna())
    )
    cabecalho: dict[str, int] = {}
    for j, v in bruto.iloc[linha].items():
        if pd.notna(v):
            cabecalho.setdefault(_chave(v), j)
    corpo = bruto.iloc[linha + 1:]

    def coluna(padrao: str) -> pd.Series | None:
        for chave, j in cabecalho.items():
            if re.fullmatch(padrao, chave):
                return corpo[j]
        return None

    def numero(padrao: str) -> pd.Series:
        s = coluna(padrao)
        if s is None:
            return pd.Series(np.nan, index=corpo.index)
        return pd.to_numeric(s, errors="coerce")

    df = pd.DataFrame(index=corpo.index)
    df["Semestre"] = rotulo
    df["Matricula"] = numero(r"matr\w*")
    grupo = coluna(r"grupo\w*")
    df["Grupo"] = grupo.astype("string").str.strip() if grupo is not None else pd.NA
    for k in MODULOS:
        df[f"Prova{k}"] = numero(rf"prova0?{k}")
        df[f"PC{k}"] = numero(rf"(pc|pontodecontrole)0?{k}")

    if all(coluna(rf"cap0?{c}") is not None for c in CAPITULOS):
        # Formato 2026.2: 0/1 por capítulo; nota do módulo por regra de três
        for c in CAPITULOS:
            df[f"Cap{c}"] = numero(rf"cap0?{c}")
        for m in MODULOS:
            caps = [f"Cap{c}" for c in CAPITULOS[(m - 1) * CAPS_POR_MODULO: m * CAPS_POR_MODULO]]
            df[f"Ativ{m}"] = df[caps].fillna(0).sum(axis=1) / CAPS_POR_MODULO * 10
        df["CapsFeitos"] = df[[f"Cap{c}" for c in CAPITULOS]].fillna(0).sum(axis=1)
    else:
        # Formato 2026.1: uma nota de 0 a 10 por módulo
        for m, faixa in zip(MODULOS, ("14", "58", "912")):
            df[f"Ativ{m}"] = numero(rf"question\w*{faixa}")

    df["NotaFinal"] = numero(r"notafinal")
    mencao = coluna(r"mencao")
    df["Mencao"] = mencao.astype("string").str.strip().str.upper() if mencao is not None else pd.NA
    df = df[df["NotaFinal"].notna()].copy()
    df["Mencao"] = df["Mencao"].fillna(df["NotaFinal"].map(mencao_da_nota)).astype("string")
    df["Matricula"] = df["Matricula"].astype("Int64").astype("string").fillna("s/ matrícula")

    # Contribuição de cada bloco, como na planilha oficial (nota em branco conta como zero)
    blocos = {
        "Provas": [f"Prova{k}" for k in MODULOS],
        "Atividades": [f"Ativ{k}" for k in MODULOS],
        "PCs": [f"PC{k}" for k in MODULOS],
    }
    for b, cols in blocos.items():
        df[f"Pts_{b}"] = df[cols].fillna(0).mean(axis=1) * PESO[b]
        df[f"Perda_{b}"] = PESO[b] * 10 - df[f"Pts_{b}"]
        df[f"Falta_{b}"] = 10 - df[cols].fillna(0).mean(axis=1)  # sem peso: quanto falta para 10
    df["NotaCalculada"] = df[[f"Pts_{b}" for b in blocos]].sum(axis=1)
    df["Aprovado"] = df["Mencao"].isin(APROVACAO)
    return df.reset_index(drop=True)


def carregar_todos() -> pd.DataFrame:
    partes = [carregar_semestre(r, str(p), p.stat().st_mtime) for r, p in SEMESTRES.items()]
    return pd.concat(partes, ignore_index=True)


dados = carregar_todos()
REF, FOCO = list(SEMESTRES)[-2:]
ORDEM = [REF, FOCO]
COR = {REF: COR_REF, FOCO: COR_FOCO}
# Caixa preenchida de leve: a legenda mostra o quadrado pintado e, ao clicar, fica claro o que está ativo
COR_FUNDO_CAIXA = {s: _translucida(c, 0.3) for s, c in COR.items()}
A = dados[dados["Semestre"] == FOCO]
B = dados[dados["Semestre"] == REF]
TEM_CAPS = "CapsFeitos" in A.columns and A["CapsFeitos"].notna().any()


def notas_de_prova(df: pd.DataFrame) -> pd.Series:
    return df[[f"Prova{k}" for k in MODULOS]].stack().dropna()


def notas_em_branco() -> list[str]:
    """Ex.: ['1 sem nota na Prova 3 em 2026.2']."""
    saida = []
    for s in ORDEM:
        d = dados[dados["Semestre"] == s]
        for col, rotulo in ITENS:
            if (faltam := int(d[col].isna().sum())):
                saida.append(f"{faltam} sem nota na {rotulo} em {s}")
    return saida


# ------------------------------------------------------------------------------
# Estilo
# ------------------------------------------------------------------------------

st.markdown(
    """
<style>
[data-testid="stMainBlockContainer"] { max-width: 1200px; padding-top: 2.4rem; padding-bottom: 3rem; }
/* O Streamlit aplica "font-size: inherit" aos <p> do markdown; por isso o !important. */
.cab-sobre { font-size: .74rem !important; letter-spacing: .08em; text-transform: uppercase; color: #666; margin: 0 0 .35rem !important; }
.cab-titulo { font-size: 2rem !important; font-weight: 650; letter-spacing: -.02em; line-height: 1.15 !important; color: #191919; margin: 0 !important; }
.cab-sub { font-size: .98rem !important; color: #666; margin: .5rem 0 0 !important; }
.chips { display: flex; gap: 1.2rem; margin: .9rem 0 .3rem; font-size: .85rem; color: #191919; }
.chip { display: inline-flex; align-items: center; gap: .45rem; }
.chip i { width: 10px; height: 10px; border-radius: 50%; display: inline-block; }
.card-titulo { font-size: 1rem !important; font-weight: 600; color: #191919; margin: 0 !important; }
.card-sub { font-size: .85rem !important; color: #666; margin: .15rem 0 0 !important; line-height: 1.45 !important; }
.rodape { font-size: .8rem !important; color: #666; margin-top: 2rem !important; padding-top: 1rem; border-top: 1px solid #ececec; }
.quadrado { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin: 0 .3rem 0 .15rem; vertical-align: -1px; }
</style>
""",
    unsafe_allow_html=True,
)


def estilizar(fig: go.Figure, altura: int, legenda: bool = False, margem: dict | None = None) -> go.Figure:
    fig.update_layout(
        height=altura,
        margin=margem or dict(l=4, r=12, t=36 if legenda else 12, b=4),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONTE, size=13, color=INK_2),
        separators=",.",
        showlegend=legenda,
        legend=dict(
            orientation="h", x=0, xanchor="left", y=1.0, yanchor="bottom",
            title_text="", font=dict(size=12, color=INK), traceorder="normal",
        ),
        hoverlabel=dict(bgcolor="white", bordercolor=BORDA, font=dict(family=FONTE, size=12, color=INK), align="left"),
        hovermode="closest",
        barcornerradius=4,
        dragmode=False,
    )
    eixo = dict(
        showgrid=False, zeroline=False, showline=False, ticks="", fixedrange=True, automargin=True,
        tickfont=dict(size=12, color=INK_2), title_font=dict(size=12, color=INK_2),
    )
    fig.update_xaxes(**eixo)
    fig.update_yaxes(**eixo)
    return fig


def cartao(titulo: str, subtitulo: str | None = None):
    caixa = st.container(border=True)
    html = f'<p class="card-titulo">{titulo}</p>'
    if subtitulo:
        html += f'<p class="card-sub">{subtitulo}</p>'
    caixa.markdown(html, unsafe_allow_html=True)
    return caixa


# ------------------------------------------------------------------------------
# Gráficos
# ------------------------------------------------------------------------------


def fig_distribuicao() -> go.Figure:
    fig = go.Figure()
    x0 = min(5.0, np.floor(dados["NotaFinal"].min() * 2) / 2) - 0.3
    for i, (m, a, b) in enumerate((("MM", 5, 7), ("MS", 7, 9), ("SS", 9, 10.3))):
        if i % 2 == 0:
            fig.add_vrect(x0=a, x1=b, fillcolor=LAVADO, line_width=0, layer="below")
        fig.add_annotation(
            x=(a + min(b, 10)) / 2, y=1, yref="paper", yanchor="bottom", text=m,
            showarrow=False, font=dict(size=11, color=INK_2),
        )
    for i, s in enumerate(ORDEM):
        d = dados[dados["Semestre"] == s].sort_values("Matricula")
        jitter = np.random.default_rng(7 + i).uniform(-0.2, 0.2, len(d))
        fig.add_trace(go.Scatter(
            x=d["NotaFinal"], y=i + jitter, mode="markers", name=s,
            marker=dict(size=11, color=COR[s], line=dict(width=2, color="#ffffff")),
            customdata=d[["Matricula", "Mencao"]].to_numpy(),
            hovertemplate="<b>%{customdata[0]}</b><br>Nota final %{x:.2f} · %{customdata[1]}<extra>" + s + "</extra>",
        ))
        mediana = d["NotaFinal"].median()
        fig.add_shape(type="line", x0=mediana, x1=mediana, y0=i - 0.32, y1=i + 0.32, line=dict(color=INK, width=2))
        fig.add_annotation(
            x=mediana, y=i + 0.32, yanchor="bottom", text=f"mediana {br(mediana)}",
            showarrow=False, font=dict(size=11, color=INK),
        )
    estilizar(fig, 260, margem=dict(l=4, r=12, t=28, b=4))
    fig.update_yaxes(
        tickvals=list(range(len(ORDEM))), ticktext=[f"<b>{s}</b>" for s in ORDEM],
        range=[-0.55, len(ORDEM) - 0.3], tickfont=dict(size=13, color=INK),
    )
    fig.update_xaxes(range=[x0, 10.3], dtick=1, showgrid=True, gridcolor=GRADE, title_text="Nota final")
    return fig


def fig_mencoes() -> go.Figure:
    fig = go.Figure()
    presentes = [m for m in MENCOES if (dados["Mencao"] == m).any()]
    topo = 0
    for s in ORDEM:
        d = dados[dados["Semestre"] == s]
        contagem = d["Mencao"].value_counts().reindex(presentes, fill_value=0)
        pct = contagem / len(d) * 100
        topo = max(topo, pct.max())
        fig.add_trace(go.Bar(
            x=presentes, y=pct, name=s, marker_color=COR[s],
            text=[br(p, 0) + "%" for p in pct], textposition="outside", cliponaxis=False,
            textfont=dict(size=12, color=INK_2), customdata=contagem.to_numpy(),
            hovertemplate="%{x}: %{customdata} alunos (%{y:.0f}%)<extra>" + s + "</extra>",
        ))
    estilizar(fig, 260, legenda=True)
    fig.update_layout(barmode="group", bargap=0.6, bargroupgap=0.12)
    fig.update_xaxes(
        tickvals=presentes,
        ticktext=[f"<b>{m}</b><br><span style='font-size:11px'>{FAIXA[m]}</span>" for m in presentes],
        tickfont=dict(color=INK),
    )
    fig.update_yaxes(range=[0, topo * 1.22], showgrid=True, gridcolor=GRADE, ticksuffix="%", nticks=5)
    return fig


ITENS = [
    ("Prova1", "Prova 1"), ("Prova2", "Prova 2"), ("Prova3", "Prova 3"),
    ("Ativ1", "Atividades · M1"), ("Ativ2", "Atividades · M2"), ("Ativ3", "Atividades · M3"),
    ("PC1", "Ponto de controle 1"), ("PC2", "Ponto de controle 2"), ("PC3", "Ponto de controle 3"),
]
POSICOES = [0, 1, 2, 3.7, 4.7, 5.7, 7.4, 8.4, 9.4]


def fig_halteres() -> go.Figure:
    """Média de cada avaliação: um ponto por semestre, ligados por um traço."""
    fig = go.Figure()
    medias = {s: [dados.loc[dados["Semestre"] == s, c].mean() for c, _ in ITENS] for s in ORDEM}
    ns = {s: [int(dados.loc[dados["Semestre"] == s, c].notna().sum()) for c, _ in ITENS] for s in ORDEM}
    xs, ys = [], []
    for p, a, b in zip(POSICOES, medias[REF], medias[FOCO]):
        xs += [a, b, None]
        ys += [p, p, None]
    fig.add_trace(go.Scatter(x=xs, y=ys, mode="lines", line=dict(color=CONECTOR, width=3), hoverinfo="skip", showlegend=False))
    rotulos = [r for _, r in ITENS]
    for s in ORDEM:
        fig.add_trace(go.Scatter(
            x=medias[s], y=POSICOES, mode="markers", name=s,
            marker=dict(size=13, color=COR[s], line=dict(width=2, color="#ffffff")),
            customdata=np.column_stack([rotulos, ns[s]]),
            hovertemplate="%{customdata[0]}: <b>%{x:.2f}</b> (n = %{customdata[1]})<extra>" + s + "</extra>",
        ))
    for p, a, b in zip(POSICOES, medias[REF], medias[FOCO]):
        dif = b - a
        cor = BOM if dif >= 0.005 else RUIM if dif <= -0.005 else INK_2
        fig.add_annotation(
            x=1, xref="paper", xanchor="left", xshift=14, y=p, text=br_sinal(dif),
            showarrow=False, font=dict(size=12, color=cor),
        )
    fig.add_annotation(
        x=1, xref="paper", xanchor="left", xshift=14, y=-0.85, text="variação",
        showarrow=False, font=dict(size=11, color=INK_2),
    )
    menor = min(min(v) for v in medias.values())
    estilizar(fig, 400, legenda=True, margem=dict(l=4, r=70, t=36, b=4))
    fig.update_yaxes(tickvals=POSICOES, ticktext=rotulos, range=[POSICOES[-1] + 0.7, -1.1], tickfont=dict(color=INK))
    fig.update_xaxes(range=[max(0, np.floor(menor) - 0.5), 10.3], dtick=1, showgrid=True, gridcolor=GRADE,
                     title_text="Nota média (0 a 10)")
    return fig


def fig_perdas() -> go.Figure:
    fig = go.Figure()
    blocos = list(PESO)
    topo = 0
    for s in ORDEM:
        d = dados[dados["Semestre"] == s]
        valores = [d[f"Falta_{b}"].mean() for b in blocos]
        topo = max(topo, max(valores))
        fig.add_trace(go.Bar(
            y=blocos, x=valores, orientation="h", name=s, marker_color=COR[s],
            text=[br(v) for v in valores], textposition="outside", cliponaxis=False,
            textfont=dict(size=12, color=INK_2), customdata=[NOME[b] for b in blocos],
            hovertemplate="%{customdata}: faltam %{x:.2f} para 10, em média<extra>" + s + "</extra>",
        ))
    estilizar(fig, 400, legenda=True)
    fig.update_layout(barmode="group", bargap=0.5, bargroupgap=0.12)
    fig.update_yaxes(
        tickvals=blocos, autorange="reversed", tickfont=dict(color=INK),
        ticktext=[f"<b>{NOME[b]}</b>" for b in blocos],
    )
    fig.update_xaxes(range=[0, topo * 1.3], showgrid=True, gridcolor=GRADE,
                     title_text="Quanto falta para 10 (média por aluno)")
    return fig


def fig_provas() -> go.Figure:
    fig = go.Figure()
    menor = 10
    for s in ORDEM:
        d = dados[dados["Semestre"] == s]
        longo = d.melt(id_vars=["Matricula"], value_vars=[f"Prova{k}" for k in MODULOS],
                       var_name="Prova", value_name="Nota").dropna(subset=["Nota"])
        longo["Prova"] = longo["Prova"].str.replace("Prova", "Prova ")
        menor = min(menor, longo["Nota"].min())
        fig.add_trace(go.Box(
            x=longo["Prova"], y=longo["Nota"], name=s,
            marker=dict(color=COR[s], size=7, line=dict(width=1, color="#ffffff")),
            line=dict(color=COR[s], width=1.5), fillcolor=COR_FUNDO_CAIXA[s],
            boxpoints="all", jitter=0.6, pointpos=0, hoveron="points",
            customdata=longo["Matricula"],
            hovertemplate="<b>%{customdata}</b><br>%{x}: %{y:.1f}<extra>" + s + "</extra>",
        ))
    estilizar(fig, 330, legenda=True)
    fig.update_layout(boxmode="group", boxgap=0.3, boxgroupgap=0.2)
    fig.update_xaxes(tickfont=dict(color=INK))
    fig.update_yaxes(range=[max(0, np.floor(menor) - 0.5), 10.5], dtick=1, showgrid=True, gridcolor=GRADE, title_text="Nota")
    return fig


def fig_atividades_modulo() -> go.Figure:
    fig = go.Figure()
    x = [f"Módulo {m}" for m in MODULOS]
    medias = {s: [dados.loc[dados["Semestre"] == s, f"Ativ{m}"].mean() for m in MODULOS] for s in ORDEM}
    for s in ORDEM:
        outro = medias[FOCO if s == REF else REF]
        posicao = ["top center" if v >= o else "bottom center" for v, o in zip(medias[s], outro)]
        fig.add_trace(go.Scatter(
            x=x, y=medias[s], name=s, mode="lines+markers+text",
            line=dict(color=COR[s], width=2.5),
            marker=dict(size=11, color=COR[s], line=dict(width=2, color="#ffffff")),
            text=[br(v, 1) for v in medias[s]], textposition=posicao, cliponaxis=False,
            textfont=dict(size=12, color=INK),
            hovertemplate="%{x}: %{y:.2f}<extra>" + s + "</extra>",
        ))
    estilizar(fig, 300, legenda=True)
    fig.update_xaxes(tickfont=dict(color=INK), range=[-0.3, len(MODULOS) - 0.7])
    fig.update_yaxes(range=[0, 10.9], dtick=2, showgrid=True, gridcolor=GRADE, title_text="Nota média (0 a 10)")
    return fig


def fig_capitulos() -> go.Figure:
    n = len(A)
    pos = [c + (c - 1) // CAPS_POR_MODULO * 0.8 for c in CAPITULOS]
    feitos = [int(A[f"Cap{c}"].fillna(0).sum()) for c in CAPITULOS]
    pct = [f / n * 100 for f in feitos]
    fig = go.Figure(go.Bar(
        x=pos, y=pct, width=0.5, marker_color=COR_FOCO,
        text=[br(p, 0) + "%" for p in pct], textposition="outside", cliponaxis=False,
        textfont=dict(size=11, color=INK_2),
        customdata=np.column_stack([CAPITULOS, feitos]),
        hovertemplate="Capítulo %{customdata[0]}: %{customdata[1]} de " + str(n) + " alunos (%{y:.0f}%)<extra></extra>",
    ))
    for m in MODULOS:
        grupo = pos[(m - 1) * CAPS_POR_MODULO: m * CAPS_POR_MODULO]
        fig.add_annotation(
            x=sum(grupo) / len(grupo), y=1, yref="paper", yanchor="bottom", yshift=4,
            text=f"Módulo {m}", showarrow=False, font=dict(size=11, color=INK_2),
        )
    estilizar(fig, 300, margem=dict(l=4, r=12, t=30, b=4))
    fig.update_xaxes(tickvals=pos, ticktext=[str(c) for c in CAPITULOS], title_text="Capítulo")
    fig.update_yaxes(range=[0, 112], dtick=25, showgrid=True, gridcolor=GRADE, ticksuffix="%")
    return fig


def fig_mapa() -> go.Figure:
    colunas = [f"Cap{c}" for c in CAPITULOS]
    d = A.sort_values(["CapsFeitos", "Matricula"], ascending=[False, True])
    z = d[colunas].fillna(0).to_numpy()
    # Eixos numéricos com rótulos próprios: matrícula é texto que parece número, e o
    # Plotly a leria como posição se ela fosse usada direto como coordenada.
    linhas = list(range(len(d)))
    fig = go.Figure(go.Heatmap(
        z=z, x=CAPITULOS, y=linhas,
        colorscale=[[0, CELULA_VAZIA], [0.5, CELULA_VAZIA], [0.5, COR_FOCO], [1, COR_FOCO]],
        zmin=0, zmax=1, showscale=False, xgap=3, ygap=3,
        customdata=np.dstack([np.where(z == 1, "fez", "não fez"), np.repeat(d[["Matricula"]].to_numpy(), z.shape[1], axis=1)]),
        hovertemplate="<b>%{customdata[1]}</b> · capítulo %{x}: %{customdata[0]}<extra></extra>",
    ))
    for limite in (CAPS_POR_MODULO + 0.5, 2 * CAPS_POR_MODULO + 0.5):
        fig.add_vline(x=limite, line=dict(color="#ffffff", width=8))
    for m in MODULOS:
        fig.add_annotation(
            x=(m - 1) * CAPS_POR_MODULO + (CAPS_POR_MODULO + 1) / 2, y=1, yref="paper", yanchor="bottom", yshift=22,
            text=f"Módulo {m}", showarrow=False, font=dict(size=11, color=INK_2),
        )
    for linha, total in zip(linhas, d["CapsFeitos"]):
        fig.add_annotation(
            x=1, xref="paper", xanchor="left", xshift=8, y=linha, text=f"{int(total)}/{len(CAPITULOS)}",
            showarrow=False, font=dict(size=11, color=INK_2),
        )
    estilizar(fig, 19 * len(d) + 70, margem=dict(l=4, r=48, t=58, b=4))
    fig.update_xaxes(side="top", tickvals=CAPITULOS, tickfont=dict(color=INK), range=[0.5, len(CAPITULOS) + 0.5])
    fig.update_yaxes(tickvals=linhas, ticktext=d["Matricula"].tolist(), range=[len(d) - 0.5, -0.5], tickfont=dict(size=11))
    return fig


# ------------------------------------------------------------------------------
# Resumo em texto
# ------------------------------------------------------------------------------


def resumo() -> list[str]:
    frases = []
    ma, mb = A["NotaFinal"].mean(), B["NotaFinal"].mean()
    ss_a, ss_b = (A["Mencao"] == "SS").mean(), (B["Mencao"] == "SS").mean()
    if abs(ma - mb) < 0.05:
        frases.append(f"A média final ficou estável: {br(mb)} em {REF} e {br(ma)} em {FOCO}.")
    else:
        verbo = "subiu" if ma > mb else "caiu"
        frases.append(
            f"A média final {verbo} de **{br(mb)}** para **{br(ma)}**, e a parcela da turma com SS "
            f"foi de {pct(ss_b)} para {pct(ss_a)}."
        )

    perdas = {b: (B[f"Perda_{b}"].mean(), A[f"Perda_{b}"].mean()) for b in PESO}
    variacao = {b: depois - antes for b, (antes, depois) in perdas.items()}
    melhor = min(variacao, key=variacao.get)
    if variacao[melhor] < -0.05:
        antes, depois = perdas[melhor]
        frase = (f"O bloco de **{NOME[melhor].lower()}** foi o que mais melhorou: a perda média por aluno na nota final "
                 f"caiu de {pontos(antes)} para {pontos(depois)}.")
        if melhor == "Provas":
            dez_a, dez_b = (notas_de_prova(A) == 10).mean(), (notas_de_prova(B) == 10).mean()
            frase += f" Em {FOCO}, {pct(dez_a)} das notas de prova foram 10 (em {REF}, {pct(dez_b)})."
        frases.append(frase)

    pior = max(variacao, key=variacao.get)
    if variacao[pior] > 0.05:
        antes, depois = perdas[pior]
        fatia = depois / sum(p[1] for p in perdas.values())
        frases.append(
            f"O bloco de **{NOME[pior].lower()}** foi o que mais piorou: a perda subiu de {pontos(antes)} "
            f"para {pontos(depois)} e passou a ser {pct(fatia)} de tudo o que a turma perde na nota final."
        )

    entrega = [(A[f"Ativ{m}"] > 0).mean() for m in MODULOS]
    if entrega[0] - entrega[-1] > 0.10:
        frases.append(
            f"A entrega de atividades caiu ao longo de {FOCO}: {pct(entrega[0])} dos alunos fizeram ao menos "
            f"uma no módulo 1, e {pct(entrega[-1])} no módulo 3."
        )
    return frases


# ------------------------------------------------------------------------------
# Cabeçalho
# ------------------------------------------------------------------------------

st.markdown(
    f"""
<p class="cab-sobre">UnB · EPR0072 · Prof. Edgard Costa Oliveira</p>
<p class="cab-titulo">Painel de notas de SIEP</p>
<p class="cab-sub">Sistemas de Informação em Engenharia de Produção — comparativo entre {REF} e {FOCO}</p>
<div class="chips">
  <span class="chip"><i style="background:{COR_REF}"></i>{REF}</span>
  <span class="chip"><i style="background:{COR_FOCO}"></i>{FOCO}</span>
</div>
""",
    unsafe_allow_html=True,
)

aba_geral, aba_componentes, aba_atividades, aba_alunos, aba_metodo = st.tabs(
    ["Visão geral", "Componentes", "Atividades", "Alunos", "Metodologia"]
)

# ------------------------------------------------------------------------------
# Visão geral
# ------------------------------------------------------------------------------

with aba_geral:
    desc = f"vs {REF}"
    st.markdown(
        f'<p class="card-titulo">Turma de {FOCO}</p>'
        f'<p class="card-sub">Números de {FOCO}; abaixo de cada um, a variação em relação a {REF}.</p>',
        unsafe_allow_html=True,
    )
    c = st.columns(5)
    c[0].metric("Alunos", len(A), delta=f"{len(A) - len(B):+d}", delta_color="off",
                delta_description=desc, border=True)
    c[1].metric("Média final", br(A["NotaFinal"].mean()),
                **delta_metric(A["NotaFinal"].mean() - B["NotaFinal"].mean()), delta_description=desc, border=True)
    c[2].metric("Mediana", br(A["NotaFinal"].median()),
                **delta_metric(A["NotaFinal"].median() - B["NotaFinal"].median()), delta_description=desc, border=True)
    aprov_a, aprov_b = A["Aprovado"].mean() * 100, B["Aprovado"].mean() * 100
    c[3].metric("Aprovação", br(aprov_a, 0) + "%", **delta_metric(aprov_a - aprov_b, 0, " p.p."),
                delta_description=desc, border=True, help="Alunos com menção SS, MS ou MM.")
    ss_a, ss_b = (A["Mencao"] == "SS").mean() * 100, (B["Mencao"] == "SS").mean() * 100
    c[4].metric("Com menção SS", br(ss_a, 0) + "%", **delta_metric(ss_a - ss_b, 0, " p.p."),
                delta_description=desc, border=True,
                help=f"{int((A['Mencao'] == 'SS').sum())} de {len(A)} alunos em {FOCO}.")

    esq, dir_ = st.columns([1.45, 1])
    with esq, cartao("Distribuição da nota final", "Cada ponto é um aluno; o traço marca a mediana de cada semestre."):
        st.plotly_chart(fig_distribuicao(), **PLOTLY)
    with dir_, cartao("Menções", "Percentual da turma em cada menção."):
        st.plotly_chart(fig_mencoes(), **PLOTLY)

    with cartao("Em resumo"):
        st.markdown("\n".join(f"- {f}" for f in resumo()))

# ------------------------------------------------------------------------------
# Componentes
# ------------------------------------------------------------------------------

with aba_componentes:
    esq, dir_ = st.columns([1.25, 1])
    with esq, cartao(
        "Média por avaliação",
        "Nota média geral.",
    ):
        st.plotly_chart(fig_halteres(), **PLOTLY)
        if notas_em_branco():
            st.caption("Notas em branco ficam fora da média.")
    with dir_, cartao(
        "Onde a turma perde pontos",
        "Quanto falta, em média, para chegar a 10 em cada bloco. Quanto menor, melhor.",
    ):
        st.plotly_chart(fig_perdas(), **PLOTLY)

    dez = {s: (notas_de_prova(dados[dados["Semestre"] == s]) == 10).mean() for s in ORDEM}
    with cartao(
        "Notas das provas",
        "Cada ponto é a nota de um aluno; a caixa vai do 1º ao 3º quartil. "
        + f"Notas 10: {pct(dez[REF])} em {REF} e {pct(dez[FOCO])} em {FOCO}.",
    ):
        st.plotly_chart(fig_provas(), **PLOTLY)

# ------------------------------------------------------------------------------
# Atividades
# ------------------------------------------------------------------------------

with aba_atividades:
    desc = f"vs {REF}"
    aprov_ativ_a = A[[f"Ativ{m}" for m in MODULOS]].mean(axis=1).mean() * 10
    aprov_ativ_b = B[[f"Ativ{m}" for m in MODULOS]].mean(axis=1).mean() * 10
    perda_a, perda_b = A["Perda_Atividades"].mean(), B["Perda_Atividades"].mean()

    c = st.columns(5 if TEM_CAPS else 2)
    c[0].metric("Aproveitamento", br(aprov_ativ_a, 0) + "%", **delta_metric(aprov_ativ_a - aprov_ativ_b, 0, " p.p."),
                delta_description=desc, border=True,
                help="Nota média de atividades nos três módulos, em percentual da nota máxima.")
    variacao_perda = delta_metric(perda_a - perda_b)
    variacao_perda.setdefault("delta_color", "inverse")  # aqui, subir é ruim
    c[1].metric("Pontos perdidos", br(perda_a), **variacao_perda, delta_description=desc, border=True,
                help="Média por aluno, na nota final. O bloco vale no máximo 2,5 pontos.")
    if TEM_CAPS:
        todas = int((A["CapsFeitos"] == len(CAPITULOS)).sum())
        nenhuma = int((A["CapsFeitos"] == 0).sum())
        c[2].metric(f"Fizeram as {len(CAPITULOS)}", pct(todas / len(A)), delta=f"{todas} alunos",
                    delta_color="off", delta_arrow="off", border=True)
        c[3].metric("Não fizeram nenhuma", pct(nenhuma / len(A)), delta=f"{nenhuma} alunos",
                    delta_color="off", delta_arrow="off", border=True)
        c[4].metric("Cada atividade vale", f"{br(VALOR_ATIVIDADE)} pt", delta="na nota final",
                    delta_color="off", delta_arrow="off", border=True,
                    help="25% da nota ÷ 3 módulos ÷ 4 capítulos por módulo.")

    esq, dir_ = st.columns([1, 1.25]) if TEM_CAPS else (st.container(), None)
    with esq, cartao(
        "Nota de atividades por módulo",
        "Média da turma, de 0 a 10." + (f" Em {FOCO}, pela regra de três: feitas ÷ 4 × 10." if TEM_CAPS else ""),
    ):
        st.plotly_chart(fig_atividades_modulo(), **PLOTLY)
    if TEM_CAPS:
        with dir_, cartao(f"Realização por capítulo · {FOCO}", "Percentual da turma que fez a atividade de cada capítulo."):
            st.plotly_chart(fig_capitulos(), **PLOTLY)

        esq, dir_ = st.columns([1.35, 1])
        with esq, cartao(
            f"Mapa de atividades · {FOCO}",
            f"Cada linha é um aluno, ordenado pelo total feito. "
            f"<span class='quadrado' style='background:{COR_FOCO}'></span>fez "
            f"<span class='quadrado' style='background:{CELULA_VAZIA}'></span>não fez",
        ):
            st.plotly_chart(fig_mapa(), **PLOTLY)
        with dir_, cartao("Da atividade à nota", f"Como o 0/1 de cada capítulo vira nota em {FOCO}."):
            st.markdown(
                f"A nota de atividades é a média dos três módulos e vale 25% da nota final. "
                f"Por isso, **cada atividade não feita custa {br(VALOR_ATIVIDADE)} ponto** — "
                f"um módulo inteiro em branco custa {br(VALOR_ATIVIDADE * CAPS_POR_MODULO)}."
            )
            padroes = A["CapsFeitos"].value_counts()
            completos = int(padroes.reindex([0, 4, 8, 12], fill_value=0).sum())
            st.markdown(
                f"Em {FOCO}, {completos} de {len(A)} alunos terminaram com 0, 4, 8 ou 12 atividades, ou seja, "
                f"só módulos inteiros: quem deixou de fazer, em geral, pulou o módulo todo."
            )

# ------------------------------------------------------------------------------
# Alunos
# ------------------------------------------------------------------------------

with aba_alunos:
    c1, c2, _ = st.columns([1, 1.4, 2])
    semestre = c1.segmented_control("Semestre", ORDEM, default=FOCO, required=True)
    busca = c2.text_input("Buscar matrícula", placeholder="Ex.: 241008353")

    d = dados[dados["Semestre"] == semestre]
    if busca.strip():
        d = d[d["Matricula"].str.contains(busca.strip(), regex=False)]

    colunas = ["Matricula"]
    if d["Grupo"].notna().any():
        colunas.append("Grupo")
    colunas += [f"Prova{k}" for k in MODULOS] + [f"Ativ{m}" for m in MODULOS]
    tem_caps_sem = "CapsFeitos" in d.columns and d["CapsFeitos"].notna().any()
    if tem_caps_sem:
        colunas.append("CapsFeitos")
    colunas += [f"PC{k}" for k in MODULOS] + ["NotaFinal", "Mencao"]

    nomes = {"Matricula": "Matrícula", "NotaFinal": "Nota final", "Mencao": "Menção", "CapsFeitos": "Atividades feitas"}
    nomes |= {f"Prova{k}": f"Prova {k}" for k in MODULOS}
    nomes |= {f"Ativ{m}": f"Ativ. M{m}" for m in MODULOS}
    nomes |= {f"PC{k}": f"PC {k}" for k in MODULOS}

    tabela = d[colunas].sort_values("NotaFinal", ascending=False).rename(columns=nomes)
    if tem_caps_sem:
        tabela["Atividades feitas"] = tabela["Atividades feitas"].map(lambda k: f"{int(k)}/{len(CAPITULOS)}")
    uma_casa = [nomes[c] for c in colunas if c[:-1] in ("Prova", "Ativ", "PC")]
    estilo = tabela.style.format(lambda v: br(v, 1), subset=uma_casa).format(lambda v: br(v, 2), subset=["Nota final"])

    st.dataframe(estilo, hide_index=True, height=min(35 * (len(tabela) + 1) + 3, 660))
    st.caption(
        f"{len(tabela)} alunos · Ativ. = nota de atividades do módulo (0 a 10) · PC = ponto de controle do projeto. "
        "Os alunos aparecem só pela matrícula."
    )
    st.download_button(
        "Baixar tabela (CSV)",
        tabela.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
        file_name=f"siep_{semestre.replace('.', '-')}_notas.csv",
        mime="text/csv",
        icon=":material/download:",
    )

# ------------------------------------------------------------------------------
# Metodologia
# ------------------------------------------------------------------------------

with aba_metodo:
    esq, dir_ = st.columns(2, gap="large")
    with esq:
        st.markdown(
            """
#### Como a nota final é calculada

| Bloco | Peso | O que entra |
|---|---|---|
| Provas | 50% | Média das três provas individuais |
| Atividades | 25% | Tarefas individuais: questionários e casos dos capítulos do livro de O'Brien, quatro por módulo |
| Pontos de controle | 25% | Média dos três pontos de controle do projeto em grupo (PSP2) |

**Nota final** = 0,50 × provas + 0,25 × atividades + 0,25 × pontos de controle, em que cada termo é a média dos três módulos.
"""
        )
    with dir_:
        st.markdown(
            "#### Menções\n\n| Menção | Faixa | Situação |\n|---|---|---|\n"
            + "\n".join(f"| {m} | {FAIXA[m]} | {'Aprovado' if m in APROVACAO else 'Reprovado'} |" for m in MENCOES)
        )
        brancos = notas_em_branco()
        st.markdown(
            f"""
#### Sobre os dados

- **Fontes:** planilha final de notas de 2026.1 e PDF de notas de 2026.2, convertido para planilha (`data/notas_2026-2.xlsx`).
- **Notas em branco** contam como zero na nota final, como na planilha oficial, e ficam fora das médias por avaliação{(" (" + "; ".join(brancos) + ")") if brancos else ""}.
- **Privacidade:** os alunos aparecem só pela matrícula; nenhum nome entra no painel.
"""
        )

st.markdown(
    f'<p class="rodape">SIEP · EPR0072 · Universidade de Brasília · Notas de {" e ".join(ORDEM)}</p>',
    unsafe_allow_html=True,
)
