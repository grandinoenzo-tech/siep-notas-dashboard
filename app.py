"""Painel de análise das notas de SIEP 2026.1 (EPR0072)."""

from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# --------------------------------------------------------------------------------------
# Configuração geral
# --------------------------------------------------------------------------------------

st.set_page_config(
    page_title="SIEP 2026.1 — Painel de Notas",
    page_icon="🎓",
    layout="wide",
)

DATA_PATH = Path(__file__).resolve().parent / "NOTAS SIEP 2026-1.xlsx"

MENCAO_ORDER = ["SS", "MS", "MM", "MI", "II", "SR"]
MENCAO_COLOR = {
    "SS": "#006300",
    "MS": "#0ca30c",
    "MM": "#fab219",
    "MI": "#ec835a",
    "II": "#d03b3b",
    "SR": "#52514e",
}
MENCAO_LABEL = {
    "SS": "SS · Superior (9,0–10)",
    "MS": "MS · Médio Superior (7,0–8,9)",
    "MM": "MM · Médio (5,0–6,9)",
    "MI": "MI · Médio Inferior (3,0–4,9)",
    "II": "II · Inferior (0,5–2,9)",
    "SR": "SR · Sem Rendimento (0 / 25%+ faltas)",
}
APROVADO = {"SS", "MS", "MM"}

CAT_BLUE, CAT_AQUA, CAT_YELLOW = "#2a78d6", "#1baf7a", "#eda100"
MUTED = "#898781"
GRID = "#e1e0d9"

COMPONENT_MAP = {
    "PC1": ("Ponto de Controle", "Módulo 1"),
    "PC2": ("Ponto de Controle", "Módulo 2"),
    "PC3": ("Ponto de Controle", "Módulo 3"),
    "Quest1_4": ("Questionário", "Módulo 1"),
    "Quest5_8": ("Questionário", "Módulo 2"),
    "Quest9_12": ("Questionário", "Módulo 3"),
    "Prova1": ("Prova", "Módulo 1"),
    "Prova2": ("Prova", "Módulo 2"),
    "Prova3": ("Prova", "Módulo 3"),
}
COMPONENT_COLS = list(COMPONENT_MAP.keys())

COMPONENT_LABEL = {
    "PC1": "PC 1",
    "PC2": "PC 2",
    "PC3": "PC 3",
    "Quest1_4": "Quest. 1–4",
    "Quest5_8": "Quest. 5–8",
    "Quest9_12": "Quest. 9–12",
    "Prova1": "Prova 1",
    "Prova2": "Prova 2",
    "Prova3": "Prova 3",
}
QUEST_COLS = ["Quest1_4", "Quest5_8", "Quest9_12"]
PROVA_COLS = ["Prova1", "Prova2", "Prova3"]

# As colunas são localizadas pelo texto do CABEÇALHO (não pela posição), para que o
# painel funcione tanto com a planilha atual quanto com a versão final sem a coluna
# de nome do aluno (que desloca todas as colunas). A coluna "Aluno" é deliberadamente
# ignorada — o nome nunca entra no app, por privacidade.
HEADER_MATCHERS = {
    "Matricula": ("matr",),
    "Grupo": ("grupo",),
    "PC1": ("controle", "1"),
    "PC2": ("controle", "2"),
    "PC3": ("controle", "3"),
    "Quest1_4": ("1-4",),
    "Quest5_8": ("5-8",),
    "Quest9_12": ("9-12",),
    "Prova1": ("prova 1",),
    "Prova2": ("prova 2",),
    "Prova3": ("prova 3",),
    "NotaFinal": ("nota final",),
    "Mencao": ("men",),
}


# --------------------------------------------------------------------------------------
# Dados
# --------------------------------------------------------------------------------------


@st.cache_data
def load_data(path: str, mtime: float) -> pd.DataFrame:
    raw = pd.read_excel(path, header=1, sheet_name="Sheet1")
    cabecalhos = {str(c).strip().lower(): c for c in raw.columns}

    def achar(subs):
        for texto, original in cabecalhos.items():
            if all(s in texto for s in subs):
                return original
        return None

    dados = {}
    for nome, subs in HEADER_MATCHERS.items():
        col = achar(subs)
        dados[nome] = raw[col] if col is not None else pd.NA
    df = pd.DataFrame(dados)

    # Remove linhas sem conteúdo (título, separadores) sem depender da coluna de nome
    df = df[df["NotaFinal"].notna() | df["Matricula"].notna()].copy()

    df["Grupo"] = df["Grupo"].astype(str).str.strip()
    df["Grupo"] = df["Grupo"].replace({"----": "Sem grupo", "nan": "Sem grupo", "": "Sem grupo"})
    # Menção vazia vira "—" para o aluno não sumir dos filtros
    df["Mencao"] = df["Mencao"].astype(str).str.strip().replace({"nan": "—", "": "—"})
    df["Matricula"] = df["Matricula"].astype("Int64")
    # Rótulo de exibição (gráficos/hover): a matrícula substitui o nome, por privacidade
    df["Rotulo"] = df["Matricula"].astype("string")
    df.loc[df["Rotulo"].isna(), "Rotulo"] = "s/ matrícula"
    df["Aprovado"] = df["Mencao"].isin(APROVADO)

    # Contribuição de cada bloco para a Nota Final, replicando a fórmula da planilha:
    # NotaFinal = média(Provas)*0,5 + média(Questionários)*0,25 + média(PCs)*0,25
    # (o Excel trata célula vazia como 0 dentro da soma — replicado aqui com fillna(0))
    df["Contrib_Provas"] = df[PROVA_COLS].fillna(0).mean(axis=1) * 0.5
    df["Contrib_Quest"] = df[QUEST_COLS].fillna(0).mean(axis=1) * 0.25
    df["Contrib_PC"] = df[["PC1", "PC2", "PC3"]].fillna(0).mean(axis=1) * 0.25

    return df.reset_index(drop=True)


# O mtime participa da chave do cache: se o Excel for atualizado, o painel recarrega sozinho
df = load_data(str(DATA_PATH), DATA_PATH.stat().st_mtime)

# --------------------------------------------------------------------------------------
# Sidebar — filtros
# --------------------------------------------------------------------------------------

st.sidebar.title("🎓 SIEP 2026.1")

grupos_disponiveis = sorted(df["Grupo"].unique())
mencoes_disponiveis = [m for m in MENCAO_ORDER if m in df["Mencao"].unique()]
mencoes_disponiveis += sorted(set(df["Mencao"].unique()) - set(MENCAO_ORDER))

grupos_sel = st.sidebar.multiselect("Grupo / Projeto", grupos_disponiveis, default=grupos_disponiveis)
mencoes_sel = st.sidebar.multiselect(
    "Menção", mencoes_disponiveis, default=mencoes_disponiveis,
    format_func=lambda m: MENCAO_LABEL.get(m, m),
)
busca_matricula = st.sidebar.text_input("Buscar aluno por matrícula")

df_f = df[df["Grupo"].isin(grupos_sel) & df["Mencao"].isin(mencoes_sel)]
if busca_matricula:
    alvo = busca_matricula.strip()
    df_f = df_f[df_f["Matricula"].astype("string").str.contains(alvo, na=False)]

st.sidebar.divider()
st.sidebar.metric("Alunos no filtro", len(df_f))

# --------------------------------------------------------------------------------------
# Header
# --------------------------------------------------------------------------------------

st.title("Painel de Notas — SIEP 2026.1")
st.caption("EPR0072 · Sistemas de Informação para Engenharia de Produção · Prof. Edgard Costa Oliveira")

tabs = st.tabs([
    "📖 Sobre a Disciplina",
    "📊 Visão Geral",
    "🧩 Componentes da Avaliação",
    "👥 Grupos",
    "🎓 Alunos",
])

# --------------------------------------------------------------------------------------
# Aba 1 — Sobre a disciplina
# --------------------------------------------------------------------------------------

with tabs[0]:
    col_a, col_b = st.columns([1.2, 1])

    with col_a:
        st.subheader("Critério de avaliação")
        st.markdown("""
A menção final é composta por três blocos, cada um com média mínima de 5,0 (MM):

| Bloco | Peso | Composição |
|---|---|---|
| **Avaliações Individuais** (3 provas) | 50% | Prova 1 (23/04) · Prova 2 (02/06) · Prova 3 (25/06) |
| **Ponto de Controle** | 25% | Questionários dos capítulos do livro O'Brien, 2,5% cada |
| **Projeto em Grupo** | 25% | Segue as entregas da disciplina PSP2 |
""")

    with col_b:
        st.subheader("Escala de menções")
        escala = pd.DataFrame(
            {
                "Menção": ["SS", "MS", "MM", "MI", "II", "SR"],
                "Faixa": ["9,0 – 10", "7,0 – 8,9", "5,0 – 6,9", "3,0 – 4,9", "0,5 – 2,9", "0 (25%+ faltas)"],
                "Situação": ["Aprovado", "Aprovado", "Aprovado", "Reprovado", "Reprovado", "Reprovado"],
            }
        )
        st.dataframe(escala, hide_index=True, width="stretch")

# --------------------------------------------------------------------------------------
# Aba 2 — Visão geral
# --------------------------------------------------------------------------------------

with tabs[1]:
    n = len(df_f)
    media = df_f["NotaFinal"].mean() if n else float("nan")
    taxa_aprov = df_f["Aprovado"].mean() * 100 if n else float("nan")
    em_risco = int((~df_f["Aprovado"]).sum())

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Alunos", n)
    c2.metric("Média da turma", f"{media:.2f}" if n else "—")
    c3.metric("Taxa de aprovação", f"{taxa_aprov:.0f}%" if n else "—")
    c4.metric("Alunos em risco (MI/II/SR)", em_risco)

    col1, col2 = st.columns([1.4, 1])

    with col1:
        st.subheader("Distribuição da Nota Final")
        fig = px.histogram(
            df_f, x="NotaFinal", nbins=16,
            color_discrete_sequence=[CAT_BLUE],
        )
        fig.add_vline(x=5.0, line_dash="dash", line_color=MUTED,
                       annotation_text="mínimo p/ aprovação (5,0)", annotation_position="top")
        fig.update_layout(
            template="plotly_white", bargap=0.08,
            xaxis_title="Nota Final", yaxis_title="Nº de alunos",
            plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(t=30, l=10, r=10, b=10),
        )
        fig.update_xaxes(gridcolor=GRID, range=[0, 10.4])
        fig.update_yaxes(gridcolor=GRID)
        st.plotly_chart(fig, width="stretch")

    with col2:
        st.subheader("Menções da turma")
        contagem = (
            df_f["Mencao"].value_counts().reindex(MENCAO_ORDER).dropna().astype(int)
        )
        fig2 = go.Figure(
            go.Bar(
                x=contagem.values,
                y=[MENCAO_LABEL[m] for m in contagem.index],
                orientation="h",
                marker_color=[MENCAO_COLOR[m] for m in contagem.index],
                text=contagem.values,
                textposition="outside",
            )
        )
        fig2.update_layout(
            template="plotly_white",
            xaxis_title="Nº de alunos", yaxis_title="",
            plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(t=30, l=10, r=10, b=10),
            yaxis=dict(autorange="reversed"),
        )
        fig2.update_xaxes(gridcolor=GRID)
        st.plotly_chart(fig2, width="stretch")

    st.subheader("Provas vs. Nota Final")
    df_f = df_f.assign(MediaProvas=df_f[["Prova1", "Prova2", "Prova3"]].mean(axis=1, skipna=True))
    fig3 = px.scatter(
        df_f, x="MediaProvas", y="NotaFinal", color="Mencao",
        category_orders={"Mencao": MENCAO_ORDER},
        color_discrete_map=MENCAO_COLOR,
        hover_name="Rotulo", hover_data={"Grupo": True, "MediaProvas": ":.2f", "NotaFinal": ":.2f", "Mencao": False},
        labels={"MediaProvas": "Média das 3 provas", "NotaFinal": "Nota Final"},
    )
    fig3.update_traces(marker=dict(size=10, line=dict(width=1, color="white")))
    fig3.update_layout(
        template="plotly_white",
        plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        legend_title="Menção", margin=dict(t=20, l=10, r=10, b=10),
    )
    fig3.update_xaxes(gridcolor=GRID)
    fig3.update_yaxes(gridcolor=GRID)
    st.plotly_chart(fig3, width="stretch")
    st.caption(
        "Cada ponto é um aluno. Compara o desempenho puramente individual nas provas (50% da menção) "
        "com a Nota Final (que também inclui TI e Projeto em Grupo)."
    )

# --------------------------------------------------------------------------------------
# Aba 3 — Componentes da avaliação
# --------------------------------------------------------------------------------------

with tabs[2]:
    st.subheader("Desempenho médio por componente")

    linhas = []
    for col, (tipo, modulo) in COMPONENT_MAP.items():
        serie = df_f[col]
        linhas.append({
            "Tipo": tipo, "Módulo": modulo,
            "Média": serie.mean(skipna=True),
            "N": int(serie.notna().sum()),
            "Total": len(df_f),
        })
    comp_df = pd.DataFrame(linhas)

    fig4 = px.bar(
        comp_df, x="Módulo", y="Média", color="Tipo", barmode="group",
        category_orders={"Tipo": ["Ponto de Controle", "Questionário", "Prova"], "Módulo": ["Módulo 1", "Módulo 2", "Módulo 3"]},
        color_discrete_map={"Ponto de Controle": CAT_BLUE, "Questionário": CAT_AQUA, "Prova": CAT_YELLOW},
        text=comp_df["Média"].map(lambda x: f"{x:.2f}"),
        custom_data=["N", "Total"],
    )
    fig4.update_traces(
        textposition="outside",
        hovertemplate="%{y:.2f} (n=%{customdata[0]} de %{customdata[1]})<extra>%{fullData.name}</extra>",
    )
    fig4.update_layout(
        template="plotly_white", yaxis_title="Nota média (0–10)",
        plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        margin=dict(t=20, l=10, r=10, b=10), legend_title="",
    )
    fig4.update_xaxes(gridcolor=GRID)
    fig4.update_yaxes(gridcolor=GRID, range=[0, 11])
    st.plotly_chart(fig4, width="stretch")
    st.caption(
        "Valor no topo da barra é a nota média do item. Passe o mouse para ver quantos alunos "
        "já têm nota lançada — repare como o Ponto de Controle do Módulo 3 ainda tem poucos lançamentos."
    )

    colA, colB = st.columns(2)

    with colA:
        st.subheader("Entrega dos questionários")
        linhas_q = []
        for c in QUEST_COLS:
            s = df_f[c].fillna(0)
            entregues = int((s > 0).sum())
            linhas_q.append({
                "Questionário": COMPONENT_LABEL[c],
                "Entrega": 100 * entregues / len(df_f) if len(df_f) else 0,
                "Entregues": entregues,
                "MediaEntregues": df_f.loc[df_f[c] > 0, c].mean(),
            })
        quest_df = pd.DataFrame(linhas_q)
        figq = go.Figure(
            go.Bar(
                x=quest_df["Questionário"], y=quest_df["Entrega"],
                marker_color=CAT_AQUA,
                text=[
                    f"{p:.0f}% ({e} de {len(df_f)})"
                    for p, e in zip(quest_df["Entrega"], quest_df["Entregues"])
                ],
                textposition="outside",
            )
        )
        figq.update_layout(
            template="plotly_white", yaxis_title="% de alunos que entregaram",
            plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(t=20, l=10, r=10, b=10),
        )
        figq.update_yaxes(gridcolor=GRID, range=[0, 110])
        st.plotly_chart(figq, width="stretch")
        st.caption(
            "Nota 0 é lida como questionário não entregue — quem entrega tira em média "
            + " / ".join(f"{m:.1f}" for m in quest_df["MediaEntregues"])
            + " nos três módulos. O desafio não é a dificuldade, é a entrega."
        )

    with colB:
        st.subheader("Distribuição das provas")
        provas_long = df_f.melt(
            id_vars=["Rotulo"], value_vars=PROVA_COLS,
            var_name="Prova", value_name="Nota",
        ).dropna(subset=["Nota"])
        provas_long["Prova"] = provas_long["Prova"].map(COMPONENT_LABEL)
        figp = px.box(
            provas_long, x="Prova", y="Nota", points="all",
            hover_name="Rotulo", color_discrete_sequence=[CAT_BLUE],
        )
        figp.add_hline(y=5.0, line_dash="dash", line_color=MUTED)
        figp.update_layout(
            template="plotly_white", xaxis_title="", yaxis_title="Nota",
            plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(t=20, l=10, r=10, b=10),
        )
        figp.update_xaxes(gridcolor=GRID)
        figp.update_yaxes(gridcolor=GRID, range=[0, 10.5])
        st.plotly_chart(figp, width="stretch")
        st.caption("Cada ponto é a nota de um aluno naquela prova.")

    st.subheader("Composição média da Nota Final")
    media_contrib = df_f[["Contrib_Provas", "Contrib_Quest", "Contrib_PC"]].mean()
    fig5 = go.Figure(
        go.Bar(
            x=["Provas (50%)", "Questionários (25%)", "Pontos de Controle (25%)"],
            y=media_contrib.values,
            marker_color=[CAT_YELLOW, CAT_AQUA, CAT_BLUE],
            text=[f"{v:.2f}" for v in media_contrib.values],
            textposition="outside",
        )
    )
    fig5.update_layout(
        template="plotly_white", yaxis_title="Pontos na Nota Final (de 0 a 10)",
        plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        margin=dict(t=20, l=10, r=10, b=10),
    )
    fig5.update_yaxes(gridcolor=GRID, range=[0, 6])
    st.plotly_chart(fig5, width="stretch")

# --------------------------------------------------------------------------------------
# Aba 4 — Grupos
# --------------------------------------------------------------------------------------

with tabs[3]:
    st.subheader("Nota Final média por Grupo / Projeto")

    grupo_stats = (
        df_f.groupby("Grupo")
        .agg(Alunos=("NotaFinal", "count"), Media=("NotaFinal", "mean"), Aprovacao=("Aprovado", "mean"))
        .sort_values("Media", ascending=False)
        .reset_index()
    )
    grupo_stats["Aprovacao"] = (grupo_stats["Aprovacao"] * 100).round(0)

    fig7 = go.Figure(
        go.Bar(
            x=grupo_stats["Media"], y=grupo_stats["Grupo"], orientation="h",
            marker_color=CAT_BLUE,
            text=[f"{v:.2f}" for v in grupo_stats["Media"]], textposition="outside",
        )
    )
    fig7.add_vline(x=5.0, line_dash="dash", line_color=MUTED,
                    annotation_text="mínimo (5,0)", annotation_position="top")
    fig7.update_layout(
        template="plotly_white", xaxis_title="Nota Final média", yaxis_title="",
        plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        margin=dict(t=30, l=10, r=10, b=10),
        yaxis=dict(autorange="reversed"),
        height=max(320, 34 * len(grupo_stats)),
    )
    fig7.update_xaxes(gridcolor=GRID, range=[0, 10.5])
    st.plotly_chart(fig7, width="stretch")

    st.subheader("Dispersão das notas dentro de cada grupo")
    fig8 = px.box(
        df_f, x="Grupo", y="NotaFinal", points="all",
        category_orders={"Grupo": list(grupo_stats["Grupo"])},
        color_discrete_sequence=[CAT_BLUE],
        hover_name="Rotulo",
    )
    fig8.add_hline(y=5.0, line_dash="dash", line_color=MUTED)
    fig8.update_layout(
        template="plotly_white", yaxis_title="Nota Final", xaxis_title="",
        plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        margin=dict(t=20, l=10, r=10, b=10),
    )
    fig8.update_xaxes(gridcolor=GRID, tickangle=-30)
    fig8.update_yaxes(gridcolor=GRID)
    st.plotly_chart(fig8, width="stretch")

    st.subheader("Tabela por grupo")
    st.dataframe(
        grupo_stats.rename(columns={"Media": "Nota Final média", "Aprovacao": "Aprovação (%)"}),
        hide_index=True, width="stretch",
    )

# --------------------------------------------------------------------------------------
# Aba 5 — Alunos
# --------------------------------------------------------------------------------------

with tabs[4]:
    st.subheader("Tabela completa de notas")
    st.caption(
        "Identificação apenas pela matrícula — o nome do aluno não é exibido nem exportado, "
        "por privacidade. Use os filtros da barra lateral (grupo, menção ou matrícula) para "
        "recortar a tabela."
    )

    col_rotulos = {"Matricula": "Matrícula", "NotaFinal": "Nota Final", "Mencao": "Menção"}
    col_rotulos |= COMPONENT_LABEL

    tabela_cols = ["Matricula", "Grupo"] + COMPONENT_COLS + ["NotaFinal", "Mencao"]
    tabela_completa = df_f[tabela_cols].sort_values("NotaFinal", ascending=False).copy()
    # astype("string") em vez de apply(): evita o ".0" que o apply gera numa coluna
    # Int64 com valores ausentes (a matrícula em branco vira "—")
    tabela_completa["Matricula"] = tabela_completa["Matricula"].astype("string").fillna("—")
    tabela_exibida = tabela_completa.rename(columns=col_rotulos)

    fmt = {col_rotulos[c]: "{:.1f}" for c in COMPONENT_COLS} | {"Nota Final": "{:.2f}"}
    st.dataframe(
        tabela_exibida.style.format(fmt, na_rep="—"),
        hide_index=True, width="stretch", height=560,
    )
    st.download_button(
        "⬇️ Baixar tabela filtrada (CSV)",
        tabela_exibida.to_csv(index=False).encode("utf-8-sig"),
        file_name="siep_2026_1_notas.csv",
        mime="text/csv",
    )
