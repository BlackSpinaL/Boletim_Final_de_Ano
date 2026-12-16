import io
import csv
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Painel de Boletins Escolares",
    page_icon="📊",
    layout="wide",
)

st.title("📊 Painel de Análise de Boletins - CTPM")
st.caption("Faça o upload do arquivo CSV de boletins para analisar notas, faltas, recuperações e desempenho por turma.")


def to_float(valor: str):
    if valor is None:
        return None
    texto = valor.strip().replace(",", ".")
    if texto == "":
        return None
    try:
        return float(texto)
    except ValueError:
        return None


@st.cache_data
def processar_boletins(conteudo_bytes: bytes) -> pd.DataFrame:
    texto = conteudo_bytes.decode("utf-8-sig", errors="replace")
    leitor = csv.reader(io.StringIO(texto))

    registros = []
    aluno_atual = {}

    for linha in leitor:
        if not any(celula.strip() for celula in linha):
            continue

        c0 = linha[0].strip() if len(linha) > 0 else ""

        if c0.startswith("MATRÍCULA") or c0.startswith("MATRICULA"):
            aluno_atual = {
                "Matrícula": linha[1].strip().removesuffix(".0") if len(linha) > 1 else "",
                "Aluno": linha[3].strip() if len(linha) > 3 else "",
                "Período": linha[9].strip() if len(linha) > 9 else "",
            }
        elif c0.startswith("COLÉGIO") or c0.startswith("COLEGIO"):
            aluno_atual["Colégio"] = linha[1].strip() if len(linha) > 1 else ""
            aluno_atual["Curso"] = linha[5].strip() if len(linha) > 5 else ""
            aluno_atual["Turma"] = linha[9].strip().removesuffix(".0") if len(linha) > 9 else ""
        elif c0 == "Disciplina" or c0 == "":
            continue
        else:
            nota_1 = to_float(linha[1]) if len(linha) > 1 else None
            faltas_1 = to_float(linha[2]) if len(linha) > 2 else 0.0
            nota_2 = to_float(linha[3]) if len(linha) > 3 else None
            faltas_2 = to_float(linha[4]) if len(linha) > 4 else 0.0
            nota_3 = to_float(linha[5]) if len(linha) > 5 else None
            faltas_3 = to_float(linha[6]) if len(linha) > 6 else 0.0
            total_nota = to_float(linha[7]) if len(linha) > 7 else None
            total_faltas = to_float(linha[8]) if len(linha) > 8 else 0.0
            recuperacao = to_float(linha[9]) if len(linha) > 9 else None

            nota_final = recuperacao if (recuperacao is not None and recuperacao > (total_nota or 0)) else total_nota

            registros.append({
                **aluno_atual,
                "Disciplina": c0,
                "1ª Etapa (Nota)": nota_1,
                "1ª Etapa (Faltas)": faltas_1 or 0.0,
                "2ª Etapa (Nota)": nota_2,
                "2ª Etapa (Faltas)": faltas_2 or 0.0,
                "3ª Etapa (Nota)": nota_3,
                "3ª Etapa (Faltas)": faltas_3 or 0.0,
                "Total (Nota)": total_nota,
                "Recuperação": recuperacao,
                "Nota Final": nota_final,
                "Total (Faltas)": total_faltas or 0.0,
            })

    return pd.DataFrame(registros)


arquivo = st.file_uploader("Envie o arquivo CSV exportado do sistema escolar", type=["csv", "txt"])

if arquivo is None:
    st.info("👆 Envie o arquivo CSV de boletins acima para gerar os gráficos e relatórios.")
    st.stop()

df = processar_boletins(arquivo.getvalue())

if df.empty:
    st.error("Não foi possível identificar registros de alunos neste arquivo.")
    st.stop()

# Filtros na barra lateral
st.sidebar.header("Filtros")
cursos = ["Todos"] + sorted(df["Curso"].dropna().unique().tolist())
curso_sel = st.sidebar.selectbox("Curso / Série", cursos)

df_filtrado = df.copy()
if curso_sel != "Todos":
    df_filtrado = df_filtrado[df_filtrado["Curso"] == curso_sel]

turmas = ["Todas"] + sorted(df_filtrado["Turma"].dropna().unique().tolist())
turma_sel = st.sidebar.selectbox("Turma", turmas)
if turma_sel != "Todas":
    df_filtrado = df_filtrado[df_filtrado["Turma"] == turma_sel]

disciplinas = ["Todas"] + sorted(df_filtrado["Disciplina"].dropna().unique().tolist())
disc_sel = st.sidebar.selectbox("Disciplina", disciplinas)
if disc_sel != "Todas":
    df_filtrado = df_filtrado[df_filtrado["Disciplina"] == disc_sel]

media_corte = st.sidebar.slider("Nota mínima para aprovação (Total)", min_value=50.0, max_value=70.0, value=60.0, step=1.0)

# Indicadores principais
col1, col2, col3, col4 = st.columns(4)
col1.metric("Alunos filtrados", df_filtrado["Matrícula"].nunique())
col2.metric("Média Geral (Nota Final)", f"{df_filtrado['Nota Final'].mean():.2f}")
col3.metric("Total de Faltas", int(df_filtrado["Total (Faltas)"].sum()))
abaixo_media = df_filtrado[df_filtrado["Nota Final"] < media_corte]
col4.metric(f"Registros < {media_corte:.0f} pts", len(abaixo_media))

aba1, aba2, aba3 = st.tabs(["🏫 Visão por Disciplina", "🧑‍🎓 Boletim Individual", "⚠️ Atenção (Notas e Faltas)"])

with aba1:
    st.subheader("Média das Notas Finais por Disciplina")
    resumo_disc = (
        df_filtrado.groupby("Disciplina", as_index=False)
        .agg(
            Media_Nota=("Nota Final", "mean"),
            Media_Faltas=("Total (Faltas)", "mean"),
            Total_Faltas=("Total (Faltas)", "sum"),
        )
        .sort_values("Media_Nota", ascending=True)
    )
    st.bar_chart(resumo_disc.set_index("Disciplina")["Media_Nota"])
    st.dataframe(resumo_disc.round(2), use_container_width=True, hide_index=True)

with aba2:
    alunos = sorted(df_filtrado["Aluno"].dropna().unique().tolist())
    aluno_sel = st.selectbox("Selecione o aluno", alunos)
    df_aluno = df_filtrado[df_filtrado["Aluno"] == aluno_sel]

    if not df_aluno.empty:
        info = df_aluno.iloc[0]
        st.markdown(
            f"**Matrícula:** {info['Matrícula']} | **Curso:** {info['Curso']} | **Turma:** {info['Turma']}"
        )
        c1, c2, c3 = st.columns(3)
        c1.metric("Média do Aluno", f"{df_aluno['Nota Final'].mean():.2f}")
        c2.metric("Faltas Acumuladas", int(df_aluno["Total (Faltas)"].sum()))
        c3.metric("Disciplinas < Corte", int((df_aluno["Nota Final"] < media_corte).sum()))

        colunas_exibir = [
            "Disciplina",
            "1ª Etapa (Nota)",
            "2ª Etapa (Nota)",
            "3ª Etapa (Nota)",
            "Total (Nota)",
            "Recuperação",
            "Nota Final",
            "Total (Faltas)",
        ]
        st.dataframe(df_aluno[colunas_exibir], use_container_width=True, hide_index=True)

with aba3:
    st.subheader(f"Disciplinas com Nota Final abaixo de {media_corte:.0f} pontos")
    st.dataframe(
        abaixo_media[["Turma", "Aluno", "Disciplina", "Total (Nota)", "Recuperação", "Nota Final", "Total (Faltas)"]]
        .sort_values(["Nota Final", "Total (Faltas)"], ascending=[True, False]),
        use_container_width=True,
        hide_index=True,
    )

# Exportar base tratada em formato tabular limpo
st.divider()
csv_limpo = df_filtrado.to_csv(index=False).encode("utf-8-sig")
st.download_button(
    "⬇️ Baixar Planilha Consolidada (CSV limpo)",
    data=csv_limpo,
    file_name="boletins_consolidados.csv",
    mime="text/csv",
)
