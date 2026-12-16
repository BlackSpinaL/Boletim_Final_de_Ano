import io
import csv
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Painel de Boletins Escolares - CTPM",
    page_icon="📊",
    layout="wide",
)

st.title("📊 Painel de Análise e Ata de Recuperação - CTPM")
st.caption("Envie a planilha de boletins (.xlsx, .xls ou .csv) para analisar o desempenho e gerar a Ata de Recuperação.")

CODIGOS_DISCIPLINAS = {
    "EDUCACAO FISICA": "012 - EDUCACAO FISICA",
    "LINGUA INGLESA": "601 - LINGUA INGLESA",
    "LIN.PORTUGUESA": "002 - LIN.PORTUGUESA",
    "LIN.PORTUGUESA 2": "003 - LIN.PORTUGUESA 2",
    "GEOGRAFIA": "009 - GEOGRAFIA",
    "HISTORIA": "010 - HISTORIA",
    "MATEMATICA": "017 - MATEMATICA",
    "CIENCIAS": "019 - CIENCIAS",
    "ARTE": "490 - ARTE",
    "ED.SOCIO.ENS.RELIG.": "275 - ED.SOCIO.ENS.RELIG.",
    "SOCIOLOGIA": "028 - SOCIOLOGIA",
    "FILOSOFIA": "030 - FILOSOFIA",
    "BIOLOGIA": "020 - BIOLOGIA",
    "FISICA": "021 - FISICA",
    "QUIMICA": "022 - QUIMICA",
}


def formatar_nome_disciplina(nome_bruto: str) -> str:
    chave = nome_bruto.strip().upper()
    return CODIGOS_DISCIPLINAS.get(chave, nome_bruto.strip())


def to_float(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    texto = str(valor).strip().replace(",", ".")
    if texto == "" or texto.lower() == "nan":
        return None
    try:
        return float(texto)
    except ValueError:
        return None


def extrair_linhas(nome_arquivo: str, conteudo_bytes: bytes) -> list[list[str]]:
    nome_lower = nome_arquivo.lower()
    linhas_brutas = []

    if nome_lower.endswith(".xlsx"):
        abas = pd.read_excel(
            io.BytesIO(conteudo_bytes),
            sheet_name=None,
            header=None,
            dtype=str,
            engine="openpyxl",
        )
        for df_aba in abas.values():
            df_aba = df_aba.fillna("")
            linhas_brutas.extend(df_aba.values.tolist())
    elif nome_lower.endswith(".xls"):
        abas = pd.read_excel(
            io.BytesIO(conteudo_bytes),
            sheet_name=None,
            header=None,
            dtype=str,
            engine="xlrd",
        )
        for df_aba in abas.values():
            df_aba = df_aba.fillna("")
            linhas_brutas.extend(df_aba.values.tolist())
    else:
        texto = conteudo_bytes.decode("utf-8-sig", errors="replace")
        leitor = csv.reader(io.StringIO(texto))
        linhas_brutas = list(leitor)

    return linhas_brutas


@st.cache_data
def processar_boletins(nome_arquivo: str, conteudo_bytes: bytes) -> pd.DataFrame:
    linhas = extrair_linhas(nome_arquivo, conteudo_bytes)
    registros = []
    aluno_atual = {}

    for linha in linhas:
        linha_limpa = [str(celula).strip() if celula is not None else "" for celula in linha]
        if not any(linha_limpa):
            continue

        c0 = linha_limpa[0]

        if c0.startswith("MATRÍCULA") or c0.startswith("MATRICULA"):
            aluno_atual = {
                "Matrícula": linha_limpa[1].removesuffix(".0") if len(linha_limpa) > 1 else "",
                "Aluno": linha_limpa[3] if len(linha_limpa) > 3 else "",
                "Período": linha_limpa[9] if len(linha_limpa) > 9 else "",
            }
        elif c0.startswith("COLÉGIO") or c0.startswith("COLEGIO"):
            aluno_atual["Colégio"] = linha_limpa[1] if len(linha_limpa) > 1 else ""
            aluno_atual["Curso"] = linha_limpa[5] if len(linha_limpa) > 5 else ""
            aluno_atual["Turma"] = linha_limpa[9].removesuffix(".0") if len(linha_limpa) > 9 else ""
        elif c0 == "Disciplina" or c0 == "":
            continue
        else:
            nota_1 = to_float(linha_limpa[1]) if len(linha_limpa) > 1 else None
            faltas_1 = to_float(linha_limpa[2]) if len(linha_limpa) > 2 else 0.0
            nota_2 = to_float(linha_limpa[3]) if len(linha_limpa) > 3 else None
            faltas_2 = to_float(linha_limpa[4]) if len(linha_limpa) > 4 else 0.0
            nota_3 = to_float(linha_limpa[5]) if len(linha_limpa) > 5 else None
            faltas_3 = to_float(linha_limpa[6]) if len(linha_limpa) > 6 else 0.0
            total_nota = to_float(linha_limpa[7]) if len(linha_limpa) > 7 else None
            total_faltas = to_float(linha_limpa[8]) if len(linha_limpa) > 8 else 0.0
            recuperacao = to_float(linha_limpa[9]) if len(linha_limpa) > 9 else None

            nota_final = recuperacao if (recuperacao is not None and recuperacao > (total_nota or 0)) else total_nota

            registros.append({
                **aluno_atual,
                "Disciplina": c0,
                "Disciplina_Formatada": formatar_nome_disciplina(c0),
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
            if qtd_linhas > 1:
                colunas_para_mesclar = (
                    [col_turma, col_aluno]
                    + list(range(col_disc_ini, col_disc_fim + 1))
                    + [col_sit_aluno]
                    + list(range(col_lista_ini, col_lista_fim + 1))
                    + [col_total, col_sit_final]
                )
                for col_m in colunas_para_mesclar:
                    ws.merge_cells(
                        start_row=linha_atual,
                        start_column=col_m,
                        end_row=linha_fim,
                        end_column=col_m,
                    )

            for r_sub in range(linha_atual, linha_fim + 1):
                ws.row_dimensions[r_sub].height = 22
                for c in range(1, col_sit_final + 1):
                    cel = ws.cell(r_sub, c)
                    cel.border = borda
                    if c in (col_aluno, col_res_disc) or (col_lista_ini <= c <= col_lista_fim):
                        cel.alignment = alinhamento_esq
                    else:
                        cel.alignment = alinhamento_centro
                    if cel.font == Font():
                        cel.font = fonte_texto

            c_sit_al = ws.cell(linha_atual, col_sit_aluno)
            if item["situacao_aluno"] == "Em Recuperação":
                c_sit_al.fill = fill_rec
                c_sit_al.font = fonte_rec
            else:
                c_sit_al.fill = fill_aprov
                c_sit_al.font = fonte_aprov

            c_sit_fn = ws.cell(linha_atual, col_sit_final)
            if item["situacao_final"] == "Reprovado":
                c_sit_fn.fill = fill_rec
                c_sit_fn.font = fonte_rec
            elif item["situacao_final"] == "Aprovado":
                c_sit_fn.fill = fill_aprov
                c_sit_fn.font = fonte_aprov

            linha_atual = linha_fim + 1

        ws.column_dimensions[get_column_letter(col_turma)].width = 10
        ws.column_dimensions[get_column_letter(col_aluno)].width = 34
        for idx in range(num_disc):
            ws.column_dimensions[get_column_letter(col_disc_ini + idx)].width = 18
        ws.column_dimensions[get_column_letter(col_sit_aluno)].width = 18
        for idx in range(max_rec):
            ws.column_dimensions[get_column_letter(col_lista_ini + idx)].width = 22
        ws.column_dimensions[get_column_letter(col_total)].width = 9
        ws.column_dimensions[get_column_letter(col_res_disc)].width = 24
        ws.column_dimensions[get_column_letter(col_res_nota)].width = 16
        ws.column_dimensions[get_column_letter(col_res_status)].width = 18
        ws.column_dimensions[get_column_letter(col_sit_final)].width = 18

        ws.freeze_panes = "C4"

    return buffer.getvalue()
arquivo = st.file_uploader(
    "Envie a planilha de boletins (.xlsx, .xls ou .csv)",
    type=["xlsx", "xls", "csv"],
)

if arquivo is None:
    st.info("👆 Selecione o arquivo Excel ou CSV acima para visualizar os dados e gerar a Ata.")
    st.stop()

df = processar_boletins(arquivo.name, arquivo.getvalue())

if df.empty:
    st.error("Não foi possível identificar registros de alunos neste arquivo.")
    st.stop()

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

media_corte = st.sidebar.slider("Nota mínima para aprovação (Total)", min_value=50.0, max_value=70.0, value=60.0, step=1.0)

col1, col2, col3, col4 = st.columns(4)
col1.metric("Alunos filtrados", df_filtrado["Matrícula"].nunique())
col2.metric("Média Geral (Nota Final)", f"{df_filtrado['Nota Final'].mean():.2f}")
col3.metric("Total de Faltas", int(df_filtrado["Total (Faltas)"].sum()))
abaixo_media = df_filtrado[df_filtrado["Total (Nota)"] < media_corte]
col4.metric(f"Recuperações (< {media_corte:.0f} pts)", len(abaixo_media))

aba1, aba2, aba3, aba4 = st.tabs([
    "📋 Ata de Recuperação (Prévia)",
    "🏫 Visão por Disciplina",
    "🧑‍🎓 Boletim Individual",
    "⚠️ Lista de Recuperação",
])

with aba1:
    st.subheader("Prévia da Ata de Recuperação")
    st.caption("Células cinzas (`---`) indicam disciplinas que o aluno não cursa.")
    disciplinas_ata, dados_alunos_ata, _ = montar_dados_ata(df_filtrado, media_corte)

    linhas_previa = []
    for item in dados_alunos_ata:
        linha_dict = {
            "Turma": item["turma"],
            "Aluno": item["aluno"],
        }
        for d in disciplinas_ata:
            linha_dict[d] = item["mapa_disc"].get(d, "---")
        linha_dict["Situação do Aluno"] = item["situacao_aluno"]
        linha_dict["Disciplinas em Rec."] = ", ".join(r["disciplina"] for r in item["em_recuperacao"]) or "-"
        linha_dict["Total"] = item["total_rec"]
        linha_dict["Resultado Rec. Final"] = (
            " | ".join(
                f"{r['disciplina']}: {r['nota_rec'] if r['nota_rec'] is not None else 'S/N'} ({r['status_rec']})"
                for r in item["em_recuperacao"]
            )
            or "-"
        )
        linha_dict["Situação Final"] = item["situacao_final"]
        linhas_previa.append(linha_dict)

    df_previa = pd.DataFrame(linhas_previa)

    def estilizar_celula(val):
        if val == "---":
            return "background-color: #A6A6A6; color: #A6A6A6;"
        if val in ("Recuperação", "Em Recuperação", "Reprovado"):
            return "background-color: #FFC7CE; color: #9C0006; font-weight: bold;"
        if val == "Aprovado":
            return "background-color: #C6EFCE; color: #006100; font-weight: bold;"
        return ""

    st.dataframe(
        df_previa.style.map(estilizar_celula),
        use_container_width=True,
        hide_index=True,
    )

with aba2:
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

with aba3:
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
        c3.metric("Disciplinas em Rec.", int((df_aluno["Total (Nota)"] < media_corte).sum()))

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

with aba4:
    st.subheader(f"Disciplinas com Total abaixo de {media_corte:.0f} pontos")
    st.dataframe(
        abaixo_media[["Turma", "Aluno", "Disciplina", "Total (Nota)", "Recuperação", "Nota Final", "Total (Faltas)"]]
        .sort_values(["Turma", "Aluno", "Total (Nota)"], ascending=[True, True, True]),
        use_container_width=True,
        hide_index=True,
    )

st.divider()
excel_bytes = gerar_excel_completo(df_filtrado, media_corte)
st.download_button(
    "⬇️ Baixar Excel Completo (Boletim Consolidado + Ata de Recuperação)",
    data=excel_bytes,
    file_name="boletim_e_ata_recuperacao.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
