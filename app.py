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

def montar_dados_ata(df_base: pd.DataFrame, media_corte: float):
    disciplinas_ordenadas = []
    vistos = set()
    for d in df_base["Disciplina_Formatada"].tolist():
        if d not in vistos:
            vistos.add(d)
            disciplinas_ordenadas.append(d)

    alunos_unicos = (
        df_base[["Turma", "Matrícula", "Aluno", "Período"]]
        .drop_duplicates(subset=["Turma", "Matrícula", "Aluno"])
        .sort_values(["Turma", "Aluno"])
    )

    dados_alunos = []
    max_rec = 1

    for _, row_aluno in alunos_unicos.iterrows():
        turma = row_aluno["Turma"]
        matricula = row_aluno["Matrícula"]
        nome = row_aluno["Aluno"]
        periodo = row_aluno["Período"]

        df_al = df_base[
            (df_base["Turma"] == turma)
            & (df_base["Matrícula"] == matricula)
            & (df_base["Aluno"] == nome)
        ]

        mapa_disc = {}
        em_recuperacao = []

        for _, r in df_al.iterrows():
            disc_fmt = r["Disciplina_Formatada"]
            total = r["Total (Nota)"]
            rec = r["Recuperação"]

            if total is None:
                mapa_disc[disc_fmt] = "---"
            elif total < media_corte:
                mapa_disc[disc_fmt] = "Recuperação"
                if rec is None:
                    status_rec = "Em Recuperação"
                elif rec >= media_corte:
                    status_rec = "Aprovado"
                else:
                    status_rec = "Reprovado"

                em_recuperacao.append({
                    "disciplina": disc_fmt,
                    "nota_rec": rec,
                    "status_rec": status_rec,
                })
            else:
                mapa_disc[disc_fmt] = "Aprovado"

        if not em_recuperacao:
            situacao_aluno = "Aprovado"
            situacao_final = "Aprovado"
        else:
            situacao_aluno = "Em Recuperação"
            statuses = [item["status_rec"] for item in em_recuperacao]
            if "Reprovado" in statuses:
                situacao_final = "Reprovado"
            elif "Em Recuperação" in statuses:
                situacao_final = "Em Recuperação"
            else:
                situacao_final = "Aprovado"

        max_rec = max(max_rec, len(em_recuperacao))

        dados_alunos.append({
            "turma": turma,
            "aluno": nome,
            "periodo": periodo,
            "mapa_disc": mapa_disc,
            "situacao_aluno": situacao_aluno,
            "em_recuperacao": em_recuperacao,
            "total_rec": len(em_recuperacao),
            "situacao_final": situacao_final,
        })

    return disciplinas_ordenadas, dados_alunos, max_rec
def gerar_excel_completo(df_base: pd.DataFrame, media_corte: float) -> bytes:
    buffer = io.BytesIO()
    disciplinas, dados_alunos, max_rec = montar_dados_ata(df_base, media_corte)
    num_disc = len(disciplinas)

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        colunas_export = [c for c in df_base.columns if c != "Disciplina_Formatada"]
        df_base[colunas_export].to_excel(writer, index=False, sheet_name="Boletim_Consolidado")

        wb = writer.book
        ws = wb.create_sheet(title="Ata_Recuperacao")

        borda_fina = Side(border_style="thin", color="000000")
        borda = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)
        alinhamento_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
        alinhamento_esq = Alignment(horizontal="left", vertical="center", wrap_text=True)

        fonte_header = Font(bold=True, size=10, color="000000")
        fonte_texto = Font(size=10, color="000000")
        fonte_rec = Font(bold=True, size=10, color="9C0006")
        fonte_aprov = Font(bold=True, size=10, color="006100")

        fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        fill_sub = PatternFill(start_color="EDF2F8", end_color="EDF2F8", fill_type="solid")
        fill_nao_estuda = PatternFill(start_color="A6A6A6", end_color="A6A6A6", fill_type="solid")
        fill_rec = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        fill_aprov = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")

        col_turma = 1
        col_aluno = 2
        col_disc_ini = 3
        col_disc_fim = col_disc_ini + num_disc - 1
        col_sit_aluno = col_disc_fim + 1
        col_lista_ini = col_sit_aluno + 1
        col_lista_fim = col_lista_ini + max_rec - 1
        col_total = col_lista_fim + 1
        col_res_disc = col_total + 1
        col_res_nota = col_total + 2
        col_res_status = col_total + 3
        col_sit_final = col_total + 4

        periodo_titulo = str(dados_alunos[0]["periodo"]).strip() if dados_alunos else "ANO 2026"
        if not periodo_titulo.lower().startswith("ano"):
            periodo_titulo = f"Ano Letivo - {periodo_titulo}"

        ws.cell(1, col_turma, "Turma")
        ws.merge_cells(start_row=1, start_column=col_turma, end_row=3, end_column=col_turma)

        ws.cell(1, col_aluno, "Aluno")
        ws.merge_cells(start_row=1, start_column=col_aluno, end_row=3, end_column=col_aluno)

        ws.cell(1, col_disc_ini, periodo_titulo)
        ws.merge_cells(start_row=1, start_column=col_disc_ini, end_row=1, end_column=col_disc_fim)

        ws.cell(2, col_disc_ini, "Disciplinas")
        ws.merge_cells(start_row=2, start_column=col_disc_ini, end_row=2, end_column=col_disc_fim)

        for idx, disc in enumerate(disciplinas):
            ws.cell(3, col_disc_ini + idx, disc)

        ws.cell(1, col_sit_aluno, "Situação do Aluno")
        ws.merge_cells(start_row=1, start_column=col_sit_aluno, end_row=3, end_column=col_sit_aluno)

        ws.cell(1, col_lista_ini, "Lista das Disciplinas em Recuperação")
        ws.merge_cells(start_row=1, start_column=col_lista_ini, end_row=3, end_column=col_lista_fim)

        ws.cell(1, col_total, "Total")
        ws.merge_cells(start_row=1, start_column=col_total, end_row=3, end_column=col_total)

        ws.cell(1, col_res_disc, "Resultado da Recuperação Final")
        ws.merge_cells(start_row=1, start_column=col_res_disc, end_row=1, end_column=col_sit_final)

        ws.cell(2, col_res_disc, "Disciplinas")
        ws.merge_cells(start_row=2, start_column=col_res_disc, end_row=3, end_column=col_res_disc)

        ws.cell(2, col_res_nota, "Nota da Avaliação")
        ws.merge_cells(start_row=2, start_column=col_res_nota, end_row=3, end_column=col_res_nota)

        ws.cell(2, col_res_status, "Status na Disciplina")
        ws.merge_cells(start_row=2, start_column=col_res_status, end_row=3, end_column=col_res_status)

        ws.cell(2, col_sit_final, "Situação Final")
        ws.merge_cells(start_row=2, start_column=col_sit_final, end_row=3, end_column=col_sit_final)

        for r in range(1, 4):
            for c in range(1, col_sit_final + 1):
                celula = ws.cell(r, c)
                celula.font = fonte_header
                celula.alignment = alinhamento_centro
                celula.border = borda
                celula.fill = fill_header if r == 1 else fill_sub

        ws.row_dimensions[1].height = 24
        ws.row_dimensions[2].height = 22
        ws.row_dimensions[3].height = 36
        linha_atual = 4
        for item in dados_alunos:
            recs = item["em_recuperacao"]
            qtd_linhas = max(1, len(recs))
            linha_fim = linha_atual + qtd_linhas - 1

            ws.cell(linha_atual, col_turma, item["turma"])
            ws.cell(linha_atual, col_aluno, item["aluno"])
            ws.cell(linha_atual, col_sit_aluno, item["situacao_aluno"])
            ws.cell(linha_atual, col_total, item["total_rec"])
            ws.cell(linha_atual, col_sit_final, item["situacao_final"])

            for idx, disc in enumerate(disciplinas):
                c_idx = col_disc_ini + idx
                status_disc = item["mapa_disc"].get(disc, "---")
                cel = ws.cell(linha_atual, c_idx, "" if status_disc == "---" else status_disc)

                if status_disc == "---":
                    for r_sub in range(linha_atual, linha_fim + 1):
                        ws.cell(r_sub, c_idx).fill = fill_nao_estuda
                elif status_disc == "Recuperação":
                    cel.fill = fill_rec
                    cel.font = fonte_rec
                else:
                    cel.fill = fill_aprov
                    cel.font = fonte_aprov

            for idx_rec in range(max_rec):
                c_idx = col_lista_ini + idx_rec
                nome_rec = recs[idx_rec]["disciplina"] if idx_rec < len(recs) else ""
                ws.cell(linha_atual, c_idx, nome_rec)

            if recs:
                for offset, rec_info in enumerate(recs):
                    r_sub = linha_atual + offset
                    ws.cell(r_sub, col_res_disc, rec_info["disciplina"])
                    ws.cell(
                        r_sub,
                        col_res_nota,
                        rec_info["nota_rec"] if rec_info["nota_rec"] is not None else "",
                    )
                    c_st = ws.cell(r_sub, col_res_status, rec_info["status_rec"])
                    if rec_info["status_rec"] == "Aprovado":
                        c_st.fill = fill_aprov
                        c_st.font = fonte_aprov
                    elif rec_info["status_rec"] == "Reprovado":
                        c_st.fill = fill_rec
                        c_st.font = fonte_rec
            else:
                ws.cell(linha_atual, col_res_disc, "-")
                ws.cell(linha_atual, col_res_nota, "-")
                ws.cell(linha_atual, col_res_status, "-")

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
