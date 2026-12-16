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
        # Aba 1: Boletim Consolidado
        colunas_export = [c for c in df_base.columns if c != "Disciplina_Formatada"]
        df_base[colunas_export].to_excel(writer, index=False, sheet_name="Boletim_Consolidado")

        # Aba 2: Ata de Recuperação (no modelo enviado)
        wb = writer.book
        ws = wb.create_sheet(title="Ata_Recuperacao")

        # Estilos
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

        # Índices das colunas da Ata
        col_turma = 1
        col_aluno = 2
        col_disc_ini = 3
        col_disc_fim = col_disc_ini + num_disc - 1
        col_sit_aluno = col_disc_fim + 1
        col_lista_ini = col_sit_aluno + 1
