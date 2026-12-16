from datetime import date, timedelta
import io
import calendar
import pandas as pd
import requests
import streamlit as st

st.set_page_config(page_title="Visualização de Escalas", layout="wide")

SHEET_ID = "14bcU4m3Dn9xCuaF8_PFG4bXopnISSb7wtrZpjEA30L0"
XLSX_EXPORT_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=xlsx"

# Coordenadas exatas da planilha (0-based no pandas)
IDX_COL_COLABORADOR = 0   # Coluna A
IDX_LINHA_INICIO_COLAB = 6  # Linha 7
IDX_LINHA_DIA_SEMANA = 4  # Linha 5
IDX_LINHA_DIA_MES = 5     # Linha 6
IDX_COL_INICIO_DIAS = 5   # Coluna F

MESES_PT = {
    1: "Janeiro",
    2: "Fevereiro",
    3: "Março",
    4: "Abril",
    5: "Maio",
    6: "Junho",
    7: "Julho",
    8: "Agosto",
    9: "Setembro",
    10: "Outubro",
    11: "Novembro",
    12: "Dezembro",
}

DIAS_SEMANA_PT = {
    0: "Segunda-feira",
    1: "Terça-feira",
    2: "Quarta-feira",
    3: "Quinta-feira",
    4: "Sexta-feira",
    5: "Sábado",
    6: "Domingo",
}

LEGENDAS = {
    "T": "Trabalha",
    "MN": "Medicina Nuclear",
    "DSR": "DSR",
    "BH": "Banco de Horas",
    "PN": "Pneumo Lab",
    "FA": "Folga Abonada",
    "FÉRIAS": "Férias",
    "AT": "Atestado",
    "F": "Falta",
}


@st.cache_data(ttl=300)
def carregar_workbook_xlsx(url: str) -> dict[str, pd.DataFrame]:
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    excel_file = pd.ExcelFile(io.BytesIO(resp.content), engine="openpyxl")
    return {
        sheet: excel_file.parse(sheet, header=None)
        for sheet in excel_file.sheet_names
    }


def encontrar_aba_do_mes(abas: list[str], mes_num: int) -> str:
    nome_mes = MESES_PT[mes_num].lower()
    for aba in abas:
        if nome_mes in aba.strip().lower():
            return aba
    for aba in abas:
        if f"{mes_num:02d}" in aba or str(mes_num) == aba.strip():
            return aba
    return abas[0]


def extrair_ano_da_aba(nome_aba: str, ano_padrao: int) -> int:
    for token in nome_aba.replace("/", "-").replace("_", "-").split("-"):
        t = token.strip()
        if len(t) == 4 and t.isdigit():
            return int(t)
    return ano_padrao


def extrair_mes_da_aba(nome_aba: str, mes_padrao: int) -> int:
    low = nome_aba.strip().lower()
    for num, nome in MESES_PT.items():
        if nome.lower() in low:
            return num
    return mes_padrao


def calcular_semanas_do_mes(ano: int, mes: int) -> dict[date, str]:
    """
    Semana 1 começa na primeira segunda-feira do mês e vai até + 6 dias.
    As semanas seguintes recomeçam no próximo dia após o fim da semana anterior.
    """
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    inicio_mes = date(ano, mes, 1)
    fim_mes = date(ano, mes, ultimo_dia)

    primeira_segunda = inicio_mes
    while primeira_segunda.weekday() != 0:
        primeira_segunda += timedelta(days=1)

    mapa_semana: dict[date, str] = {}

    # Dias anteriores à primeira segunda-feira do mês (se houver)
    if primeira_segunda > inicio_mes:
        d = inicio_mes
        while d < primeira_segunda:
            mapa_semana[d] = f"Pré-Semana 1 ({inicio_mes.strftime('%d/%m')} a {(primeira_segunda - timedelta(days=1)).strftime('%d/%m')})"
            d += timedelta(days=1)

    # Blocos de 7 dias a partir da primeira segunda-feira
    semana_idx = 1
    inicio_bloco = primeira_segunda
    while inicio_bloco <= fim_mes:
        fim_bloco = min(inicio_bloco + timedelta(days=6), fim_mes)
        rotulo = f"Semana {semana_idx} ({inicio_bloco.strftime('%d/%m')} a {fim_bloco.strftime('%d/%m')})"
        d = inicio_bloco
        while d <= fim_bloco:
            mapa_semana[d] = rotulo
            d += timedelta(days=1)
        inicio_bloco = fim_bloco + timedelta(days=1)
        semana_idx += 1

    return mapa_semana


def montar_tabela_escala(df_raw: pd.DataFrame, ano: int, mes: int) -> pd.DataFrame:
    if df_raw.shape[0] <= IDX_LINHA_INICIO_COLAB or df_raw.shape[1] <= IDX_COL_INICIO_DIAS:
        return pd.DataFrame()

    # Colaboradores: Coluna A (0), Linha 7 em diante (6:)
    colaboradores_serie = (
        df_raw.iloc[IDX_LINHA_INICIO_COLAB:, IDX_COL_COLABORADOR]
        .dropna()
        .astype(str)
        .str.strip()
    )
    colaboradores = [c for c in colaboradores_serie.tolist() if c != ""]

    if not colaboradores:
        return pd.DataFrame()

    mapa_semanas = calcular_semanas_do_mes(ano, mes)
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    registros = []

    for c_idx in range(IDX_COL_INICIO_DIAS, df_raw.shape[1]):
        raw_dia = df_raw.iloc[IDX_LINHA_DIA_MES, c_idx]
        if pd.isna(raw_dia):
            continue

        try:
            dia_num = int(float(str(raw_dia).strip()))
        except ValueError:
            continue

        if not (1 <= dia_num <= ultimo_dia):
            continue

        data_atual = date(ano, mes, dia_num)
        semana_rotulo = mapa_semanas[data_atual]

        # Prioriza o nome do dia da semana da Linha 5 se preenchido; senão usa o calendário
        raw_dia_sem = df_raw.iloc[IDX_LINHA_DIA_SEMANA, c_idx]
        if pd.notna(raw_dia_sem) and str(raw_dia_sem).strip() != "":
            dia_semana_rotulo = str(raw_dia_sem).strip()
        else:
            dia_semana_rotulo = DIAS_SEMANA_PT[data_atual.weekday()]

        for offset_c, colab in enumerate(colaboradores):
            linha_colab = IDX_LINHA_INICIO_COLAB + offset_c
            valor = ""
            if linha_colab < df_raw.shape[0]:
                v = df_raw.iloc[linha_colab, c_idx]
                if pd.notna(v):
                    valor = str(v).strip().upper()

            registros.append({
                "Colaborador": colab,
                "Data": data_atual,
                "Dia do Mês": dia_num,
                "Dia da Semana": dia_semana_rotulo,
                "Semana": semana_rotulo,
                "Escala": valor,
            })

    return pd.DataFrame(registros)


# --- INTERFACE ---
st.title("📅 Visualização de Escalas")

try:
    abas_dict = carregar_workbook_xlsx(XLSX_EXPORT_URL)
except Exception as e:
    st.error(f"Erro ao carregar a planilha do Google Sheets: {e}")
    st.stop()

nomes_abas = list(abas_dict.keys())
hoje = date.today()
ano_atual = hoje.year
mes_atual = hoje.month

aba_padrao = encontrar_aba_do_mes(nomes_abas, mes_atual)

if "mostrar_opcoes" not in st.session_state:
    st.session_state.mostrar_opcoes = True

col_btn, col_atualizar = st.columns([2, 1])
with col_btn:
    if st.button("⚙️ Abrir / Fechar Opções e Filtros", use_container_width=True):
        st.session_state.mostrar_opcoes = not st.session_state.mostrar_opcoes
with col_atualizar:
    if st.button("🔄 Atualizar Planilha", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

# Filtro de Mês / Aba (abre automaticamente no mês atual)
aba_selecionada = st.selectbox(
    "Mês (Aba)",
    options=nomes_abas,
    index=nomes_abas.index(aba_padrao),
)

ano_aba = extrair_ano_da_aba(aba_selecionada, ano_atual)
mes_aba = extrair_mes_da_aba(aba_selecionada, mes_atual)

df_base = montar_tabela_escala(abas_dict[aba_selecionada], ano_aba, mes_aba)

if df_base.empty:
    st.warning("Não foram encontrados dados válidos de colaboradores ou dias a partir da Coluna F / Linha 6 nesta aba.")
    st.stop()

# Identifica a semana atual se o mês selecionado for o mês/ano atual
mapa_semanas_aba = calcular_semanas_do_mes(ano_aba, mes_aba)
semana_atual_rotulo = mapa_semanas_aba.get(hoje) if (ano_aba == ano_atual and mes_aba == mes_atual) else None

st.caption(
    f"Hoje: **{hoje.strftime('%d/%m/%Y')}**"
    + (f" | Semana atual: **{semana_atual_rotulo}**" if semana_atual_rotulo else "")
)

pessoas_opcoes = sorted(df_base["Colaborador"].unique().tolist())
dias_semana_opcoes = list(dict.fromkeys(df_base["Dia da Semana"].tolist()))
dias_mes_opcoes = sorted(df_base["Dia do Mês"].unique().tolist())
semanas_opcoes = list(dict.fromkeys(df_base["Semana"].tolist()))

semana_default = [semana_atual_rotulo] if semana_atual_rotulo in semanas_opcoes else []

if st.session_state.mostrar_opcoes:
    with st.expander("Filtros (múltipla escolha)", expanded=True):
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            pessoas_sel = st.multiselect("Pessoa (Colaborador)", options=pessoas_opcoes, default=[])
        with c2:
            dias_semana_sel = st.multiselect("Dia da Semana", options=dias_semana_opcoes, default=[])
        with c3:
            dias_mes_sel = st.multiselect("Dia do Mês", options=dias_mes_opcoes, default=[])
        with c4:
            semanas_sel = st.multiselect("Semana", options=semanas_opcoes, default=semana_default)
else:
    pessoas_sel, dias_semana_sel, dias_mes_sel, semanas_sel = [], [], [], semana_default

df_filtrado = df_base.copy()
if pessoas_sel:
    df_filtrado = df_filtrado[df_filtrado["Colaborador"].isin(pessoas_sel)]
if dias_semana_sel:
    df_filtrado = df_filtrado[df_filtrado["Dia da Semana"].isin(dias_semana_sel)]
if dias_mes_sel:
    df_filtrado = df_filtrado[df_filtrado["Dia do Mês"].isin(dias_mes_sel)]
if semanas_sel:
    df_filtrado = df_filtrado[df_filtrado["Semana"].isin(semanas_sel)]

if df_filtrado.empty:
    st.info("Nenhum registro encontrado para os filtros selecionados.")
else:
    grade = df_filtrado.pivot_table(
        index="Colaborador",
        columns="Data",
        values="Escala",
        aggfunc=lambda x: " / ".join([item for item in x if item]),
        fill_value="",
    )
    grade.columns = [
        f"{d.strftime('%d/%m')} ({DIAS_SEMANA_PT[d.weekday()][:3]})"
        for d in grade.columns
    ]
    st.dataframe(grade.reset_index(), use_container_width=True, hide_index=True)

# Legenda das siglas
with st.expander("📌 Legenda das siglas"):
    leg_df = pd.DataFrame(
        [{"Sigla": k, "Descrição": v} for k, v in LEGENDAS.items()]
    )
    st.dataframe(leg_df, use_container_width=True, hide_index=True)