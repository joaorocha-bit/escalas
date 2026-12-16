from datetime import date, timedelta
import io
import calendar
import pandas as pd
import requests
from openpyxl import load_workbook
import streamlit as st

st.set_page_config(page_title="Escalas", layout="wide")

SHEET_ID = "14bcU4m3Dn9xCuaF8_PFG4bXopnISSb7wtrZpjEA30L0"
XLSX_EXPORT_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=xlsx"

# Coordenadas preferenciais (0-based para DataFrame / 1-based para openpyxl)
IDX_COL_COLABORADOR = 0     # Coluna A
IDX_LINHA_INICIO_COLAB = 6  # Linha 7
IDX_LINHA_DIA_SEMANA = 4    # Linha 5
IDX_LINHA_DIA_MES = 5       # Linha 6
IDX_COL_INICIO_DIAS = 5     # Coluna F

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

NOMES_MESES_ORDENADOS = [MESES_PT[m] for m in range(1, 13)]

DIAS_SEMANA_PT = {
    0: "Segunda-feira",
    1: "Terça-feira",
    2: "Quarta-feira",
    3: "Quinta-feira",
    4: "Sexta-feira",
    5: "Sábado",
    6: "Domingo",
}

DIAS_SEMANA_CURTO = {
    0: "SEG",
    1: "TER",
    2: "QUA",
    3: "QUI",
    4: "SEX",
    5: "SÁB",
    6: "DOM",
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


def _converter_para_int_dia(valor) -> int | None:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    txt = str(valor).strip()
    if not txt:
        return None
    try:
        num = int(float(txt.replace(",", ".")))
        return num
    except ValueError:
        return None


def _hex_de_cor_openpyxl(color_obj) -> str | None:
    if color_obj is None:
        return None
    if getattr(color_obj, "type", None) == "rgb" and color_obj.rgb:
        rgb = str(color_obj.rgb).strip()
        if len(rgb) == 8:
            rgb = rgb[2:]
        if len(rgb) == 6 and rgb.upper() not in ("000000", "FFFFFF"):
            return f"#{rgb.upper()}"
    return None


@st.cache_data(ttl=3600)
def carregar_dados_planilha(url: str):
    """
    Carrega valores e estilos (fundo/fonte) da planilha a cada 1 hora (ttl=3600).
    Retorna apenas abas que correspondem aos meses de Janeiro a Dezembro.
    """
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    conteudo = resp.content

    excel_file = pd.ExcelFile(io.BytesIO(conteudo), engine="openpyxl")
    wb_estilo = load_workbook(io.BytesIO(conteudo), data_only=False)

    abas_meses = {}
    for nome_aba in excel_file.sheet_names:
        nome_limpo = nome_aba.strip()
        for mes_num, nome_mes in MESES_PT.items():
            if nome_limpo.lower() == nome_mes.lower() or nome_mes.lower() in nome_limpo.lower():
                df_raw = excel_file.parse(nome_aba, header=None)
                ws = wb_estilo[nome_aba]
                abas_meses[nome_mes] = {
                    "mes_num": mes_num,
                    "df_raw": df_raw,
                    "ws": ws,
                }
                break

    return {mes: abas_meses[mes] for mes in NOMES_MESES_ORDENADOS if mes in abas_meses}


def calcular_semanas_do_mes(ano: int, mes: int) -> dict[date, str]:
    """
    Semana 1 começa na primeira segunda-feira do mês + 6 dias.
    Recomeça no próximo dia após o término da semana anterior.
    """
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    inicio_mes = date(ano, mes, 1)
    fim_mes = date(ano, mes, ultimo_dia)

    primeira_segunda = inicio_mes
    while primeira_segunda.weekday() != 0:
        primeira_segunda += timedelta(days=1)

    mapa_semana: dict[date, str] = {}

    if primeira_segunda > inicio_mes:
        d = inicio_mes
        while d < primeira_segunda:
            mapa_semana[d] = (
                f"Pré-Semana 1 ({inicio_mes.strftime('%d/%m')} a "
                f"{(primeira_segunda - timedelta(days=1)).strftime('%d/%m')})"
            )
            d += timedelta(days=1)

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


def estilo_celula(valor: str, bg_sheets: str | None, fg_sheets: str | None) -> str:
    val = (valor or "").strip().upper()
    if val == "T":
        return "background-color: #d1fae5; color: #065f46; font-weight: 700; text-align: center;"

    estilos = ["text-align: center;", "font-weight: 600;"]
    if bg_sheets:
        estilos.append(f"background-color: {bg_sheets};")
    if fg_sheets:
        estilos.append(f"color: {fg_sheets};")
    elif bg_sheets:
        estilos.append("color: #111827;")
    return " ".join(estilos)


def localizar_coordenadas_aba(df_raw: pd.DataFrame, ultimo_dia: int):
    """
    Tenta primeiro Linha 6 (idx 5) a partir da Coluna F (idx 5).
    Se não encontrar dias válidos ali, busca automaticamente nas primeiras 15 linhas.
    """
    # 1. Tentativa direta na Linha 6, Coluna F+
    if df_raw.shape[0] > IDX_LINHA_DIA_MES and df_raw.shape[1] > IDX_COL_INICIO_DIAS:
        dias_linha6 = [
            _converter_para_int_dia(df_raw.iloc[IDX_LINHA_DIA_MES, c])
            for c in range(IDX_COL_INICIO_DIAS, df_raw.shape[1])
        ]
        validos_l6 = [d for d in dias_linha6 if d is not None and 1 <= d <= ultimo_dia]
        if len(validos_l6) >= 20:
            linha_sem = IDX_LINHA_DIA_SEMANA if IDX_LINHA_DIA_SEMANA < df_raw.shape[0] else max(0, IDX_LINHA_DIA_MES - 1)
            return IDX_LINHA_DIA_MES, linha_sem, IDX_COL_INICIO_DIAS

    # 2. Fallback automático: procura linha com sequência de dias do mês
    melhor_linha = None
    melhor_qtd = 0
    for r_idx in range(min(15, df_raw.shape[0])):
        vals = [
            _converter_para_int_dia(df_raw.iloc[r_idx, c])
            for c in range(1, df_raw.shape[1])
        ]
        validos = [d for d in vals if d is not None and 1 <= d <= ultimo_dia]
        if len(validos) > melhor_qtd:
            melhor_qtd = len(validos)
            melhor_linha = r_idx

    if melhor_linha is not None and melhor_qtd >= 15:
        # Primeira coluna válida nessa linha
        col_ini = IDX_COL_INICIO_DIAS
        for c_idx in range(1, df_raw.shape[1]):
            d = _converter_para_int_dia(df_raw.iloc[melhor_linha, c_idx])
            if d is not None and 1 <= d <= ultimo_dia:
                col_ini = c_idx
                break
        linha_sem = melhor_linha - 1 if melhor_linha > 0 else melhor_linha
        return melhor_linha, linha_sem, col_ini

    return None, None, None


def montar_grade_e_estilos(df_raw: pd.DataFrame, ws, ano: int, mes: int):
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    linha_dias, linha_semana, col_inicio = localizar_coordenadas_aba(df_raw, ultimo_dia)

    if linha_dias is None or col_inicio is None:
        return pd.DataFrame(), pd.DataFrame(), {}

    # Linha de início dos colaboradores: logo após a linha dos dias (no padrão, linha 7 -> idx 6)
    linha_ini_colab = max(IDX_LINHA_INICIO_COLAB, linha_dias + 1)
    if linha_ini_colab >= df_raw.shape[0]:
        linha_ini_colab = linha_dias + 1

    colaboradores = []
    for r_idx in range(linha_ini_colab, df_raw.shape[0]):
        val_col_a = df_raw.iloc[r_idx, IDX_COL_COLABORADOR]
        if pd.notna(val_col_a):
            nome = str(val_col_a).strip()
            # Ignora linhas de resumo/rodapé comuns se não forem nomes
            if nome and nome.lower() not in {"total", "resumo", "legenda", "observações", "observacoes"}:
                colaboradores.append((r_idx, nome))

    if not colaboradores:
        return pd.DataFrame(), pd.DataFrame(), {}

    mapa_semanas = calcular_semanas_do_mes(ano, mes)
    registros = []
    estilos_mapa = {}

    for c_idx in range(col_inicio, df_raw.shape[1]):
        dia_num = _converter_para_int_dia(df_raw.iloc[linha_dias, c_idx])
        if dia_num is None or not (1 <= dia_num <= ultimo_dia):
            continue

        data_atual = date(ano, mes, dia_num)
        semana_rotulo = mapa_semanas[data_atual]

        raw_dia_sem = df_raw.iloc[linha_semana, c_idx] if linha_semana is not None else None
        if pd.notna(raw_dia_sem) and str(raw_dia_sem).strip() != "":
            dia_semana_rotulo = str(raw_dia_sem).strip()
        else:
            dia_semana_rotulo = DIAS_SEMANA_PT[data_atual.weekday()]

        for linha_idx, colab in colaboradores:
            v = df_raw.iloc[linha_idx, c_idx]
            valor = "" if pd.isna(v) else str(v).strip().upper()

            cell = ws.cell(row=linha_idx + 1, column=c_idx + 1)
            bg_hex = None
            if cell.fill and cell.fill.fill_type == "solid":
                bg_hex = _hex_de_cor_openpyxl(cell.fill.start_color)
            fg_hex = _hex_de_cor_openpyxl(cell.font.color if cell.font else None)

            estilos_mapa[(colab, data_atual)] = estilo_celula(valor, bg_hex, fg_hex)

            registros.append({
                "Colaborador": colab,
                "Data": data_atual,
                "Dia do Mês": dia_num,
                "Dia da Semana": dia_semana_rotulo,
                "Semana": semana_rotulo,
                "Escala": valor,
            })

    return pd.DataFrame(registros), estilos_mapa, mapa_semanas


# --- ESTILO VISUAL MINIMALISTA ---
st.markdown(
    """
    <style>
        .mes-destaque {
            padding: 12px 18px;
            border-radius: 10px;
            background: linear-gradient(90deg, #eff6ff 0%, #f0fdf4 100%);
            border-left: 6px solid #2563eb;
            margin-bottom: 14px;
            font-size: 1.25rem;
            font-weight: 700;
            color: #0f172a;
        }
        .subinfo-linha {
            font-size: 0.9rem;
            color: #475569;
            margin-bottom: 12px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

try:
    abas_meses = carregar_dados_planilha(XLSX_EXPORT_URL)
except Exception as e:
    st.error(f"Não foi possível carregar a planilha do Google Sheets: {e}")
    st.stop()

if not abas_meses:
    st.warning("Nenhuma aba com nome de mês (Janeiro a Dezembro) foi encontrada na planilha.")
    st.stop()

hoje = date.today()
ano_atual = hoje.year
mes_atual_nome = MESES_PT[hoje.month]

meses_disponiveis = list(abas_meses.keys())
indice_mes_padrao = meses_disponiveis.index(mes_atual_nome) if mes_atual_nome in meses_disponiveis else 0

# Barra de filtros em linha única
f_mes, f_pessoa, f_diasem, f_diames, f_semana = st.columns([1.2, 1.5, 1.4, 1.2, 1.6])

with f_mes:
    mes_selecionado = st.selectbox("Mês", options=meses_disponiveis, index=indice_mes_padrao)

dados_aba = abas_meses[mes_selecionado]
mes_num = dados_aba["mes_num"]

df_base, estilos_mapa, mapa_semanas = montar_grade_e_estilos(
    dados_aba["df_raw"], dados_aba["ws"], ano_atual, mes_num
)

if df_base.empty:
    st.warning(f"Não há dados válidos de escala em {mes_selecionado}.")
    st.stop()

pessoas_opcoes = sorted(df_base["Colaborador"].unique().tolist())
dias_semana_opcoes = [DIAS_SEMANA_PT[i] for i in range(7) if i in {d.weekday() for d in df_base["Data"]}]
dias_mes_opcoes = sorted(df_base["Dia do Mês"].unique().tolist())
semanas_opcoes = list(dict.fromkeys(df_base["Semana"].tolist()))

semana_atual_rotulo = mapa_semanas.get(hoje) if (ano_atual == hoje.year and mes_num == hoje.month) else None
semana_default = [semana_atual_rotulo] if semana_atual_rotulo in semanas_opcoes else []

with f_pessoa:
    pessoas_sel = st.multiselect("Pessoa", options=pessoas_opcoes, default=[])
with f_diasem:
    dias_semana_sel = st.multiselect("Dia da Semana", options=dias_semana_opcoes, default=[])
with f_diames:
    dias_mes_sel = st.multiselect("Dia do Mês", options=dias_mes_opcoes, default=[])
with f_semana:
    semanas_sel = st.multiselect("Semana", options=semanas_opcoes, default=semana_default)

# Destaque do Mês filtrado
st.markdown(f'<div class="mes-destaque">🗓️ Mês em exibição: {mes_selecionado} / {ano_atual}</div>', unsafe_allow_html=True)

info_semana_txt = f" | Semana atual: <b>{semana_atual_rotulo}</b>" if semana_atual_rotulo else ""
st.markdown(
    f'<div class="subinfo-linha">Hoje: <b>{hoje.strftime("%d/%m/%Y")}</b>{info_semana_txt} · Atualização automática a cada 1 hora</div>',
    unsafe_allow_html=True,
)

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
    datas_ordenadas = sorted(df_filtrado["Data"].unique().tolist())
    colaboradores_filtrados = list(dict.fromkeys(df_filtrado["Colaborador"].tolist()))

    rotulo_por_data = {
        d: f"{DIAS_SEMANA_CURTO[d.weekday()]} {d.day:02d}"
        for d in datas_ordenadas
    }

    mapa_valores = {
        (row["Colaborador"], row["Data"]): row["Escala"]
        for _, row in df_filtrado.iterrows()
    }

    linhas_tabela = []
    for colab in colaboradores_filtrados:
        linha_dict = {"Colaborador": colab}
        for d in datas_ordenadas:
            linha_dict[rotulo_por_data[d]] = mapa_valores.get((colab, d), "")
        linhas_tabela.append(linha_dict)

    df_calendario = pd.DataFrame(linhas_tabela)

    def aplicar_estilos(data_df: pd.DataFrame):
        styles = pd.DataFrame("", index=data_df.index, columns=data_df.columns)
        for r_idx, row in data_df.iterrows():
            colab = row["Colaborador"]
            styles.loc[r_idx, "Colaborador"] = "font-weight: 700; text-align: left;"
            for d in datas_ordenadas:
                col_nome = rotulo_por_data[d]
                val = row[col_nome]
                estilo_base = estilos_mapa.get((colab, d), "text-align: center;")
                if str(val).strip().upper() == "T":
                    styles.loc[r_idx, col_nome] = "background-color: #d1fae5; color: #065f46; font-weight: 700; text-align: center;"
                else:
                    styles.loc[r_idx, col_nome] = estilo_base
        return styles

    styled_df = df_calendario.style.apply(aplicar_estilos, axis=None)
    st.dataframe(styled_df, use_container_width=True, hide_index=True, height=520)

with st.expander("Legenda das siglas"):
    cols_leg = st.columns(3)
    itens_leg = list(LEGENDAS.items())
    for idx, (sigla, desc) in enumerate(itens_leg):
        with cols_leg[idx % 3]:
            st.markdown(f"**{sigla}** = {desc}")
