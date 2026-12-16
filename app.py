from datetime import date, datetime, timedelta
import html
import io
import calendar
import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles.colors import RGBColor
import streamlit as st

st.set_page_config(page_title="Escalas", layout="wide")

SHEET_ID = "14bcU4m3Dn9xCuaF8_PFG4bXopnISSb7wtrZpjEA30L0"
XLSX_EXPORT_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=xlsx"

# Coordenadas exatas da planilha (0-based no pandas)
IDX_COL_COLABORADOR = 0     # Coluna A
IDX_LINHA_INICIO_COLAB = 6  # Linha 7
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
MAPA_MES_LOWER = {nome.lower(): (num, nome) for num, nome in MESES_PT.items()}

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

# Paleta padrão de tema (Office / Google Sheets export XLSX)
THEME_PALETTE = {
    0: "FFFFFF",  # Fundo claro 1
    1: "000000",  # Texto escuro 1
    2: "E7E6E6",  # Fundo claro 2
    3: "44546A",  # Texto escuro 2
    4: "4472C4",  # Ênfase 1
    5: "ED7D31",  # Ênfase 2
    6: "A5A5A5",  # Ênfase 3
    7: "FFC000",  # Ênfase 4
    8: "5B9BD5",  # Ênfase 5
    9: "70AD47",  # Ênfase 6
}

# Cores indexadas clássicas do Excel/Sheets
INDEXED_COLORS = {
    0: "000000", 1: "FFFFFF", 2: "FF0000", 3: "00FF00", 4: "0000FF", 5: "FFFF00",
    6: "FF00FF", 7: "00FFFF", 8: "000000", 9: "FFFFFF", 10: "FF0000", 11: "00FF00",
    12: "0000FF", 13: "FFFF00", 14: "FF00FF", 15: "00FFFF", 16: "800000", 17: "008000",
    18: "000080", 19: "808000", 20: "800080", 21: "008080", 22: "C0C0C0", 23: "808080",
    64: "FFFFFF", 65: "000000",
}


def _converter_para_int_dia(valor) -> int | None:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    if isinstance(valor, (datetime, date, pd.Timestamp)):
        return valor.day
    txt = str(valor).strip()
    if not txt:
        return None
    try:
        return int(float(txt.replace(",", ".")))
    except ValueError:
        return None


def _aplicar_tint(hex_rgb: str, tint: float | None) -> str:
    if tint is None or tint == 0:
        return hex_rgb.upper()
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)

    def _ajustar_canal(c: int) -> int:
        if tint < 0:
            val = c * (1.0 + tint)
        else:
            val = c + (255.0 - c) * tint
        return max(0, min(255, int(round(val))))

    return f"{_ajustar_canal(r):02X}{_ajustar_canal(g):02X}{_ajustar_canal(b):02X}"


def _hex_de_cor_openpyxl(color_obj, is_background: bool = False) -> str | None:
    if color_obj is None:
        return None

    tipo = getattr(color_obj, "type", None)
    hex_base = None

    if tipo == "rgb" and color_obj.rgb:
        rgb = str(color_obj.rgb).strip().upper()
        if len(rgb) == 8:
            rgb = rgb[2:]
        if len(rgb) == 6:
            hex_base = rgb
    elif tipo == "theme" and color_obj.theme is not None:
        base = THEME_PALETTE.get(int(color_obj.theme))
        if base:
            hex_base = _aplicar_tint(base, getattr(color_obj, "tint", None))
    elif tipo == "indexed" and color_obj.indexed is not None:
        base = INDEXED_COLORS.get(int(color_obj.indexed))
        if base:
            hex_base = base

    if not hex_base:
        return None

    # Em células de grade, ignora fundo branco puro sem formatação real
    if is_background and hex_base == "FFFFFF":
        return None

    return f"#{hex_base}"


def _cor_legivel_para_fundo(bg_hex: str) -> str:
    limpo = bg_hex.lstrip("#")
    r = int(limpo[0:2], 16) / 255.0
    g = int(limpo[2:4], 16) / 255.0
    b = int(limpo[4:6], 16) / 255.0
    luminancia = 0.2126 * r + 0.7152 * g + 0.0722 * b
    return "#111827" if luminancia > 0.55 else "#FFFFFF"


@st.cache_data(ttl=3600)
def carregar_dados_planilha(url: str):
    """
    Atualiza automaticamente a cada 1 hora (ttl=3600).
    Carrega apenas abas cujo nome é exatamente um mês (Janeiro a Dezembro)
    e extrai cores (rgb, theme+tint, indexed) em dicionário simples.
    """
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    conteudo = resp.content

    excel_file = pd.ExcelFile(io.BytesIO(conteudo), engine="openpyxl")
    wb_estilo = load_workbook(io.BytesIO(conteudo), data_only=False)

    abas_meses = {}
    for nome_aba in excel_file.sheet_names:
        chave = nome_aba.strip().lower()
        if chave not in MAPA_MES_LOWER:
            continue

        mes_num, nome_mes = MAPA_MES_LOWER[chave]
        df_raw = excel_file.parse(nome_aba, header=None)
        ws = wb_estilo[nome_aba]

        cores = {}
        max_r = ws.max_row
        max_c = ws.max_column
        for r in range(IDX_LINHA_INICIO_COLAB + 1, max_r + 1):
            for c in range(IDX_COL_INICIO_DIAS + 1, max_c + 1):
                cell = ws.cell(row=r, column=c)
                bg_hex = None
                if cell.fill and cell.fill.fill_type not in (None, "none"):
                    bg_hex = _hex_de_cor_openpyxl(cell.fill.start_color, is_background=True)
                fg_hex = _hex_de_cor_openpyxl(cell.font.color if cell.font else None, is_background=False)
                if bg_hex or fg_hex:
                    cores[(r - 1, c - 1)] = (bg_hex, fg_hex)

        abas_meses[nome_mes] = {
            "mes_num": mes_num,
            "df_raw": df_raw,
            "cores": cores,
        }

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
        else:
            estilos.append(f"color: {_cor_legivel_para_fundo(bg_sheets)};")
    elif fg_sheets:
        estilos.append(f"color: {fg_sheets};")
    return " ".join(estilos)


def montar_grade_e_estilos(df_raw: pd.DataFrame, cores: dict, ano: int, mes: int):
    if df_raw.shape[0] <= IDX_LINHA_INICIO_COLAB or df_raw.shape[1] <= IDX_COL_INICIO_DIAS:
        return pd.DataFrame(), {}, {}

    colaboradores = []
    for r_idx in range(IDX_LINHA_INICIO_COLAB, df_raw.shape[0]):
        v = df_raw.iloc[r_idx, IDX_COL_COLABORADOR]
        if pd.notna(v):
            nome = str(v).strip()
            if nome:
                colaboradores.append((r_idx, nome))

    if not colaboradores:
        return pd.DataFrame(), {}, {}

    mapa_semanas = calcular_semanas_do_mes(ano, mes)
    ultimo_dia = calendar.monthrange(ano, mes)[1]

    registros = []
    estilos_mapa = {}

    for c_idx in range(IDX_COL_INICIO_DIAS, df_raw.shape[1]):
        dia_num = _converter_para_int_dia(df_raw.iloc[IDX_LINHA_DIA_MES, c_idx])
        if dia_num is None or not (1 <= dia_num <= ultimo_dia):
            continue

        data_atual = date(ano, mes, dia_num)
        semana_rotulo = mapa_semanas[data_atual]
        dia_semana_rotulo = DIAS_SEMANA_PT[data_atual.weekday()]

        for linha_idx, colab in colaboradores:
            v = df_raw.iloc[linha_idx, c_idx]
            valor = "" if pd.isna(v) else str(v).strip().upper()

            bg_hex, fg_hex = cores.get((linha_idx, c_idx), (None, None))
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


def renderizar_tabela_responsiva(colaboradores, datas_ordenadas, mapa_valores, estilos_mapa) -> str:
    cabecalhos = ['<th class="col-nome">Colaborador</th>']
    for d in datas_ordenadas:
        dia_sem = DIAS_SEMANA_CURTO[d.weekday()]
        cabecalhos.append(
            f'<th class="col-dia" title="{d.strftime("%d/%m/%Y")} - {DIAS_SEMANA_PT[d.weekday()]}">'
            f'<div>{dia_sem}</div><div>{d.day:02d}</div></th>'
        )

    linhas_html = []
    for colab in colaboradores:
        colab_esc = html.escape(colab)
        celulas = [f'<td class="col-nome" title="{colab_esc}">{colab_esc}</td>']
        for d in datas_ordenadas:
            val = str(mapa_valores.get((colab, d), "")).strip()
            val_esc = html.escape(val)
            if val.upper() == "T":
                estilo = "background-color: #d1fae5; color: #065f46; font-weight: 700; text-align: center;"
            else:
                estilo = estilos_mapa.get((colab, d), "text-align: center;")
            celulas.append(f'<td class="col-dia" style="{estilo}" title="{colab_esc} | {d.strftime("%d/%m")}: {val_esc}">{val_esc}</td>')
        linhas_html.append(f'<tr>{"".join(celulas)}</tr>')

    return (
        '<div class="escala-wrapper">'
        '<table class="escala-table">'
        f'<thead><tr>{"".join(cabecalhos)}</tr></thead>'
        f'<tbody>{"".join(linhas_html)}</tbody>'
        '</table>'
        '</div>'
    )


# --- ESTILO VISUAL MINIMALISTA E RESPONSIVO ---
st.markdown(
    """
    <style>
        .block-container {
            padding-left: 1.2rem;
            padding-right: 1.2rem;
            padding-top: 1.5rem;
            max-width: 100%;
        }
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
        .escala-wrapper {
            width: 100%;
            max-height: 68vh;
            overflow-y: auto;
            overflow-x: hidden;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            background: #ffffff;
        }
        .escala-table {
            width: 100%;
            border-collapse: collapse;
            table-layout: fixed;
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        }
        .escala-table thead th {
            position: sticky;
            top: 0;
            z-index: 2;
            background-color: #f1f5f9;
            color: #0f172a;
            border: 1px solid #cbd5e1;
            padding: 4px 1px;
            font-size: clamp(8px, 0.7vw, 12px);
            line-height: 1.15;
            text-align: center;
            font-weight: 700;
        }
        .escala-table th.col-nome,
        .escala-table td.col-nome {
            width: clamp(105px, 12vw, 185px);
            text-align: left;
            padding: 5px 6px;
            font-weight: 700;
            font-size: clamp(9px, 0.78vw, 13px);
            color: #0f172a;
            background-color: #ffffff;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            border: 1px solid #e2e8f0;
        }
        .escala-table thead th.col-nome {
            background-color: #f1f5f9;
            border: 1px solid #cbd5e1;
        }
        .escala-table td.col-dia {
            border: 1px solid #e2e8f0;
            padding: 5px 1px;
            text-align: center;
            font-size: clamp(8px, 0.68vw, 12px);
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }
        .escala-table tbody tr:hover td.col-nome {
            background-color: #f8fafc;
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
    st.warning("Nenhuma aba com nome exato de mês (Janeiro a Dezembro) foi encontrada na planilha.")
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
    dados_aba["df_raw"], dados_aba["cores"], ano_atual, mes_num
)

if df_base.empty:
    st.warning(f"Não há dados válidos de escala em {mes_selecionado}.")
    st.stop()

pessoas_opcoes = sorted(df_base["Colaborador"].unique().tolist())
dias_semana_opcoes = [DIAS_SEMANA_PT[i] for i in range(7) if DIAS_SEMANA_PT[i] in df_base["Dia da Semana"].unique()]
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

    mapa_valores = {
        (row["Colaborador"], row["Data"]): row["Escala"]
        for _, row in df_filtrado.iterrows()
    }

    tabela_html = renderizar_tabela_responsiva(
        colaboradores_filtrados, datas_ordenadas, mapa_valores, estilos_mapa
    )
    st.markdown(tabela_html, unsafe_allow_html=True)

with st.expander("Legenda das siglas"):
    cols_leg = st.columns(3)
    itens_leg = list(LEGENDAS.items())
    for idx, (sigla, desc) in enumerate(itens_leg):
        with cols_leg[idx % 3]:
            st.markdown(f"**{sigla}** = {desc}")
