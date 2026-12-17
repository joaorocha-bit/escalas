from datetime import date, datetime, time, timedelta
import html
import io
import calendar
import pandas as pd
import requests
import streamlit as st

st.set_page_config(page_title="Escalas", layout="wide")

SHEET_ID = "14bcU4m3Dn9xCuaF8_PFG4bXopnISSb7wtrZpjEA30L0"
XLSX_EXPORT_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=xlsx"

# Coordenadas exatas da planilha (0-based no pandas)
IDX_COL_COLABORADOR = 0       # Coluna A
IDX_COL_ENTRADA = 1           # Coluna B
IDX_COL_SAIDA = 2             # Coluna C
IDX_COL_ENTRADA_FINDE = 3     # Coluna D
IDX_COL_SAIDA_FINDE = 4       # Coluna E
IDX_LINHA_INICIO_COLAB = 6    # Linha 7
IDX_LINHA_DIA_MES = 5         # Linha 6
IDX_COL_INICIO_DIAS = 5       # Coluna F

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


def _formatar_horario(valor) -> str:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    if isinstance(valor, (datetime, pd.Timestamp)):
        return valor.strftime("%H:%M")
    if isinstance(valor, time):
        return valor.strftime("%H:%M")
    txt = str(valor).strip()
    if not txt or txt.lower() in ("nan", "nat", "none"):
        return ""
    return txt


def _mesclar_horarios(h1: str, h2: str) -> str:
    if h1 and h2:
        return f"{h1} / {h2}"
    return h1 or h2 or ""


def estilo_legenda_app(valor: str) -> str:
    """
    Define a cor diretamente no app (sem puxar do Google Sheets):
    - 'T' -> Verde
    - 'FÉRIAS' / 'FERIAS' -> Laranja
    - 'DSR' -> Azul
    - Demais legendas preenchidas -> Vermelho
    """
    val = (valor or "").strip().upper()
    if not val:
        return "text-align: center;"

    if val == "T":
        return "background-color: #d1fae5; color: #065f46; font-weight: 700; text-align: center;"
    if val in ("FÉRIAS", "FERIAS"):
        return "background-color: #ffedd5; color: #9a3412; font-weight: 700; text-align: center;"
    if val == "DSR":
        return "background-color: #dbeafe; color: #1e40af; font-weight: 700; text-align: center;"
    return "background-color: #fee2e2; color: #991b1b; font-weight: 700; text-align: center;"


@st.cache_data(ttl=3600)
def carregar_dados_planilha(url: str):
    """
    Atualiza automaticamente a cada 1 hora (ttl=3600).
    Carrega apenas abas cujo nome é exatamente um mês (Janeiro a Dezembro).
    """
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()

    excel_file = pd.ExcelFile(io.BytesIO(resp.content), engine="openpyxl")

    abas_meses = {}
    for nome_aba in excel_file.sheet_names:
        chave = nome_aba.strip().lower()
        if chave not in MAPA_MES_LOWER:
            continue

        mes_num, nome_mes = MAPA_MES_LOWER[chave]
        abas_meses[nome_mes] = {
            "mes_num": mes_num,
            "df_raw": excel_file.parse(nome_aba, header=None),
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


def montar_grade(df_raw: pd.DataFrame, ano: int, mes: int):
    if df_raw.shape[0] <= IDX_LINHA_INICIO_COLAB or df_raw.shape[1] <= IDX_COL_INICIO_DIAS:
        return pd.DataFrame(), {}, {}

    colaboradores = []
    horarios_por_colab = {}

    for r_idx in range(IDX_LINHA_INICIO_COLAB, df_raw.shape[0]):
        v = df_raw.iloc[r_idx, IDX_COL_COLABORADOR]
        if pd.notna(v):
            nome = str(v).strip()
            if nome:
                entrada = _formatar_horario(df_raw.iloc[r_idx, IDX_COL_ENTRADA]) if df_raw.shape[1] > IDX_COL_ENTRADA else ""
                saida = _formatar_horario(df_raw.iloc[r_idx, IDX_COL_SAIDA]) if df_raw.shape[1] > IDX_COL_SAIDA else ""
                entrada_finde = _formatar_horario(df_raw.iloc[r_idx, IDX_COL_ENTRADA_FINDE]) if df_raw.shape[1] > IDX_COL_ENTRADA_FINDE else ""
                saida_finde = _formatar_horario(df_raw.iloc[r_idx, IDX_COL_SAIDA_FINDE]) if df_raw.shape[1] > IDX_COL_SAIDA_FINDE else ""

                mescla_semana = _mesclar_horarios(entrada, saida)
                mescla_finde = _mesclar_horarios(entrada_finde, saida_finde)

                colaboradores.append((r_idx, nome))
                horarios_por_colab[nome] = (mescla_semana, mescla_finde)

    if not colaboradores:
        return pd.DataFrame(), {}, {}

    mapa_semanas = calcular_semanas_do_mes(ano, mes)
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    registros = []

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
            mescla_semana, mescla_finde = horarios_por_colab.get(colab, ("", ""))

            registros.append({
                "Colaborador": colab,
                "Entrada e Saída": mescla_semana,
                "Entra e Saída Finde": mescla_finde,
                "Data": data_atual,
                "Dia do Mês": dia_num,
                "Dia da Semana": dia_semana_rotulo,
                "Semana": semana_rotulo,
                "Escala": valor,
            })

    return pd.DataFrame(registros), mapa_semanas, horarios_por_colab


def renderizar_tabela_responsiva(colaboradores, horarios_por_colab, datas_ordenadas, mapa_valores) -> str:
    cabecalhos = [
        '<th class="col-nome">Colaborador</th>',
        '<th class="col-hora" title="Entrada e Saída">Entrada e Saída</th>',
        '<th class="col-hora" title="Entra e Saída Finde">Entra e Saída Finde</th>',
    ]
    for d in datas_ordenadas:
        dia_sem = DIAS_SEMANA_CURTO[d.weekday()]
        cabecalhos.append(
            f'<th class="col-dia" title="{d.strftime("%d/%m/%Y")} - {DIAS_SEMANA_PT[d.weekday()]}">'
            f'<div>{dia_sem}</div><div>{d.day:02d}</div></th>'
        )

    linhas_html = []
    for colab in colaboradores:
        colab_esc = html.escape(colab)
        mescla_semana, mescla_finde = horarios_por_colab.get(colab, ("", ""))
        semana_esc = html.escape(mescla_semana)
        finde_esc = html.escape(mescla_finde)

        celulas = [
            f'<td class="col-nome" title="{colab_esc}">{colab_esc}</td>',
            f'<td class="col-hora" title="Entrada e Saída: {semana_esc}">{semana_esc}</td>',
            f'<td class="col-hora" title="Entra e Saída Finde: {finde_esc}">{finde_esc}</td>',
        ]
        for d in datas_ordenadas:
            val = str(mapa_valores.get((colab, d), "")).strip()
            val_esc = html.escape(val)
            estilo = estilo_legenda_app(val)
            celulas.append(
                f'<td class="col-dia" style="{estilo}" title="{colab_esc} | {d.strftime("%d/%m")}: {val_esc}">{val_esc}</td>'
            )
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
            padding-top: 3.2rem;
            max-width: 100%;
        }
        div[data-testid="stWidgetLabel"] p {
            font-size: 0.85rem !important;
            font-weight: 700 !important;
            color: #0f172a !important;
            margin-bottom: 4px !important;
        }
        .mes-destaque {
            padding: 12px 18px;
            border-radius: 10px;
            background: linear-gradient(90deg, #eff6ff 0%, #f0fdf4 100%);
            border-left: 6px solid #2563eb;
            margin-top: 8px;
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
            width: clamp(92px, 10.5vw, 155px);
            text-align: left;
            padding: 5px 6px;
            font-weight: 700;
            font-size: clamp(9px, 0.75vw, 13px);
            color: #0f172a;
            background-color: #ffffff;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            border: 1px solid #e2e8f0;
        }
        .escala-table th.col-hora,
        .escala-table td.col-hora {
            width: clamp(64px, 6.2vw, 96px);
            text-align: center;
            padding: 5px 3px;
            font-weight: 600;
            font-size: clamp(8px, 0.66vw, 11px);
            color: #1e293b;
            background-color: #f8fafc;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            border: 1px solid #e2e8f0;
        }
        .escala-table thead th.col-nome,
        .escala-table thead th.col-hora {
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
        .escala-table tbody tr:hover td.col-nome,
        .escala-table tbody tr:hover td.col-hora {
            background-color: #f1f5f9;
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

# Barra de filtros em linha única com rótulos sempre visíveis
f_mes, f_pessoa, f_diasem, f_diames, f_semana = st.columns([1.2, 1.5, 1.4, 1.2, 1.6])

with f_mes:
    mes_selecionado = st.selectbox("Mês", options=meses_disponiveis, index=indice_mes_padrao)

dados_aba = abas_meses[mes_selecionado]
mes_num = dados_aba["mes_num"]

df_base, mapa_semanas, horarios_por_colab = montar_grade(dados_aba["df_raw"], ano_atual, mes_num)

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
    pessoas_sel = st.multiselect("Pessoa", options=pessoas_opcoes, default=[], placeholder="Selecione pessoa(s)")
with f_diasem:
    dias_semana_sel = st.multiselect("Dia da Semana", options=dias_semana_opcoes, default=[], placeholder="Selecione dia(s) da semana")
with f_diames:
    dias_mes_sel = st.multiselect("Dia do Mês", options=dias_mes_opcoes, default=[], placeholder="Selecione dia(s) do mês")
with f_semana:
    semanas_sel = st.multiselect("Semana", options=semanas_opcoes, default=semana_default, placeholder="Selecione semana(s)")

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
        colaboradores_filtrados, horarios_por_colab, datas_ordenadas, mapa_valores
    )
    st.markdown(tabela_html, unsafe_allow_html=True)

with st.expander("Legenda das siglas"):
    cols_leg = st.columns(3)
    itens_leg = list(LEGENDAS.items())
    for idx, (sigla, desc) in enumerate(itens_leg):
        with cols_leg[idx % 3]:
            st.markdown(f"**{sigla}** = {desc}")
