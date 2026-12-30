from datetime import date, datetime, time, timedelta
import calendar
import hashlib
import hmac
import html
import io
import json
from pathlib import Path
import re
import secrets
import unicodedata
import pandas as pd
import requests
import streamlit as st

st.set_page_config(page_title="Escalas & Ocupação Guichês", layout="wide")

# ==============================================================================
# CONFIGURAÇÕES GERAIS
# ==============================================================================
SHEET_ID = "14bcU4m3Dn9xCuaF8_PFG4bXopnISSb7wtrZpjEA30L0"
XLSX_EXPORT_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=xlsx"

# Credenciais provisórias de administrador (recomendado mover para st.secrets em produção)
ADMIN_LOGIN = "adm"
ADMIN_SENHA = "UDI2027"

# Armazenamento local das senhas (fallback quando não há Service Account configurada)
ARQUIVO_SENHAS = Path("senhas_usuarios.json")
PREFIXO_HASH = "pbkdf2_sha256$"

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

MAPA_DIA_SEM_PLANILHA = {
    "seg": 0,
    "ter": 1,
    "qua": 2,
    "qui": 3,
    "sex": 4,
    "sab": 5,
    "dom": 6,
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

# Eixo de 24 horas igual à aba Contagem Box: 05:00 até 04:00 (madrugada do dia seguinte)
HORAS_EIXO = [(h, h * 60, f"{h % 24:02d}:00") for h in range(5, 29)]
ROTULOS_HORAS_EIXO = [x[2] for x in HORAS_EIXO]
MAPA_ROTULO_PARA_MIN = {x[2]: x[1] for x in HORAS_EIXO}


# ==============================================================================
# UTILITÁRIOS DE TEXTO, DATA E HORÁRIO
# ==============================================================================
def _normalizar_texto(texto) -> str:
    if texto is None or (isinstance(texto, float) and pd.isna(texto)):
        return ""
    s = str(texto).strip().lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"\s+", " ", s)
    return s


def _normalizar_nome_colab(texto) -> str:
    s = _normalizar_texto(texto)
    s = re.sub(r"\s*\|\s*", "|", s)
    s = re.sub(r"\s*\(\s*", "(", s)
    s = re.sub(r"\s*\)\s*", ")", s)
    return s


def _normalizar_matricula(valor) -> str:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    if isinstance(valor, int):
        return str(valor).strip()
    if isinstance(valor, float):
        return str(int(valor)) if valor.is_integer() else str(valor).strip()
    txt = str(valor).strip()
    if re.fullmatch(r"\d+\.0+", txt):
        txt = txt.split(".")[0]
    return txt.lower()


def _comparar_seguro(valor: str, esperado: str) -> bool:
    return hmac.compare_digest(valor.encode("utf-8"), esperado.encode("utf-8"))


def _converter_para_int_dia(valor) -> int | None:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    if isinstance(valor, (datetime, date, pd.Timestamp)):
        return valor.day
    txt = str(valor).strip()
    if not txt:
        return None
    try:
        num = float(txt.replace(",", "."))
        if num.is_integer():
            return int(num)
    except ValueError:
        return None
    return None


def _formatar_horario(valor) -> str:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    if isinstance(valor, (datetime, pd.Timestamp, time)):
        return valor.strftime("%H:%M")
    if isinstance(valor, (int, float)):
        vf = float(valor)
        if 0.0 <= vf < 1.0:
            tot = int(round(vf * 1440)) % 1440
            return f"{tot // 60:02d}:{tot % 60:02d}"
    txt = str(valor).strip()
    if not txt or txt.lower() in ("nan", "nat", "none"):
        return ""
    m = re.fullmatch(r"(\d{1,2}):(\d{2})(?::\d{2})?", txt)
    if m:
        return f"{int(m.group(1)):02d}:{int(m.group(2)):02d}"
    return txt


def _mesclar_horarios(h1: str, h2: str) -> str:
    if h1 and h2:
        return f"{h1} / {h2}"
    return h1 or h2 or ""


def _parse_hora_para_minutos(valor) -> int | None:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    if isinstance(valor, (datetime, pd.Timestamp, time)):
        return valor.hour * 60 + valor.minute
    if isinstance(valor, (int, float)):
        vf = float(valor)
        if 0.0 <= vf < 1.0:
            return int(round(vf * 1440)) % 1440
        if 0 <= vf <= 24 and vf.is_integer():
            return int(vf) * 60
        return None
    txt = str(valor).strip()
    if not txt or txt.lower() in ("nan", "nat", "none"):
        return None
    m = re.fullmatch(r"(\d{1,2})\s*[:hH]\s*(\d{2})(?::\d{2})?", txt)
    if m:
        hh, mm = int(m.group(1)), int(m.group(2))
        if 0 <= hh <= 24 and 0 <= mm <= 59:
            return hh * 60 + mm
    m2 = re.fullmatch(r"(\d{1,2})\s*[hH]", txt)
    if m2:
        hh = int(m2.group(1))
        if 0 <= hh <= 24:
            return hh * 60
    return None


def _intervalo_no_eixo(entrada_str: str, saida_str: str) -> tuple[int, int] | None:
    """
    Converte Entrada e Saída para o eixo contínuo 05:00 (300) .. 04:00 do dia seguinte (1680).
    Ex.: 17:06 - 02:00 -> (1026, 1560).
    """
    ent = _parse_hora_para_minutos(entrada_str)
    sai = _parse_hora_para_minutos(saida_str)
    if ent is None or sai is None:
        return None

    if ent < 5 * 60 and sai <= 5 * 60:
        ent += 1440
        sai += 1440
    elif sai < ent:
        sai += 1440
    elif sai == 0 and ent > 0:
        sai = 1440

    return ent, sai


def _trabalha_na_hora(ent_min: int, sai_min: int, hora_min: int) -> bool:
    """Regra idêntica à aba Escala Dia: hora_coluna >= Entrada e hora_coluna <= Saída."""
    return ent_min <= hora_min <= sai_min


def _formatar_num_pt(valor: float) -> str:
    if abs(valor - round(valor)) < 1e-6:
        return str(int(round(valor)))
    return f"{valor:.1f}".replace(".", ",")


# ==============================================================================
# SEGURANÇA, HASH E PERSISTÊNCIA DE SENHAS
# ==============================================================================
def _gerar_hash_senha(senha: str) -> str:
    salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), salt.encode("utf-8"), 150_000)
    return f"{PREFIXO_HASH}{salt}${dk.hex()}"


def _verificar_hash_senha(senha: str, hash_salvo: str) -> bool:
    if not hash_salvo or not hash_salvo.startswith(PREFIXO_HASH):
        return False
    corpo = hash_salvo[len(PREFIXO_HASH):]
    partes = corpo.split("$", 1)
    if len(partes) != 2:
        return False
    salt, hex_esperado = partes
    dk = hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), salt.encode("utf-8"), 150_000)
    return hmac.compare_digest(dk.hex(), hex_esperado)


def _carregar_senhas_locais() -> dict[str, dict]:
    if not ARQUIVO_SENHAS.exists():
        return {}
    try:
        dados = json.loads(ARQUIVO_SENHAS.read_text(encoding="utf-8"))
        return dados if isinstance(dados, dict) else {}
    except Exception:
        return {}


def _salvar_senhas_locais(dados: dict[str, dict]) -> None:
    ARQUIVO_SENHAS.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")


def _conectar_aba_login_gspread():
    try:
        if "gcp_service_account" not in st.secrets:
            return None
        import gspread

        cred = dict(st.secrets["gcp_service_account"])
        client = gspread.service_account_from_dict(cred)
        sh = client.open_by_key(SHEET_ID)
        for ws in sh.worksheets():
            if _normalizar_texto(ws.title) == "login":
                return ws
    except Exception:
        return None
    return None


def _carregar_senhas_combinadas(senhas_planilha: dict[str, str]) -> dict[str, str]:
    locais = _carregar_senhas_locais()
    combinado: dict[str, str] = {}
    for mat_k, info in locais.items():
        if isinstance(info, dict) and str(info.get("hash", "")).startswith(PREFIXO_HASH):
            combinado[mat_k] = info["hash"]
    for mat_k, h in senhas_planilha.items():
        if str(h).startswith(PREFIXO_HASH):
            combinado[mat_k] = h
    return combinado


def _persistir_senha_usuario(matricula_norm: str, nome: str, senha_hash: str) -> tuple[bool, str]:
    locais = _carregar_senhas_locais()
    locais[matricula_norm] = {
        "nome": nome,
        "hash": senha_hash,
        "atualizado_em": datetime.now().isoformat(timespec="seconds"),
    }
    _salvar_senhas_locais(locais)

    ws = _conectar_aba_login_gspread()
    if ws is not None:
        try:
            col_b = ws.col_values(2)
            for idx_1based, val in enumerate(col_b, start=1):
                if _normalizar_matricula(val) == matricula_norm:
                    ws.update_cell(idx_1based, 3, senha_hash)
                    carregar_aba_login.clear()
                    return True, "Senha salva permanentemente na aba Login."
        except Exception:
            pass

    return False, "Senha salva localmente com segurança."


def _resetar_senha_usuario(matricula_norm: str) -> tuple[bool, str]:
    locais = _carregar_senhas_locais()
    if matricula_norm in locais:
        del locais[matricula_norm]
        _salvar_senhas_locais(locais)

    ws = _conectar_aba_login_gspread()
    if ws is not None:
        try:
            col_b = ws.col_values(2)
            for idx_1based, val in enumerate(col_b, start=1):
                if _normalizar_matricula(val) == matricula_norm:
                    ws.update_cell(idx_1based, 3, "")
                    carregar_aba_login.clear()
                    return True, "Senha redefinida na aba Login e no cache local."
        except Exception:
            pass

    return False, "Senha redefinida no armazenamento local."


# ==============================================================================
# LEITURA DAS ABAS DO GOOGLE SHEETS (cache curto de 2 min)
# ==============================================================================
@st.cache_data(ttl=120)
def _baixar_xlsx_bytes(url: str) -> bytes:
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    return resp.content


def _encontrar_nome_aba(sheet_names: list[str], alvos_normalizados: list[str]) -> str | None:
    mapa = {_normalizar_texto(n): n for n in sheet_names}
    for alvo in alvos_normalizados:
        if alvo in mapa:
            return mapa[alvo]
    for alvo in alvos_normalizados:
        for norm, orig in mapa.items():
            if alvo in norm:
                return orig
    return None


@st.cache_data(ttl=120)
def carregar_dados_planilha_meses(url: str) -> dict:
    """Atualiza automaticamente a cada 2 minutos (ttl=120). Lê abas exatas Janeiro..Dezembro."""
    excel_file = pd.ExcelFile(io.BytesIO(_baixar_xlsx_bytes(url)), engine="openpyxl")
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


@st.cache_data(ttl=120)
def carregar_aba_login(url: str) -> dict:
    """
    Lê a aba 'Login' (Coluna A = Colaborador, Coluna B = Matrícula, Coluna C = Hash opcional).
    """
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    excel_file = pd.ExcelFile(io.BytesIO(resp.content), engine="openpyxl")
    nome_aba = _encontrar_nome_aba(excel_file.sheet_names, ["login", "logins", "acesso"])
    if not nome_aba:
        return {"aba_encontrada": False, "usuarios": {}, "senhas_planilha": {}, "sem_matricula": []}

    df_login = excel_file.parse(nome_aba, header=None, dtype=str)
    usuarios = {}
    senhas_planilha = {}
    sem_matricula = []

    for r_idx in range(len(df_login)):
        raw_nome = df_login.iloc[r_idx, 0] if df_login.shape[1] > 0 else None
        raw_mat = df_login.iloc[r_idx, 1] if df_login.shape[1] > 1 else None
        raw_hash = df_login.iloc[r_idx, 2] if df_login.shape[1] > 2 else None

        nome = "" if pd.isna(raw_nome) else str(raw_nome).strip()
        mat_raw = "" if pd.isna(raw_mat) else str(raw_mat).strip()
        if re.fullmatch(r"\d+\.0+", mat_raw):
            mat_raw = mat_raw.split(".")[0]
        mat_norm = _normalizar_matricula(mat_raw)
        h_val = "" if pd.isna(raw_hash) else str(raw_hash).strip()

        if not nome and not mat_norm:
            continue

        if r_idx == 0:
            n_norm = _normalizar_texto(nome)
            m_norm = _normalizar_texto(mat_raw)
            if any(p in m_norm for p in ("matr", "login", "id", "cod", "numero")) or any(
                p in n_norm for p in ("nome", "colab", "funcionar", "usuario")
            ):
                continue

        if not mat_norm:
            if nome and "vaga aberta" not in _normalizar_texto(nome):
                sem_matricula.append(nome)
            continue

        usuarios[mat_norm] = {
            "nome": nome,
            "matricula_exib": mat_raw,
        }
        if h_val.startswith(PREFIXO_HASH):
            senhas_planilha[mat_norm] = h_val

    return {
        "aba_encontrada": True,
        "usuarios": usuarios,
        "senhas_planilha": senhas_planilha,
        "sem_matricula": sem_matricula,
    }


@st.cache_data(ttl=120)
def carregar_abas_guiches(url: str) -> dict:
    excel_file = pd.ExcelFile(io.BytesIO(_baixar_xlsx_bytes(url)), engine="openpyxl")
    aba_cb = _encontrar_nome_aba(excel_file.sheet_names, ["contagem box", "contagem de box", "contagembox"])
    aba_ed = _encontrar_nome_aba(excel_file.sheet_names, ["escala dia", "escala do dia", "escaladia"])
    return {
        "aba_contagem_box": aba_cb,
        "df_contagem_box": excel_file.parse(aba_cb, header=None) if aba_cb else None,
        "aba_escala_dia": aba_ed,
        "df_escala_dia": excel_file.parse(aba_ed, header=None) if aba_ed else None,
    }


# ==============================================================================
# PARSERS EXATOS PARA "Escala Recepção 2027 5x2"
# ==============================================================================
def _detectar_estrutura_aba_mes(df_raw: pd.DataFrame, mes_num: int) -> dict | None:
    header_idx = None
    col_colab = None

    for r_idx in range(min(15, df_raw.shape[0])):
        for c_idx in range(min(5, df_raw.shape[1])):
            val = _normalizar_texto(df_raw.iloc[r_idx, c_idx])
            if val in ("colaborador", "nome", "funcionario"):
                header_idx = r_idx
                col_colab = c_idx
                break
        if header_idx is not None:
            break

    if header_idx is None:
        return None

    col_ent = col_sai = col_ent_f = col_sai_f = col_turno = col_local = None
    colunas_dias = []  # lista de (col_idx, dia_num)

    for c_idx in range(df_raw.shape[1]):
        h_raw = df_raw.iloc[header_idx, c_idx]
        h_norm = _normalizar_texto(h_raw)

        if c_idx != col_colab:
            if h_norm == "entrada":
                col_ent = c_idx
                continue
            if h_norm in ("saida", "saída", "saída ", "saida "):
                col_sai = c_idx
                continue
            if "entrada" in h_norm and ("finde" in h_norm or "fds" in h_norm or "fim" in h_norm):
                col_ent_f = c_idx
                continue
            if ("saida" in h_norm or "saída" in h_norm) and ("finde" in h_norm or "fds" in h_norm or "fim" in h_norm):
                col_sai_f = c_idx
                continue
            if h_norm == "turno":
                col_turno = c_idx
                continue
            if h_norm in ("local", "setor"):
                col_local = c_idx
                continue

        dia_num = _converter_para_int_dia(h_raw)
        if dia_num is not None and 1 <= dia_num <= 31:
            colunas_dias.append((c_idx, dia_num))
        elif colunas_dias and h_norm:
            # Para antes de "DSR 5X2" / "Sáb / Dom"
            break

    # Detecta o ano exato comparando a linha de dias da semana (ex.: Sáb, Dom, Seg...) acima do cabeçalho
    melhor_ano = 2027
    melhor_score = -1
    if header_idx > 0 and colunas_dias:
        linha_sem = header_idx - 1
        for ano_cand in (2026, 2027, 2028, 2029, 2030):
            ultimo_d = calendar.monthrange(ano_cand, mes_num)[1]
            score = 0
            for c_idx, dia_num in colunas_dias:
                if dia_num > ultimo_d:
                    continue
                rot = _normalizar_texto(df_raw.iloc[linha_sem, c_idx])
                if rot in MAPA_DIA_SEM_PLANILHA:
                    if date(ano_cand, mes_num, dia_num).weekday() == MAPA_DIA_SEM_PLANILHA[rot]:
                        score += 1
            if score > melhor_score:
                melhor_score = score
                melhor_ano = ano_cand

    return {
        "header_idx": header_idx,
        "col_colab": col_colab,
        "col_ent": col_ent,
        "col_sai": col_sai,
        "col_ent_f": col_ent_f,
        "col_sai_f": col_sai_f,
        "col_turno": col_turno,
        "col_local": col_local,
        "colunas_dias": colunas_dias,
        "ano": melhor_ano,
    }


def _parse_contagem_box(df_cb: pd.DataFrame | None) -> dict:
    """
    Lê da aba Contagem Box:
      - Capacidade de boxes por Local (ex.: Recepção Geral: 12, Bloco B: 4, ...)
      - Parâmetros default (Mês, Dia, Turno, Intervalo de hora, Hora)
    """
    resultado = {
        "capacidades": {},  # {local_limpo: qtd_box}
        "mes_default": None,
        "dia_default": None,
        "turno_default": None,
        "hora_ini_default": "13:00",
        "hora_fim_default": "16:00",
        "hora_unica_default": "15:00",
        "df_limpo": None,
    }
    if df_cb is None or df_cb.empty:
        return resultado

    resultado["df_limpo"] = df_cb.dropna(how="all").dropna(axis=1, how="all").copy()

    # Lê parâmetros de filtro salvos na aba
    for r_idx in range(df_cb.shape[0]):
        c0 = _normalizar_texto(df_cb.iloc[r_idx, 0]) if df_cb.shape[1] > 0 else ""
        if c0.startswith("mes:"):
            if df_cb.shape[1] > 1 and pd.notna(df_cb.iloc[r_idx, 1]):
                resultado["mes_default"] = str(df_cb.iloc[r_idx, 1]).strip()
            if df_cb.shape[1] > 3:
                d_int = _converter_para_int_dia(df_cb.iloc[r_idx, 3])
                if d_int:
                    resultado["dia_default"] = d_int
        elif c0.startswith("por turno:"):
            if df_cb.shape[1] > 1 and pd.notna(df_cb.iloc[r_idx, 1]):
                resultado["turno_default"] = str(df_cb.iloc[r_idx, 1]).strip()
        elif c0.startswith("por intervalo de hora:"):
            if df_cb.shape[1] > 1:
                h1 = _formatar_horario(df_cb.iloc[r_idx, 1])
                if h1 in MAPA_ROTULO_PARA_MIN:
                    resultado["hora_ini_default"] = h1
            if df_cb.shape[1] > 2:
                h2 = _formatar_horario(df_cb.iloc[r_idx, 2])
                if h2 in MAPA_ROTULO_PARA_MIN:
                    resultado["hora_fim_default"] = h2
        elif c0.startswith("por hora:"):
            if df_cb.shape[1] > 1:
                hu = _formatar_horario(df_cb.iloc[r_idx, 1])
                if hu in MAPA_ROTULO_PARA_MIN:
                    resultado["hora_unica_default"] = hu

    # Lê a tabela Local | Qtd Box
    for r_idx in range(df_cb.shape[0]):
        c0 = _normalizar_texto(df_cb.iloc[r_idx, 0]) if df_cb.shape[1] > 0 else ""
        c1 = _normalizar_texto(df_cb.iloc[r_idx, 1]) if df_cb.shape[1] > 1 else ""
        if c0 == "local" and "qtd box" in c1:
            for rr in range(r_idx + 1, df_cb.shape[0]):
                loc_raw = df_cb.iloc[rr, 0] if df_cb.shape[1] > 0 else None
                qtd_raw = df_cb.iloc[rr, 1] if df_cb.shape[1] > 1 else None
                loc = "" if pd.isna(loc_raw) else str(loc_raw).strip()
                if not loc:
                    break
                ln = _normalizar_texto(loc)
                if ln.startswith("por ") or ln.startswith("total") or ln == "local":
                    break
                try:
                    qtd = int(float(str(qtd_raw).strip().replace(",", ".")))
                    if qtd >= 0:
                        resultado["capacidades"][loc] = qtd
                except (ValueError, TypeError):
                    break
            break

    return resultado


# ==============================================================================
# ESTILO GLOBAL (GUICHÊ OCUPADO = VERDE | SEM NINGUÉM = VERMELHO)
# ==============================================================================
st.markdown(
    """
    <style>
        .block-container {
            padding-left: 1.2rem;
            padding-right: 1.2rem;
            padding-top: 3.0rem;
            max-width: 100%;
        }
        div[data-testid="stWidgetLabel"] p {
            font-size: 0.85rem !important;
            font-weight: 700 !important;
            color: #0f172a !important;
            margin-bottom: 4px !important;
        }
        .home-hero {
            text-align: center;
            padding: 26px 18px 18px 18px;
            border-radius: 16px;
            background: linear-gradient(135deg, #eff6ff 0%, #f0fdf4 100%);
            border: 1px solid #dbeafe;
            margin-bottom: 24px;
        }
        .home-hero h1 {
            margin: 0 0 6px 0;
            color: #0f172a;
            font-size: clamp(1.6rem, 2.5vw, 2.2rem);
        }
        .home-hero p {
            margin: 0;
            color: #475569;
            font-size: 1rem;
        }
        .menu-card {
            padding: 24px 20px 18px 20px;
            border-radius: 14px;
            border: 1px solid #cbd5e1;
            background: #ffffff;
            box-shadow: 0 4px 12px rgba(15, 23, 42, 0.05);
            margin-bottom: 10px;
            min-height: 150px;
        }
        .menu-card h3 {
            margin: 0 0 8px 0;
            color: #0f172a;
            font-size: 1.35rem;
        }
        .menu-card p {
            margin: 0;
            color: #475569;
            font-size: 0.95rem;
            line-height: 1.45;
        }
        .mes-destaque {
            padding: 12px 18px;
            border-radius: 10px;
            background: linear-gradient(90deg, #eff6ff 0%, #f0fdf4 100%);
            border-left: 6px solid #2563eb;
            margin-top: 8px;
            margin-bottom: 12px;
            font-size: 1.2rem;
            font-weight: 700;
            color: #0f172a;
        }
        .subinfo-linha {
            font-size: 0.88rem;
            color: #475569;
            margin-bottom: 10px;
        }
        .user-pill {
            display: inline-block;
            padding: 6px 12px;
            border-radius: 999px;
            background: #e0f2fe;
            color: #075985;
            font-weight: 700;
            font-size: 0.85rem;
        }
        .admin-pill {
            display: inline-block;
            padding: 6px 12px;
            border-radius: 999px;
            background: #ede9fe;
            color: #5b21b6;
            font-weight: 700;
            font-size: 0.85rem;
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
            width: clamp(104px, 11.5vw, 168px);
            text-align: left;
            padding: 4px 6px;
            font-weight: 700;
            font-size: clamp(9px, 0.74vw, 12.5px);
            color: #0f172a;
            background-color: #ffffff;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            border: 1px solid #e2e8f0;
        }
        .colab-sub {
            font-size: 0.65rem;
            font-weight: 500;
            color: #64748b;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }
        .escala-table th.col-hora,
        .escala-table td.col-hora {
            width: clamp(64px, 6.2vw, 94px);
            text-align: center;
            padding: 4px 2px;
            font-weight: 600;
            font-size: clamp(8px, 0.65vw, 11px);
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
            padding: 4px 1px;
            text-align: center;
            font-size: clamp(7.5px, 0.66vw, 11.5px);
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }
        .escala-table tbody tr:hover td.col-nome,
        .escala-table tbody tr:hover td.col-hora {
            background-color: #f1f5f9;
        }
        /* KPIs & Visual de Guichês / Boxes (apenas VERDE = ocupado, VERMELHO = sem ninguém) */
        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
            gap: 12px;
            margin: 10px 0 18px 0;
        }
        .kpi-card {
            border-radius: 12px;
            padding: 13px 15px;
            border: 1px solid #e2e8f0;
            background: #ffffff;
            text-align: center;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        }
        .kpi-val {
            font-size: 1.7rem;
            font-weight: 800;
            color: #0f172a;
            line-height: 1.1;
        }
        .kpi-lbl {
            font-size: 0.76rem;
            font-weight: 700;
            color: #64748b;
            margin-top: 4px;
            text-transform: uppercase;
            letter-spacing: 0.03em;
        }
        .setor-panel {
            border: 1px solid #cbd5e1;
            border-radius: 14px;
            padding: 14px 16px;
            background: #ffffff;
            margin-bottom: 16px;
            box-shadow: 0 3px 10px rgba(15, 23, 42, 0.04);
        }
        .setor-header {
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 8px;
            margin-bottom: 12px;
            padding-bottom: 8px;
            border-bottom: 1px solid #e2e8f0;
        }
        .setor-title {
            font-size: 1.1rem;
            font-weight: 800;
            color: #0f172a;
        }
        .setor-stats {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            align-items: center;
        }
        .stat-chip {
            padding: 4px 10px;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 700;
        }
        .chip-neutro { background: #f1f5f9; color: #334155; }
        .chip-ocupado { background: #d1fae5; color: #065f46; }
        .chip-livre { background: #fee2e2; color: #991b1b; }
        .box-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(145px, 1fr));
            gap: 10px;
        }
        .box-tile {
            border-radius: 10px;
            padding: 9px 10px;
            border: 1.5px solid #cbd5e1;
            min-height: 76px;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
        }
        .box-tile.ocupado {
            background: #ecfdf5;
            border-color: #10b981;
        }
        .box-tile.ocupado.excesso-borda {
            border: 2px dashed #059669;
        }
        .box-tile.livre {
            background: #fef2f2;
            border-color: #ef4444;
        }
        .box-num {
            font-size: 0.72rem;
            font-weight: 800;
            text-transform: uppercase;
            letter-spacing: 0.03em;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        .box-tile.ocupado .box-num { color: #065f46; }
        .box-tile.livre .box-num { color: #991b1b; }
        .box-colab {
            font-size: 0.82rem;
            font-weight: 700;
            color: #0f172a;
            margin-top: 4px;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }
        .box-tile.ocupado .box-colab { color: #064e3b; }
        .box-tile.livre .box-colab { color: #991b1b; }
        .box-hora {
            font-size: 0.7rem;
            color: #334155;
            margin-top: 2px;
        }
        .heat-wrap {
            width: 100%;
            overflow-x: auto;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            background: #ffffff;
            margin-top: 8px;
        }
        .heat-table {
            width: 100%;
            border-collapse: collapse;
            table-layout: fixed;
            font-size: 0.71rem;
            min-width: 900px;
        }
        .heat-table th, .heat-table td {
            border: 1px solid #e2e8f0;
            text-align: center;
            padding: 5px 1px;
        }
        .heat-table th {
            background: #f1f5f9;
            color: #0f172a;
            font-weight: 700;
        }
        .heat-table th.h-nome, .heat-table td.h-nome {
            width: 145px;
            text-align: left;
            padding: 5px 8px;
            font-weight: 700;
            color: #0f172a;
            background: #ffffff;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }
        .heat-table th.h-sel {
            background: #e2e8f0;
            color: #0f172a;
        }
        .hc-ocupado { background: #d1fae5; color: #065f46; font-weight: 800; }
        .hc-livre { background: #fee2e2; color: #991b1b; font-weight: 700; }
        .hc-sel { box-shadow: inset 0 0 0 2px #0f172a; }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# LÓGICA DO MÓDULO ESCALAS
# ==============================================================================
def estilo_legenda_app(valor: str) -> str:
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


def calcular_semanas_do_mes(ano: int, mes: int) -> dict[date, str]:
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


def montar_grade(df_raw: pd.DataFrame, mes: int):
    est = _detectar_estrutura_aba_mes(df_raw, mes)
    if est is None:
        return pd.DataFrame(), {}, {}, 2027

    ano = est["ano"]
    header_idx = est["header_idx"]
    col_colab = est["col_colab"]
    col_ent = est["col_ent"]
    col_sai = est["col_sai"]
    col_ent_f = est["col_ent_f"]
    col_sai_f = est["col_sai_f"]
    col_turno = est["col_turno"]
    col_local = est["col_local"]
    colunas_dias = est["colunas_dias"]

    colaboradores = []
    meta_colab = {}

    for r_idx in range(header_idx + 1, df_raw.shape[0]):
        v = df_raw.iloc[r_idx, col_colab]
        if pd.isna(v):
            continue
        nome = str(v).strip()
        if not nome:
            continue
        n_norm = _normalizar_texto(nome)
        if n_norm.startswith("total") or n_norm.startswith("nº") or n_norm.startswith("legenda"):
            continue

        ent = _formatar_horario(df_raw.iloc[r_idx, col_ent]) if col_ent is not None else ""
        sai = _formatar_horario(df_raw.iloc[r_idx, col_sai]) if col_sai is not None else ""
        ent_f = _formatar_horario(df_raw.iloc[r_idx, col_ent_f]) if col_ent_f is not None else ""
        sai_f = _formatar_horario(df_raw.iloc[r_idx, col_sai_f]) if col_sai_f is not None else ""
        turno = "" if (col_turno is None or pd.isna(df_raw.iloc[r_idx, col_turno])) else str(df_raw.iloc[r_idx, col_turno]).strip()
        local = "" if (col_local is None or pd.isna(df_raw.iloc[r_idx, col_local])) else str(df_raw.iloc[r_idx, col_local]).strip()

        colaboradores.append((r_idx, nome))
        meta_colab[nome] = {
            "entrada": ent,
            "saida": sai,
            "entrada_finde": ent_f,
            "saida_finde": sai_f,
            "horario_sem": _mesclar_horarios(ent, sai),
            "horario_finde": _mesclar_horarios(ent_f, sai_f),
            "turno": turno,
            "local": local,
        }

    if not colaboradores:
        return pd.DataFrame(), {}, {}, ano

    mapa_semanas = calcular_semanas_do_mes(ano, mes)
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    registros = []

    for c_idx, dia_num in colunas_dias:
        if not (1 <= dia_num <= ultimo_dia):
            continue
        data_atual = date(ano, mes, dia_num)
        semana_rotulo = mapa_semanas[data_atual]
        dia_semana_rotulo = DIAS_SEMANA_PT[data_atual.weekday()]

        for linha_idx, colab in colaboradores:
            v = df_raw.iloc[linha_idx, c_idx]
            valor = "" if pd.isna(v) else str(v).strip().upper()
            info = meta_colab[colab]
            registros.append({
                "Colaborador": colab,
                "Entrada": info["entrada"],
                "Saída": info["saida"],
                "Entrada Finde": info["entrada_finde"],
                "Saída Finde": info["saida_finde"],
                "Entrada e Saída": info["horario_sem"],
                "Entra e Saída Finde": info["horario_finde"],
                "Turno": info["turno"],
                "Local": info["local"],
                "Data": data_atual,
                "Dia do Mês": dia_num,
                "Dia da Semana": dia_semana_rotulo,
                "Semana": semana_rotulo,
                "Escala": valor,
            })

    return pd.DataFrame(registros), mapa_semanas, meta_colab, ano


def renderizar_tabela_responsiva(colaboradores, meta_colab, datas_ordenadas, mapa_valores) -> str:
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
        info = meta_colab.get(colab, {})
        semana_esc = html.escape(info.get("horario_sem", ""))
        finde_esc = html.escape(info.get("horario_finde", ""))
        loc_txt = info.get("local", "")
        tur_txt = info.get("turno", "")
        sub_txt = " · ".join([x for x in (loc_txt, tur_txt) if x])
        sub_html = f'<div class="colab-sub">{html.escape(sub_txt)}</div>' if sub_txt else ""
        tip_nome = html.escape(f"{colab} ({sub_txt})" if sub_txt else colab)

        celulas = [
            f'<td class="col-nome" title="{tip_nome}"><div>{colab_esc}</div>{sub_html}</td>',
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
        '<div class="escala-wrapper"><table class="escala-table">'
        f'<thead><tr>{"".join(cabecalhos)}</tr></thead>'
        f'<tbody>{"".join(linhas_html)}</tbody>'
        '</table></div>'
    )


# ==============================================================================
# ESTADO DE SESSÃO E NAVEGAÇÃO
# ==============================================================================
if "tela" not in st.session_state:
    st.session_state.tela = "inicio"
if "auth" not in st.session_state:
    st.session_state.auth = None
if "login_etapa" not in st.session_state:
    st.session_state.login_etapa = "matricula"
if "login_pendente" not in st.session_state:
    st.session_state.login_pendente = None


def _ir_para(tela: str):
    st.session_state.tela = tela
    if tela == "login_escala":
        st.session_state.login_etapa = "matricula"
        st.session_state.login_pendente = None
    st.rerun()


def _sair():
    st.session_state.auth = None
    st.session_state.login_etapa = "matricula"
    st.session_state.login_pendente = None
    st.session_state.tela = "inicio"
    st.rerun()


# ==============================================================================
# TELA 1: PRÉ-TELA INICIAL
# ==============================================================================
def render_tela_inicio():
    auth = st.session_state.auth
    if auth is not None:
        _, c_pill, c_sair = st.columns([3.5, 2.3, 1.0])
        with c_pill:
            if auth.get("role") == "admin":
                st.markdown('<span class="admin-pill">🛡️ Sessão ativa: Administrador</span>', unsafe_allow_html=True)
            else:
                st.markdown(f'<span class="user-pill">👤 Sessão ativa: {html.escape(auth["nome"])}</span>', unsafe_allow_html=True)
        with c_sair:
            if st.button("🚪 Sair", use_container_width=True, key="btn_sair_inicio"):
                _sair()

    st.markdown(
        '<div class="home-hero">'
        '<h1>Central de Escalas &amp; Guichês</h1>'
        '<p>Selecione abaixo o módulo que deseja acessar</p>'
        '</div>',
        unsafe_allow_html=True,
    )

    _, col_esq, col_dir, _ = st.columns([0.5, 2, 2, 0.5], gap="large")

    with col_esq:
        st.markdown(
            '<div class="menu-card">'
            '<h3>📅 Escala</h3>'
            '<p>Consulte sua escala mensal e semanal com horários de entrada e saída. '
            'Acesso protegido por matrícula e senha individual (ou login administrativo).</p>'
            '</div>',
            unsafe_allow_html=True,
        )
        if st.button("Acessar Escala", type="primary", use_container_width=True, key="btn_home_escala"):
            if st.session_state.auth is not None:
                _ir_para("escala")
            else:
                _ir_para("login_escala")

    with col_dir:
        st.markdown(
            '<div class="menu-card">'
            '<h3>🔒 Ocupação Guichês</h3>'
            '<p>Visualize cada guichê/box por setor com base nas capacidades da aba Contagem Box '
            'e na escala do dia. <strong>Acesso restrito ao administrador.</strong></p>'
            '</div>',
            unsafe_allow_html=True,
        )
        if st.button("Acessar Ocupação Guichês (Admin)", type="primary", use_container_width=True, key="btn_home_guiches"):
            if st.session_state.auth is not None and st.session_state.auth.get("role") == "admin":
                _ir_para("guiches")
            elif st.session_state.auth is not None:
                _ir_para("guiches")
            else:
                _ir_para("login_guiches")


# ==============================================================================
# TELA 2: LOGIN DA ESCALA
# ==============================================================================
def render_tela_login_escala():
    col_voltar, _ = st.columns([1.2, 5])
    with col_voltar:
        if st.button("⬅️ Voltar ao Início", use_container_width=True, key="btn_voltar_login_escala"):
            _ir_para("inicio")

    _, col_centro, _ = st.columns([1.2, 2.2, 1.2])
    with col_centro:
        st.markdown("## 🔐 Acesso às Escalas")
        st.caption("Informe seu número de matrícula (ou `adm` para acesso administrativo).")

        try:
            dados_login = carregar_aba_login(XLSX_EXPORT_URL)
        except Exception as e:
            st.error(f"Não foi possível ler a aba Login do Google Sheets: {e}")
            return

        if not dados_login["aba_encontrada"]:
            st.error("A aba **Login** não foi encontrada na planilha. Verifique o nome da aba.")
            return

        usuarios = dados_login["usuarios"]
        senhas_ativas = _carregar_senhas_combinadas(dados_login["senhas_planilha"])
        etapa = st.session_state.login_etapa

        if etapa == "matricula":
            with st.form("form_matricula"):
                ident = st.text_input("Matrícula ou Login", placeholder="Ex.: 12345 ou adm")
                enviar = st.form_submit_button("Continuar", type="primary", use_container_width=True)

            if enviar:
                ident_norm = _normalizar_matricula(ident)
                if not ident_norm:
                    st.warning("Digite sua matrícula para continuar.")
                    return

                if _comparar_seguro(ident_norm, ADMIN_LOGIN):
                    st.session_state.login_etapa = "senha_adm"
                    st.session_state.login_pendente = {"matricula": ADMIN_LOGIN, "nome": "Administrador"}
                    st.rerun()

                if ident_norm not in usuarios:
                    carregar_aba_login.clear()
                    dados_login = carregar_aba_login(XLSX_EXPORT_URL)
                    usuarios = dados_login["usuarios"]
                    senhas_ativas = _carregar_senhas_combinadas(dados_login["senhas_planilha"])

                if ident_norm not in usuarios:
                    st.error(
                        "Matrícula não encontrada na lista de acesso. "
                        "Por favor, fale com seu superior para verificar seu número ou solicitar o cadastro."
                    )
                    return

                user_info = usuarios[ident_norm]
                st.session_state.login_pendente = {
                    "matricula": ident_norm,
                    "matricula_exib": user_info["matricula_exib"],
                    "nome": user_info["nome"],
                }
                st.session_state.login_etapa = "digitar_senha" if ident_norm in senhas_ativas else "criar_senha"
                st.rerun()

        elif etapa == "senha_adm":
            st.info("Acesso selecionado: **Administrador (adm)**")
            with st.form("form_senha_adm"):
                senha = st.text_input("Senha do Administrador", type="password")
                c1, c2 = st.columns(2)
                entrar = c1.form_submit_button("Entrar", type="primary", use_container_width=True)
                trocar = c2.form_submit_button("Trocar login", use_container_width=True)

            if trocar:
                st.session_state.login_etapa = "matricula"
                st.session_state.login_pendente = None
                st.rerun()

            if entrar:
                if _comparar_seguro(senha, ADMIN_SENHA):
                    st.session_state.auth = {"role": "admin", "matricula": ADMIN_LOGIN, "nome": "Administrador"}
                    st.session_state.login_etapa = "matricula"
                    st.session_state.login_pendente = None
                    st.session_state.tela = "escala"
                    st.rerun()
                else:
                    st.error("Senha de administrador incorreta.")

        elif etapa == "criar_senha":
            pend = st.session_state.login_pendente
            st.success(f"Olá, **{pend['nome']}**! Este é o seu primeiro acesso com a matrícula **{pend['matricula_exib']}**.")
            st.caption("Crie uma senha para usar nos próximos acessos.")

            with st.form("form_criar_senha"):
                s1 = st.text_input("Criar nova senha", type="password", placeholder="Mínimo 4 caracteres")
                s2 = st.text_input("Confirmar senha", type="password")
                c1, c2 = st.columns(2)
                salvar = c1.form_submit_button("Criar senha e entrar", type="primary", use_container_width=True)
                trocar = c2.form_submit_button("Voltar", use_container_width=True)

            if trocar:
                st.session_state.login_etapa = "matricula"
                st.session_state.login_pendente = None
                st.rerun()

            if salvar:
                if len(s1) < 4:
                    st.warning("A senha precisa ter pelo menos 4 caracteres.")
                elif s1 != s2:
                    st.error("As senhas digitadas não coincidem.")
                else:
                    h = _gerar_hash_senha(s1)
                    _persistir_senha_usuario(pend["matricula"], pend["nome"], h)
                    st.session_state.auth = {"role": "user", "matricula": pend["matricula"], "nome": pend["nome"]}
                    st.session_state.login_etapa = "matricula"
                    st.session_state.login_pendente = None
                    st.session_state.tela = "escala"
                    st.rerun()

        elif etapa == "digitar_senha":
            pend = st.session_state.login_pendente
            st.info(f"Bem-vindo(a) de volta, **{pend['nome']}** (Matrícula: **{pend['matricula_exib']}**).")

            with st.form("form_digitar_senha"):
                senha = st.text_input("Digite sua senha", type="password")
                c1, c2 = st.columns(2)
                entrar = c1.form_submit_button("Entrar", type="primary", use_container_width=True)
                trocar = c2.form_submit_button("Trocar matrícula", use_container_width=True)

            if trocar:
                st.session_state.login_etapa = "matricula"
                st.session_state.login_pendente = None
                st.rerun()

            if entrar:
                hash_salvo = senhas_ativas.get(pend["matricula"], "")
                if _verificar_hash_senha(senha, hash_salvo):
                    st.session_state.auth = {"role": "user", "matricula": pend["matricula"], "nome": pend["nome"]}
                    st.session_state.login_etapa = "matricula"
                    st.session_state.login_pendente = None
                    st.session_state.tela = "escala"
                    st.rerun()
                else:
                    st.error("Senha incorreta. Caso tenha esquecido, peça a redefinição ao administrador.")


# ==============================================================================
# TELA 2B: LOGIN EXCLUSIVO DE ADMINISTRADOR PARA OCUPAÇÃO GUICHÊS
# ==============================================================================
def render_tela_login_guiches():
    col_voltar, _ = st.columns([1.2, 5])
    with col_voltar:
        if st.button("⬅️ Voltar ao Início", use_container_width=True, key="btn_voltar_login_guiches"):
            _ir_para("inicio")

    _, col_centro, _ = st.columns([1.2, 2.2, 1.2])
    with col_centro:
        st.markdown("## 🔒 Acesso Restrito — Ocupação Guichês")
        st.caption("Apenas o administrador pode acessar este módulo.")

        if st.session_state.auth is not None and st.session_state.auth.get("role") != "admin":
            st.warning(
                f"Você está conectado como **{st.session_state.auth['nome']}** (colaborador). "
                "Informe as credenciais de administrador abaixo para trocar de sessão e acessar os guichês."
            )

        with st.form("form_login_adm_guiches"):
            login_adm = st.text_input("Login do Administrador", placeholder="adm")
            senha_adm = st.text_input("Senha do Administrador", type="password")
            entrar = st.form_submit_button("Entrar", type="primary", use_container_width=True)

        if entrar:
            login_norm = _normalizar_matricula(login_adm)
            login_ok = _comparar_seguro(login_norm, ADMIN_LOGIN)
            senha_ok = _comparar_seguro(senha_adm, ADMIN_SENHA)
            if login_ok and senha_ok:
                st.session_state.auth = {"role": "admin", "matricula": ADMIN_LOGIN, "nome": "Administrador"}
                st.session_state.login_etapa = "matricula"
                st.session_state.login_pendente = None
                st.session_state.tela = "guiches"
                st.rerun()
            else:
                st.error("Login ou senha de administrador incorretos.")


# ==============================================================================
# TELA 3: VISUALIZAÇÃO DE ESCALAS (ADMIN OU COLABORADOR)
# ==============================================================================
def render_tela_escala():
    auth = st.session_state.auth
    if auth is None:
        _ir_para("login_escala")
        return

    is_admin = auth["role"] == "admin"

    t1, t2, t3, t4 = st.columns([1.2, 3.3, 1.4, 1.0])
    with t1:
        if st.button("⬅️ Início", use_container_width=True, key="btn_inicio_escala"):
            _ir_para("inicio")
    with t2:
        if is_admin:
            st.markdown('<span class="admin-pill">🛡️ Modo Administrador (Todos os colaboradores)</span>', unsafe_allow_html=True)
        else:
            st.markdown(f'<span class="user-pill">👤 Colaborador: {html.escape(auth["nome"])}</span>', unsafe_allow_html=True)
    with t3:
        if st.button("🔄 Atualizar dados", use_container_width=True, key="btn_refresh_escala"):
            _baixar_xlsx_bytes.clear()
            carregar_dados_planilha_meses.clear()
            carregar_abas_guiches.clear()
            carregar_aba_login.clear()
            st.rerun()
    with t4:
        if st.button("🚪 Sair", use_container_width=True, key="btn_sair_escala"):
            _sair()

    try:
        abas_meses = carregar_dados_planilha_meses(XLSX_EXPORT_URL)
    except Exception as e:
        st.error(f"Não foi possível carregar a planilha do Google Sheets: {e}")
        return

    if not abas_meses:
        st.warning("Nenhuma aba de mês (Janeiro a Dezembro) foi encontrada na planilha.")
        return

    hoje = date.today()
    mes_atual_nome = MESES_PT[hoje.month]
    meses_disponiveis = list(abas_meses.keys())
    indice_mes_padrao = meses_disponiveis.index(mes_atual_nome) if mes_atual_nome in meses_disponiveis else 0

    if is_admin:
        f_mes, f_pessoa, f_local, f_turno, f_diasem, f_diames, f_semana = st.columns([1.0, 1.4, 1.2, 1.1, 1.1, 1.0, 1.4])
    else:
        f_mes, f_diasem, f_diames, f_semana = st.columns([1.2, 1.6, 1.4, 1.8])
        f_pessoa = f_local = f_turno = None

    with f_mes:
        mes_selecionado = st.selectbox("Mês", options=meses_disponiveis, index=indice_mes_padrao)

    dados_aba = abas_meses[mes_selecionado]
    mes_num = dados_aba["mes_num"]

    df_base, mapa_semanas, meta_colab, ano_planilha = montar_grade(dados_aba["df_raw"], mes_num)
    if df_base.empty:
        st.warning(f"Não há dados válidos de escala em {mes_selecionado}.")
        return

    if not is_admin:
        nome_login_norm = _normalizar_nome_colab(auth["nome"])
        df_base = df_base[df_base["Colaborador"].apply(_normalizar_nome_colab) == nome_login_norm].copy()
        if df_base.empty:
            st.warning(
                f"Não encontramos linha de escala para **{auth['nome']}** em **{mes_selecionado}**. "
                "Confirme com seu superior se o nome na aba **Login** (Coluna A) está igual ao da aba mensal."
            )
            return

    pessoas_opcoes = sorted(df_base["Colaborador"].unique().tolist())
    locais_opcoes = sorted([x for x in df_base["Local"].unique().tolist() if x])
    turnos_opcoes = sorted([x for x in df_base["Turno"].unique().tolist() if x])
    dias_semana_opcoes = [DIAS_SEMANA_PT[i] for i in range(7) if DIAS_SEMANA_PT[i] in df_base["Dia da Semana"].unique()]
    dias_mes_opcoes = sorted(df_base["Dia do Mês"].unique().tolist())
    semanas_opcoes = list(dict.fromkeys(df_base["Semana"].tolist()))

    semana_atual_rotulo = mapa_semanas.get(hoje) if (ano_planilha == hoje.year and mes_num == hoje.month) else None
    semana_default = [semana_atual_rotulo] if semana_atual_rotulo in semanas_opcoes else []

    if is_admin:
        with f_pessoa:
            pessoas_sel = st.multiselect("Pessoa", options=pessoas_opcoes, default=[], placeholder="Todas")
        with f_local:
            locais_sel = st.multiselect("Local", options=locais_opcoes, default=[], placeholder="Todos")
        with f_turno:
            turnos_sel = st.multiselect("Turno", options=turnos_opcoes, default=[], placeholder="Todos")
    else:
        pessoas_sel, locais_sel, turnos_sel = [], [], []

    with f_diasem:
        dias_semana_sel = st.multiselect("Dia da Semana", options=dias_semana_opcoes, default=[], placeholder="Todos")
    with f_diames:
        dias_mes_sel = st.multiselect("Dia do Mês", options=dias_mes_opcoes, default=[], placeholder="Todos")
    with f_semana:
        semanas_sel = st.multiselect("Semana", options=semanas_opcoes, default=semana_default, placeholder="Todas")

    st.markdown(f'<div class="mes-destaque">🗓️ Mês em exibição: {mes_selecionado} / {ano_planilha}</div>', unsafe_allow_html=True)

    info_semana_txt = f" | Semana atual: <b>{semana_atual_rotulo}</b>" if semana_atual_rotulo else ""
    st.markdown(
        f'<div class="subinfo-linha">Hoje: <b>{hoje.strftime("%d/%m/%Y")}</b>{info_semana_txt} · Atualização automática a cada 2 minutos</div>',
        unsafe_allow_html=True,
    )

    df_filtrado = df_base.copy()
    if pessoas_sel:
        df_filtrado = df_filtrado[df_filtrado["Colaborador"].isin(pessoas_sel)]
    if locais_sel:
        df_filtrado = df_filtrado[df_filtrado["Local"].isin(locais_sel)]
    if turnos_sel:
        df_filtrado = df_filtrado[df_filtrado["Turno"].isin(turnos_sel)]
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
        mapa_valores = {(row["Colaborador"], row["Data"]): row["Escala"] for _, row in df_filtrado.iterrows()}
        st.markdown(
            renderizar_tabela_responsiva(colaboradores_filtrados, meta_colab, datas_ordenadas, mapa_valores),
            unsafe_allow_html=True,
        )

    with st.expander("Legenda das siglas"):
        cols_leg = st.columns(3)
        for idx, (sigla, desc) in enumerate(LEGENDAS.items()):
            with cols_leg[idx % 3]:
                st.markdown(f"**{sigla}** = {desc}")

    if is_admin:
        with st.expander("🔐 Gerenciar Acessos e Senhas (Admin)"):
            try:
                dados_login = carregar_aba_login(XLSX_EXPORT_URL)
                if dados_login["sem_matricula"]:
                    st.warning(
                        f"**{len(dados_login['sem_matricula'])} colaborador(es)** na aba **Login** ainda estão "
                        "sem número de matrícula preenchido na **Coluna B**. Assim que você preencher, o acesso será liberado."
                    )

                senhas_ativas = _carregar_senhas_combinadas(dados_login["senhas_planilha"])
                linhas_adm = []
                opcoes_reset = {}
                for mat_norm, info in sorted(dados_login["usuarios"].items(), key=lambda x: x[1]["nome"]):
                    tem_senha = mat_norm in senhas_ativas
                    linhas_adm.append({
                        "Colaborador": info["nome"],
                        "Matrícula": info["matricula_exib"],
                        "Status": "Senha criada" if tem_senha else "Primeiro acesso pendente",
                    })
                    if tem_senha:
                        opcoes_reset[f"{info['nome']} ({info['matricula_exib']})"] = mat_norm

                if linhas_adm:
                    st.dataframe(pd.DataFrame(linhas_adm), use_container_width=True, hide_index=True)

                if opcoes_reset:
                    c_sel, c_btn = st.columns([3, 1.3])
                    with c_sel:
                        escolhido = st.selectbox("Resetar senha de:", options=list(opcoes_reset.keys()))
                    with c_btn:
                        st.write("")
                        if st.button("Resetar Senha", use_container_width=True):
                            _, msg = _resetar_senha_usuario(opcoes_reset[escolhido])
                            st.success(f"{escolhido}: {msg}")
                            st.rerun()
                else:
                    st.caption("Nenhum colaborador com matrícula criou senha ainda.")
            except Exception as e:
                st.error(f"Erro ao carregar lista de acessos: {e}")


# ==============================================================================
# TELA 4: OCUPAÇÃO GUICHÊS (EXCLUSIVO ADM | VERDE = OCUPADO | VERMELHO = VAZIO)
# ==============================================================================
def _render_cards_boxes_setor(
    local: str,
    qtd_box: int,
    ocupantes: list[dict],
    excesso_qtd: int | None = None,
    sub_rotulo: str = "",
):
    qtd_occ = len(ocupantes)
    dif = qtd_occ - qtd_box if excesso_qtd is None else excesso_qtd

    if dif > 0:
        chip_cls, chip_txt = "chip-ocupado", f"Faltam {dif} box(es) (+{dif})"
    elif dif == 0:
        chip_cls, chip_txt = "chip-ocupado", "Todos ocupados (Dif: 0)"
    else:
        chip_cls, chip_txt = "chip-livre", f"{abs(dif)} sem ninguém (Dif: {dif})"

    extra_sub = f'<span class="stat-chip chip-neutro">{html.escape(sub_rotulo)}</span>' if sub_rotulo else ""

    tiles = []
    # Boxes físicos disponíveis (1..qtd_box)
    for idx in range(qtd_box):
        box_label = f"Box {idx + 1:02d}"
        if idx < qtd_occ:
            p = ocupantes[idx]
            nome_esc = html.escape(p["colab"])
            hr_esc = html.escape(f"{p['entrada']} - {p['saida']}")
            tip = html.escape(f"{local} | {box_label}: {p['colab']} ({p['entrada']} - {p['saida']})")
            tiles.append(
                f'<div class="box-tile ocupado" title="{tip}">'
                f'<div class="box-num"><span>🖥️ {box_label}</span><span>OCUPADO</span></div>'
                f'<div class="box-colab">{nome_esc}</div>'
                f'<div class="box-hora">{hr_esc}</div>'
                f'</div>'
            )
        else:
            tip = html.escape(f"{local} | {box_label}: Sem ninguém")
            tiles.append(
                f'<div class="box-tile livre" title="{tip}">'
                f'<div class="box-num"><span>🖥️ {box_label}</span><span>SEM NINGUÉM</span></div>'
                f'<div class="box-colab">Livre</div>'
                f'<div class="box-hora">Sem ocupação</div>'
                f'</div>'
            )

    # Colaboradores excedentes além dos boxes físicos (verde tracejado para manter apenas verde/vermelho)
    if qtd_occ > qtd_box:
        for extra_idx, p in enumerate(ocupantes[qtd_box:], start=1):
            nome_esc = html.escape(p["colab"])
            hr_esc = html.escape(f"{p['entrada']} - {p['saida']}")
            tip = html.escape(f"SEM BOX! {local}: {p['colab']} ({p['entrada']} - {p['saida']})")
            tiles.append(
                f'<div class="box-tile ocupado excesso-borda" title="{tip}">'
                f'<div class="box-num"><span>Sem Box {extra_idx:02d}</span><span>OCUPADO</span></div>'
                f'<div class="box-colab">{nome_esc}</div>'
                f'<div class="box-hora">{hr_esc}</div>'
                f'</div>'
            )

    panel_html = (
        '<div class="setor-panel">'
        '<div class="setor-header">'
        f'<div class="setor-title">📍 {html.escape(local)}</div>'
        '<div class="setor-stats">'
        f'<span class="stat-chip chip-neutro">Boxes: {qtd_box}</span>'
        f'<span class="stat-chip chip-neutro">Alocados: {qtd_occ}</span>'
        f'{extra_sub}'
        f'<span class="stat-chip {chip_cls}">{html.escape(chip_txt)}</span>'
        '</div></div>'
        f'<div class="box-grid">{"".join(tiles)}</div>'
        '</div>'
    )
    st.markdown(panel_html, unsafe_allow_html=True)


def render_tela_guiches():
    # Bloqueio de acesso: apenas administrador pode visualizar ou carregar dados deste módulo
    auth = st.session_state.auth
    if auth is None:
        _ir_para("login_guiches")
        return
    if auth.get("role") != "admin":
        st.error("🔒 Acesso restrito. Apenas o administrador pode acessar o módulo **Ocupação Guichês**.")
        c1, c2, _ = st.columns([1.4, 2.0, 3.0])
        with c1:
            if st.button("⬅️ Voltar ao Início", use_container_width=True, key="btn_guiches_neg_inicio"):
                _ir_para("inicio")
        with c2:
            if st.button("🔑 Entrar como Administrador", type="primary", use_container_width=True, key="btn_guiches_neg_adm"):
                _ir_para("login_guiches")
        return

    t1, t2, t3, t4 = st.columns([1.1, 3.5, 1.4, 0.9])
    with t1:
        if st.button("⬅️ Início", use_container_width=True, key="btn_inicio_guiches"):
            _ir_para("inicio")
    with t2:
        st.markdown("### 🖥️ Ocupação de Guichês / Boxes")
        st.markdown('<span class="admin-pill">🛡️ Acesso exclusivo do Administrador</span>', unsafe_allow_html=True)
    with t3:
        if st.button("🔄 Atualizar dados", use_container_width=True, key="btn_refresh_guiches"):
            _baixar_xlsx_bytes.clear()
            carregar_dados_planilha_meses.clear()
            carregar_abas_guiches.clear()
            st.rerun()
    with t4:
        if st.button("🚪 Sair", use_container_width=True, key="btn_sair_guiches"):
            _sair()

    try:
        abas_meses = carregar_dados_planilha_meses(XLSX_EXPORT_URL)
        dados_g = carregar_abas_guiches(XLSX_EXPORT_URL)
    except Exception as e:
        st.error(f"Não foi possível carregar os dados da planilha: {e}")
        return

    if not abas_meses:
        st.warning("Nenhuma aba mensal (Janeiro a Dezembro) encontrada.")
        return

    info_cb = _parse_contagem_box(dados_g["df_contagem_box"])
    capacidades = info_cb["capacidades"]

    if not capacidades:
        st.error("Não foi possível ler as capacidades de `Local` e `Qtd Box` na aba **Contagem Box**.")
        return

    meses_disp = list(abas_meses.keys())
    hoje = date.today()

    if info_cb["mes_default"] in meses_disp:
        idx_mes_padrao = meses_disp.index(info_cb["mes_default"])
    elif MESES_PT[hoje.month] in meses_disp:
        idx_mes_padrao = meses_disp.index(MESES_PT[hoje.month])
    else:
        idx_mes_padrao = 0

    c_mes, c_dia, c_modo, c_finde = st.columns([1.2, 1.3, 1.8, 1.4])
    with c_mes:
        mes_sel = st.selectbox("Mês", options=meses_disp, index=idx_mes_padrao, key="g_mes")

    dados_aba = abas_meses[mes_sel]
    mes_num = dados_aba["mes_num"]
    df_mes, _, _, ano_planilha = montar_grade(dados_aba["df_raw"], mes_num)

    if df_mes.empty:
        st.warning(f"Não há dados válidos em {mes_sel}.")
        return

    dias_disp = sorted(df_mes["Dia do Mês"].unique().tolist())
    if ano_planilha == hoje.year and mes_num == hoje.month and hoje.day in dias_disp:
        dia_def = hoje.day
    elif info_cb["dia_default"] in dias_disp:
        dia_def = info_cb["dia_default"]
    else:
        dia_def = dias_disp[0]

    def _rotulo_dia(d_int: int) -> str:
        dt = date(ano_planilha, mes_num, d_int)
        return f"Dia {d_int:02d} ({DIAS_SEMANA_CURTO[dt.weekday()]})"

    with c_dia:
        dia_sel = st.selectbox(
            "Dia",
            options=dias_disp,
            index=dias_disp.index(dia_def),
            format_func=_rotulo_dia,
            key="g_dia",
        )

    dt_sel = date(ano_planilha, mes_num, dia_sel)
    eh_finde = dt_sel.weekday() >= 5

    with c_modo:
        modo_visao = st.selectbox(
            "Modo de Análise (igual Contagem Box)",
            options=["Por Hora", "Por Intervalo de Hora", "Por Turno"],
            index=0,
            key="g_modo",
        )

    with c_finde:
        st.write("")
        usar_horario_finde = st.checkbox(
            "Usar horário Finde (Sáb/Dom)",
            value=eh_finde,
            key=f"g_finde_{mes_sel}_{dia_sel}",
        )

    hora_sel_min = MAPA_ROTULO_PARA_MIN[info_cb["hora_unica_default"]]
    ini_sel_min = MAPA_ROTULO_PARA_MIN[info_cb["hora_ini_default"]]
    fim_sel_min = MAPA_ROTULO_PARA_MIN[info_cb["hora_fim_default"]]
    turno_sel = "Todos"
    criterio_intervalo = "Pico (Pior cenário)"

    turnos_disp = sorted([t for t in df_mes["Turno"].unique().tolist() if t])
    setores_box = list(capacidades.keys())

    if modo_visao == "Por Hora":
        f1, f2 = st.columns([1.4, 3.0])
        with f1:
            hora_lbl = st.selectbox(
                "Horário",
                options=ROTULOS_HORAS_EIXO,
                index=ROTULOS_HORAS_EIXO.index(info_cb["hora_unica_default"]),
                key="g_hora_unica",
            )
            hora_sel_min = MAPA_ROTULO_PARA_MIN[hora_lbl]
        with f2:
            setores_sel = st.multiselect("Setor / Local", options=setores_box, default=[], placeholder="Todos os setores da Contagem Box", key="g_setores_h")
        subtitulo_periodo = f"{hora_lbl}"

    elif modo_visao == "Por Intervalo de Hora":
        f1, f2, f3, f4 = st.columns([1.1, 1.1, 1.4, 2.2])
        with f1:
            ini_lbl = st.selectbox(
                "Das",
                options=ROTULOS_HORAS_EIXO,
                index=ROTULOS_HORAS_EIXO.index(info_cb["hora_ini_default"]),
                key="g_h_ini",
            )
        with f2:
            fim_lbl = st.selectbox(
                "Até",
                options=ROTULOS_HORAS_EIXO,
                index=ROTULOS_HORAS_EIXO.index(info_cb["hora_fim_default"]),
                key="g_h_fim",
            )
        with f3:
            criterio_intervalo = st.selectbox(
                "Exibir boxes por",
                options=["Pico (Pior cenário)", "Média (Contagem Box)"],
                index=0,
                key="g_crit_int",
            )
        with f4:
            setores_sel = st.multiselect("Setor / Local", options=setores_box, default=[], placeholder="Todos os setores da Contagem Box", key="g_setores_i")

        ini_sel_min = MAPA_ROTULO_PARA_MIN[ini_lbl]
        fim_sel_min = MAPA_ROTULO_PARA_MIN[fim_lbl]
        if fim_sel_min < ini_sel_min:
            st.warning("O horário final ('Até') precisa ser maior ou igual ao inicial ('Das').")
            return
        subtitulo_periodo = f"{ini_lbl} às {fim_lbl}"

    else:  # Por Turno
        opcoes_turno = ["Todos"] + turnos_disp
        idx_t_def = opcoes_turno.index(info_cb["turno_default"]) if info_cb["turno_default"] in opcoes_turno else (1 if len(opcoes_turno) > 1 else 0)
        f1, f2 = st.columns([1.6, 3.0])
        with f1:
            turno_sel = st.selectbox("Turno", options=opcoes_turno, index=idx_t_def, key="g_turno")
        with f2:
            setores_sel = st.multiselect("Setor / Local", options=setores_box, default=[], placeholder="Todos os setores da Contagem Box", key="g_setores_t")
        subtitulo_periodo = f"Turno: {turno_sel}"

    setores_ativos = setores_sel if setores_sel else setores_box
    mapa_local_norm = {_normalizar_texto(loc): loc for loc in setores_box}

    # Filtra quem trabalha ("T") no dia escolhido
    df_dia = df_mes[df_mes["Dia do Mês"] == dia_sel].copy()
    df_trab = df_dia[df_dia["Escala"] == "T"].copy()

    trabalhadores = []
    for _, row in df_trab.iterrows():
        ent_txt = row["Entrada Finde"] if (usar_horario_finde and row["Entrada Finde"]) else row["Entrada"]
        sai_txt = row["Saída Finde"] if (usar_horario_finde and row["Saída Finde"]) else row["Saída"]
        par = _intervalo_no_eixo(ent_txt, sai_txt)
        trabalhadores.append({
            "colab": row["Colaborador"],
            "local": str(row["Local"]).strip(),
            "turno": str(row["Turno"]).strip(),
            "entrada": ent_txt,
            "saida": sai_txt,
            "ent_min": par[0] if par else None,
            "sai_min": par[1] if par else None,
        })

    # Matriz horária completa 05:00..04:00 por setor (comparação normalizada)
    matriz_por_setor: dict[str, dict[int, list[dict]]] = {
        loc: {h_min: [] for _, h_min, _ in HORAS_EIXO} for loc in setores_box
    }
    for p in trabalhadores:
        loc_canon = mapa_local_norm.get(_normalizar_texto(p["local"]))
        if loc_canon is None or p["ent_min"] is None or p["sai_min"] is None:
            continue
        for _, h_min, _ in HORAS_EIXO:
            if _trabalha_na_hora(p["ent_min"], p["sai_min"], h_min):
                matriz_por_setor[loc_canon][h_min].append(p)

    linhas_resumo = []
    dados_cards = []
    total_boxes = sum(capacidades[loc] for loc in setores_ativos)
    soma_alocados = 0.0
    total_faltantes = 0
    total_livres = 0

    for loc in setores_ativos:
        cap = capacidades[loc]
        if modo_visao == "Por Hora":
            ocup = sorted(matriz_por_setor[loc][hora_sel_min], key=lambda x: (x["ent_min"] or 0, x["colab"]))
            qtd = float(len(ocup))
            dif = qtd - cap
            soma_alocados += qtd
            if dif > 0:
                total_faltantes += int(dif)
            else:
                total_livres += int(abs(dif))
            linhas_resumo.append({
                "Local": loc,
                "Qtd Box": cap,
                "Qtd": int(qtd),
                "Dif Qtd Box": int(dif),
                "Status": f"Faltam {int(dif)}" if dif > 0 else ("Todos ocupados" if dif == 0 else f"{int(abs(dif))} sem ninguém"),
            })
            dados_cards.append((loc, cap, ocup, int(dif), f"Horário: {subtitulo_periodo}"))

        elif modo_visao == "Por Intervalo de Hora":
            horas_janela = [(h_min, rot) for _, h_min, rot in HORAS_EIXO if ini_sel_min <= h_min <= fim_sel_min]
            contagens = [(len(matriz_por_setor[loc][hm]), rot, hm) for hm, rot in horas_janela]
            media = sum(c for c, _, _ in contagens) / len(contagens) if contagens else 0.0
            media_arr = int(media + 0.5)  # 0,5 arredonda para 1 (igual Google Sheets)
            pico_qtd, pico_rot, pico_hm = max(contagens, key=lambda x: x[0]) if contagens else (0, "-", ini_sel_min)
            dif_media = media_arr - cap
            dif_pico = pico_qtd - cap

            soma_alocados += media
            if dif_media > 0:
                total_faltantes += dif_media
            else:
                total_livres += abs(dif_media)

            linhas_resumo.append({
                "Local": loc,
                "Qtd Box": cap,
                "Média Qtd": _formatar_num_pt(media),
                "Pico Qtd": f"{pico_qtd} ({pico_rot})",
                "Dif (Média)": dif_media,
                "Dif (Pico)": dif_pico,
                "Status": f"Faltam {dif_media} na média" if dif_media > 0 else ("Todos ocupados na média" if dif_media == 0 else f"{abs(dif_media)} sem ninguém na média"),
            })

            if criterio_intervalo.startswith("Pico"):
                ocup_card = sorted(matriz_por_setor[loc][pico_hm], key=lambda x: (x["ent_min"] or 0, x["colab"]))
                dados_cards.append((loc, cap, ocup_card, dif_pico, f"Pico às {pico_rot} · Média: {_formatar_num_pt(media)}"))
            else:
                todos_unicos = {}
                for _, _, hm in contagens:
                    for p in matriz_por_setor[loc][hm]:
                        todos_unicos.setdefault(p["colab"], [0, p])[0] += 1
                ordenados = [item[1] for item in sorted(todos_unicos.values(), key=lambda x: (-x[0], x[1]["ent_min"] or 0))]
                ocup_card = ordenados[:media_arr]
                dados_cards.append((loc, cap, ocup_card, dif_media, f"Média: {_formatar_num_pt(media)} · Pico: {pico_qtd} ({pico_rot})"))

        else:  # Por Turno
            ocup = sorted(
                [
                    p for p in trabalhadores
                    if mapa_local_norm.get(_normalizar_texto(p["local"])) == loc
                    and (turno_sel == "Todos" or p["turno"] == turno_sel)
                ],
                key=lambda x: (x["ent_min"] or 0, x["colab"]),
            )
            qtd = len(ocup)
            dif = qtd - cap
            soma_alocados += qtd
            if dif > 0:
                total_faltantes += dif
            else:
                total_livres += abs(dif)
            linhas_resumo.append({
                "Local": loc,
                "Qtd Box": cap,
                "Qtd": qtd,
                "Dif Qtd Box": dif,
                "Status": f"Faltam {dif}" if dif > 0 else ("Todos ocupados" if dif == 0 else f"{abs(dif)} sem ninguém"),
            })
            dados_cards.append((loc, cap, ocup, dif, subtitulo_periodo))

    # --- KPIs ---
    st.markdown(
        '<div class="kpi-grid">'
        f'<div class="kpi-card"><div class="kpi-val">{total_boxes}</div><div class="kpi-lbl">Boxes Disponíveis</div></div>'
        f'<div class="kpi-card"><div class="kpi-val" style="color:#065f46;">{_formatar_num_pt(soma_alocados)}</div><div class="kpi-lbl">{"Média Ocupados" if modo_visao == "Por Intervalo de Hora" else "Ocupados (T)"}</div></div>'
        f'<div class="kpi-card"><div class="kpi-val" style="color:#991b1b;">{total_livres}</div><div class="kpi-lbl">Sem Ninguém</div></div>'
        f'<div class="kpi-card"><div class="kpi-val" style="color:#0f172a;">{total_faltantes}</div><div class="kpi-lbl">Excedente (Sem Box)</div></div>'
        f'<div class="kpi-card"><div class="kpi-val" style="color:#0f172a;">{len(trabalhadores)}</div><div class="kpi-lbl">Total Trabalhando no Dia</div></div>'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        f"#### Visualização dos Guichês — {mes_sel} / {ano_planilha} · Dia {dia_sel:02d} ({DIAS_SEMANA_PT[dt_sel.weekday()]}) · {subtitulo_periodo}"
    )
    st.caption("Verde: guichê ocupado · Vermelho: guichê sem ninguém. Atualização automática a cada 2 minutos.")

    # --- CARDS VISUAIS DE BOXES POR SETOR ---
    for loc, cap, ocup, exc_val, sub_r in dados_cards:
        _render_cards_boxes_setor(loc, cap, ocup, excesso_qtd=exc_val, sub_rotulo=sub_r)

    # Colaboradores trabalhando em locais fora da tabela Contagem Box (ex.: Triagem)
    fora_box = sorted(
        [
            p for p in trabalhadores
            if _normalizar_texto(p["local"]) not in mapa_local_norm and (
                (modo_visao == "Por Turno" and (turno_sel == "Todos" or p["turno"] == turno_sel))
                or (
                    modo_visao == "Por Hora"
                    and p["ent_min"] is not None
                    and p["sai_min"] is not None
                    and _trabalha_na_hora(p["ent_min"], p["sai_min"], hora_sel_min)
                )
                or (
                    modo_visao == "Por Intervalo de Hora"
                    and p["ent_min"] is not None
                    and p["sai_min"] is not None
                    and any(
                        _trabalha_na_hora(p["ent_min"], p["sai_min"], hm)
                        for _, hm, _ in HORAS_EIXO
                        if ini_sel_min <= hm <= fim_sel_min
                    )
                )
            )
        ],
        key=lambda x: (x["local"], x["ent_min"] or 0, x["colab"]),
    )
    if fora_box:
        agrup = {}
        for p in fora_box:
            agrup.setdefault(p["local"] or "Sem local", []).append(f"{p['colab']} ({p['entrada']}–{p['saida']})")
        partes_txt = " · ".join([f"**{loc}**: {', '.join(lista)}" for loc, lista in agrup.items()])
        st.info(f"ℹ️ Colaboradores em setores fora da lista de boxes da **Contagem Box** neste período: {partes_txt}")

    # --- TABELA RESUMO ---
    st.markdown("#### Resumo Comparativo (estilo Contagem Box)")
    st.dataframe(pd.DataFrame(linhas_resumo), use_container_width=True, hide_index=True)

    # --- MAPA DE CALOR 24H (05:00 -> 04:00) ---
    st.markdown("#### Ocupação Hora a Hora do Dia (05:00 às 04:00)")
    st.caption("Verde: com colaborador (ocupado) · Vermelho: sem ninguém (0 ocupados).")

    cab_h = ['<th class="h-nome">Local (Boxes)</th>']
    for _, h_min, rot in HORAS_EIXO:
        destacada = (
            (modo_visao == "Por Hora" and h_min == hora_sel_min)
            or (modo_visao == "Por Intervalo de Hora" and ini_sel_min <= h_min <= fim_sel_min)
        )
        cls_th = ' class="h-sel"' if destacada else ""
        cab_h.append(f"<th{cls_th}>{rot[:2]}h</th>")

    linhas_h = []
    for loc in setores_ativos:
        cap = capacidades[loc]
        tds = [f'<td class="h-nome" title="{html.escape(loc)} ({cap} boxes)">{html.escape(loc)} ({cap})</td>']
        for _, h_min, rot in HORAS_EIXO:
            qtd = len(matriz_por_setor[loc][h_min])
            destacada = (
                (modo_visao == "Por Hora" and h_min == hora_sel_min)
                or (modo_visao == "Por Intervalo de Hora" and ini_sel_min <= h_min <= fim_sel_min)
            )
            cls_sel = " hc-sel" if destacada else ""
            cls_cor = "hc-ocupado" if qtd > 0 else "hc-livre"
            status_tip = "ocupado" if qtd > 0 else "sem ninguém"
            tip = html.escape(f"{loc} | {rot} | {qtd}/{cap} ({status_tip})")
            tds.append(f'<td class="{cls_cor}{cls_sel}" title="{tip}">{qtd}</td>')
        linhas_h.append(f'<tr>{"".join(tds)}</tr>')

    st.markdown(
        '<div class="heat-wrap"><table class="heat-table">'
        f'<thead><tr>{"".join(cab_h)}</tr></thead>'
        f'<tbody>{"".join(linhas_h)}</tbody>'
        '</table></div>',
        unsafe_allow_html=True,
    )

    with st.expander("👥 Detalhamento da equipe no dia (Trabalhando vs Ausências)"):
        df_det = df_dia[["Colaborador", "Local", "Turno", "Entrada", "Saída", "Escala"]].copy()
        df_det = df_det.sort_values(["Escala", "Local", "Entrada", "Colaborador"])
        st.dataframe(df_det, use_container_width=True, hide_index=True)


# ==============================================================================
# ROTEAMENTO PRINCIPAL
# ==============================================================================
tela_atual = st.session_state.tela
if tela_atual == "inicio":
    render_tela_inicio()
elif tela_atual == "login_escala":
    render_tela_login_escala()
elif tela_atual == "login_guiches":
    render_tela_login_guiches()
elif tela_atual == "escala":
    render_tela_escala()
elif tela_atual == "guiches":
    render_tela_guiches()
else:
    render_tela_inicio()
