"""
Painel de Acompanhamento Acadêmico — RAPP 2026 · 1ª DIREC (Natal/RN)

Arquitetura (resumo):
- A "Base componentes" (1 linha por aluno x componente x plataforma) é a FONTE ÚNICA da verdade.
  A situação de cada aluno (por plataforma e geral) é sempre DERIVADA dela, então todas as abas
  (Visão Geral, Prioritárias, Todas as Escolas, Caderneta, Detalhamento, Relatório) ficam coerentes.
- Importações do Plurall (Redash) e do Avalia atualizam a base de componentes, registram quem mudou
  de situação e gravam um "marco" (snapshot) datado para o gráfico de evolução.
- Visitas, frequência, base atualizada, marcos e log de mudanças são persistidos no Google Sheets
  (via conta de serviço). Sem credenciais, o app funciona em "modo local" (CSV na pasta dados_app/).
"""

import os
import re
import unicodedata
import uuid
from datetime import datetime, date
from zoneinfo import ZoneInfo

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ============================================================
# CONFIGURAÇÃO DA PÁGINA (precisa ser o primeiro comando st.*)
# ============================================================
st.set_page_config(
    page_title="Painel de Acompanhamento Acadêmico - 1ª DIREC",
    page_icon="🎓",
    layout="wide",
)

st.markdown("""
    <style>
        .main { background-color: #f8fafc; }
        .stMetric { background-color: #ffffff; padding: 12px; border-radius: 12px; border: 1px solid #e2e8f0; box-shadow: 0 1px 2px rgba(0,0,0,0.05); }
        @media (max-width: 768px) {
            .main .block-container { padding-left: 0.5rem !important; padding-right: 0.5rem !important; padding-top: 1rem !important; }
            .stMetric { padding: 10px !important; margin-bottom: 8px !important; }
            div[data-testid="column"] { width: 100% !important; flex: 1 1 100% !important; min-width: 100% !important; }
        }
        /* ===== IMPRESSÃO / PDF ===== */
        @media print {
            @page { size: A4 landscape; margin: 12mm; }
            * { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
            section[data-testid="stSidebar"], header[data-testid="stHeader"], [data-testid="stToolbar"],
            [data-testid="stDecoration"], [data-testid="stStatusWidget"], footer, iframe[title="streamlit_app"],
            .stButton, .stDownloadButton, [data-testid="stExpander"], [data-testid="stFileUploader"],
            .viewerBadge_container__1QSob, [class*="viewerBadge"], .no-print { display: none !important; }
            .main .block-container, [data-testid="stMainBlockContainer"], [data-testid="stAppViewBlockContainer"] {
                max-width: 100% !important; width: 100% !important; padding: 0 !important; margin: 0 !important; }
            [data-testid="stAppViewContainer"], [data-testid="stMain"], .main { margin-left: 0 !important; padding-left: 0 !important; }
            /* não corta gráfico, tabela ou cartão no meio da página */
            [data-testid="stPlotlyChart"], [data-testid="stDataFrame"], [data-testid="stMetric"], .stMetric {
                break-inside: avoid !important; page-break-inside: avoid !important; }
            h1, h2, h3 { break-after: avoid !important; page-break-after: avoid !important; }
            .stMetric { box-shadow: none !important; }
        }
    </style>
""", unsafe_allow_html=True)

# ============================================================
# CONSTANTES
# ============================================================
EXCEL_DEFAULT = "RAPP_1DIREC_Situacao_Alunos_Tratada.xlsx"
DATA_BASE_INICIAL = date(2026, 9, 28)   # data do relatório que originou a base tratada
SENHA_ADMIN = "direc2026"               # altere quando desejar (ou defina admin_password em secrets)
TZ = ZoneInfo("America/Sao_Paulo")
PASTA_LOCAL = "dados_app"

AP, NAP, NAV = "Aprovado", "Não aprovado", "Não avaliado"
ORDEM_SIT = [AP, NAP, NAV]
CORES_SIT = {AP: "#10b981", NAP: "#f43f5e", NAV: "#f59e0b"}

COMP_COLS = ["Professor tutor", "Escola", "Matrícula", "Nome", "Série", "Componente",
             "Rendimento", "Situação", "Status plataforma", "Plataforma", "Prova", "Atualizado em", "Origem"]
ORIGEM_BASE_OFICIAL = "Base oficial"
STATUS_AP_1C = "Aprovado no 1º ciclo"
# Filtro da DIREC: "01ª DIREC - NATAL". Não pode casar com 11ª, 21ª... (o filtro antigo "1ª DIREC" casava com "11ª DIREC")
FILTRO_1A_DIREC = r"(?<!\d)0?1\s*[ªº°]?\s*DIREC"
# Estudantes da 11ª DIREC (Assu) que entraram por engano na importação do Redash de 16/11/2026
# (filtro antigo). São retirados da base automaticamente ao carregar o painel.
MATRICULAS_OUTRA_DIREC = frozenset({
    "201330711282", "201332330472", "201430266179", "201431186591", "201530506877", "201631507540",
    "201730504949", "201730617049", "201730621201", "201830118480", "201830544571", "201830545238",
    "201930449987", "201930451386", "201930593695", "202030428311", "202030450232", "202030547161",
    "202130229704", "202130395456", "202230108416", "202230116928", "202230262461", "202230497379",
    "202230552050", "202230659163", "202330016676", "202330097576", "202330285530", "202330394033",
    "202330402037", "202330520522", "202330576297", "202430008069", "202430019788", "202430028929",
    "202430038602", "202430038792", "202430044379", "202430092750", "202430159214", "202430164582",
    "202430179594", "202430187863", "202430189868", "202430201701", "202430215206", "202430227691",
    "202430229337", "202430266457", "202430267857", "202430273308", "202430324917", "202430339992",
    "202430340358", "202430341785", "202430375442", "202430395570", "202430400705", "202430405247",
    "202430424725", "202430428671", "202430453333", "202430497454", "202430523797", "202430556143",
    "202530012064", "202530028037", "202530034778", "202530048380", "202530053049", "202530069817",
    "202530071628", "202530126557", "202530137917", "202530146504", "202530173673", "202530174250",
    "202530313353", "202530354267", "202530355086", "202530376827", "202530395475", "202630073287",
    "202630254086", "202630381955"
})

# Abas (worksheets) usadas na planilha do Google Drive
WS_VISITAS = "Visitas"
WS_FREQ = "Frequencia"
WS_HIST = "Historico_Situacao"
WS_LOG = "Log_Mudancas"
WS_IMPORT = "Importacoes"
WS_BASE = "Base_Atual"

COLS_VISITAS = ["ID", "Data_Visita", "Data_Registro", "Escola", "Turno", "Articulador",
                "Registrado_por", "Atendidos", "Aprovados_Liberados", "Presentes", "Observacoes"]
COLS_FREQ = ["ID_Visita", "Data_Visita", "Escola", "Matrícula", "Nome", "Plataforma",
             "Situação", "Frequencia", "Data_Registro"]
COLS_HIST = ["Import_ID", "Data_Referencia", "Data_Registro", "Fonte", "Escola", "Professor_tutor",
             "Assessor", "Total", "Aprovados", "Nao_Aprovados", "Nao_Avaliados", "Recorte"]
COLS_LOG = ["Import_ID", "Data_Referencia", "Matrícula", "Nome", "Escola", "Plataforma",
            "Situacao_anterior", "Situacao_nova"]
COLS_IMPORT = ["Import_ID", "Data_Importacao", "Data_Referencia", "Fonte", "Arquivos",
               "Linhas_lidas", "Componentes_atualizados", "Componentes_novos",
               "Alunos_mudaram", "Novos_aprovados", "Fora_da_base"]

# Variações de nome de escola entre plataformas / abas (chave já normalizada -> chave canônica)
ALIASES_ESCOLA = {
    "INST PE MIGUELINHO": "INSTITUTO PADRE MIGUELINHO",
    "E E GOV WALFREDO GURGEL":
        "E E GOV WALFREDO GURGEL ENSINO MEDIO EM TEMPO INTEGRAL E EDUC PROFISSIONAL TECNICA DE NIVEL MEDIO",
    "INSTITUTO ESTADUAL DE EDUCACAO PROFISSIONAL TECNOLOGIA E INOVACAO DO RN NATAL":
        "INSTITUTO ESTADUAL DE EDUCACAO PROFISSIONAL TECNOLOGIA E INOVACAO DO RIO GRANDE DO NORTE NATAL",
}
ALIASES_COMPONENTE = {"LINGUA INGLES": "LINGUA INGLESA"}


def agora():
    return datetime.now(TZ)


# ============================================================
# NORMALIZAÇÕES
# ============================================================
def norm_txt(v):
    """Sem acento, maiúsculo, sem pontuação, espaços simples."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    s = unicodedata.normalize("NFKD", str(v)).encode("ascii", "ignore").decode()
    s = re.sub(r"[^A-Za-z0-9]+", " ", s).upper()
    return " ".join(s.split())


def key_escola(v):
    k = norm_txt(v)
    if k.startswith("IERN "):
        k = k[5:]
    return ALIASES_ESCOLA.get(k, k)


def key_comp(v):
    k = norm_txt(v)
    return ALIASES_COMPONENTE.get(k, k)


def key_mat(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = re.sub(r"\D", "", s).lstrip("0")
    return s


def norm_situacao(v):
    """Converte qualquer status de plataforma nas 3 situações oficiais."""
    k = norm_txt(v)
    if k == "APROVADO":
        return AP
    if k in ("REPROVADO", "NAO APROVADO"):
        return NAP
    # Não Avaliado, AGUARDANDO_INICIO, AGENDADA, NÃO AGENDADA, CANCELADA, Não obrigado...
    return NAV


def situacao_agregada(sits):
    s = set(sits)
    if NAP in s:
        return NAP
    if NAV in s:
        return NAV
    return AP


def fmt_data_br(iso):
    try:
        return pd.to_datetime(iso).strftime("%d/%m/%Y")
    except Exception:
        return str(iso)


# ============================================================
# CAMADA DE ARMAZENAMENTO (Google Sheets com fallback local)
# ============================================================
def _cfg_gsheets():
    """Aceita o bloco [gsheets] ou spreadsheet_id solto no topo dos Secrets."""
    try:
        if "gsheets" in st.secrets:
            return dict(st.secrets["gsheets"])
        cfg = {k: st.secrets[k] for k in st.secrets.keys()
               if k in ("spreadsheet_id", "spreadsheet_url") or str(k).startswith("aba_")}
        return cfg if ("spreadsheet_id" in cfg or "spreadsheet_url" in cfg) else None
    except Exception:
        return None


def _consertar_chave(chave):
    """Remonta a private_key no formato PEM, tolerando \n literais, espaços e quebras de linha erradas."""
    chave = str(chave).strip().strip('"').strip("'")
    m = re.search(r"-----BEGIN PRIVATE KEY-----(.*?)-----END PRIVATE KEY-----", chave, re.S)
    if not m:
        return chave
    corpo = m.group(1).replace("\\n", "").replace("\\r", "")
    corpo = re.sub(r"[^A-Za-z0-9+/=]", "", corpo)
    linhas = [corpo[i:i + 64] for i in range(0, len(corpo), 64)]
    return "-----BEGIN PRIVATE KEY-----\n" + "\n".join(linhas) + "\n-----END PRIVATE KEY-----\n"


def _info_conta():
    """Credenciais da conta de serviço. Aceita o .json inteiro colado em
    gcp_service_account_json = \'\'\'{ ... }\'\'\'  (recomendado) ou o bloco [gcp_service_account]."""
    import json
    try:
        if "gcp_service_account_json" in st.secrets:
            info = json.loads(str(st.secrets["gcp_service_account_json"]), strict=False)
        elif "gcp_service_account" in st.secrets:
            info = dict(st.secrets["gcp_service_account"])
        else:
            return None
    except Exception:
        return None
    if "private_key" in info:
        info["private_key"] = _consertar_chave(info["private_key"])
    return info


def gsheets_configurado():
    try:
        return _info_conta() is not None and _cfg_gsheets() is not None
    except Exception:
        return False


@st.cache_resource(show_spinner=False)
def _abrir_planilha():
    import gspread
    cliente = gspread.service_account_from_dict(_info_conta())
    cfg = _cfg_gsheets() or {}
    ref = str(cfg.get("spreadsheet_id") or cfg.get("spreadsheet_url") or "").strip()
    m = re.search(r"/d/([A-Za-z0-9_-]+)", ref)   # aceita tanto o ID quanto o link completo
    return cliente.open_by_key(m.group(1) if m else ref)


def _nome_ws(nome):
    """Permite renomear abas via secrets: [gsheets] aba_visitas = 'Página1'."""
    try:
        mapa = {WS_VISITAS: "aba_visitas", WS_FREQ: "aba_frequencia", WS_HIST: "aba_historico",
                WS_LOG: "aba_log", WS_IMPORT: "aba_importacoes", WS_BASE: "aba_base"}
        return (_cfg_gsheets() or {}).get(mapa.get(nome, ""), nome)
    except Exception:
        return nome


def _ws(nome, colunas):
    import gspread
    sh = _abrir_planilha()
    titulo = _nome_ws(nome)
    existentes = {w.title: w for w in sh.worksheets()}
    candidatos = [titulo]
    if nome == WS_VISITAS:  # aceita a aba que já existe na planilha (ex.: "aba_visitas")
        candidatos += ["Visitas", "aba_visitas", "Página1", "Sheet1"]
    titulo_ok = next((c for c in candidatos if c in existentes), None)
    try:
        if titulo_ok is None:
            raise gspread.WorksheetNotFound(titulo)
        ws = existentes[titulo_ok]
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=titulo, rows=1000, cols=max(len(colunas), 12))
        ws.update(values=[colunas], range_name="A1")
        return ws, list(colunas)
    cab = ws.row_values(1)
    if not cab:
        ws.update(values=[colunas], range_name="A1")
        return ws, list(colunas)
    faltando = [c for c in colunas if c not in cab]
    if faltando:  # aba antiga com cabeçalho diferente: acrescenta as colunas que faltam
        cab = cab + faltando
        if ws.col_count < len(cab):
            ws.add_cols(len(cab) - ws.col_count)
        ws.update(values=[cab], range_name="A1")
    return ws, cab


def diagnosticar_gsheets():
    """Testa a conexão passo a passo e devolve (ok, lista de mensagens)."""
    msgs = []
    try:
        chaves = list(st.secrets.keys())
    except Exception as e:
        return False, [f"❌ Os Secrets não puderam ser lidos (formato TOML inválido?). Detalhe: {e}"]
    if _cfg_gsheets() is None:
        msgs.append("❌ Falta o spreadsheet_id nos Secrets (bloco [gsheets]).")
    if _info_conta() is None:
        if "gcp_service_account_json" in chaves:
            msgs.append("❌ gcp_service_account_json não é um JSON válido: cole o conteúdo do arquivo .json inteiro, "
                        "de { até }, entre três aspas simples.")
        else:
            msgs.append("❌ Faltam as credenciais da conta de serviço (gcp_service_account_json).")
    if msgs:
        msgs.append(f"Blocos encontrados nos Secrets: {chaves or 'nenhum'}")
        return False, msgs
    msgs.append("✅ Secrets encontrados.")
    try:
        import gspread  # noqa: F401
        msgs.append("✅ Biblioteca gspread instalada.")
    except Exception:
        return False, msgs + ["❌ gspread não instalado: confira se o requirements.txt está na raiz do repositório."]
    conta = _info_conta()
    email = conta.get("client_email", "?")
    msgs.append(f"ℹ️ E-mail da conta de serviço: {email}")
    if "BEGIN PRIVATE KEY" not in str(conta.get("private_key", "")):
        return False, msgs + ["❌ private_key inválida: use gcp_service_account_json com o .json inteiro."]
    corpo = re.sub(r"-----[^-]+-----|\s", "", conta["private_key"])
    msgs.append(f"ℹ️ Tamanho da chave: {len(corpo)} caracteres (o normal fica entre 1.620 e 1.630).")
    try:
        _abrir_planilha.clear()
        sh = _abrir_planilha()
        msgs.append(f"✅ Planilha aberta: {sh.title}")
        msgs.append(f"ℹ️ Abas: {', '.join(w.title for w in sh.worksheets())}")
    except Exception as e:
        txt = f"{type(e).__name__}: {e}"
        dica = ""
        if "PERMISSION" in txt.upper() or "403" in txt:
            dica = (f" → Compartilhe a planilha com {email} como EDITOR, e confirme que a Google Sheets API "
                    "e a Google Drive API estão ativadas no projeto do Google Cloud.")
        elif "404" in txt or "NOT FOUND" in txt.upper() or "SpreadsheetNotFound" in txt:
            dica = " → O spreadsheet_id está errado, ou a planilha não foi compartilhada com a conta de serviço."
        elif any(t in txt for t in ("invalid_grant", "JWT", "PEM")) or "key" in txt.lower():
            dica = " → Problema na chave: gere uma nova chave JSON e cole de novo nos Secrets."
        return False, msgs + [f"❌ Não abriu a planilha. {txt[:300]}{dica}"]
    try:
        ws, cab = _ws(WS_VISITAS, COLS_VISITAS)
        msgs.append(f"✅ Aba de visitas: '{ws.title}' (colunas: {', '.join(cab)})")
    except Exception as e:
        return False, msgs + [f"❌ Erro ao preparar a aba de visitas: {e}"]
    ler_tabela.clear()
    return True, msgs


def _csv_local(nome):
    os.makedirs(PASTA_LOCAL, exist_ok=True)
    return os.path.join(PASTA_LOCAL, f"{nome}.csv")


def _ler(nome, colunas):
    if gsheets_configurado():
        ws, _ = _ws(nome, colunas)
        valores = ws.get_all_values()
        if len(valores) <= 1:
            return pd.DataFrame(columns=colunas)
        df = pd.DataFrame(valores[1:], columns=valores[0])
    else:
        caminho = _csv_local(nome)
        if not os.path.exists(caminho):
            return pd.DataFrame(columns=colunas)
        df = pd.read_csv(caminho, dtype=str, keep_default_na=False)
    for c in colunas:
        if c not in df.columns:
            df[c] = ""
    df = df.replace("", pd.NA)
    return df.dropna(how="all")


@st.cache_data(ttl=60, show_spinner=False)
def ler_tabela(nome, colunas):
    return _ler(nome, list(colunas))


@st.cache_data(ttl=300, show_spinner=False)
def ler_base_persistida():
    return _ler(WS_BASE, COMP_COLS)


def acrescentar_linhas(nome, colunas, linhas):
    """linhas: lista de dicts."""
    if not linhas:
        return
    if gsheets_configurado():
        ws, cab = _ws(nome, colunas)
        valores = [["" if pd.isna(l.get(c, "")) else str(l.get(c, "")) for c in cab] for l in linhas]
        ws.append_rows(valores, value_input_option="RAW")
    else:
        caminho = _csv_local(nome)
        novo = pd.DataFrame(linhas, columns=colunas)
        existe = os.path.exists(caminho)
        if existe:
            cab = list(pd.read_csv(caminho, nrows=0).columns)
            if [c for c in colunas if c not in cab]:  # arquivo antigo sem as colunas novas: regrava com elas
                antigo = pd.read_csv(caminho, dtype=str, keep_default_na=False)
                pd.concat([antigo, novo.astype(str)], ignore_index=True).to_csv(caminho, index=False)
                ler_tabela.clear()
                return
            novo = novo.reindex(columns=cab)
        novo.to_csv(caminho, mode="a", header=not existe, index=False)
    ler_tabela.clear()


def sobrescrever_base(df):
    df = df[COMP_COLS].fillna("").astype(str)
    if gsheets_configurado():
        ws, _ = _ws(WS_BASE, COMP_COLS)
        ws.clear()
        n_lin, n_col = len(df) + 1, len(COMP_COLS)
        if ws.row_count < n_lin or ws.col_count < n_col:
            ws.resize(rows=max(n_lin, ws.row_count), cols=max(n_col, ws.col_count))
        ws.update(values=[COMP_COLS] + df.values.tolist(), range_name="A1", value_input_option="RAW")
    else:
        df.to_csv(_csv_local(WS_BASE), index=False)
    ler_base_persistida.clear()


def remover_linhas(nome, colunas, mascara_fn):
    """Apaga as linhas em que mascara_fn(df) for True e regrava a aba (uso exclusivo do admin)."""
    if gsheets_configurado():
        ws, cab = _ws(nome, colunas)
        valores = ws.get_all_values()
        if len(valores) <= 1:
            return 0
        df = pd.DataFrame(valores[1:], columns=valores[0])
        apagar = mascara_fn(df)
        manter = df[~apagar]
        ws.clear()
        ws.update(values=[valores[0]] + manter.values.tolist(), range_name="A1", value_input_option="RAW")
    else:
        caminho = _csv_local(nome)
        if not os.path.exists(caminho):
            return 0
        df = pd.read_csv(caminho, dtype=str, keep_default_na=False)
        apagar = mascara_fn(df)
        df[~apagar].to_csv(caminho, index=False)
    ler_tabela.clear()
    return int(apagar.sum())


def apagar_base_persistida():
    if gsheets_configurado():
        ws, _ = _ws(WS_BASE, COMP_COLS)
        ws.clear()
        ws.update(values=[COMP_COLS], range_name="A1")
    else:
        caminho = _csv_local(WS_BASE)
        if os.path.exists(caminho):
            os.remove(caminho)
    ler_base_persistida.clear()


# ============================================================
# CARGA E PADRONIZAÇÃO DA BASE
# ============================================================
def mapa_escolas_canonicas(nomes):
    """chave normalizada -> nome de exibição (prefere a grafia em MAIÚSCULAS, a mais frequente)."""
    s = pd.Series(list(nomes)).dropna().astype(str).str.strip()
    s = s.str.replace(r"\s+", " ", regex=True)
    df = pd.DataFrame({"nome": s, "k": s.map(key_escola)})
    df["maiusc"] = df["nome"].str.upper() == df["nome"]
    df = (df.groupby(["k", "nome", "maiusc"]).size().reset_index(name="n")
            .sort_values(["k", "maiusc", "n"], ascending=[True, False, False]))
    return df.drop_duplicates("k").set_index("k")["nome"].to_dict()


def padronizar_comp(comp):
    comp = comp.copy()
    comp.columns = [str(c).strip() for c in comp.columns]
    if "Rendimento (%)" in comp.columns and "Rendimento" not in comp.columns:
        comp = comp.rename(columns={"Rendimento (%)": "Rendimento"})
    if "Status plataforma" not in comp.columns or comp["Status plataforma"].isna().all():
        comp["Status plataforma"] = comp["Situação"]
    for c in COMP_COLS:
        if c not in comp.columns:
            comp[c] = ""
    comp = comp[COMP_COLS]
    comp["Matrícula"] = comp["Matrícula"].map(lambda v: key_mat(v) or str(v))
    for c in ["Professor tutor", "Escola", "Nome", "Série", "Componente", "Plataforma",
              "Status plataforma", "Prova", "Atualizado em", "Rendimento", "Origem"]:
        comp[c] = comp[c].fillna("").astype(str).str.strip()
    comp["Componente"] = comp["Componente"].str.replace(r"\s+", " ", regex=True)
    comp.loc[comp["Origem"] == "", "Origem"] = ORIGEM_BASE_OFICIAL
    comp["Situação"] = comp["Situação"].map(norm_situacao)
    comp["Plataforma"] = comp["Plataforma"].map(lambda p: "Avalia" if "AVALIA" in norm_txt(p) else "Plurall")
    # Escola com grafia única (corrige escolas que apareciam duplicadas: MAIÚSCULA x Título, siglas etc.)
    canon = mapa_escolas_canonicas(comp["Escola"])
    comp["Escola"] = comp["Escola"].map(lambda e: canon.get(key_escola(e), e))
    # Remove linhas 100% duplicadas (mesmo aluno, componente, prova, nota e situação)
    comp = comp.drop_duplicates(subset=["Matrícula", "Plataforma", "Componente", "Prova",
                                        "Rendimento", "Status plataforma"])
    return comp.reset_index(drop=True)


@st.cache_data(show_spinner="Carregando base oficial...")
def carregar_base_inicial(caminho, _mtime):
    xls = pd.ExcelFile(caminho)
    comp = pd.read_excel(xls, sheet_name="Base componentes", dtype={"Matrícula": str})
    aba_art = next((s for s in xls.sheet_names if "articulador" in s.lower()), None)
    art = pd.read_excel(xls, sheet_name=aba_art) if aba_art else pd.DataFrame(columns=["Escola", "Assessor(a)"])
    return padronizar_comp(comp), art


def mapear_articuladores(escolas, art):
    """Liga cada escola da base à linha da aba Articuladores (tolera acentos, caixa e nomes truncados)."""
    art = art.copy()
    art["_k"] = art["Escola"].map(key_escola)
    art = art[art["_k"] != ""]
    resultado = {}
    for esc in escolas:
        k = key_escola(esc)
        linha = art[art["_k"] == k]
        if linha.empty:  # nomes cortados em ~80 caracteres na aba Articuladores
            linha = art[art["_k"].map(lambda a: len(a) >= 25 and (k.startswith(a) or a.startswith(k)))]
        if not linha.empty:
            r = linha.iloc[0]
            resultado[esc] = {
                "Assessor(a)": str(r.get("Assessor(a)", "") or "Não Informado").strip(),
                "Articulador(a)": str(r.get("Articulador(a)", "") or "").strip(),
            }
    return resultado


def consolidar_plataforma(comp):
    """1 linha por aluno x plataforma (mesma regra da planilha tratada)."""
    c = comp.copy()
    c["_nap"] = c["Situação"] == NAP
    c["_nav"] = c["Situação"] == NAV
    c["_pend"] = c["Componente"].where(c["Situação"] != AP)
    g = c.groupby(["Matrícula", "Plataforma"], sort=False)
    df = g.agg(**{
        "Professor tutor": ("Professor tutor", "first"),
        "Escola": ("Escola", "first"),
        "Nome": ("Nome", "first"),
        "Origem": ("Origem", "first"),
        "Série": ("Série", lambda x: " / ".join(sorted(set(v for v in x if v)))),
        "Componentes": ("Componente", "size"),
        "_nap": ("_nap", "any"),
        "_nav": ("_nav", "any"),
        "Pendências": ("_pend", lambda x: ", ".join(sorted(set(v for v in x.dropna())))),
    }).reset_index()
    df["Situação do aluno"] = AP
    df.loc[df["_nav"], "Situação do aluno"] = NAV
    df.loc[df["_nap"], "Situação do aluno"] = NAP
    return df.drop(columns=["_nap", "_nav"])


def consolidar_alunos(cons):
    """1 linha por aluno (une Plurall + Avalia). Liberado = sem nenhuma pendência em nenhuma plataforma."""
    if cons.empty:
        return pd.DataFrame(columns=["Matrícula", "Nome", "Escola", "Professor tutor", "Assessor(a)",
                                     "Plataforma", "Série", "Situação do aluno", "Pendências"])
    g = cons.groupby("Matrícula", sort=False)
    df = g.agg(**{
        "Nome": ("Nome", "first"),
        "Escola": ("Escola", "first"),
        "Origem": ("Origem", lambda x: ORIGEM_BASE_OFICIAL if (x == ORIGEM_BASE_OFICIAL).any() else x.iloc[0]),
        "Professor tutor": ("Professor tutor", "first"),
        "Assessor(a)": ("Assessor(a)", "first"),
        "Plataforma": ("Plataforma", lambda x: " + ".join(sorted(set(x)))),
        "Série": ("Série", "first"),
        "Situação do aluno": ("Situação do aluno", situacao_agregada),
        "Pendências": ("Pendências", lambda x: "; ".join(v for v in x if v)),
    }).reset_index()
    return df


def restaurar_notas_1o_ciclo(comp, comp_ini):
    """Linhas do Plurall 'Aprovado' que vieram do Redash do 2º ciclo com nota abaixo de 60% são aprovações
    do 1º ciclo mantidas (o Redash traz 0%). Devolve a nota do 1º ciclo, da planilha tratada."""
    rend = pd.to_numeric(comp["Rendimento"].astype(str).str.replace(",", "."), errors="coerce")
    alvo = (comp["Plataforma"] == "Plurall") & (comp["Situação"] == AP) & \
           comp["Prova"].astype(str).str.contains("2º", na=False) & (rend.isna() | (rend < 60))
    if not alvo.any():
        return comp
    comp = comp.copy()
    ini = comp_ini[(comp_ini["Plataforma"] == "Plurall") & (comp_ini["Situação"] == AP)].copy()
    ini["_k"] = ini["Matrícula"].map(key_mat) + "|" + ini["Componente"].map(key_comp)
    nota_ini = ini.drop_duplicates("_k").set_index("_k")["Rendimento"]
    chave = comp.loc[alvo, "Matrícula"].map(key_mat) + "|" + comp.loc[alvo, "Componente"].map(key_comp)
    comp.loc[alvo, "Rendimento"] = chave.map(nota_ini).fillna("—").values
    comp.loc[alvo, "Status plataforma"] = STATUS_AP_1C
    comp.loc[alvo, "Prova"] = "Aprovação do 1º ciclo (mantida)"
    return comp


@st.cache_data(ttl=300, show_spinner="Atualizando painel...")
def obter_dados():
    caminho = EXCEL_DEFAULT
    comp_ini, art = carregar_base_inicial(caminho, os.path.getmtime(caminho))
    origem = "Base inicial (planilha tratada)"
    try:
        persistida = ler_base_persistida()
        if persistida is not None and len(persistida) > 0:
            comp = padronizar_comp(persistida)
            # remove estudantes de outra DIREC incluídos por engano (Redash de 16/11 com o filtro antigo)
            fora_direc = comp["Matrícula"].map(key_mat).isin(MATRICULAS_OUTRA_DIREC) & \
                comp["Origem"].astype(str).str.startswith("Incluído")
            if fora_direc.any():
                comp = comp[~fora_direc].reset_index(drop=True)
            comp = restaurar_notas_1o_ciclo(comp, comp_ini)
            origem = "Base atualizada (salva no armazenamento)"
        else:
            comp = comp_ini
    except Exception as e:
        comp = comp_ini
        origem = f"Base inicial (não foi possível ler a base salva: {e})"
    mapa = mapear_articuladores(comp["Escola"].unique(), art)
    comp["Assessor(a)"] = comp["Escola"].map(lambda e: mapa.get(e, {}).get("Assessor(a)", "Não Informado"))
    cons = consolidar_plataforma(comp)
    cons["Assessor(a)"] = cons["Escola"].map(lambda e: mapa.get(e, {}).get("Assessor(a)", "Não Informado"))
    cons["Articulador(a)"] = cons["Escola"].map(lambda e: mapa.get(e, {}).get("Articulador(a)", ""))
    return comp, cons, mapa, origem


def recarregar_tudo():
    obter_dados.clear()
    ler_base_persistida.clear()
    ler_tabela.clear()


# ============================================================
# IMPORTAÇÃO: PLURALL (Redash) e AVALIA
# ============================================================
def identificar_planilha(df, nomes_abas=None):
    cols = {norm_txt(c) for c in df.columns}
    if "EMAIL ALUNO" in cols and "SITUACAO" in cols:
        return "Plurall"
    if "MATRICULA SISTEMA" in cols and "SITUACAO DA AVALIACAO" in cols:
        return "Avalia"
    if nomes_abas and "Base componentes" in nomes_abas:
        return "Base consolidada"
    return None


def _col(df, *alvos):
    mapa = {norm_txt(c): c for c in df.columns}
    for a in alvos:
        if norm_txt(a) in mapa:
            return mapa[norm_txt(a)]
    return None


def preparar_plurall(raw, comp):
    df = raw.copy()
    c_grupo = _col(df, "Grupo")
    if c_grupo:
        df = df[df[c_grupo].astype(str).str.contains(FILTRO_1A_DIREC, case=False, na=False)]
    c_email, c_aluno, c_escola = _col(df, "email_aluno"), _col(df, "aluno"), _col(df, "escola")
    c_prova, c_nome_prova = _col(df, "prova"), _col(df, "name")
    c_rend, c_sit = _col(df, "rendimento (%)", "rendimento"), _col(df, "Situação")

    # matrícula só quando o e-mail é "<matrícula>@...": e-mails fora do padrão (ex.: 1d.nome@educar...)
    # ficam sem matrícula e são identificados pelo nome + escola
    _local = df[c_email].astype(str).str.strip().str.split("@").str[0]
    df["_mk"] = _local.where(_local.str.fullmatch(r"\d{8,}", na=False), "").map(lambda v: key_mat(v) if v else "")
    # Linhas sem e-mail: recupera a matrícula pelo nome (+ escola) do aluno na base
    sem = df["_mk"] == ""
    if sem.any() and c_aluno:
        b = comp.drop_duplicates(["Matrícula"]).copy()
        b["_kn"] = b["Nome"].map(norm_txt)
        b["_ke"] = b["Escola"].map(key_escola)
        por_nome_escola = b.drop_duplicates(["_kn", "_ke"], keep=False).set_index(["_kn", "_ke"])["Matrícula"]
        por_nome = b.drop_duplicates("_kn", keep=False).set_index("_kn")["Matrícula"]
        for i in df.index[sem]:
            kn = norm_txt(df.at[i, c_aluno])
            ke = key_escola(df.at[i, c_escola]) if c_escola else ""
            m = por_nome_escola.get((kn, ke)) or por_nome.get(kn)
            if m:
                df.at[i, "_mk"] = key_mat(m)

    out = pd.DataFrame({
        "_mk": df["_mk"],
        "_ck": df[c_prova].map(key_comp),
        "Componente_raw": df[c_prova].astype(str).str.strip(),
        "Nome_raw": df[c_aluno].astype(str) if c_aluno else "",
        "Escola_raw": df[c_escola].astype(str) if c_escola else "",
        "Prova": df[c_nome_prova].astype(str).str.strip() if c_nome_prova else df[c_prova].astype(str),
        "Status plataforma": df[c_sit].astype(str).str.strip(),
        "_rend": pd.to_numeric(df[c_rend], errors="coerce") if c_rend else pd.NA,
        "Serie_raw": (df[c_nome_prova].astype(str).str.extract(r"(\d+\s*[ºªo°]\s*(?:ano|s[ée]rie))", flags=re.I)[0]
                      .fillna("").str.upper() if c_nome_prova else ""),
    })
    out["Situação"] = out["Status plataforma"].map(norm_situacao)
    out["Rendimento"] = out["_rend"].map(lambda v: "—" if pd.isna(v) else f"{v:g}")
    # Planilha limpa: quando a aprovação do 1º ciclo prevalece, o Redash do 2º ciclo traz 0%.
    # Usa a nota do 1º ciclo (que vem na coluna "Motivo da situação") e marca a linha.
    c_motivo = _col(df, "Motivo da situação")
    if c_motivo:
        motivo = df[c_motivo].astype(str)
        prevalece = motivo.str.contains("1º ciclo", na=False) & motivo.str.contains("prevalece", na=False) \
            & (out["Situação"] == AP).values
        nota_1c = motivo.str.extract(r"1º ciclo \((\d+(?:[.,]\d+)?)%\)")[0].str.replace(",", ".")
        idx = prevalece[prevalece].index
        out.loc[idx, "_rend"] = pd.to_numeric(nota_1c[idx], errors="coerce")
        out.loc[idx, "Rendimento"] = nota_1c[idx].fillna("—")
        out.loc[idx, "Status plataforma"] = STATUS_AP_1C
        out.loc[idx, "Prova"] = "Aprovação do 1º ciclo (mantida)"
    out["_rank"] = out["Situação"].map({AP: 2, NAP: 1, NAV: 0})
    # Mesma prova repetida (refação): fica o melhor resultado
    out = (out.sort_values(["_rank", "_rend"], ascending=False)
              .drop_duplicates(["_mk", "_ck", "Prova"]))
    return out, len(df)


def preparar_avalia(raw):
    df = raw.copy()
    c_direc = _col(df, "DIREC")
    if c_direc:
        df = df[df[c_direc].astype(str).str.contains(FILTRO_1A_DIREC, case=False, na=False)]
    c_mat, c_comp = _col(df, "MATRÍCULA SISTEMA"), _col(df, "COMPONENTE CURRICULAR")
    c_sit, c_nota = _col(df, "SITUAÇÃO DA AVALIAÇÃO"), _col(df, "NOTA FINAL")
    c_nome, c_esc = _col(df, "NOME DO ESTUDANTE"), _col(df, "ESCOLA")
    out = pd.DataFrame({
        "_mk": df[c_mat].map(key_mat),
        "_ck": df[c_comp].map(key_comp),
        "Componente_raw": df[c_comp].astype(str).str.strip(),
        "Nome_raw": df[c_nome].astype(str) if c_nome else "",
        "Escola_raw": df[c_esc].astype(str) if c_esc else "",
        "Prova": "",
        "Status plataforma": df[c_sit].astype(str).str.strip(),
        "Rendimento": df[c_nota].astype(str).str.strip().replace({"-": "—", "nan": "—"}) if c_nota else "—",
        "Serie_raw": df[_col(df, "SÉRIE")].astype(str).str.strip().str.upper() if _col(df, "SÉRIE") else "",
    })
    out["Situação"] = out["Status plataforma"].map(norm_situacao)
    prioridade = {"APROVADO": 5, "REPROVADO": 4, "AGENDADA": 3, "AGUARDANDO INICIO": 2, "NAO AGENDADA": 1}
    out["_rank"] = out["Status plataforma"].map(lambda s: prioridade.get(norm_txt(s), 0))
    out = out.sort_values("_rank", ascending=False).drop_duplicates(["_mk", "_ck"])
    return out, len(df)


def aplicar_atualizacao(comp, novos, plataforma, data_ref_iso, incluir_novos=True):
    """Atualiza a base com o arquivo da plataforma.
    - Para cada (aluno, componente) do arquivo, substitui as linhas da plataforma.
    - O que não aparece no arquivo é mantido (nada é apagado por ausência).
    - APROVADO PREVALECE: componente já aprovado (em qualquer ciclo) não volta a ficar pendente.
    - Estudantes que não estão na base são incluídos (incluir_novos=True), marcados na coluna Origem."""
    comp = comp.copy()
    comp["_mk"] = comp["Matrícula"].map(key_mat)
    comp["_ck"] = comp["Componente"].map(key_comp)
    rotulo_novo = f"Incluído pela importação de {fmt_data_br(data_ref_iso)}"

    sem_matricula = novos[novos["_mk"] == ""]
    novos = novos[novos["_mk"] != ""].copy()
    alunos_base = set(comp["_mk"])

    # Mesmo aluno com matrícula diferente na base: casa por nome + escola (evita contar 2x)
    remapeados = []
    b = comp.drop_duplicates("_mk").copy()
    b["_kne"] = b["Nome"].map(norm_txt) + "|" + b["Escola"].map(key_escola)
    mapa_ne = b.drop_duplicates("_kne", keep=False).set_index("_kne")["_mk"]
    fora_idx = ~novos["_mk"].isin(alunos_base)
    for i in novos.index[fora_idx]:
        k = norm_txt(novos.at[i, "Nome_raw"]) + "|" + key_escola(novos.at[i, "Escola_raw"])
        if k in mapa_ne.index:
            remapeados.append((novos.at[i, "_mk"], mapa_ne[k], novos.at[i, "Nome_raw"]))
            novos.at[i, "_mk"] = mapa_ne[k]

    fora = novos[~novos["_mk"].isin(alunos_base)]
    meta_novos = pd.DataFrame()
    if incluir_novos and len(fora):
        escolas_base = comp.drop_duplicates("Escola")[["Escola"]].copy()
        escolas_base["_ke"] = escolas_base["Escola"].map(key_escola)
        canon = escolas_base.set_index("_ke")["Escola"].to_dict()
        tutor_escola = (comp[comp["Professor tutor"] != ""].groupby("Escola")["Professor tutor"]
                        .agg(lambda x: x.mode().iat[0]).to_dict())

        def escola_canon(nome):
            k = key_escola(nome)
            if k in canon:
                return canon[k]
            for kb, nb in canon.items():  # nomes cortados / abreviados
                if len(k) >= 25 and (kb.startswith(k) or k.startswith(kb)):
                    return nb
            return " ".join(str(nome).split()).upper()

        f1 = fora.sort_values("Serie_raw", ascending=False).drop_duplicates("_mk")
        meta_novos = pd.DataFrame({
            "_mk": f1["_mk"].values,
            "Matrícula": f1["_mk"].values,
            "Nome": f1["Nome_raw"].map(lambda v: " ".join(str(v).split()).upper()).values,
            "Escola": f1["Escola_raw"].map(escola_canon).values,
            "Série": f1["Serie_raw"].values,
        })
        meta_novos["Professor tutor"] = meta_novos["Escola"].map(tutor_escola).fillna("Sem professor tutor")
        meta_novos["Origem"] = rotulo_novo
        meta_novos = meta_novos.set_index("_mk")
        nao_incluidos = fora.iloc[0:0]
    else:
        nao_incluidos = fora
        novos = novos[novos["_mk"].isin(alunos_base)]

    eh_plat = comp["Plataforma"] == plataforma

    # Aprovado prevalece: se a base já tem o componente aprovado e o arquivo novo não traz aprovação, mantém
    aprovados_base = set(zip(comp.loc[eh_plat & (comp["Situação"] == AP), "_mk"],
                             comp.loc[eh_plat & (comp["Situação"] == AP), "_ck"]))
    novo_tem_ap = novos.groupby(["_mk", "_ck"])["Situação"].agg(lambda x: (x == AP).any())
    manter = {k for k, tem in novo_tem_ap.items() if (not tem) and k in aprovados_base}
    # Não aprovado no 1º ciclo + prova do 2º ciclo não realizada -> continua Não aprovado
    # (só vale para reprovação do 1º ciclo: linhas da base sem prova do 2º ciclo)
    eh_1c = ~comp["Prova"].astype(str).str.contains("2º", na=False)
    nap_1c = set(zip(comp.loc[eh_plat & eh_1c & (comp["Situação"] == NAP), "_mk"],
                     comp.loc[eh_plat & eh_1c & (comp["Situação"] == NAP), "_ck"]))
    so_nav = novos.groupby(["_mk", "_ck"])["Situação"].agg(lambda x: (x == NAV).all())
    manter_nap = {k for k, nav in so_nav.items() if nav and k in nap_1c}
    manter |= manter_nap
    if manter:
        chave_novos = pd.Series(list(zip(novos["_mk"], novos["_ck"])), index=novos.index)
        novos = novos[~chave_novos.isin(manter)]

    chaves_novas = pd.MultiIndex.from_arrays([novos["_mk"], novos["_ck"]]).unique()
    idx_comp = pd.MultiIndex.from_arrays([comp["_mk"], comp["_ck"]])
    substituir = eh_plat & idx_comp.isin(chaves_novas)

    chaves_base_plat = set(zip(comp.loc[eh_plat, "_mk"], comp.loc[eh_plat, "_ck"]))
    alunos_novos = set(meta_novos.index)
    n_novos_comp = sum(1 for k in zip(novos["_mk"], novos["_ck"])
                       if k not in chaves_base_plat and k[0] not in alunos_novos)

    meta = pd.concat([comp[eh_plat], comp[~eh_plat]]).drop_duplicates("_mk").set_index("_mk")
    nome_comp = (comp.drop_duplicates(["_mk", "_ck"]).set_index(["_mk", "_ck"])["Componente"])
    nome_comp_geral = comp.drop_duplicates("_ck").set_index("_ck")["Componente"]

    linhas = []
    for r in novos.to_dict("records"):
        m = meta.loc[r["_mk"]] if r["_mk"] in meta.index else meta_novos.loc[r["_mk"]]
        comp_nome = nome_comp.get((r["_mk"], r["_ck"])) or nome_comp_geral.get(r["_ck"]) or r["Componente_raw"]
        linhas.append({
            "Professor tutor": m["Professor tutor"], "Escola": m["Escola"], "Matrícula": m["Matrícula"],
            "Nome": m["Nome"], "Série": m["Série"], "Componente": comp_nome,
            "Rendimento": r["Rendimento"], "Situação": r["Situação"], "Status plataforma": r["Status plataforma"],
            "Plataforma": plataforma, "Prova": r["Prova"], "Atualizado em": data_ref_iso,
            "Origem": m.get("Origem", ORIGEM_BASE_OFICIAL) or ORIGEM_BASE_OFICIAL,
        })
    novo_comp = pd.concat([comp.loc[~substituir, COMP_COLS], pd.DataFrame(linhas, columns=COMP_COLS)],
                          ignore_index=True)

    incluidos = meta_novos.reset_index(drop=True)[["Matrícula", "Nome", "Escola", "Série", "Professor tutor"]] \
        if len(meta_novos) else pd.DataFrame()
    if len(incluidos):
        incluidos["Plataforma"] = plataforma
    stats = {
        "linhas_validas": len(novos),
        "componentes_atualizados": int(substituir.sum()),
        "componentes_novos": n_novos_comp,
        "aprovados_mantidos": len(manter) - len(manter_nap),
        "nao_aprovados_mantidos": len(manter_nap),
        "fora_da_base": pd.concat([sem_matricula, nao_incluidos]),
        "incluidos": incluidos,
        "remapeados": remapeados,
    }
    return novo_comp, stats


def comparar_situacoes(cons_antes, cons_depois):
    a = cons_antes[["Matrícula", "Plataforma", "Situação do aluno"]].rename(columns={"Situação do aluno": "Antes"})
    d = cons_depois[["Matrícula", "Plataforma", "Nome", "Escola", "Situação do aluno"]].rename(
        columns={"Situação do aluno": "Depois"})
    m = d.merge(a, on=["Matrícula", "Plataforma"], how="left")
    m["Antes"] = m["Antes"].fillna("(sem registro)")
    return m[m["Antes"] != m["Depois"]].reset_index(drop=True)


def mascara_novos(alunos):
    """True para os estudantes novos: incluídos pelas importações do 2º ciclo e que não estavam no 1º ciclo
    (nem na planilha tratada, nem na master, nem no Redash do 1º ciclo). Mesma regra da coluna 'Novato'."""
    if alunos.empty:
        return pd.Series(False, index=alunos.index)
    try:
        _, mks_1c, nomes_1c = referencias_1o_ciclo()
    except Exception:
        mks_1c, nomes_1c = set(), set()
    incluido = alunos["Origem"].astype(str).str.startswith("Incluído")
    ja_1c = alunos["Matrícula"].map(key_mat).isin(mks_1c) | alunos["Nome"].map(norm_txt).isin(nomes_1c)
    return incluido & ~ja_1c


RECORTE_TODOS, RECORTE_BASE = "Todos", "Base 1º ciclo"


def calcular_snapshot(cons, import_id, data_ref_iso, fonte):
    """Um marco por escola, gravado duas vezes: com todos os estudantes e só com a base do 1º ciclo."""
    uni = consolidar_alunos(cons)
    registro = agora().strftime("%Y-%m-%d %H:%M:%S")
    linhas = []
    for recorte, alunos in ((RECORTE_TODOS, uni), (RECORTE_BASE, uni[~mascara_novos(uni)])):
        for esc, g in alunos.groupby("Escola"):
            vc = g["Situação do aluno"].value_counts()
            linhas.append({
                "Import_ID": import_id, "Data_Referencia": data_ref_iso, "Data_Registro": registro,
                "Fonte": fonte, "Escola": esc,
                "Professor_tutor": g["Professor tutor"].mode().iat[0] if len(g) else "",
                "Assessor": g["Assessor(a)"].mode().iat[0] if len(g) else "",
                "Total": len(g), "Aprovados": int(vc.get(AP, 0)),
                "Nao_Aprovados": int(vc.get(NAP, 0)), "Nao_Avaliados": int(vc.get(NAV, 0)),
                "Recorte": recorte,
            })
    return linhas


def registrar_marco(cons, data_ref_iso, fonte):
    import_id = agora().strftime("%Y%m%d%H%M%S") + "-" + uuid.uuid4().hex[:4]
    acrescentar_linhas(WS_HIST, COLS_HIST, calcular_snapshot(cons, import_id, data_ref_iso, fonte))
    return import_id


def processar_importacao(arquivos_lidos, data_ref, comp_atual, cons_atual, mapa_art):
    """arquivos_lidos: lista de (nome_arquivo, tipo, DataFrame)."""
    data_ref_iso = data_ref.isoformat()
    import_id = agora().strftime("%Y%m%d%H%M%S") + "-" + uuid.uuid4().hex[:4]
    comp = comp_atual[COMP_COLS].copy()
    total_lidas, atualizados, novos_comp, mantidos, nap_mantidos = 0, 0, 0, 0, 0
    fora_lista, fontes, incluidos_lista, remapeados = [], [], [], []
    for nome_arq, tipo, df in arquivos_lidos:
        if tipo == "Plurall":
            novos, lidas = preparar_plurall(df, comp)
        else:
            novos, lidas = preparar_avalia(df)
        comp, stt = aplicar_atualizacao(comp, novos, tipo, data_ref_iso)
        total_lidas += lidas
        atualizados += stt["componentes_atualizados"]
        novos_comp += stt["componentes_novos"]
        mantidos += stt["aprovados_mantidos"]
        nap_mantidos += stt["nao_aprovados_mantidos"]
        remapeados += stt["remapeados"]
        if len(stt["incluidos"]):
            incluidos_lista.append(stt["incluidos"])
        fontes.append(tipo)
        if len(stt["fora_da_base"]):
            f = stt["fora_da_base"][["_mk", "Nome_raw", "Escola_raw", "Componente_raw", "Situação"]].copy()
            f.columns = ["Matrícula", "Nome", "Escola", "Componente", "Situação"]
            f["Matrícula"] = f["Matrícula"].replace("", "(sem matrícula/e-mail)")
            f["Plataforma"] = tipo
            fora_lista.append(f)

    comp = padronizar_comp(comp)
    cons_novo = consolidar_plataforma(comp)
    cons_novo["Assessor(a)"] = cons_novo["Escola"].map(lambda e: mapa_art.get(e, {}).get("Assessor(a)", "Não Informado"))
    mudancas = comparar_situacoes(cons_atual, cons_novo)

    # Persistência: base atual, log de mudanças, marco para o gráfico de evolução e registro da importação
    sobrescrever_base(comp)
    acrescentar_linhas(WS_LOG, COLS_LOG, [{
        "Import_ID": import_id, "Data_Referencia": data_ref_iso, "Matrícula": r["Matrícula"],
        "Nome": r["Nome"], "Escola": r["Escola"], "Plataforma": r["Plataforma"],
        "Situacao_anterior": r["Antes"], "Situacao_nova": r["Depois"],
    } for _, r in mudancas.iterrows()])
    fonte_txt = " + ".join(sorted(set(fontes)))
    acrescentar_linhas(WS_HIST, COLS_HIST, calcular_snapshot(cons_novo, import_id, data_ref_iso, fonte_txt))
    fora = pd.concat(fora_lista, ignore_index=True) if fora_lista else pd.DataFrame()
    acrescentar_linhas(WS_IMPORT, COLS_IMPORT, [{
        "Import_ID": import_id, "Data_Importacao": agora().strftime("%Y-%m-%d %H:%M:%S"),
        "Data_Referencia": data_ref_iso, "Fonte": fonte_txt,
        "Arquivos": " | ".join(a[0] for a in arquivos_lidos), "Linhas_lidas": total_lidas,
        "Componentes_atualizados": atualizados, "Componentes_novos": novos_comp,
        "Alunos_mudaram": len(mudancas), "Novos_aprovados": int((mudancas["Depois"] == AP).sum()),
        "Fora_da_base": len(fora),
    }])
    recarregar_tudo()
    return {
        "import_id": import_id, "data_ref": data_ref_iso, "fonte": fonte_txt,
        "linhas_lidas": total_lidas, "atualizados": atualizados, "novos_comp": novos_comp,
        "mudancas": mudancas, "fora": fora, "aprovados_mantidos": mantidos, "nao_aprovados_mantidos": nap_mantidos, "remapeados": remapeados,
        "incluidos": pd.concat(incluidos_lista, ignore_index=True).drop_duplicates("Matrícula")
        if incluidos_lista else pd.DataFrame(),
    }


# ============================================================
# PLANILHA COMPLETA · EJA · NOVATOS · EXTRAÇÃO POR ESCOLA
# ============================================================
PASTA_REF = "referencias"


def _achar_ref(nome):
    """Procura a planilha de referência na pasta 'referencias' e, se não estiver lá, na raiz do repositório."""
    for caminho in (os.path.join(PASTA_REF, nome), nome):
        if os.path.exists(caminho):
            return caminho
    return os.path.join(PASTA_REF, nome)


REF_C1 = _achar_ref("Redash_1o_ciclo.xlsx")
REF_MASTER = _achar_ref("Planilha_master_1o_ciclo.xlsx")
PADRAO_EJA = r"PER[IÍ]ODO|TURMA\s+II\b|SEMESTRE|M[OÓ]DULO|\bEJA\b"
SEM_COMPONENTE = "(sem componente informado)"
COR_EJA, COR_NOVATO, COR_NOVO_HOJE = "DBEAFE", "FEF3C7", "FED7AA"   # azul, amarelo, laranja
COR_FONTE_SIT = {AP: "047857", NAP: "BE123C", NAV: "B45309"}
TURNOS_TURMA = {"M": "MATUTINO", "V": "VESPERTINO", "N": "NOTURNO", "INT": "INTEGRAL", "I": "INTEGRAL"}


def _juntar(valores):
    vistos = {}
    for v in valores:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            continue
        s = " ".join(str(v).split())
        if s and s not in ("-", "—", "nan") and s.upper() not in vistos:
            vistos[s.upper()] = s
    return " / ".join(sorted(vistos.values()))


def _mtime(caminho):
    return os.path.getmtime(caminho) if os.path.exists(caminho) else 0


def refs_de(m=None, r=None):
    """Cadastro da planilha master (série, turno...) e chaves de quem já existia no 1º ciclo
    (master + Redash do 1º ciclo). Usado para turno, série, EJA e novatos."""
    cad = pd.DataFrame(columns=["Escola", "Nome", "Professor tutor", "Plataforma", "Série master", "Turno master"])
    mks, nomes = set(), set()
    if m is not None and len(m):
        m = m.copy().astype(str).replace({"nan": None})
        c_mat, c_nome, c_esc = _col(m, "Matrícula"), _col(m, "Nome"), _col(m, "Escola")
        c_serie, c_turno = _col(m, "Série"), _col(m, "TURNO", "Turno")
        c_tutor, c_plat = _col(m, "Professor tutor"), _col(m, "Plataforma")
        m["_mk"] = m[c_mat].map(key_mat)
        m = m[m["_mk"] != ""]
        agg = {"Escola": (c_esc, "first"), "Nome": (c_nome, "first")}
        if c_tutor:
            agg["Professor tutor"] = (c_tutor, "first")
        if c_plat:
            agg["Plataforma"] = (c_plat, "first")
        if c_serie:
            agg["Série master"] = (c_serie, _juntar)
        if c_turno:
            agg["Turno master"] = (c_turno, lambda x: _juntar(str(v).strip().upper() for v in x if pd.notna(v)))
        cad = m.groupby("_mk").agg(**agg)
        mks |= set(m["_mk"])
        nomes |= set(m[c_nome].map(norm_txt))
    if r is not None and len(r):
        ce, ca = _col(r, "email_aluno"), _col(r, "aluno")
        if ce:
            loc = r[ce].astype(str).str.strip().str.split("@").str[0]
            mks |= set(loc[loc.str.fullmatch(r"\d{8,}", na=False)].map(key_mat))
        if ca:
            nomes |= set(r[ca].map(norm_txt))
    return cad, mks, nomes


@st.cache_data(show_spinner=False)
def carregar_referencias(mt_master, mt_c1):
    m = pd.read_excel(REF_MASTER, dtype=str) if mt_master else None
    r = pd.read_excel(REF_C1) if mt_c1 else None
    return refs_de(m, r)


def referencias_1o_ciclo():
    """Usa as planilhas enviadas na aba de limpeza (se houver nesta sessão); senão, as do repositório."""
    enviadas = st.session_state.get("_refs_enviadas")
    if enviadas is not None:
        return enviadas
    return carregar_referencias(_mtime(REF_MASTER), _mtime(REF_C1))


def situacao_eja(serie):
    """'Sim' se a série é de EJA (períodos, turma II, semestre, módulo); avisa quando também há série regular."""
    partes = [p.strip() for p in str(serie or "").split(" / ") if p.strip()]
    eja = [p for p in partes if re.search(PADRAO_EJA, p, flags=re.I)]
    if not eja:
        return ""
    return "Sim" if len(eja) == len(partes) else "Sim (conferir: também aparece em série regular)"


def turmas_do_redash(df_redash):
    """matrícula -> turma(s) e turno atuais, lidos do class_name do Redash do dia."""
    if df_redash is None:
        return None
    ce, ct = _col(df_redash, "email_aluno"), _col(df_redash, "class_name")
    if not (ce and ct):
        return None
    loc = df_redash[ce].astype(str).str.strip().str.split("@").str[0]
    d = pd.DataFrame({"_mk": loc.where(loc.str.fullmatch(r"\d{8,}", na=False), "").map(lambda v: key_mat(v) if v else ""),
                      "Turma": df_redash[ct].astype(str).str.strip()})
    d = d[d["_mk"] != ""]
    d["Turno turma"] = d["Turma"].str.split("-").str[1].map(lambda c: TURNOS_TURMA.get(str(c).upper(), ""))
    return d.groupby("_mk").agg(Turma=("Turma", _juntar), **{"Turno turma": ("Turno turma", _juntar)})


def _fmt_nota(nota, plataforma, situacao=None, status=""):
    s = str(nota).strip()
    if status == STATUS_AP_1C:
        return f"{s}% (1º ciclo)" if s not in ("", "—", "-", "nan", "None") else "aprovado no 1º ciclo"
    if s in ("", "—", "-", "nan", "None") or (situacao == NAV and s in ("0", "0.0")):
        return "sem nota"
    return f"{s}%" if plataforma == "Plurall" else s


# ============================================================
# BUSCA ATIVA (formulário das escolas) e BASE EJA (série do componente em RAPP)
# ============================================================
WS_BUSCA = "Busca_Ativa"
COLS_BUSCA = ["Escola", "Nome", "Matrícula", "Situação busca ativa", "Relato da escola", "Comprovante",
              "Data da resposta", "Atualizado em"]
WS_EJA = "Base_EJA"
COLS_EJA = ["Matrícula", "Nome", "Escola", "Série atual", "Componente", "Série do componente em RAPP",
            "Classificação EJA", "Observação", "Atualizado em"]
EJA_NAO_RAPP = "Pendência na modalidade EJA (não faz RAPP)"
EJA_REGULAR = "Pendência no ensino regular (faz RAPP)"
EJA_MISTA = "Regular e EJA (faz RAPP pela parte regular – conferir)"
EJA_SEM = "Sem pendência a cobrar (pagou, 2027 ou não consta)"
BUSCA_GRAVE = ("EVADIDO", "TRANSFERIDO", "DEIXOU DE FREQUENTAR")
COR_BUSCA, COR_BUSCA_GRAVE, COR_NAO_RAPP = "FCE7F3", "FECACA", "E5E7EB"   # rosa, vermelho claro, cinza


def classificar_serie_rapp(serie):
    """Classifica a 'série do componente em RAPP' da base EJA. Só quem deve o componente no ensino regular
    faz a prova do RAPP; pendência na modalidade EJA (períodos) é resolvida no próprio EJA."""
    k = norm_txt(serie)
    if not k:
        return ""
    if re.search(r"PAGOU|NAO CONSTA|2027|NAO GERA", k):
        return EJA_SEM
    partes = [norm_txt(p) for p in re.split(r"&|/|\s+e\s+(?=ENSINO|EJA|CURSO)", str(serie), flags=re.I) if norm_txt(p)]
    eja = [p for p in partes if re.search(r"PERIODO|\bEJA\b", p)]
    if eja and len(eja) == len(partes):
        return EJA_NAO_RAPP
    return EJA_MISTA if eja else EJA_REGULAR


def ler_busca_ativa(df):
    """Respostas do formulário (1 linha por escola, 1 coluna por estudante) -> 1 linha por estudante."""
    cols = list(df.columns)
    c_data = next((c for c in cols if "CARIMBO" in norm_txt(c) or norm_txt(c).startswith("DATA")), None)
    c_esc = next((c for c in cols if "ESCOLA" in norm_txt(c)), None)
    if "INDICADOR" in [norm_txt(c) for c in cols]:
        raise ValueError("este arquivo é a planilha de análise (Busca_Ativa_RAPP_situacao.xlsx). Envie a planilha "
                         "de RESPOSTAS baixada do Google Forms: 'Busca Ativa (estudantes do RAPP 2026 - 1ª DIREC) "
                         "(respostas).xlsx' (no Forms: Respostas → Ver no Planilhas → Arquivo → Fazer download → .xlsx).")
    if c_esc is None or not any("[" in str(c) for c in cols):
        raise ValueError("não parece a planilha de respostas do formulário de busca ativa "
                         "(falta a coluna da escola ou as colunas '... [NOME DO ESTUDANTE]').")
    linhas = []
    for _, r in df.iterrows():
        secao = []
        for c in cols:
            nc, v = norm_txt(c), r[c]
            m_ = re.search(r"\[(.+?)\]", str(c))
            if m_ and "SITUACAO" in nc:
                if pd.notna(v) and str(v).strip():
                    secao.append({"Escola": " ".join(str(r[c_esc]).split()), "Nome": " ".join(m_.group(1).split()).upper(),
                                  "Situação busca ativa": str(v).strip(), "Relato da escola": "", "Comprovante": "",
                                  "Data da resposta": str(r[c_data])[:16] if c_data else ""})
            elif nc.startswith("RELATE"):
                if pd.notna(v) and str(v).strip():
                    for p in secao:
                        p["Relato da escola"] = "\n".join(" ".join(x.split()) for x in str(v).splitlines() if x.strip())
            elif nc.startswith("ANEXE"):
                if pd.notna(v) and str(v).strip():
                    for p in secao:
                        p["Comprovante"] = str(v).strip()
                linhas += secao
                secao = []
        linhas += secao
    out = pd.DataFrame(linhas, columns=["Escola", "Nome", "Situação busca ativa", "Relato da escola", "Comprovante",
                                        "Data da resposta"])
    # a mesma escola pode responder mais de uma vez: vale a resposta mais recente de cada estudante
    out["_ke"], out["_kn"] = out["Escola"].map(key_escola), out["Nome"].map(norm_txt)
    out = out.sort_values("Data da resposta").drop_duplicates(["_ke", "_kn"], keep="last")
    return out.drop(columns=["_ke", "_kn"]).reset_index(drop=True)


def casar_por_nome(df, comp):
    """Matrícula do painel para cada linha (nome + escola; se não achar, nome único na rede)."""
    b = comp.drop_duplicates(["Matrícula"]).copy()
    b["_kn"], b["_ke"] = b["Nome"].map(norm_txt), b["Escola"].map(key_escola)
    por_ne = b.drop_duplicates(["_kn", "_ke"], keep=False).set_index(["_kn", "_ke"])["Matrícula"]
    por_n = b.drop_duplicates("_kn", keep=False).set_index("_kn")["Matrícula"]
    return [por_ne.get((norm_txt(n_), key_escola(e_))) or por_n.get(norm_txt(n_)) or ""
            for n_, e_ in zip(df["Nome"], df["Escola"])]


def ler_base_eja(arquivo):
    """Planilha '1ª D - Base estudantes de RAPP 2º Ciclo - EJA': usa a aba que tem 'série do componente em RAPP'."""
    abas = pd.read_excel(arquivo, sheet_name=None, dtype=str)
    alvo = next((d for d in abas.values() if any("SERIE DO COMPONENTE" in norm_txt(c) for c in d.columns)), None)
    if alvo is None:
        if any("REALIZAM" in norm_txt(n_) for n_ in abas):
            raise ValueError("este arquivo é a planilha de análise (EJA_quem_realiza_RAPP.xlsx). Envie a planilha "
                             "original '1ª D - Base estudantes de RAPP 2º Ciclo - EJA.xlsx', a que tem a coluna "
                             "'serie do componente em RAPP'.")
        raise ValueError("nenhuma aba tem a coluna 'serie do componente em RAPP'.")
    d = alvo
    col = lambda *a: _col(d, *a)
    c_serie = next(c for c in d.columns if "SERIE DO COMPONENTE" in norm_txt(c))
    out = pd.DataFrame({
        "Matrícula": d[col("MATRÍCULA", "Matricula")].map(key_mat),
        "Nome": d[col("NOME")].astype(str).str.strip() if col("NOME") else "",
        "Escola": d[col("ESCOLA")].astype(str).str.strip() if col("ESCOLA") else "",
        "Série atual": d[col("SÉRIE ATUAL")].astype(str).str.strip() if col("SÉRIE ATUAL") else "",
        "Componente": d[col("COMPONENTE")].astype(str).str.strip(),
        "Série do componente em RAPP": d[c_serie].fillna("").astype(str).str.strip(),
        "Observação": d[col("Observação")].fillna("").astype(str).str.strip() if col("Observação") else "",
    })
    out["Classificação EJA"] = out["Série do componente em RAPP"].map(classificar_serie_rapp)
    return out[out["Matrícula"] != ""].reset_index(drop=True)


def salvar_tabela(nome, colunas, df):
    """Regrava uma aba inteira (Google Sheets ou CSV local)."""
    df = df.reindex(columns=colunas).fillna("").astype(str)
    if gsheets_configurado():
        ws, _ = _ws(nome, colunas)
        ws.clear()
        if ws.row_count < len(df) + 1 or ws.col_count < len(colunas):
            ws.resize(rows=max(len(df) + 1, ws.row_count), cols=max(len(colunas), ws.col_count))
        ws.update(values=[colunas] + df.values.tolist(), range_name="A1", value_input_option="RAW")
    else:
        df.to_csv(_csv_local(nome), index=False)
    ler_tabela.clear()


def tabelas_marcacao():
    """(busca ativa, base EJA) salvas no painel; vazias se ainda não foram enviadas."""
    try:
        ba = ler_tabela(WS_BUSCA, tuple(COLS_BUSCA)).fillna("")
        ej = ler_tabela(WS_EJA, tuple(COLS_EJA)).fillna("")
    except Exception:
        ba, ej = pd.DataFrame(columns=COLS_BUSCA), pd.DataFrame(columns=COLS_EJA)
    return ba, ej


def relatos_por_estudante(ba):
    """O formulário tem um único campo de relato por escola. Separa o que se refere a cada estudante:
    - frases que citam o estudante pelo nome (nome completo, os 2 ou 3 primeiros nomes, ou primeiro + último)
      vão só para ele, com as frases seguintes que não citam ninguém (continuação do mesmo assunto);
    - frases que não citam ninguém e vêm antes de qualquer nome são o relato geral da escola, que vai só
      para os estudantes marcados como "Outra situação" que não foram citados pelo nome;
    - transferido, evadido etc. sem citação pelo nome ficam sem relato."""
    out = {}
    if ba is None or not len(ba):
        return out
    ba = ba.fillna("")
    for (esc, rel), g in ba.groupby(["Escola", "Relato da escola"], sort=False):
        rel = str(rel).strip()
        if not rel:
            continue
        nomes = {}
        for r in g.to_dict("records"):
            k = key_mat(r.get("Matrícula", "")) or ("NOME:" + norm_txt(r["Nome"]) + "|" + key_escola(r["Escola"]))
            nomes[k] = (norm_txt(r["Nome"]).split(), r["Situação busca ativa"])
        # variantes do nome que identificam o estudante sem ambiguidade dentro da escola
        cont = {}
        for k, (p, _) in nomes.items():
            for v in {" ".join(p), " ".join(p[:3]), " ".join(p[:2]), " ".join([p[0], p[-1]]) if len(p) > 1 else ""}:
                if len(v.split()) >= 2:
                    cont.setdefault(v, set()).add(k)
        variantes = {v: ks.pop() for v, ks in cont.items() if len(ks) == 1}
        frases = [f.strip() for f in re.split(r"(?<=[.;!?])\s+|\n+|\s+-{2,}\s+(?=[A-ZÁÉÍÓÚÂÊÔÃÕÇ]{3,}\s)", rel) if f.strip()]
        geral, por_aluno, atuais = [], {}, []
        for f in frases:
            nf = " " + norm_txt(f) + " "
            citados = [k for v, k in sorted(variantes.items(), key=lambda x: -len(x[0])) if " " + v + " " in nf]
            citados = list(dict.fromkeys(citados))
            if citados:
                atuais = citados
                for k in citados:
                    por_aluno.setdefault(k, []).append(f)
            elif atuais:
                for k in atuais:
                    por_aluno[k].append(f)
            else:
                geral.append(f)
        for k, (_, sit) in nomes.items():
            if k in por_aluno:
                out[k] = " ".join(por_aluno[k])
            elif geral and "OUTRA" in norm_txt(sit):
                out[k] = "Relato geral da escola: " + " ".join(geral)
    return out


def marcar_busca_e_eja(est, comp_out):
    """Acrescenta as colunas de busca ativa e de pendência EJA (estudante e componente)."""
    ba, ej = tabelas_marcacao()
    est = est.copy()
    comp_out = comp_out.copy()
    mk_est = est["Matrícula"].map(key_mat)
    # ---- busca ativa: por matrícula (casada ao salvar) ou nome + escola
    sit_ba, rel_ba = {}, {}
    if len(ba):
        for r in ba.to_dict("records"):
            k = key_mat(r.get("Matrícula", "")) or ("NOME:" + norm_txt(r["Nome"]) + "|" + key_escola(r["Escola"]))
            sit_ba[k] = r["Situação busca ativa"]
        rel_ba = relatos_por_estudante(ba)
    k_nome = "NOME:" + est["Nome"].map(norm_txt) + "|" + est["Escola"].map(key_escola)
    est["Busca ativa"] = [sit_ba.get(a) or sit_ba.get(b) or "" for a, b in zip(mk_est, k_nome)]
    est["Relato busca ativa"] = [rel_ba.get(a) or rel_ba.get(b) or "" for a, b in zip(mk_est, k_nome)]
    # ---- base EJA: classificação por matrícula + componente
    cls = {}
    if len(ej):
        grupos = {}
        for r in ej.to_dict("records"):
            grupos.setdefault((key_mat(r["Matrícula"]), key_comp(r["Componente"])), set()).add(r["Classificação EJA"])
        for k, cl in grupos.items():
            cl.discard("")
            if cl == {EJA_NAO_RAPP}:
                cls[k] = EJA_NAO_RAPP
            elif EJA_NAO_RAPP in cl or EJA_MISTA in cl:   # mesma disciplina devida no EJA e no regular
                cls[k] = EJA_MISTA if (cl - {EJA_NAO_RAPP, EJA_SEM}) or EJA_MISTA in cl else EJA_NAO_RAPP
            elif EJA_REGULAR in cl:
                cls[k] = EJA_REGULAR
            elif cl:
                cls[k] = EJA_SEM
    comp_out["Pendência EJA (série do componente)"] = [
        cls.get((key_mat(m_), key_comp(c_)), "") if s_ != AP else ""
        for m_, c_, s_ in zip(comp_out["Matrícula"], comp_out["Componente"], comp_out["Situação"])]
    comp_out["Faz RAPP?"] = comp_out["Pendência EJA (série do componente)"].map(
        lambda v: "Não" if v in (EJA_NAO_RAPP, EJA_SEM) else ("Conferir" if v == EJA_MISTA else
                                                              ("Sim" if v == EJA_REGULAR else "")))

    pend = comp_out[comp_out["Situação"] != AP]
    resumo_eja = {}
    for mk, d in pend.groupby(pend["Matrícula"].map(key_mat)):
        c = d["Pendência EJA (série do componente)"]
        if not (c != "").any():
            continue
        n_eja, n_sem = int((c == EJA_NAO_RAPP).sum()), int((c == EJA_SEM).sum())
        n_mista, n_reg = int((c == EJA_MISTA).sum()), int((c == EJA_REGULAR).sum())
        n_fora = n_eja + n_sem          # pendências que NÃO são cobradas no RAPP
        n_faz = len(d) - n_fora          # regular, mista ou componente sem registro na base EJA
        if n_faz == 0:
            resumo_eja[mk] = ("Não faz RAPP: pendência só na modalidade EJA" if n_sem == 0 else
                              "Não faz RAPP: sem pendência a cobrar" if n_eja == 0 else
                              "Não faz RAPP: pendência no EJA ou sem pendência a cobrar")
        elif n_mista:
            resumo_eja[mk] = "Conferir: o mesmo componente aparece como regular e EJA"
        elif n_fora:
            resumo_eja[mk] = f"Faz RAPP em parte: {n_faz} de {len(d)} pendências (as outras são do EJA ou nada a cobrar)"
        else:
            resumo_eja[mk] = "Faz RAPP: pendência no ensino regular"
    est["Pendência EJA"] = mk_est.map(resumo_eja).fillna("")
    return est, comp_out


def montar_tabelas(comp, data_ref_iso=None, turmas=None, comp_painel=None):
    """Monta (estudantes, componentes) com série, turno, EJA e novatos.
    Novato = estudante que não está na base oficial, na planilha master nem no Redash do 1º ciclo.
    comp_painel (opcional): base atual do painel, para saber em que data cada novato entrou."""
    cad, mks_1c, nomes_1c = referencias_1o_ciclo()
    c = comp.copy()
    c["_mk"] = c["Matrícula"].map(key_mat)
    if c.empty:
        return pd.DataFrame(), pd.DataFrame()
    data_ref_br = fmt_data_br(data_ref_iso) if data_ref_iso else ""

    # data em que cada estudante incluído entrou (o painel guarda na coluna Origem)
    entrada = {}
    fontes = ([comp_painel] if comp_painel is not None else []) + [c]
    for f in fontes:
        f = f[f["Origem"].astype(str).str.startswith("Incluído")]
        for mk, o in zip(f["Matrícula"].map(key_mat), f["Origem"]):
            m_ = re.search(r"(\d{2}/\d{2}/\d{4})", str(o))
            entrada.setdefault(mk, m_.group(1) if m_ else "")
    oficiais = set(c.loc[c["Origem"] == ORIGEM_BASE_OFICIAL, "_mk"])

    c["Nota"] = [_fmt_nota(n, p, st_, sp) for n, p, st_, sp in
                 zip(c["Rendimento"], c["Plataforma"], c["Situação"], c["Status plataforma"])]
    c["_nota_txt"] = c["Componente"] + " (" + c["Plataforma"] + "): " + c["Nota"] + " – " + c["Situação"]
    c["_pend_txt"] = (c["Componente"] + " (" + c["Situação"] + ")").where(c["Situação"] != AP)

    g = c.groupby("_mk", sort=False)
    est = g.agg(**{
        "Escola": ("Escola", "first"), "Professor tutor": ("Professor tutor", "first"),
        "Matrícula": ("Matrícula", "first"), "Nome": ("Nome", "first"), "Série": ("Série", _juntar),
        "Plataformas": ("Plataforma", _juntar), "Origem": ("Origem", "first"),
        "Situação do aluno": ("Situação", situacao_agregada),
        "Componentes": ("Componente", "size"),
        "Notas por componente": ("_nota_txt", lambda x: "; ".join(x)),
        "Pendências": ("_pend_txt", lambda x: "; ".join(v for v in x.dropna())),
    })
    sit_plat = c.groupby(["_mk", "Plataforma"])["Situação"].agg(situacao_agregada).unstack()
    for p in ("Plurall", "Avalia"):
        est[f"Situação {p}"] = sit_plat[p] if p in sit_plat.columns else pd.NA
        est[f"Situação {p}"] = est[f"Situação {p}"].fillna("—")

    # série e turno: base + planilha master; turma e turno atuais: Redash do dia
    est["Série"] = [_juntar([s, cad["Série master"].get(k, "") if "Série master" in cad else ""])
                    for k, s in zip(est.index, est["Série"])]
    turno_m = cad["Turno master"] if "Turno master" in cad else pd.Series(dtype=str)
    if turmas is not None and len(turmas):
        est["Turma (Redash)"] = est.index.map(lambda k: turmas["Turma"].get(k, ""))
        t_atual = est.index.map(lambda k: turmas["Turno turma"].get(k, ""))
    else:
        est["Turma (Redash)"] = ""
        t_atual = [""] * len(est)
    est["Turno"] = [t or turno_m.get(k, "") for k, t in zip(est.index, t_atual)]
    est["EJA"] = est["Série"].map(situacao_eja)

    def novato(k, nome, origem):
        if k in oficiais or k in mks_1c or norm_txt(nome) in nomes_1c:
            return ""
        d = entrada.get(k, "")
        if data_ref_br and d == data_ref_br:
            return f"Novo hoje ({d})"
        return f"Novato desde {d}" if d else "Novato"
    est["Novato"] = [novato(k, n, o) for k, n, o in zip(est.index, est["Nome"], est["Origem"])]
    est["Observação"] = ""
    est.loc[est["Origem"].astype(str).str.startswith("Incluído") & (est["Novato"] == ""),
            "Observação"] = "Fora da planilha master, mas já fez prova no 1º ciclo"
    est.loc[(est["Notas por componente"].str.contains(re.escape(SEM_COMPONENTE))) & (est["Componentes"] == 1),
            "Observação"] = "Está na planilha master sem componentes informados"

    cols_est = ["Escola", "Professor tutor", "Matrícula", "Nome", "Série", "Turno", "Turma (Redash)", "EJA", "Novato",
                "Situação do aluno", "Situação Plurall", "Situação Avalia", "Componentes", "Notas por componente",
                "Pendências", "Observação"]
    est = est.sort_values(["Escola", "Nome"])[cols_est].reset_index(drop=True)

    flags = est.set_index(est["Matrícula"].map(key_mat))[["Série", "Turno", "EJA", "Novato"]]
    comp_out = c.drop(columns=["Série"]).join(flags, on="_mk")
    comp_out["Prova"] = comp_out["Prova"].replace("", "—")
    cols_comp = ["Escola", "Professor tutor", "Matrícula", "Nome", "Série", "Turno", "EJA", "Novato", "Plataforma",
                 "Componente", "Nota", "Situação", "Status plataforma", "Prova", "Atualizado em"]
    comp_out = comp_out.sort_values(["Escola", "Nome", "Plataforma", "Componente"])[cols_comp].reset_index(drop=True)
    # busca ativa (formulário das escolas) e base EJA (só deve RAPP quem tem pendência no ensino regular)
    est, comp_out = marcar_busca_e_eja(est, comp_out)
    est = est[cols_est[:9] + ["Busca ativa", "Relato busca ativa", "Pendência EJA"] + cols_est[9:]]
    comp_out = comp_out[cols_comp[:8] + ["Faz RAPP?"] + cols_comp[8:] + ["Pendência EJA (série do componente)"]]
    return est, comp_out


def resumo_por_escola(est):
    if est.empty:
        return pd.DataFrame()
    r = est.groupby("Escola").agg(
        Estudantes=("Matrícula", "size"),
        Aprovados=("Situação do aluno", lambda x: int((x == AP).sum())),
        **{"Não aprovados": ("Situação do aluno", lambda x: int((x == NAP).sum())),
           "Não avaliados": ("Situação do aluno", lambda x: int((x == NAV).sum())),
           "EJA": ("EJA", lambda x: int((x != "").sum())),
           "Novatos": ("Novato", lambda x: int((x != "").sum())),
           "Novos hoje": ("Novato", lambda x: int(x.str.startswith("Novo hoje").sum())),
           "Busca ativa": ("Busca ativa", lambda x: int((x != "").sum())),
           "EJA sem RAPP": ("Pendência EJA", lambda x: int(x.str.startswith("Não faz RAPP").sum()))})
    r["Pendentes"] = r["Não aprovados"] + r["Não avaliados"]
    r["% aprovados"] = (100 * r["Aprovados"] / r["Estudantes"]).round(1)
    return r.reset_index()[["Escola", "Estudantes", "Aprovados", "Não aprovados", "Não avaliados", "Pendentes",
                            "% aprovados", "EJA", "Novatos", "Novos hoje", "Busca ativa", "EJA sem RAPP"]
                           ].sort_values("Pendentes", ascending=False)


def resumo_geral(est, titulo, data_ref_iso=None, extras=None):
    vc = est["Situação do aluno"].value_counts() if len(est) else pd.Series(dtype=int)
    linhas = [[titulo, ""]]
    if data_ref_iso:
        linhas.append(["Data de referência", fmt_data_br(data_ref_iso)])
    linhas += [
        ["Estudantes", len(est)],
        ["  Aprovados (sem pendência)", int(vc.get(AP, 0))],
        ["  Não aprovados", int(vc.get(NAP, 0))],
        ["  Não avaliados", int(vc.get(NAV, 0))],
        ["Estudantes de EJA", int((est["EJA"] != "").sum()) if len(est) else 0],
        ["Novatos (não estavam no 1º ciclo)", int((est["Novato"] != "").sum()) if len(est) else 0],
        ["  entraram na planilha pela 1ª vez hoje", int(est["Novato"].str.startswith("Novo hoje").sum()) if len(est) else 0],
    ]
    if len(est) and "Busca ativa" in est:
        ba_ = est.loc[est["Busca ativa"] != "", "Busca ativa"]
        linhas.append(["Estudantes com resposta da busca ativa", len(ba_)])
        for sit, q in ba_.value_counts().items():
            linhas.append([f"  {sit}", int(q)])
        nao_rapp = est["Pendência EJA"].str.startswith("Não faz RAPP")
        linhas += [["Estudantes da base EJA que fazem RAPP (pendência no ensino regular)",
                    int(est["Pendência EJA"].str.startswith("Faz RAPP").sum())],
                   ["Estudantes da base EJA que NÃO fazem RAPP (pendência no EJA ou nada a cobrar)", int(nao_rapp.sum())],
                   ["Estudantes da base EJA para conferir", int(est["Pendência EJA"].str.startswith("Conferir").sum())],
                   ["Estudantes EJA que fazem RAPP só em parte das pendências",
                    int(est["Pendência EJA"].str.startswith("Faz RAPP em parte").sum())],
                   ["Pendentes que fazem RAPP (sem os de pendência só no EJA)",
                    int(((est["Situação do aluno"] != AP) & ~nao_rapp).sum())]]
    linhas += extras or []
    linhas += [["", ""], ["LEGENDA DAS CORES", ""],
               ["Linha laranja", "Novato que aparece pela primeira vez nesta planilha (novo hoje)"],
               ["Linha amarela", "Novato: não estava na planilha master nem no Redash do 1º ciclo"],
               ["Linha azul / célula EJA azul", "Estudante de EJA (série em períodos, turma II, semestre ou módulo)"],
               ["Célula 'Busca ativa' vermelha / rosa", "Evadido, transferido ou deixou de frequentar / outra situação"],
               ["Célula 'Pendência EJA' / 'Faz RAPP?'", "Verde = faz RAPP (pendência no ensino regular); cinza = não faz "
                "(pendência na modalidade EJA – período – ou sem pendência a cobrar); amarelo = conferir"],
               ["Situação do aluno", "Aprovado = sem pendência; Não aprovado = reprovou em algum componente; "
                                     "Não avaliado = tem prova não realizada (e nenhuma reprovação)"]]
    return pd.DataFrame(linhas, columns=["Indicador", "Valor"])


def excel_rapp(abas):
    """abas: {nome: DataFrame}. Linhas pintadas: novo hoje (laranja), novato (amarelo), EJA (azul)."""
    import io
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nome, df in abas.items():
            df.to_excel(w, sheet_name=nome[:31], index=False)
        for nome, df in abas.items():
            ws = w.sheets[nome[:31]]
            for cel in ws[1]:
                cel.font = Font(bold=True, color="FFFFFF")
                cel.fill = PatternFill("solid", fgColor="1F4E79")
                cel.alignment = Alignment(wrap_text=True, vertical="center")
            for i, col in enumerate(df.columns, start=1):
                amostra = [str(col)] + [str(v) for v in df[col].head(300)]
                larg = max(len(s) for s in amostra) + 2
                ws.column_dimensions[get_column_letter(i)].width = min(60 if "Notas" not in str(col) else 90, max(10, larg))
            ws.freeze_panes = "A2"
            if len(df):
                ws.auto_filter.ref = ws.dimensions
            cols = list(df.columns)
            i_sit = [cols.index(c) + 1 for c in cols if str(c).startswith("Situação")]
            i_eja = cols.index("EJA") + 1 if "EJA" in cols else None
            i_ba = [cols.index(c) + 1 for c in cols if c == "Busca ativa"]
            i_rapp = [cols.index(c) + 1 for c in cols if c in ("Pendência EJA", "Faz RAPP?", "Pendência EJA (série do componente)")]
            fill_b, fill_bg, fill_nr = (PatternFill("solid", fgColor=c) for c in (COR_BUSCA, COR_BUSCA_GRAVE, COR_NAO_RAPP))
            tem_flags = "Novato" in cols and "EJA" in cols
            if not (tem_flags or i_sit or i_ba or i_rapp):
                continue
            nov = df["Novato"].astype(str).tolist() if tem_flags else [""] * len(df)
            eja = df["EJA"].astype(str).tolist() if tem_flags else [""] * len(df)
            fill_nh, fill_nv, fill_eja = (PatternFill("solid", fgColor=c) for c in (COR_NOVO_HOJE, COR_NOVATO, COR_EJA))
            fontes = {s: Font(bold=True, color=c) for s, c in COR_FONTE_SIT.items()}
            for r, linha in enumerate(ws.iter_rows(min_row=2, max_row=len(df) + 1), start=0):
                n_, e_ = nov[r], eja[r]
                fill = fill_nh if n_.startswith("Novo hoje") else fill_nv if n_ else fill_eja if e_ else None
                if fill is not None:
                    for cel in linha:
                        cel.fill = fill
                if e_ and i_eja:
                    linha[i_eja - 1].fill = fill_eja
                for j in i_sit:
                    f_ = fontes.get(linha[j - 1].value)
                    if f_ is not None:
                        linha[j - 1].font = f_
                for j in i_ba:
                    v_ = str(linha[j - 1].value or "")
                    if v_:
                        linha[j - 1].fill = fill_bg if any(g in norm_txt(v_) for g in BUSCA_GRAVE) else fill_b
                for j in i_rapp:
                    v_ = str(linha[j - 1].value or "")
                    if v_.startswith("Não") or v_ in (EJA_NAO_RAPP, EJA_SEM):
                        linha[j - 1].fill = fill_nr
                    elif v_.startswith("Conferir") or v_ == EJA_MISTA:
                        linha[j - 1].fill = PatternFill("solid", fgColor="FDE68A")
                    elif v_.startswith("Sim") or v_.startswith("Faz RAPP") or v_ == EJA_REGULAR:
                        linha[j - 1].fill = PatternFill("solid", fgColor="BBF7D0")
    return buf.getvalue()


OPC_EVADIDO = "Evadido/Deixou de frequentar"


def eh_evadido(sit_busca):
    """Busca ativa: evadido ou deixou de frequentar (saem da contagem quando o filtro pede)."""
    k = norm_txt(sit_busca)
    return ("EVADIDO" in k) or ("DEIXOU DE FREQUENTAR" in k)


def situacao_busca_ativa(df):
    """Situação informada na busca ativa para cada linha de df (colunas Matrícula, Nome, Escola)."""
    ba, _ = tabelas_marcacao()
    if df.empty or not len(ba):
        return pd.Series("", index=df.index, dtype=str)
    sit = {}
    for r in ba.to_dict("records"):
        k = key_mat(r.get("Matrícula", "")) or ("NOME:" + norm_txt(r["Nome"]) + "|" + key_escola(r["Escola"]))
        sit[k] = r["Situação busca ativa"]
    mk = df["Matrícula"].map(key_mat)
    kn = "NOME:" + df["Nome"].map(norm_txt) + "|" + df["Escola"].map(key_escola)
    return pd.Series([sit.get(a) or sit.get(b) or "" for a, b in zip(mk, kn)], index=df.index, dtype=str)


def _pdf_base():
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    azul = colors.HexColor("#1F4E79")
    return {
        "azul": azul,
        "tit": ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=13, leading=16, textColor=azul),
        "sub": ParagraphStyle("s", fontName="Helvetica", fontSize=9, leading=12, textColor=colors.HexColor("#374151")),
        "esc": ParagraphStyle("e", fontName="Helvetica-Bold", fontSize=11, leading=14, textColor=azul),
        "cel": ParagraphStyle("c", fontName="Helvetica", fontSize=8, leading=9.5),
        "celb": ParagraphStyle("cb", fontName="Helvetica-Bold", fontSize=8, leading=9.5),
        "cab": ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=8, leading=9.5, textColor=colors.white),
        "cor_sit": {AP: "#047857", NAP: "#BE123C", NAV: "#B45309"},
    }


def _pdf_doc(buf, titulo):
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate
    return SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=10 * mm, rightMargin=10 * mm,
                             topMargin=10 * mm, bottomMargin=12 * mm, title=titulo, author="1ª DIREC - RAPP 2026")


def _pdf_rodape(texto):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.units import mm

    def rodape(canvas, doc_):
        canvas.saveState()
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(colors.HexColor("#6B7280"))
        canvas.drawString(10 * mm, 6 * mm, texto[:150])
        canvas.drawRightString(landscape(A4)[0] - 10 * mm, 6 * mm, f"Página {doc_.page}")
        canvas.restoreState()
    return rodape


def _pdf_bloco_escola(escola, comp, E, tutor="", base_em="", filtro_txt="", titulo_geral=True):
    """Cabeçalho da escola + tabela estudante x componente (lista de flowables)."""
    from reportlab.lib import colors
    from reportlab.lib.units import mm
    from reportlab.platypus import Table, TableStyle, Paragraph, Spacer
    from xml.sax.saxutils import escape
    d = comp.sort_values(["Série", "Nome", "Plataforma", "Componente"])
    vc = d["Situação"].value_counts()
    cs = E["cor_sit"]
    elems = []
    if titulo_geral:
        elems += [Paragraph("RAPP 2026 · Situação dos estudantes por componente", E["tit"]),
                  Paragraph(f"<b>{escape(escola)}</b>", E["sub"])]
    else:
        elems.append(Paragraph(escape(escola), E["esc"]))
    linha = []
    if tutor:
        linha.append(f"Professor(a) tutor(a): {escape(tutor)}")
    if base_em:
        linha.append(f"Dados do painel atualizados em {base_em}")
    if titulo_geral:
        linha.append(f"Gerado em {agora():%d/%m/%Y %H:%M}")
    if linha:
        elems.append(Paragraph(" · ".join(linha), E["sub"]))
    elems.append(Paragraph(
        f"{d['Matrícula'].nunique()} estudantes · {len(d)} componentes: "
        f"<font color='{cs[AP]}'><b>{int(vc.get(AP, 0))} aprovados</b></font> · "
        f"<font color='{cs[NAP]}'><b>{int(vc.get(NAP, 0))} não aprovados</b></font> · "
        f"<font color='{cs[NAV]}'><b>{int(vc.get(NAV, 0))} não avaliados</b></font>"
        + (f" · Filtro: {escape(filtro_txt)}" if filtro_txt else ""), E["sub"]))
    if "Busca ativa" in d.columns:
        ba_alunos = d.drop_duplicates("Matrícula")["Busca ativa"].fillna("").astype(str)
        ba_alunos = ba_alunos[ba_alunos != ""]
        elems.append(Paragraph(
            "Busca ativa: " + (f"{len(ba_alunos)} estudantes com situação informada pela escola ("
                               + ", ".join(f"{q} {s_.lower()}" for s_, q in ba_alunos.value_counts().items()) + ")"
                               if len(ba_alunos) else "a escola ainda não informou a situação de nenhum estudante desta lista"),
            E["sub"]))
    elems.append(Spacer(1, 3 * mm))
    if d.empty:
        elems.append(Paragraph("Nenhum componente com os filtros escolhidos.", E["sub"]))
        return elems
    com_ba = "Busca ativa" in d.columns
    cab = ["Matrícula", "Nome", "Série", "Turno", "Plataforma", "Componente", "Nota", "Situação"]
    dados = [[Paragraph(c, E["cab"]) for c in cab + (["Busca ativa"] if com_ba else [])]]
    for r in d.to_dict("records"):
        sit = r.get("Situação", "")
        linha_ = ([Paragraph(escape(str(r.get(c, "") if c != "Turno" else str(r.get(c, "")).title())), E["cel"])
                   for c in cab[:-1]]
                  + [Paragraph(f"<font color='{cs.get(sit, '#111827')}'><b>{escape(str(sit))}</b></font>", E["cel"])])
        if com_ba:
            ba_ = str(r.get("Busca ativa", "") or "")
            cor_ = "#B91C1C" if any(g in norm_txt(ba_) for g in BUSCA_GRAVE) else "#6D28D9"
            linha_.append(Paragraph(f"<font color='{cor_}'>{escape(ba_)}</font>" if ba_ else "", E["cel"]))
        dados.append(linha_)
    larg_ = [24, 59, 28, 20, 21, 48, 20, 27, 30] if com_ba else [26, 70, 32, 22, 20, 56, 22, 29]
    t = Table(dados, colWidths=[w * mm for w in larg_], repeatRows=1)
    estilo = [("BACKGROUND", (0, 0), (-1, 0), E["azul"]), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
              ("LINEBELOW", (0, 0), (-1, -1), 0.25, colors.HexColor("#D1D5DB")),
              ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5)]
    estilo += [("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F3F6FA")) for i in range(2, len(dados), 2)]
    t.setStyle(TableStyle(estilo))
    elems.append(t)
    return elems


def pdf_escola(escola, comp, tutor="", base_em="", filtro_txt=""):
    """PDF (A4 deitado) com a situação de cada estudante por componente, para o tutor enviar à escola."""
    import io
    buf = io.BytesIO()
    doc = _pdf_doc(buf, f"RAPP - {escola}")
    E = _pdf_base()
    rodape = _pdf_rodape(f"RAPP 2026 · 1ª DIREC · {escola}")
    doc.build(_pdf_bloco_escola(escola, comp, E, tutor, base_em, filtro_txt), onFirstPage=rodape, onLaterPages=rodape)
    return buf.getvalue()


def resumo_escolas_grupo(est):
    """Quantitativo por escola (estudantes únicos), com a linha de total no fim."""
    cols = ["Escola", "Assessor(a)", "Professor tutor", "Estudantes", "Aprovados", "Não aprovados", "Não avaliados",
            "Pendentes", "Busca ativa"]
    if est.empty:
        return pd.DataFrame(columns=cols)
    r = est.groupby("Escola").agg(**{
        "Professor tutor": ("Professor tutor", lambda x: x.mode().iat[0] if len(x.mode()) else ""),
        "Estudantes": ("Matrícula", "size"),
        "Aprovados": ("Situação do aluno", lambda x: int((x == AP).sum())),
        "Não aprovados": ("Situação do aluno", lambda x: int((x == NAP).sum())),
        "Não avaliados": ("Situação do aluno", lambda x: int((x == NAV).sum()))}).reset_index()
    r["Assessor(a)"] = r["Escola"].map(lambda e: MAPA_ART.get(e, {}).get("Assessor(a)", "Não Informado"))
    r["Pendentes"] = r["Não aprovados"] + r["Não avaliados"]
    if "Busca ativa" in est.columns:
        ba_n = est[est["Busca ativa"].fillna("") != ""].groupby("Escola").size()
        ba_g = est[est["Busca ativa"].map(lambda v: any(g in norm_txt(v) for g in ("EVADIDO", "DEIXOU DE FREQUENTAR")))] \
            .groupby("Escola").size()
        r["Busca ativa"] = [f"Respondeu: {int(ba_n[e])}" + (f" ({int(ba_g.get(e, 0))} evad./deixou)" if ba_g.get(e, 0) else "")
                            if e in ba_n.index else "Não respondeu" for e in r["Escola"]]
        n_resp = int(r["Busca ativa"].str.startswith("Respondeu").sum())
    else:
        r["Busca ativa"], n_resp = "", 0
    r = r.sort_values(["Pendentes", "Estudantes"], ascending=False)[cols]
    tot = {"Escola": f"TOTAL ({len(r)} escolas)", "Assessor(a)": "", "Professor tutor": "",
           "Busca ativa": f"{n_resp} de {len(r)} responderam"}
    tot.update({c: int(r[c].sum()) for c in cols[3:8]})
    return pd.concat([r, pd.DataFrame([tot])], ignore_index=True)


def pdf_grupo(tipo, nome, resumo, blocos, base_em="", filtro_txt=""):
    """PDF compilado de um professor tutor ou assessor: tabela-resumo de todas as escolas e, se pedido,
    a lista de estudantes x componentes de cada escola (uma escola por página)."""
    import io
    from reportlab.lib import colors
    from reportlab.lib.units import mm
    from reportlab.platypus import Table, TableStyle, Paragraph, Spacer, PageBreak
    from xml.sax.saxutils import escape
    buf = io.BytesIO()
    doc = _pdf_doc(buf, f"RAPP - {tipo} {nome}")
    E = _pdf_base()
    elems = [Paragraph(f"RAPP 2026 · Situação das escolas · {escape(tipo)}: {escape(nome)}", E["tit"])]
    linha = [f"{len(resumo) - 1} escolas"]
    if base_em:
        linha.append(f"Dados do painel atualizados em {base_em}")
    linha.append(f"Gerado em {agora():%d/%m/%Y %H:%M}")
    if filtro_txt:
        linha.append(f"Filtro: {escape(filtro_txt)}")
    elems += [Paragraph(" · ".join(linha), E["sub"]), Spacer(1, 4 * mm)]
    cab = list(resumo.columns)
    dados = [[Paragraph(c, E["cab"]) for c in cab]]
    for i, r in enumerate(resumo.to_dict("records")):
        total = i == len(resumo) - 1
        st_ = E["celb"] if total else E["cel"]
        dados.append([Paragraph(escape(str(r[c])), st_) for c in cab])
    t = Table(dados, colWidths=[w * mm for w in [78, 25, 25, 21, 21, 23, 23, 21, 40]], repeatRows=1)
    estilo = [("BACKGROUND", (0, 0), (-1, 0), E["azul"]), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
              ("ALIGN", (3, 0), (7, -1), "RIGHT"),
              ("LINEBELOW", (0, 0), (-1, -1), 0.25, colors.HexColor("#D1D5DB")),
              ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
              ("BACKGROUND", (0, len(dados) - 1), (-1, len(dados) - 1), colors.HexColor("#DBEAFE")),
              ("LINEABOVE", (0, len(dados) - 1), (-1, len(dados) - 1), 1, E["azul"])]
    estilo += [("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F3F6FA")) for i in range(2, len(dados) - 1, 2)]
    t.setStyle(TableStyle(estilo))
    elems.append(t)
    for escola, tutor, comp in blocos:
        elems.append(PageBreak())
        elems += _pdf_bloco_escola(escola, comp, E, tutor=tutor, titulo_geral=False)
    rodape = _pdf_rodape(f"RAPP 2026 · 1ª DIREC · {tipo}: {nome}")
    doc.build(elems, onFirstPage=rodape, onLaterPages=rodape)
    return buf.getvalue()


def montar_planilha_completa(result_limpo, df_avalia, data_ref, comp_painel=None):
    """Base oficial do 1º ciclo (planilha tratada + master) + Redash do dia já limpo + Avalia mais recente.
    Traz TODOS os estudantes, inclusive os não avaliados que não aparecem no Redash do dia.
    Não altera a base do painel."""
    iso = data_ref.isoformat()
    comp0, _ = carregar_base_inicial(EXCEL_DEFAULT, os.path.getmtime(EXCEL_DEFAULT))
    comp = comp0[COMP_COLS].copy()

    # estudantes da master que não estão na planilha tratada (a master não informa os componentes)
    cad, _, _ = referencias_1o_ciclo()
    ja_na_base = set(comp["Matrícula"].map(key_mat))
    faltam = [k for k in cad.index if k not in ja_na_base]
    if faltam:
        extra = pd.DataFrame([{
            "Professor tutor": cad.at[k, "Professor tutor"] if "Professor tutor" in cad else "",
            "Escola": cad.at[k, "Escola"], "Matrícula": k, "Nome": cad.at[k, "Nome"],
            "Série": cad.at[k, "Série master"] if "Série master" in cad else "", "Componente": SEM_COMPONENTE,
            "Rendimento": "—", "Situação": NAV, "Status plataforma": "Sem componente informado",
            "Plataforma": cad.at[k, "Plataforma"] if "Plataforma" in cad and pd.notna(cad.at[k, "Plataforma"]) else "Plurall",
            "Prova": "", "Atualizado em": "", "Origem": ORIGEM_BASE_OFICIAL} for k in faltam], columns=COMP_COLS)
        comp = padronizar_comp(pd.concat([comp, extra], ignore_index=True))

    stats = {}
    novos_p, _ = preparar_plurall(result_limpo, comp)
    comp, stats["Plurall"] = aplicar_atualizacao(comp, novos_p, "Plurall", iso)
    if df_avalia is not None:
        novos_a, _ = preparar_avalia(df_avalia)
        comp, stats["Avalia"] = aplicar_atualizacao(comp, novos_a, "Avalia", iso)
    # o "sem componente" sai quando o estudante passa a ter componentes de verdade
    mk_comp = comp["Matrícula"].map(key_mat)
    reais = set(mk_comp[comp["Componente"] != SEM_COMPONENTE])
    comp = padronizar_comp(comp[~((comp["Componente"] == SEM_COMPONENTE) & mk_comp.isin(reais))])

    # o que já entrou no painel e não veio no Redash do dia continua na planilha (com a última situação conhecida)
    retidos = pd.DataFrame(columns=COMP_COLS)
    if comp_painel is not None and len(comp_painel):
        chave = lambda d: list(zip(d["Matrícula"].map(key_mat), d["Plataforma"].astype(str),
                                   d["Componente"].map(norm_txt)))
        ja = set(chave(comp))
        cp = comp_painel[comp_painel["Componente"] != SEM_COMPONENTE]
        cp = cp[[k not in ja for k in chave(cp)]]
        if len(cp):
            retidos = cp[COMP_COLS].copy()
            comp = padronizar_comp(pd.concat([comp, retidos], ignore_index=True))
            mk_comp = comp["Matrícula"].map(key_mat)
            reais = set(mk_comp[comp["Componente"] != SEM_COMPONENTE])
            comp = padronizar_comp(comp[~((comp["Componente"] == SEM_COMPONENTE) & mk_comp.isin(reais))])

    est, comp_out = montar_tabelas(comp, iso, turmas_do_redash(result_limpo), comp_painel)
    fora = pd.DataFrame(columns=list(est.columns) + ["Fora do Redash do dia"])
    est["Fora do Redash do dia"] = ""
    if len(retidos):
        data_br = fmt_data_br(iso)
        mk_ret = retidos["Matrícula"].map(key_mat)
        ult = retidos.assign(_mk=mk_ret).groupby("_mk")["Atualizado em"].agg(
            lambda x: max((v for v in x.astype(str) if v and v != "nan"), default=""))
        comps_ret = retidos.assign(_mk=mk_ret).groupby("_mk")["Componente"].agg(lambda x: ", ".join(sorted(set(x))))
        mk_est = est["Matrícula"].map(key_mat)
        # estudante que só existe no painel: nenhum componente no Redash do dia nem na base oficial
        presentes_dia = set(k for k, _, _ in ja)
        def marca(k):
            if k not in comps_ret.index:
                return ""
            u = f" (última atualização {fmt_data_br(ult[k])})" if ult.get(k) else ""
            if k not in presentes_dia:
                return f"Não consta no Redash de {data_br}: mantida a situação do painel{u}"
            return f"Componentes mantidos do painel, ausentes no Redash de {data_br}: {comps_ret[k]}{u}"
        est["Fora do Redash do dia"] = mk_est.map(marca)
        mk_c = comp_out["Matrícula"].map(key_mat)
        ret_set = set(zip(mk_ret, retidos["Plataforma"].astype(str), retidos["Componente"].map(norm_txt)))
        comp_out["Fora do Redash do dia"] = [
            f"Mantido do painel (não consta no Redash de {data_br})" if (k, p, norm_txt(c_)) in ret_set else ""
            for k, p, c_ in zip(mk_c, comp_out["Plataforma"].astype(str), comp_out["Componente"])]
        fora = est[est["Fora do Redash do dia"] != ""]
    else:
        comp_out["Fora do Redash do dia"] = ""
    n_fora_est = int(est["Fora do Redash do dia"].str.startswith("Não consta").sum())

    sem = []
    for plat, s in stats.items():
        f = s["fora_da_base"]
        if len(f):
            f = f[["Nome_raw", "Escola_raw", "Componente_raw", "Rendimento", "Situação"]].copy()
            f.columns = ["Nome", "Escola", "Componente", "Nota", "Situação"]
            f.insert(0, "Plataforma", plat)
            sem.append(f)
    sem = pd.concat(sem, ignore_index=True) if sem else pd.DataFrame(columns=["Plataforma", "Nome", "Escola", "Componente", "Nota", "Situação"])
    n_sem = sem.drop_duplicates(["Nome", "Escola"]).shape[0] if len(sem) else 0
    resumo = resumo_geral(est, "Planilha completa RAPP · 1ª DIREC", iso, extras=[
        ["Estudantes sem matrícula no Redash (fora da planilha, ver aba 'Sem matrícula')", n_sem],
        ["Estudantes do painel que não constam no Redash do dia (mantidos com a última situação, ver aba 'Fora do Redash')",
         n_fora_est],
        ["Estudantes com algum componente que não consta no Redash do dia (mantido do painel)",
         int(est["Fora do Redash do dia"].str.startswith("Componentes").sum())],
        ["Fontes", "Planilha tratada + master + Redash do 1º ciclo (fim do 1º ciclo), Redash do dia limpo"
                   + (" e Avalia mais recente" if df_avalia is not None else " (Avalia não enviado: mantida a situação anterior)")],
    ])
    return {"estudantes": est, "componentes": comp_out, "sem_matricula": sem, "resumo": resumo,
            "por_escola": resumo_por_escola(est), "comp": comp, "fora": fora}


def planilha_completa_excel(pc):
    est = pc["estudantes"]
    return excel_rapp({
        "Resumo": pc["resumo"],
        "Estudantes": est,
        "Componentes": pc["componentes"],
        "Por escola": pc["por_escola"],
        "Novatos": est[est["Novato"] != ""],
        "EJA": est[est["EJA"] != ""],
        "Busca ativa": est[est["Busca ativa"] != ""],
        "EJA - faz RAPP": est[est["Pendência EJA"] != ""],
        "Fora do Redash": pc.get("fora", est.iloc[0:0]),
        "Sem matrícula": pc["sem_matricula"],
    })


def estilo_linhas(df):
    """Mesmas cores do Excel para st.dataframe."""
    cores = {"nh": f"background-color: #{COR_NOVO_HOJE}", "nv": f"background-color: #{COR_NOVATO}",
             "eja": f"background-color: #{COR_EJA}"}

    def pinta(row):
        n_, e_ = str(row.get("Novato", "")), str(row.get("EJA", ""))
        css = cores["nh"] if n_.startswith("Novo hoje") else cores["nv"] if n_ else cores["eja"] if e_ else ""
        return [css] * len(row)
    return df.style.apply(pinta, axis=1)


# ============================================================
# CARREGAMENTO PRINCIPAL
# ============================================================
if not os.path.exists(EXCEL_DEFAULT):
    st.error(f"Arquivo {EXCEL_DEFAULT} não encontrado no repositório.")
    st.stop()

try:
    df_comp, df_cons, MAPA_ART, ORIGEM_BASE = obter_dados()
except Exception as e:
    st.error(f"Erro ao carregar a base: {e}")
    st.stop()

ARMAZENAMENTO_OK = True
try:
    df_visitas = ler_tabela(WS_VISITAS, tuple(COLS_VISITAS)).copy()
    df_hist = ler_tabela(WS_HIST, tuple(COLS_HIST)).copy()
    df_log = ler_tabela(WS_LOG, tuple(COLS_LOG)).copy()
    df_imports = ler_tabela(WS_IMPORT, tuple(COLS_IMPORT)).copy()
except Exception as e:
    ARMAZENAMENTO_OK = False
    ERRO_ARMAZENAMENTO = str(e)
    df_visitas = pd.DataFrame(columns=COLS_VISITAS)
    df_hist = pd.DataFrame(columns=COLS_HIST)
    df_log = pd.DataFrame(columns=COLS_LOG)
    df_imports = pd.DataFrame(columns=COLS_IMPORT)

# Visitas: compatibilidade com registros antigos (só com Data_Registro)
for c in ["Atendidos", "Aprovados_Liberados", "Presentes"]:
    df_visitas[c] = pd.to_numeric(df_visitas[c], errors="coerce").fillna(0).astype(int)
df_visitas["Data_Visita"] = df_visitas["Data_Visita"].fillna(df_visitas["Data_Registro"])
df_visitas["_data"] = pd.to_datetime(df_visitas["Data_Visita"], errors="coerce", dayfirst=False)
if len(df_visitas):
    canon_v = {key_escola(e): e for e in df_cons["Escola"].unique()}
    df_visitas["Escola"] = df_visitas["Escola"].map(lambda e: canon_v.get(key_escola(e), e))

# Marco inicial automático (1x): situação da base tratada, para o gráfico ter ponto de partida
if ARMAZENAMENTO_OK and df_hist.empty and not st.session_state.get("_marco_inicial_ok"):
    st.session_state["_marco_inicial_ok"] = True
    try:
        registrar_marco(df_cons, DATA_BASE_INICIAL.isoformat(), "Marco inicial (base tratada)")
        df_hist = ler_tabela(WS_HIST, tuple(COLS_HIST)).copy()
    except Exception:
        pass

for c in ["Total", "Aprovados", "Nao_Aprovados", "Nao_Avaliados"]:
    df_hist[c] = pd.to_numeric(df_hist[c], errors="coerce").fillna(0).astype(int)

ESCOLAS = sorted(df_cons["Escola"].unique())

# ============================================================
# NAVEGAÇÃO
# ============================================================
ABA_VISITAS = "Registro de Visitas & Campo"
ABA_ESCOLA = "🏫 Dados de uma Escola"
ABA_GRUPO = "📄 PDFs por Tutor / Assessor"
opcoes_menu = [
    "Visão Geral",
    "Escolas Prioritárias (25)",
    "Todas as Escolas",
    ABA_VISITAS,
    "Detalhamento por Componentes",
    "📁 Atualizar Base de Dados",
    "🧹 Limpeza do Redash",
    ABA_ESCOLA,
    ABA_GRUPO,
    "Relatório Executivo / WhatsApp",
]
KEY_ESC_FORM = "sel_escola_form"
KEY_ESC_CAD = "sel_escola_caderneta"

st.session_state.setdefault("aba_ativa", "Visão Geral")
st.session_state.setdefault("escola_selecionada_visita", "Selecione...")


def ir_para_visita(nome_escola):
    """Callback do ✈️: roda ANTES do próximo rerun, então os widgets já nascem com a escola."""
    st.session_state["escola_selecionada_visita"] = nome_escola
    st.session_state[KEY_ESC_FORM] = nome_escola
    st.session_state[KEY_ESC_CAD] = nome_escola
    st.session_state["aba_ativa"] = ABA_VISITAS


def sincronizar_caderneta():
    esc = st.session_state.get(KEY_ESC_CAD, "Selecione...")
    st.session_state["escola_selecionada_visita"] = esc
    st.session_state[KEY_ESC_FORM] = esc


st.sidebar.markdown("### 🎓 1ª DIREC - Natal/RN")
st.sidebar.markdown("<p style='font-size: 12px; color: #64748b;'>Monitoramento de Ciclos, Visitas e Plataformas</p>",
                    unsafe_allow_html=True)
st.sidebar.markdown("---")
if "_ir_para_aba" in st.session_state:  # navegação pedida por um botão no rerun anterior
    st.session_state["aba_ativa"] = st.session_state.pop("_ir_para_aba")
aba = st.sidebar.radio("Navegação", opcoes_menu, key="aba_ativa")

st.sidebar.markdown("---")
st.sidebar.markdown("🔒 **Área de Gestão / Trava**")
senha_admin = st.sidebar.text_input("Senha de Administrador", type="password", key="key_admin_pass")
try:
    senha_ok = st.secrets.get("admin_password", SENHA_ADMIN)
except Exception:
    senha_ok = SENHA_ADMIN
st.session_state.is_admin = senha_admin == senha_ok
if st.session_state.is_admin:
    st.sidebar.success("🔑 Modo Admin Ativo")
else:
    st.sidebar.caption("🔒 *Exclusões e resets bloqueados.*")

# --- FILTROS GLOBAIS (aplicados em todas as abas) ---
st.sidebar.markdown("---")
st.sidebar.markdown("### 🔍 Filtros Globais")
filtro_assessor = st.sidebar.selectbox("Assessor(a)", ["Todos(as)"] + sorted(df_cons["Assessor(a)"].dropna().unique()))
filtro_tutor = st.sidebar.selectbox("Professor-Tutor", ["Todos(as)"] + sorted(df_cons["Professor tutor"].dropna().unique()))
filtro_escola = st.sidebar.selectbox("Escola", ["Todos(as)"] + ESCOLAS)
filtro_plataforma = st.sidebar.selectbox("Plataforma", ["Todas (Plural & Avalia)", "Plural (Redash)", "Avalia"])

st.sidebar.markdown("---")
if gsheets_configurado() and ARMAZENAMENTO_OK:
    st.sidebar.caption("🟢 Google Sheets conectado")
elif gsheets_configurado():
    st.sidebar.caption(f"🔴 Erro no Google Sheets: {ERRO_ARMAZENAMENTO[:120]}")
else:
    st.sidebar.caption("🟡 Modo local (configure o Google Sheets em secrets para salvar de forma permanente)")
st.sidebar.caption(f"📦 {ORIGEM_BASE}")
with st.sidebar.expander("🔧 Testar conexão com o Google Sheets"):
    if st.button("Testar agora", key="btn_diag"):
        ok_diag, msgs_diag = diagnosticar_gsheets()
        for m_ in msgs_diag:
            st.markdown(m_)
        if ok_diag:
            st.success("Tudo certo! As visitas serão gravadas na planilha.")
            obter_dados.clear()


def filtrar(df, col_plat="Plataforma"):
    out = df
    if filtro_assessor != "Todos(as)":
        out = out[out["Assessor(a)"] == filtro_assessor]
    if filtro_tutor != "Todos(as)":
        out = out[out["Professor tutor"] == filtro_tutor]
    if filtro_escola != "Todos(as)":
        out = out[out["Escola"] == filtro_escola]
    if filtro_plataforma == "Plural (Redash)":
        out = out[out[col_plat] == "Plurall"]
    elif filtro_plataforma == "Avalia":
        out = out[out[col_plat] == "Avalia"]
    return out


cons_f = filtrar(df_cons)
comp_f = filtrar(df_comp)
alunos_f = consolidar_alunos(cons_f)                 # estudantes únicos (filtrados)


novo_f = mascara_novos(alunos_f)
alunos_base_f = alunos_f[~novo_f]                    # só quem já estava no 1º ciclo
alunos_novos_f = alunos_f[novo_f]
escolas_f = set(cons_f["Escola"].unique())


def contar(alunos):
    vc = alunos["Situação do aluno"].value_counts()
    return len(alunos), int(vc.get(AP, 0)), int(vc.get(NAP, 0)), int(vc.get(NAV, 0))


def evolucao_filtrada(recorte=RECORTE_TODOS):
    """Série temporal (último marco de cada data) somando as escolas do filtro atual.
    recorte: 'Todos' (com os estudantes novos) ou 'Base 1º ciclo' (sem os novos). Marcos antigos, gravados antes
    desta separação, valem como 'Todos'; o marco inicial (base tratada) vale para os dois, pois não tinha novos."""
    if df_hist.empty:
        return pd.DataFrame()
    h = df_hist.copy()
    rec = h["Recorte"].fillna("").astype(str).replace("", RECORTE_TODOS) if "Recorte" in h else pd.Series(RECORTE_TODOS, index=h.index)
    if recorte == RECORTE_BASE:
        inicial = h["Fonte"].astype(str).str.startswith("Marco inicial") & (rec == RECORTE_TODOS)
        h = h[(rec == RECORTE_BASE) | inicial]
    else:
        h = h[rec == RECORTE_TODOS]
    if filtro_assessor != "Todos(as)":
        h = h[h["Assessor"] == filtro_assessor]
    if filtro_tutor != "Todos(as)":
        h = h[h["Professor_tutor"] == filtro_tutor]
    if filtro_escola != "Todos(as)":
        h = h[h["Escola"] == filtro_escola]
    if h.empty:
        return pd.DataFrame()
    ultimo = h.sort_values("Data_Registro").groupby("Data_Referencia")["Import_ID"].last()
    h = h[h["Import_ID"].isin(ultimo.values)]
    ev = (h.groupby("Data_Referencia")[["Total", "Aprovados", "Nao_Aprovados", "Nao_Avaliados"]]
            .sum().reset_index().sort_values("Data_Referencia"))
    ev["Data"] = pd.to_datetime(ev["Data_Referencia"])
    return ev


def visitas_filtradas():
    if df_visitas.empty:
        return df_visitas
    return df_visitas[df_visitas["Escola"].isin(escolas_f)]


def resumo_escolas(cons_rows, alunos):
    if alunos.empty:
        return pd.DataFrame()
    base = alunos.groupby("Escola").agg(
        Tutor=("Professor tutor", "first"),
        Assessor=("Assessor(a)", "first"),
        Total_Alunos=("Matrícula", "nunique"),
        Aprovados=("Situação do aluno", lambda x: (x == AP).sum()),
        Nao_Aprovados=("Situação do aluno", lambda x: (x == NAP).sum()),
        Nao_Avaliados=("Situação do aluno", lambda x: (x == NAV).sum()),
    )
    plat = cons_rows[cons_rows["Situação do aluno"] == NAV].groupby(["Escola", "Plataforma"]).size().unstack(fill_value=0)
    base["Nao_Avaliados_Plural"] = plat.get("Plurall", pd.Series(dtype=int)).reindex(base.index).fillna(0).astype(int)
    base["Nao_Avaliados_Avalia"] = plat.get("Avalia", pd.Series(dtype=int)).reindex(base.index).fillna(0).astype(int)
    base["Total_Pendentes"] = base["Nao_Aprovados"] + base["Nao_Avaliados"]
    v = visitas_filtradas()
    if len(v):
        vg = v.groupby("Escola").agg(Visitas=("Escola", "size"), Ultima_Visita=("_data", "max"))
        base = base.join(vg)
    else:
        base["Visitas"], base["Ultima_Visita"] = 0, pd.NaT
    base["Visitas"] = base["Visitas"].fillna(0).astype(int)
    return base.reset_index()


def lista_escolas_com_botao(tabela, prefixo):
    for i, row in enumerate(tabela.itertuples(index=False)):
        col_info, col_btn = st.columns([5, 1])
        ult = "" if pd.isna(row.Ultima_Visita) else f" | 🚐 {row.Visitas} visita(s), última {row.Ultima_Visita:%d/%m}"
        col_info.markdown(
            f"**{row.Escola}** | Tutor: {row.Tutor} | Assessor(a): {row.Assessor} | "
            f"Total Alunos: **{row.Total_Alunos}** | Aprovados: **{row.Aprovados}** | "
            f"Não Avaliados Plural: **{row.Nao_Avaliados_Plural}** | Não Avaliados Avalia: **{row.Nao_Avaliados_Avalia}** | "
            f"Não Aprovados: **{row.Nao_Aprovados}** | 🔴 **Pendentes: {row.Total_Pendentes}**{ult}"
        )
        col_btn.button("✈️ Visitar", key=f"{prefixo}_{i}_{key_escola(row.Escola)[:40]}",
                       on_click=ir_para_visita, args=(row.Escola,))


# ==========================================
# ABA 1: VISÃO GERAL
# ==========================================
if aba == "Visão Geral":
    st.title("📊 Painel de Acompanhamento Acadêmico")
    st.markdown("Monitoramento de Ciclos, Visitas e Plataformas (Plural & Avalia)")
    if len(df_imports):
        ult = df_imports.sort_values("Data_Importacao").iloc[-1]
        st.caption(f"🕒 Última atualização da base: {fmt_data_br(ult['Data_Referencia'])} "
                   f"({ult['Fonte']}, importada em {ult['Data_Importacao']})")
    st.markdown("---")

    ev = evolucao_filtrada()
    ini = ev.iloc[0] if (len(ev) >= 1 and filtro_plataforma.startswith("Todas")) else None

    def cartoes(alunos, rotulo_total="Total de Estudantes"):
        t_, a_, n_, v_ = contar(alunos)
        d_ = [None] * 4 if ini is None else [None, a_ - ini["Aprovados"], n_ - ini["Nao_Aprovados"], v_ - ini["Nao_Avaliados"]]
        k1, k2, k3, k4 = st.columns(4)
        k1.metric(rotulo_total, f"{t_:,}".replace(",", "."))
        k2.metric("Aprovados / Liberados", f"{a_:,}".replace(",", "."), delta=None if d_[1] is None else int(d_[1]))
        k3.metric("Não Aprovados", f"{n_:,}".replace(",", "."),
                  delta=None if d_[2] is None else int(d_[2]), delta_color="inverse")
        k4.metric("Não Avaliados", f"{v_:,}".replace(",", "."),
                  delta=None if d_[3] is None else int(d_[3]), delta_color="inverse")
        return t_, a_, n_, v_

    def rosca(alunos, chave):
        df_s = alunos["Situação do aluno"].value_counts().reindex(ORDEM_SIT, fill_value=0).reset_index()
        df_s.columns = ["Situação", "Quantidade"]
        if df_s["Quantidade"].sum() == 0:
            st.info("Nenhum estudante neste recorte.")
            return
        fig_ = px.pie(df_s, names="Situação", values="Quantidade", hole=0.5,
                      color="Situação", color_discrete_map=CORES_SIT)
        fig_.update_layout(margin=dict(t=20, b=20, l=20, r=20))
        st.plotly_chart(fig_, use_container_width=True, key=chave)

    if ini is not None:
        st.caption(f"Variações calculadas em relação ao primeiro marco ({ini['Data']:%d/%m/%Y}).")
    total, ap, nap, nav = cartoes(alunos_base_f)
    n_novos_txt = f"{len(alunos_novos_f):,}".replace(",", ".")
    st.caption(f"Estudantes da base do 1º ciclo, **sem os {n_novos_txt} estudantes novos** que entraram "
               "pelo 2º ciclo (veja abaixo a situação com eles). "
               + "Liberado = estudante sem nenhuma pendência em nenhuma plataforma. "
               "Estudantes presentes no Plurall e no Avalia são contados uma única vez.")

    with st.expander(f"➕ Situação com os estudantes novos ({len(alunos_novos_f):,} novos)".replace(",", ".")):
        if ini is not None:
            st.caption(f"Variações calculadas em relação ao primeiro marco ({ini['Data']:%d/%m/%Y}).")
        cartoes(alunos_f)
        st.caption("Todos os estudantes da base atual: os do 1º ciclo e os novos. "
                   "Liberado = estudante sem nenhuma pendência em nenhuma plataforma.")
        cn1, cn2 = st.columns(2)
        with cn1:
            st.subheader("Status por Situação (com os novos)")
            rosca(alunos_f, "rosca_todos")
        with cn2:
            st.subheader(f"Só os Estudantes Novos ({len(alunos_novos_f):,})".replace(",", "."))
            rosca(alunos_novos_f, "rosca_novos")

    with st.expander("🚸 Situação considerando a busca ativa (sem evadidos / deixou de frequentar)"):
        ba_vg, _ = tabelas_marcacao()
        if not len(ba_vg):
            st.info("Nenhuma resposta da busca ativa salva no painel. Envie o formulário em 🧹 Limpeza do Redash → "
                    "📋 Busca ativa e base EJA.")
        else:
            rec_vg = st.radio("Estudantes", ["Base do 1º ciclo (sem os novos)", "Com os estudantes novos"],
                              horizontal=True, key="vg_ba_rec")
            alunos_r = alunos_base_f if rec_vg.startswith("Base") else alunos_f
            sba = situacao_busca_ativa(alunos_r)
            fora = sba.map(eh_evadido)
            ajust = alunos_r[~fora]
            t0, a0, n0, v0 = contar(alunos_r)
            t1, a1, n1, v1 = contar(ajust)
            b1, b2, b3, b4 = st.columns(4)
            b1.metric("Total de Estudantes", f"{t1:,}".replace(",", "."), delta=int(t1 - t0) or None, delta_color="off")
            b2.metric("Aprovados / Liberados", f"{a1:,}".replace(",", "."), delta=int(a1 - a0) or None, delta_color="off")
            b3.metric("Não Aprovados", f"{n1:,}".replace(",", "."), delta=int(n1 - n0) or None, delta_color="off")
            b4.metric("Não Avaliados", f"{v1:,}".replace(",", "."), delta=int(v1 - v0) or None, delta_color="off")
            vc_f = sba[fora].value_counts()
            atual_ba = ba_vg["Atualizado em"].dropna().astype(str)
            st.caption(f"Saem da contagem {int(fora.sum())} estudantes informados pelas escolas na busca ativa: "
                       + ", ".join(f"{q} {s_.lower()}" for s_, q in vc_f.items())
                       + (f" (busca ativa salva em {atual_ba.iloc[-1]})" if len(atual_ba) else "")
                       + ". As variações mostram a diferença em relação aos números sem essa retirada. "
                         "Os números principais do painel não mudam.")
            gb1, gb2 = st.columns(2)
            with gb1:
                st.subheader("Status por Situação (sem evadidos)")
                rosca(ajust, "rosca_busca")
            with gb2:
                st.subheader("Antes x depois da retirada")
                comp_ba = pd.DataFrame({
                    "Situação": ORDEM_SIT * 2,
                    "Recorte": ["Antes"] * 3 + ["Sem evadidos / deixou de frequentar"] * 3,
                    "Estudantes": [a0, n0, v0, a1, n1, v1]})
                fig_ba = px.bar(comp_ba, x="Situação", y="Estudantes", color="Recorte", barmode="group", text="Estudantes",
                                color_discrete_sequence=["#cbd5e1", "#1F4E79"])
                fig_ba.update_layout(margin=dict(t=20, b=20, l=20, r=20), legend=dict(orientation="h", y=-0.2),
                                     legend_title_text="")
                st.plotly_chart(fig_ba, use_container_width=True, key="barra_busca")

    with st.expander("🔎 Conferência dos números (por plataforma)"):
        linhas_conf = []
        for nome_plat, filtro_p in [("Só Plurall (todos os alunos com prova no Plurall, com os novos)", "Plurall"),
                                    ("Só Avalia (todos os alunos com prova no Avalia, com os novos)", "Avalia")]:
            sub = cons_f[cons_f["Plataforma"] == filtro_p]
            vc = sub["Situação do aluno"].value_counts()
            linhas_conf.append([nome_plat, len(sub), int(vc.get(AP, 0)), int(vc.get(NAP, 0)), int(vc.get(NAV, 0))])
        linhas_conf.append(["Soma das linhas das duas plataformas (aluno nas 2 conta 2x)", len(cons_f),
                            int((cons_f["Situação do aluno"] == AP).sum()), int((cons_f["Situação do aluno"] == NAP).sum()),
                            int((cons_f["Situação do aluno"] == NAV).sum())])
        linhas_conf.append(["Estudantes únicos, com os novos", *contar(alunos_f)])
        linhas_conf.append(["  estudantes novos", *contar(alunos_novos_f)])
        linhas_conf.append(["Estudantes únicos sem os novos (números dos cartões acima)", total, ap, nap, nav])
        st.dataframe(pd.DataFrame(linhas_conf, columns=["Recorte", "Total", AP, NAP, NAV]),
                     hide_index=True, use_container_width=True)
        dupla = cons_f[cons_f["Matrícula"].duplicated(keep=False)]
        if len(dupla):
            st.caption(f"{dupla['Matrícula'].nunique()} estudantes têm provas nas duas plataformas. "
                       "Eles só contam como Aprovados/Liberados se estiverem aprovados nas duas.")

    col_g1, col_g2 = st.columns(2)
    with col_g1:
        st.subheader("Status por Situação (Estudantes Únicos, sem os novos)")
        rosca(alunos_base_f, "rosca_base")

    with col_g2:
        st.subheader("Fluxo das Visitas de Campo")
        v = visitas_filtradas()
        if v.empty:
            st.info("Nenhuma visita registrada até o momento.")
        else:
            vd = (v.dropna(subset=["_data"]).groupby(v["_data"].dt.date)
                    .agg(Visitas=("Escola", "size"), Atendidos=("Atendidos", "sum")).reset_index())
            vd.columns = ["Data", "Visitas", "Atendidos"]
            vd["Visitas acumuladas"] = vd["Visitas"].cumsum()
            fig = go.Figure()
            fig.add_bar(x=vd["Data"], y=vd["Atendidos"], name="Alunos atendidos", marker_color="#d97706")
            fig.add_scatter(x=vd["Data"], y=vd["Visitas acumuladas"], name="Visitas acumuladas",
                            mode="lines+markers", yaxis="y2", line=dict(color="#334155"))
            fig.update_layout(margin=dict(t=20, b=20, l=20, r=20), legend=dict(orientation="h", y=-0.2),
                              yaxis=dict(title="Atendidos"),
                              yaxis2=dict(title="Visitas", overlaying="y", side="right", rangemode="tozero"),
                              xaxis=dict(tickformat="%d/%m"))
            st.plotly_chart(fig, use_container_width=True)

    st.markdown("---")

    def grafico_evolucao(ev_, chave):
        ev_long = ev_.melt(id_vars=["Data"], value_vars=["Aprovados", "Nao_Aprovados", "Nao_Avaliados"],
                           var_name="Situação", value_name="Estudantes")
        ev_long["Situação"] = ev_long["Situação"].map({"Aprovados": AP, "Nao_Aprovados": NAP, "Nao_Avaliados": NAV})
        fig_ = px.line(ev_long, x="Data", y="Estudantes", color="Situação", markers=True, text="Estudantes",
                       color_discrete_map=CORES_SIT, line_dash="Situação", symbol="Situação",
                       line_dash_map={AP: "solid", NAP: "dash", NAV: "dot"},
                       symbol_map={AP: "circle", NAP: "square", NAV: "diamond"})
        fig_.update_traces(textposition="top center", marker=dict(size=9), line=dict(width=3))
        v_ = visitas_filtradas()
        for d in sorted(v_["_data"].dropna().dt.normalize().unique()) if len(v_) else []:
            fig_.add_vline(x=pd.Timestamp(d).timestamp() * 1000, line_dash="dot", line_color="#94a3b8")
        fig_.update_layout(margin=dict(t=20, b=20, l=20, r=20), xaxis=dict(tickformat="%d/%m"),
                           legend=dict(orientation="h", y=-0.2))
        st.plotly_chart(fig_, use_container_width=True, key=chave)
        st.caption("Linhas pontilhadas = dias com visita registrada.")

        tab = ev_[["Data", "Total", "Aprovados", "Nao_Aprovados", "Nao_Avaliados"]].copy()
        tab["Δ Aprovados"] = tab["Aprovados"].diff().fillna(0).astype(int)
        v_ = visitas_filtradas()
        if len(v_):
            datas = tab["Data"].tolist()
            vis = []
            for i, d in enumerate(datas):
                antes = datas[i - 1] if i else pd.Timestamp.min
                vis.append(int(((v_["_data"] > antes) & (v_["_data"] <= d)).sum()))
            tab["Visitas no período"] = vis
        tab["Data"] = tab["Data"].dt.strftime("%d/%m/%Y")
        tab = tab.rename(columns={"Nao_Aprovados": "Não aprovados", "Nao_Avaliados": "Não avaliados"})
        st.dataframe(tab, hide_index=True, use_container_width=True, key=chave + "_tab")

    # --- 1) só a base do 1º ciclo: marco inicial + marcos gravados com a separação + situação de hoje
    st.subheader("📈 Evolução por Data · base do 1º ciclo (sem os novos)")
    if not filtro_plataforma.startswith("Todas"):
        st.caption("A evolução é registrada com as duas plataformas somadas (filtro de plataforma não se aplica aqui).")
    ev_base = evolucao_filtrada(RECORTE_BASE)
    if filtro_plataforma.startswith("Todas") and len(alunos_base_f):
        ult_ref = (pd.to_datetime(df_imports.sort_values("Data_Importacao").iloc[-1]["Data_Referencia"])
                   if len(df_imports) else pd.Timestamp(agora().date()))
        if ev_base.empty or ev_base["Data"].max() < ult_ref:
            t_, a_, n_, v_ = contar(alunos_base_f)
            hoje = pd.DataFrame([{"Data_Referencia": ult_ref.date().isoformat(), "Total": t_, "Aprovados": a_,
                                  "Nao_Aprovados": n_, "Nao_Avaliados": v_, "Data": ult_ref}])
            ev_base = pd.concat([ev_base, hoje], ignore_index=True)
    if ev_base.empty:
        st.info("Ainda não há marcos registrados.")
    else:
        grafico_evolucao(ev_base, "evol_base")
        st.caption("Os pontos intermediários só existem a partir das importações feitas com esta versão do painel; "
                   "antes disso, a linha liga o marco inicial à situação atual da base.")

    # --- 2) com os estudantes novos (como era antes)
    st.subheader("📈 Evolução por Data · com os estudantes novos")
    if ev.empty:
        st.info("Ainda não há marcos registrados. Eles são criados a cada importação de planilha "
                "na aba 📁 Atualizar Base de Dados.")
    else:
        grafico_evolucao(ev, "evol_todos")

    if st.session_state.is_admin and len(df_hist):
        with st.expander("🔑 Admin: limpar marcos do gráfico de evolução"):
            st.caption("Apaga apenas os pontos do gráfico (Historico_Situacao). A base de alunos e as visitas não mudam.")
            marcos = (df_hist.groupby("Import_ID")
                      .agg(Data=("Data_Referencia", "first"), Fonte=("Fonte", "first"), Registro=("Data_Registro", "first"))
                      .reset_index().sort_values("Registro"))
            rotulos = {r.Import_ID: f"{fmt_data_br(r.Data)} · {r.Fonte} · registrado em {r.Registro}"
                       for r in marcos.itertuples()}
            sel = st.multiselect("Marcos a excluir", list(rotulos), format_func=lambda k: rotulos[k])
            confirma = st.checkbox("Confirmo a exclusão", key="conf_marcos")
            c_a, c_b = st.columns(2)
            if c_a.button("🗑️ Excluir marcos selecionados", disabled=not (sel and confirma)):
                n = remover_linhas(WS_HIST, COLS_HIST, lambda d: d["Import_ID"].isin(sel))
                st.success(f"{n} linha(s) removida(s).")
                st.rerun()
            if c_b.button("⚠️ Limpar todo o histórico", disabled=not confirma):
                n = remover_linhas(WS_HIST, COLS_HIST, lambda d: d["Import_ID"].astype(str) != "")
                st.session_state["_marco_inicial_ok"] = True  # não recria o marco inicial nesta sessão
                st.success(f"Histórico limpo ({n} linha(s)). Registre um novo marco em 📁 Atualizar Base de Dados.")
                st.rerun()

    log_f = df_log[df_log["Escola"].isin(escolas_f)] if len(df_log) else df_log
    if len(log_f):
        novos_ap = log_f[log_f["Situacao_nova"] == AP].copy()
        with st.expander(f"🎉 Estudantes que passaram a constar como Aprovados após atualizações ({len(novos_ap)})"):
            novos_ap["Data_Referencia"] = novos_ap["Data_Referencia"].map(fmt_data_br)
            st.dataframe(novos_ap[["Data_Referencia", "Escola", "Matrícula", "Nome", "Plataforma",
                                   "Situacao_anterior", "Situacao_nova"]],
                         hide_index=True, use_container_width=True)

# ==========================================
# ABA 2: ESCOLAS PRIORITÁRIAS (25)
# ==========================================
elif aba == "Escolas Prioritárias (25)":
    st.markdown("""
        <div style="background: linear-gradient(to right, #f59e0b, #d97706); padding: 20px; border-radius: 12px; color: white; margin-bottom: 20px;">
            <h2 style="margin: 0; font-size: 22px;">Top 25 Escolas Prioritárias</h2>
            <p style="margin: 5px 0 0 0; font-size: 13px; opacity: 0.9;">Escolas com maior volume de estudantes pendentes que exigem foco imediato de visitação de campo.</p>
        </div>
    """, unsafe_allow_html=True)
    resumo = resumo_escolas(cons_f, alunos_f)
    if resumo.empty:
        st.info("Nenhuma escola para os filtros selecionados.")
    else:
        top = resumo.sort_values(["Total_Pendentes", "Total_Alunos"], ascending=False).head(25)
        lista_escolas_com_botao(top, "prio")

# ==========================================
# ABA 3: TODAS AS ESCOLAS
# ==========================================
elif aba == "Todas as Escolas":
    st.title("🏫 Todas as Escolas da Rede (1ª DIREC)")
    st.markdown("Panorama completo de todas as unidades monitoradas na rede com conferência de quantitativos.")
    busca = st.text_input("🔍 Buscar escola pelo nome...", "")
    resumo = resumo_escolas(cons_f, alunos_f)
    if not resumo.empty:
        if busca:
            resumo = resumo[resumo["Escola"].map(norm_txt).str.contains(norm_txt(busca), na=False)]
        st.caption(f"{len(resumo)} escola(s)")
        lista_escolas_com_botao(resumo.sort_values("Escola"), "geral")

# ==========================================
# ABA 4: REGISTRO DE VISITAS & CAMPO
# ==========================================
elif aba == ABA_VISITAS:
    st.title("🚐 Caderneta de Campo & Atendimento do Articulador")
    st.markdown("Preencha o formulário de visita técnica para registrar os atendimentos nas escolas.")
    st.markdown("---")

    opcoes_escola = ["Selecione..."] + ESCOLAS
    esc_sel = st.session_state.get("escola_selecionada_visita", "Selecione...")
    if esc_sel not in opcoes_escola:
        esc_sel = "Selecione..."
    if esc_sel == "Selecione..." and filtro_escola in opcoes_escola:
        esc_sel = filtro_escola  # usa a escola do filtro lateral, se houver
    # Se o widget foi "limpo" (ao trocar de aba), ele renasce com a última escola escolhida
    for k in (KEY_ESC_FORM, KEY_ESC_CAD):
        if st.session_state.get(k) not in opcoes_escola:
            st.session_state[k] = esc_sel

    articulador_padrao = MAPA_ART.get(st.session_state[KEY_ESC_FORM], {}).get("Articulador(a)", "")

    with st.form("form_visita_manual", clear_on_submit=False):
        st.subheader("Registrar Visita Escolar & Atendimento de Campo")
        col_m1, col_m2 = st.columns(2)
        escola_manual = col_m1.selectbox("Escola Visitada", opcoes_escola, key=KEY_ESC_FORM)
        data_visita = col_m2.date_input("Data da Visita", value=agora().date(), format="DD/MM/YYYY")
        col_m3, col_m4 = st.columns(2)
        turno_manual = col_m3.selectbox("Turno da Visita", ["Matutino", "Vespertino", "Noturno"])
        articulador = col_m4.text_input("Articulador(a)", value=articulador_padrao)
        col_m5, col_m6 = st.columns(2)
        atendidos_manual = col_m5.number_input("Alunos Atendidos na Visita", min_value=0, value=0, step=1)
        aprovados_manual = col_m6.number_input("Alunos Aprovados / Liberados", min_value=0, value=0, step=1)
        registrado_por = st.text_input("Registrado por")
        obs = st.text_area("Observações", height=80)
        submitted = st.form_submit_button("💾 Salvar Visita", type="primary")
        if submitted:
            if escola_manual == "Selecione...":
                st.error("Selecione a escola visitada.")
            else:
                try:
                    acrescentar_linhas(WS_VISITAS, COLS_VISITAS, [{
                        "ID": uuid.uuid4().hex[:10], "Data_Visita": data_visita.isoformat(),
                        "Data_Registro": agora().strftime("%Y-%m-%d %H:%M:%S"),
                        "Escola": escola_manual, "Turno": turno_manual, "Articulador": articulador,
                        "Registrado_por": registrado_por, "Atendidos": int(atendidos_manual),
                        "Aprovados_Liberados": int(aprovados_manual), "Presentes": "", "Observacoes": obs,
                    }])
                    if gsheets_configurado():
                        st.success(f"✅ Visita à escola '{escola_manual}' em {data_visita:%d/%m/%Y} salva na planilha do Google Drive.")
                    else:
                        st.warning("⚠️ Visita salva só temporariamente (modo local): o Google Sheets não está configurado. "
                                   "Use '🔧 Testar conexão' na barra lateral.")
                    st.session_state["escola_selecionada_visita"] = escola_manual
                except Exception as e:
                    st.error(f"Não foi possível salvar a visita: {e}")

    st.markdown("---")
    st.subheader("Caderneta Nominal de Estudantes da Unidade")
    escola_visitada = st.selectbox("Selecione a Escola para carregar a lista nominal:", opcoes_escola,
                                   key=KEY_ESC_CAD, on_change=sincronizar_caderneta)

    if escola_visitada != "Selecione...":
        cons_esc = df_cons[df_cons["Escola"] == escola_visitada]
        alunos_esc = consolidar_alunos(cons_esc)
        t, a_, na_, nv_ = contar(alunos_esc)
        st.info(f"📊 **Resumo da Unidade ({escola_visitada}):** Total Estudantes Únicos: **{t}** | "
                f"Aprovados: **{a_}** | Não Aprovados: **{na_}** | Não Avaliados: **{nv_}**")

        st.markdown("##### Filtrar exibição nominal por situação:")
        c_ap, c_nap, c_nav = st.columns(3)
        status_permitidos = []
        if c_ap.checkbox(AP, value=False):
            status_permitidos.append(AP)
        if c_nap.checkbox(NAP, value=True):
            status_permitidos.append(NAP)
        if c_nav.checkbox(NAV, value=True):
            status_permitidos.append(NAV)

        df_alunos_escola = alunos_esc[alunos_esc["Situação do aluno"].isin(status_permitidos)].sort_values("Nome")
        if len(df_alunos_escola) > 0:
            st.markdown("##### 📋 Chamada / Presença de Campo:")
            # Presente/Ausente nas primeiras colunas para ficarem sempre visíveis (inclusive no celular)
            df_chamada = df_alunos_escola[["Nome", "Matrícula", "Série", "Plataforma", "Situação do aluno", "Pendências"]].copy()
            # 🆕 = estudante incluído por importação (não estava na base oficial)
            novos_esc = df_alunos_escola["Origem"] != ORIGEM_BASE_OFICIAL
            df_chamada.loc[novos_esc.values, "Nome"] = "🆕 " + df_chamada.loc[novos_esc.values, "Nome"]
            df_chamada.insert(0, "Ausente", False)
            df_chamada.insert(0, "Presente", False)
            df_editado = st.data_editor(
                df_chamada,
                column_config={
                    "Presente": st.column_config.CheckboxColumn("✅ Presente", default=False, width="small"),
                    "Ausente": st.column_config.CheckboxColumn("❌ Ausente", default=False, width="small"),
                    "Nome": st.column_config.TextColumn("Nome Completo", width="medium"),
                    "Situação do aluno": st.column_config.TextColumn("Situação Oficial"),
                    "Pendências": st.column_config.TextColumn("Componentes pendentes", width="medium"),
                },
                disabled=["Matrícula", "Nome", "Série", "Plataforma", "Situação do aluno", "Pendências"],
                hide_index=True, use_container_width=True,
                key=f"editor_{key_escola(escola_visitada)[:40]}_{'-'.join(status_permitidos)}",
            )
            cf1, cf2 = st.columns(2)
            data_freq = cf1.date_input("Data da frequência", value=agora().date(), format="DD/MM/YYYY", key="data_freq")
            criar_visita = cf2.checkbox("Registrar também como visita (Atendidos = presentes)", value=True)
            if st.button("💾 Salvar Frequência da Visita"):
                conflito = df_editado[df_editado["Presente"] & df_editado["Ausente"]]
                if len(conflito):
                    st.error(f"{len(conflito)} estudante(s) marcados como Presente e Ausente ao mesmo tempo. Corrija antes de salvar.")
                else:
                    marcados = df_editado[df_editado["Presente"] | df_editado["Ausente"]]
                    if marcados.empty:
                        st.warning("Nenhum estudante marcado.")
                    else:
                        id_visita = uuid.uuid4().hex[:10]
                        reg = agora().strftime("%Y-%m-%d %H:%M:%S")
                        try:
                            acrescentar_linhas(WS_FREQ, COLS_FREQ, [{
                                "ID_Visita": id_visita, "Data_Visita": data_freq.isoformat(),
                                "Escola": escola_visitada, "Matrícula": r["Matrícula"], "Nome": r["Nome"],
                                "Plataforma": r["Plataforma"], "Situação": r["Situação do aluno"],
                                "Frequencia": "Presente" if r["Presente"] else "Ausente", "Data_Registro": reg,
                            } for _, r in marcados.iterrows()])
                            presentes = int(df_editado["Presente"].sum())
                            if criar_visita:
                                acrescentar_linhas(WS_VISITAS, COLS_VISITAS, [{
                                    "ID": id_visita, "Data_Visita": data_freq.isoformat(), "Data_Registro": reg,
                                    "Escola": escola_visitada, "Turno": "",
                                    "Articulador": MAPA_ART.get(escola_visitada, {}).get("Articulador(a)", ""),
                                    "Registrado_por": "Caderneta", "Atendidos": presentes,
                                    "Aprovados_Liberados": 0, "Presentes": presentes,
                                    "Observacoes": "Registrada pela caderneta nominal",
                                }])
                            st.success(f"Frequência registrada! **{presentes}** estudantes marcados como Presentes.")
                        except Exception as e:
                            st.error(f"Não foi possível salvar a frequência: {e}")
        else:
            st.caption("Nenhum estudante com as situações selecionadas.")

    st.markdown("---")
    st.subheader("Histórico de Visitas Registradas (Sincronizado)")
    vh = df_visitas.copy()
    if escola_visitada != "Selecione..." and st.checkbox("Mostrar só a escola selecionada", value=False):
        vh = vh[vh["Escola"] == escola_visitada]
    if len(vh):
        vh = vh.sort_values(["_data", "Data_Registro"], ascending=False)
        vh["Data da visita"] = vh["_data"].dt.strftime("%d/%m/%Y")
        st.dataframe(vh[["Data da visita", "Escola", "Turno", "Articulador", "Atendidos",
                         "Aprovados_Liberados", "Presentes", "Registrado_por", "Observacoes", "Data_Registro"]],
                     hide_index=True, use_container_width=True)
        if st.session_state.is_admin:
            with st.expander("🔑 Admin: excluir visitas registradas"):
                vh["_chave"] = vh["ID"].fillna("") + "|" + vh["Data_Registro"].fillna("") + "|" + vh["Escola"].fillna("")
                rot_v = {
                    k: f"{dv} · {esc} · {int(at)} atendidos · registro {dr}"
                    for k, dv, esc, at, dr in zip(vh["_chave"], vh["Data da visita"], vh["Escola"],
                                                  vh["Atendidos"], vh["Data_Registro"])}
                sel_v = st.multiselect("Visitas a excluir", list(rot_v), format_func=lambda k: rot_v[k])
                if st.button("🗑️ Excluir visitas selecionadas", disabled=not sel_v):
                    def _mask(d):
                        for c in ("ID", "Data_Registro", "Escola"):
                            if c not in d.columns:
                                d[c] = ""
                        return (d["ID"].astype(str) + "|" + d["Data_Registro"].astype(str) + "|"
                                + d["Escola"].astype(str)).isin(sel_v)
                    n = remover_linhas(WS_VISITAS, COLS_VISITAS, _mask)
                    st.success(f"{n} visita(s) removida(s).")
                    st.rerun()
    else:
        st.markdown("<p style='color: #94a3b8; font-size: 13px;'>Nenhuma visita registrada na planilha até o momento.</p>",
                    unsafe_allow_html=True)

# ==========================================
# ABA 5: DETALHAMENTO POR COMPONENTES
# ==========================================
elif aba == "Detalhamento por Componentes":
    st.title("📚 Detalhamento de Componentes Curriculares por Escola")
    st.markdown("Visualização por disciplina respeitando a regra de multiplicidade (múltiplos componentes por aluno).")

    escolas_comp = sorted(comp_f["Escola"].unique())
    if not escolas_comp:
        st.info("Nenhuma escola para os filtros selecionados.")
        st.stop()
    idx = escolas_comp.index(filtro_escola) if filtro_escola in escolas_comp else 0
    escola_comp = st.selectbox("Selecione a Escola:", escolas_comp, index=idx)
    dce = comp_f[comp_f["Escola"] == escola_comp].copy()

    q_total = len(dce)
    vc = dce["Situação"].value_counts()
    mc1, mc2, mc3, mc4 = st.columns(4)
    mc1.metric("Componentes totais", q_total)
    mc2.metric("Aprovados", int(vc.get(AP, 0)))
    mc3.metric("Não aprovados", int(vc.get(NAP, 0)))
    mc4.metric("Não avaliados", int(vc.get(NAV, 0)))

    graf = dce.groupby(["Componente", "Situação"]).size().reset_index(name="Qtd")
    fig = px.bar(graf, y="Componente", x="Qtd", color="Situação", orientation="h",
                 color_discrete_map=CORES_SIT, category_orders={"Situação": ORDEM_SIT})
    fig.update_layout(margin=dict(t=10, b=10, l=10, r=10), height=max(260, 28 * graf["Componente"].nunique()),
                      legend=dict(orientation="h", y=-0.15), yaxis_title=None)
    st.plotly_chart(fig, use_container_width=True)

    st.markdown("##### Filtrar componentes:")
    col_f1, col_f2, col_f3 = st.columns(3)
    sits = []
    if col_f1.checkbox("Exibir Aprovados", value=True, key="f_c_ap"):
        sits.append(AP)
    if col_f2.checkbox("Exibir Não Aprovados", value=True, key="f_c_nap"):
        sits.append(NAP)
    if col_f3.checkbox("Exibir Não avaliados", value=True, key="f_c_nav"):
        sits.append(NAV)
    cf1, cf2 = st.columns(2)
    comps_sel = cf1.multiselect("Componente", sorted(dce["Componente"].unique()))
    busca_aluno = cf2.text_input("Buscar estudante (nome ou matrícula)")

    filtro = dce["Situação"].isin(sits)
    if comps_sel:
        filtro &= dce["Componente"].isin(comps_sel)
    if busca_aluno:
        b = norm_txt(busca_aluno)
        filtro &= dce["Nome"].map(norm_txt).str.contains(b, na=False) | dce["Matrícula"].str.contains(b, na=False)
    exib = dce[filtro].sort_values(["Nome", "Componente"])

    st.info(f"Exibindo {len(exib)} de {q_total} componentes da unidade selecionada.")
    st.dataframe(
        exib[["Matrícula", "Nome", "Série", "Componente", "Plataforma", "Rendimento", "Situação",
              "Status plataforma", "Atualizado em", "Origem"]],
        hide_index=True, use_container_width=True,
        column_config={"Rendimento": st.column_config.TextColumn("Rendimento (Plurall %) / Nota (Avalia)")},
    )
    st.download_button("⬇️ Baixar lista (CSV)", exib.to_csv(index=False, sep=";").encode("utf-8-sig"),
                       file_name=f"componentes_{key_escola(escola_comp)[:30].replace(' ', '_')}.csv", mime="text/csv")

# ==========================================
# ABA 6: ATUALIZAR BASE DE DADOS
# ==========================================
elif aba == "📁 Atualizar Base de Dados":
    st.title("📁 Importar / Atualizar Planilha de Dados")
    st.info(f"🕒 **Acesso à base:** {agora():%d/%m/%Y às %Hh%Mmin} · **Origem atual:** {ORIGEM_BASE}")
    st.markdown(
        "Envie a planilha do **Plurall (Redash)** — *SEEC-RN_-_Rendimento_e_participação...* — e/ou do "
        "**Avalia** — *relatorio_acompanhamento_rapp_ept_div* (pode enviar as duas juntas). "
        "Cada aluno x componente presente no arquivo é atualizado; o que não aparece no arquivo é mantido como estava."
    )

    if "ultimo_relatorio" in st.session_state:
        rel = st.session_state["ultimo_relatorio"]
        mud = rel["mudancas"]
        st.success(f"✅ Atualização de {fmt_data_br(rel['data_ref'])} ({rel['fonte']}) aplicada em todas as abas.")
        r1, r2, r3, r4 = st.columns(4)
        r1.metric("Linhas lidas", rel["linhas_lidas"])
        r2.metric("Componentes atualizados", rel["atualizados"])
        r3.metric("Alunos que mudaram de situação", len(mud))
        r4.metric("Novos aprovados", int((mud["Depois"] == AP).sum()) if len(mud) else 0)
        if rel["novos_comp"]:
            st.caption(f"ℹ️ {rel['novos_comp']} componente(s) que não constavam na base para o aluno foram incluídos.")
        if rel.get("aprovados_mantidos"):
            st.caption(f"🛡️ {rel['aprovados_mantidos']} componente(s) já aprovados foram mantidos como Aprovados, "
                       "mesmo com resultado menor no arquivo novo (regra: aprovado prevalece).")
        if rel.get("nao_aprovados_mantidos"):
            st.caption(f"📌 {rel['nao_aprovados_mantidos']} componente(s) não aprovados no 1º ciclo e sem prova feita no "
                       "2º ciclo continuam como Não aprovados.")
        for antiga, nova, nome in rel.get("remapeados", [])[:20]:
            st.caption(f"🔁 {nome}: matrícula {antiga} na plataforma foi ligada à matrícula {nova} da base (mesmo nome e escola).")
        inc = rel.get("incluidos", pd.DataFrame())
        if len(inc):
            with st.expander(f"🆕 {len(inc)} estudante(s) que não estavam na base foram incluídos"):
                st.caption("Escola, tutor e série vêm da planilha da plataforma. Só aparecem as provas que eles já fizeram.")
                st.dataframe(inc, hide_index=True, use_container_width=True)
        if len(mud):
            with st.expander("Ver alunos que mudaram de situação", expanded=True):
                st.dataframe(mud[["Escola", "Matrícula", "Nome", "Plataforma", "Antes", "Depois"]].sort_values(["Escola", "Nome"]),
                             hide_index=True, use_container_width=True)
            regrediu = mud[(mud["Antes"] == AP) & (mud["Depois"] != AP)]
            if len(regrediu):
                st.warning(f"⚠️ {len(regrediu)} aluno(s) deixaram de constar como Aprovados — vale conferir na plataforma.")
        if len(rel["fora"]):
            with st.expander(f"⚠️ {len(rel['fora'])} registro(s) sem matrícula identificável (não importados)"):
                st.caption("Linhas sem e-mail/matrícula na plataforma e cujo nome não foi encontrado na base.")
                st.dataframe(rel["fora"], hide_index=True, use_container_width=True)
        if st.button("Fechar relatório"):
            del st.session_state["ultimo_relatorio"]
            st.rerun()
        st.markdown("---")

    arquivos = st.file_uploader("Escolha a(s) planilha(s) (.xlsx / .csv)", type=["xlsx", "csv"],
                                accept_multiple_files=True, key=f"up_{st.session_state.get('upload_n', 0)}")
    lidos, base_cheia = [], None
    datas_arquivo = []
    for arq in arquivos or []:
        try:
            if arq.name.lower().endswith(".csv"):
                df_up, abas = pd.read_csv(arq, sep=None, engine="python"), None
            else:
                xls = pd.ExcelFile(arq)
                abas = xls.sheet_names
                df_up = pd.read_excel(xls, sheet_name=0)
            tipo = identificar_planilha(df_up, abas)
            if tipo in ("Plurall", "Avalia"):
                lidos.append((arq.name, tipo, df_up))
                st.write(f"✔️ **{arq.name}** → planilha do **{tipo}** ({len(df_up)} linhas)")
                m = re.search(r"(20\d{2})[_\-](\d{2})[_\-](\d{2})", arq.name)
                if m:
                    datas_arquivo.append(date(int(m.group(1)), int(m.group(2)), int(m.group(3))))
            elif tipo == "Base consolidada":
                base_cheia = (arq.name, pd.read_excel(xls, sheet_name="Base componentes", dtype={"Matrícula": str}))
                st.write(f"✔️ **{arq.name}** → **Base consolidada** (aba Base componentes)")
            else:
                st.error(f"❌ {arq.name}: formato não reconhecido. Colunas: {', '.join(map(str, df_up.columns[:10]))}")
        except Exception as ex:
            st.error(f"Erro ao ler {arq.name}: {ex}")

    if lidos:
        if datas_arquivo:
            st.caption(f"Data encontrada no nome do arquivo: {max(datas_arquivo):%d/%m/%Y}")
        data_ref = st.date_input("Data de referência desta atualização (vai para o gráfico de evolução)",
                                 value=agora().date(), format="DD/MM/YYYY")
        if st.button("🔄 Processar e atualizar painel", type="primary"):
            with st.spinner("Cruzando dados e salvando..."):
                try:
                    rel = processar_importacao(lidos, data_ref, df_comp, df_cons, MAPA_ART)
                    st.session_state["ultimo_relatorio"] = rel
                    st.session_state["upload_n"] = st.session_state.get("upload_n", 0) + 1  # limpa o uploader
                    st.rerun()
                except Exception as ex:
                    st.error(f"Erro ao processar: {ex}")

    if base_cheia:
        if not st.session_state.is_admin:
            st.warning("🔒 Substituir a base consolidada inteira exige o modo administrador.")
        elif st.button("♻️ Substituir a base inteira por esta planilha consolidada"):
            nova = padronizar_comp(base_cheia[1])
            sobrescrever_base(nova)
            recarregar_tudo()
            novo_comp, novo_cons, _, _ = obter_dados()
            registrar_marco(novo_cons, agora().date().isoformat(), "Base consolidada substituída")
            st.session_state["upload_n"] = st.session_state.get("upload_n", 0) + 1
            st.rerun()

    st.markdown("---")
    st.subheader("Marcos e histórico")
    cm1, cm2 = st.columns([2, 1])
    data_marco = cm1.date_input("Registrar a situação atual como marco na data:", value=agora().date(),
                                format="DD/MM/YYYY", key="data_marco")
    if cm2.button("📌 Registrar marco"):
        registrar_marco(df_cons, data_marco.isoformat(), "Marco manual")
        st.success("Marco registrado.")
        st.rerun()
    if len(df_imports):
        st.markdown("##### Importações realizadas")
        st.dataframe(df_imports.sort_values("Data_Importacao", ascending=False), hide_index=True, use_container_width=True)

    st.markdown("##### Baixar base atual")
    st.download_button("⬇️ Base de componentes atual (CSV)",
                       df_comp[COMP_COLS].to_csv(index=False, sep=";").encode("utf-8-sig"),
                       file_name=f"base_componentes_{agora():%Y%m%d}.csv", mime="text/csv")

    if st.session_state.is_admin:
        st.markdown("---")
        st.markdown("##### 🔑 Administração")
        if st.button("⚠️ Restaurar base inicial (descarta atualizações salvas)"):
            apagar_base_persistida()
            recarregar_tudo()
            st.success("Base inicial restaurada.")
            st.rerun()

# ==========================================
# ABA 6B: LIMPEZA DIÁRIA DO REDASH
# ==========================================
elif aba == "🧹 Limpeza do Redash":
    import limpeza_redash as lr

    st.title("🧹 Limpeza diária do Redash")
    st.markdown("Envie o Redash do dia. Regras: **nota 0 sem tempo de prova e sem data de entrega = Não avaliado**; "
                "com tempo e data de entrega, **0 a 50% = Não aprovado** e **60 a 100% = Aprovado**. "
                "Componente **aprovado no 1º ciclo continua aprovado** (o 1º ciclo prevalece) e componente "
                "**não aprovado no 1º ciclo sem prova feita no 2º continua não aprovado**.")

    ref_c1, ref_ms = REF_C1, REF_MASTER
    with st.expander("📚 Planilhas de referência do 1º ciclo", expanded=not os.path.exists(ref_c1)):
        st.caption(f"Para não precisar enviar sempre, coloque no repositório: `{ref_c1}` e `{ref_ms}`. "
                   "Antes de subir a master, apague as colunas de login e senha. "
                   "O turno e a série dos estudantes que não estão no Redash do dia vêm da master.")
        up_c1 = st.file_uploader("Redash do 1º ciclo (ex.: Redash_extra_do_15.10)", type=["xlsx", "csv"], key="ref_c1")
        up_ms = st.file_uploader("Planilha master do 1º ciclo (opcional)", type=["xlsx", "csv"], key="ref_ms")
    fonte_c1 = up_c1 or (ref_c1 if os.path.exists(ref_c1) else None)
    fonte_ms = up_ms or (ref_ms if os.path.exists(ref_ms) else None)
    st.caption(f"1º ciclo: {'✅ ' + (getattr(fonte_c1, 'name', fonte_c1)) if fonte_c1 else '❌ falta enviar'} · "
               f"Master: {'✅ ' + (getattr(fonte_ms, 'name', fonte_ms)) if fonte_ms else '❌ sem master'}")
    if fonte_ms is None:
        st.warning("Sem a planilha master, o turno e a série só aparecem para quem está no Redash do dia. "
                   f"Envie a master acima ou coloque-a no repositório em `{ref_ms}`.")

    ba_salva, eja_salva = tabelas_marcacao()
    with st.expander(f"📋 Busca ativa e base EJA · salvas no painel: {len(ba_salva)} respostas de busca ativa, "
                     f"{len(eja_salva)} componentes da base EJA"):
        st.caption("Envie a versão mais recente sempre que as planilhas forem atualizadas: o painel substitui a "
                   "anterior e passa a marcar esses estudantes na planilha completa e na aba 🏫 Dados de uma Escola.")
        cb1, cb2 = st.columns(2)
        up_ba = cb1.file_uploader("Busca ativa – respostas do formulário (.xlsx)", type=["xlsx", "csv"], key=f"up_ba_{st.session_state.get('ba_n', 0)}")
        up_ej = cb2.file_uploader("Base EJA – '1ª D - Base estudantes de RAPP 2º Ciclo - EJA' (.xlsx)", type=["xlsx"],
                                  key=f"up_ej_{st.session_state.get('ba_n', 0)}")
        novo_ba = novo_ej = None
        try:
            if up_ba is not None:
                novo_ba = ler_busca_ativa(lr._ler(up_ba))
                novo_ba["Matrícula"] = casar_por_nome(novo_ba, df_comp)
                novo_ba["Atualizado em"] = agora().strftime("%d/%m/%Y %H:%M")
                sem_m = novo_ba[novo_ba["Matrícula"] == ""]
                cb1.success(f"{len(novo_ba)} estudantes de {novo_ba['Escola'].nunique()} escolas · "
                            + ", ".join(f"{k}: {v}" for k, v in novo_ba["Situação busca ativa"].value_counts().items()))
                if len(sem_m):
                    cb1.warning(f"{len(sem_m)} não encontrados no painel pelo nome (ficam marcados pelo nome + escola): "
                                + "; ".join(sem_m["Nome"].head(10)))
            if up_ej is not None:
                novo_ej = ler_base_eja(up_ej)
                novo_ej["Atualizado em"] = agora().strftime("%d/%m/%Y %H:%M")
                cb2.success(f"{novo_ej['Matrícula'].nunique()} estudantes, {len(novo_ej)} componentes · "
                            + ", ".join(f"{k}: {v}" for k, v in novo_ej["Classificação EJA"].value_counts().items()))
        except Exception as ex:
            st.error(f"Não foi possível ler a planilha: {ex}")
        if (novo_ba is not None or novo_ej is not None) and st.button("💾 Salvar no painel", key="btn_salvar_ba"):
            if novo_ba is not None:
                salvar_tabela(WS_BUSCA, COLS_BUSCA, novo_ba)
            if novo_ej is not None:
                salvar_tabela(WS_EJA, COLS_EJA, novo_ej)
            st.session_state["ba_n"] = st.session_state.get("ba_n", 0) + 1
            st.session_state.pop("_lr_chave", None)
            st.success("Salvo! A planilha completa e a aba 🏫 Dados de uma Escola já usam a versão nova.")
            st.rerun()

    n_up = st.session_state.get("lr_n", 0)
    cu1, cu2 = st.columns(2)
    up_dia = cu1.file_uploader("1️⃣ Redash do dia (.xlsx) – Plurall", type=["xlsx", "csv"], key=f"up_dia_{n_up}")
    up_av = cu2.file_uploader("2️⃣ Avalia mais recente (opcional) – relatorio_acompanhamento_rapp_ept_div",
                              type=["xlsx", "csv"], key=f"up_av_{n_up}")
    if up_dia is not None and fonte_c1 is not None:
        data_padrao = lr.data_do_arquivo(up_dia.name, agora().date())
        data_ref_lr = st.date_input("Data de referência", value=data_padrao, format="DD/MM/YYYY", key="lr_data")
        chave_lr = (up_dia.name, up_dia.size, getattr(up_av, "name", None), getattr(up_av, "size", None),
                    str(data_ref_lr), getattr(fonte_c1, "name", fonte_c1), getattr(fonte_ms, "name", fonte_ms), len(df_comp))
        if st.session_state.get("_lr_chave") != chave_lr:
            try:
                with st.spinner("Limpando o Redash e montando a planilha completa (leva alguns segundos)..."):
                    df_dia = lr._ler(up_dia)
                    df_c1_ref = lr._ler(fonte_c1)
                    df_ms_ref = lr._ler(fonte_ms) if fonte_ms is not None else None
                    if up_c1 is not None or up_ms is not None:  # planilhas enviadas agora valem para toda a sessão
                        st.session_state["_refs_enviadas"] = refs_de(
                            df_ms_ref.astype(str) if df_ms_ref is not None else None, df_c1_ref)
                    result, corrigidos, resumo = lr.limpar_redash(df_dia, df_c1_ref, df_ms_ref)
                    xlsx = lr.gerar_excel(result, corrigidos, resumo, data_ref_lr)
                    df_av = None
                    if up_av is not None:
                        df_av = lr._ler(up_av)
                        if identificar_planilha(df_av) != "Avalia":
                            st.warning("O 2º arquivo não parece ser do Avalia (faltam as colunas MATRÍCULA SISTEMA e "
                                       "SITUAÇÃO DA AVALIAÇÃO). Ele foi ignorado.")
                            df_av = None
                    pc = montar_planilha_completa(result, df_av, data_ref_lr, df_comp)
                    xlsx_pc = planilha_completa_excel(pc)
                st.session_state["_lr_chave"] = chave_lr
                st.session_state["_lr_res"] = (result, corrigidos, resumo, xlsx, df_av, pc, xlsx_pc)
            except Exception as ex:
                st.session_state.pop("_lr_chave", None)
                st.error(f"Não foi possível limpar a planilha: {ex}")
                st.stop()
        result, corrigidos, resumo, xlsx, df_av, pc, xlsx_pc = st.session_state["_lr_res"]

        # ---------- 1. Planilha completa ----------
        st.markdown("### 📋 Planilha completa (todos os estudantes)")
        st.caption("Base do fim do 1º ciclo (planilha tratada + master) + Redash do dia limpo"
                   + (" + Avalia enviado." if df_av is not None else ". Sem Avalia novo: fica a situação que já estava na base.")
                   + " Inclui quem não aparece no Redash do dia (não avaliados e aprovados do 1º ciclo) e quem já "
                     "entrou no painel em importações anteriores mas sumiu do Redash (fica com a última situação). "
                     "Não altera o painel.")
        est_pc = pc["estudantes"]
        vc_pc = est_pc["Situação do aluno"].value_counts()
        k = st.columns(6)
        k[0].metric("Estudantes", f"{len(est_pc):,}".replace(",", "."))
        k[1].metric("Aprovados", int(vc_pc.get(AP, 0)))
        k[2].metric("Não aprovados", int(vc_pc.get(NAP, 0)))
        k[3].metric("Não avaliados", int(vc_pc.get(NAV, 0)))
        k[4].metric("🟦 EJA", int((est_pc["EJA"] != "").sum()))
        k[5].metric("🟨 Novatos", int((est_pc["Novato"] != "").sum()),
                    help=f"{int(est_pc['Novato'].str.startswith('Novo hoje').sum())} aparecem pela 1ª vez hoje (laranja)")
        st.markdown(f"<span style='background:#{COR_NOVO_HOJE};padding:2px 8px;border-radius:4px'>Novo hoje</span> "
                    f"<span style='background:#{COR_NOVATO};padding:2px 8px;border-radius:4px'>Novato</span> "
                    f"<span style='background:#{COR_EJA};padding:2px 8px;border-radius:4px'>EJA</span>",
                    unsafe_allow_html=True)
        if "Fora do Redash do dia" in est_pc.columns:
            n_f = int(est_pc["Fora do Redash do dia"].str.startswith("Não consta").sum())
            n_fc = int(est_pc["Fora do Redash do dia"].str.startswith("Componentes").sum())
            if n_f or n_fc:
                st.info(f"📌 {n_f} estudante(s) do painel não constam no Redash de hoje e {n_fc} têm componente(s) "
                        "que sumiram do Redash. Eles **continuam na planilha** com a última situação registrada no painel "
                        "(coluna *Fora do Redash do dia* e aba **Fora do Redash**).")
        st.caption(f"🩷 Busca ativa: {int((est_pc['Busca ativa'] != '').sum())} estudantes · "
                   f"⬜ EJA com pendência só na modalidade EJA (não fazem RAPP): "
                   f"{int(est_pc['Pendência EJA'].str.startswith('Não faz RAPP').sum())}")
        st.download_button("⬇️ Baixar planilha completa", xlsx_pc, type="primary",
                           file_name=f"RAPP_completa_{data_ref_lr:%d.%m}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        n_sem = pc["sem_matricula"].drop_duplicates(["Nome", "Escola"]).shape[0] if len(pc["sem_matricula"]) else 0
        if n_sem:
            st.warning(f"{n_sem} estudante(s) do Redash sem matrícula no e-mail ficaram fora (aba 'Sem matrícula'). "
                       "Peça a matrícula às escolas.")
        with st.expander("Ver novatos e EJA"):
            t1, t2 = st.tabs(["Novatos", "EJA"])
            cols_v = ["Escola", "Matrícula", "Nome", "Série", "Turno", "EJA", "Novato", "Situação do aluno", "Notas por componente"]
            t1.dataframe(estilo_linhas(est_pc.loc[est_pc["Novato"] != "", cols_v]), hide_index=True, use_container_width=True)
            t2.dataframe(estilo_linhas(est_pc.loc[est_pc["EJA"] != "", cols_v]), hide_index=True, use_container_width=True)

        # ---------- 2. Só o Redash limpo ----------
        st.markdown("---")
        st.markdown("### 🧽 Redash do dia limpo (só as linhas do Redash)")
        q = dict(zip(resumo["Indicador"], resumo["Quantidade"]))
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Aprovado", q["Aprovado (total)"],
                  help=f"Inclui {q['  corrigidas para Aprovado (aprovação do 1º ciclo prevalece)']} aprovações do 1º ciclo mantidas")
        k2.metric("Não aprovado", q["Não aprovado (fez a prova e não atingiu 60%, ou reprovado no 1º ciclo sem prova no 2º)"])
        k3.metric("Não avaliado", q["Não avaliado (0%, sem tempo e sem data de entrega)"])
        k4.metric("Corrigidas p/ Aprovado (1º ciclo)", q["  corrigidas para Aprovado (aprovação do 1º ciclo prevalece)"])
        st.caption("Contagens por linha (aluno x prova) do Redash.")
        if q["Linhas para conferir (tempo/data incompletos)"]:
            st.warning(f"{q['Linhas para conferir (tempo/data incompletos)']} linha(s) com tempo de prova ou data de entrega incompletos "
                       "(coluna 'Conferir?' na planilha).")
        st.download_button("⬇️ Baixar Redash limpo", xlsx, file_name=f"Redash_{data_ref_lr:%d.%m}_limpo.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with st.expander(f"Ver os {len(corrigidos)} componentes corrigidos"):
            st.dataframe(corrigidos, hide_index=True, use_container_width=True)

        # ---------- 3. Atualizar o painel ----------
        st.markdown("---")
        st.markdown("**Atualizar o painel** com o Redash limpo" + (" e o Avalia" if df_av is not None else "")
                    + " (equivale a importar na aba 📁 Atualizar Base de Dados).")
        if st.button("🔄 Atualizar painel agora"):
            with st.spinner("Atualizando o painel..."):
                try:
                    arqs = [(f"Redash_{data_ref_lr:%d.%m}_limpo.xlsx", "Plurall", result)]
                    if df_av is not None:
                        arqs.append((getattr(up_av, "name", "Avalia.xlsx"), "Avalia", df_av))
                    rel = processar_importacao(arqs, data_ref_lr, df_comp, df_cons, MAPA_ART)
                    st.session_state["ultimo_relatorio"] = rel
                    st.session_state["lr_n"] = n_up + 1
                    st.session_state.pop("_lr_chave", None)
                    st.session_state["_ir_para_aba"] = "📁 Atualizar Base de Dados"
                    st.rerun()
                except Exception as ex:
                    st.error(f"Erro ao atualizar o painel: {ex}")
    elif up_dia is not None:
        st.warning("Envie primeiro o Redash do 1º ciclo (em 📚 Planilhas de referência).")

# ==========================================
# ABA: EXTRAIR POR ESCOLA
# ==========================================
elif aba == ABA_ESCOLA:
    st.title("🏫 Dados de uma escola")
    st.markdown("Situação e nota de cada estudante da escola, com a **base atual do painel**. "
                f"<span style='background:#{COR_NOVATO};padding:1px 6px;border-radius:4px'>Novato</span> "
                f"<span style='background:#{COR_EJA};padding:1px 6px;border-radius:4px'>EJA</span>",
                unsafe_allow_html=True)
    escolas_x = sorted(df_comp["Escola"].unique())
    idx_x = escolas_x.index(filtro_escola) if filtro_escola in escolas_x else 0
    escola_x = st.selectbox("Escola", escolas_x, index=idx_x, key="sel_escola_extrair")
    if referencias_1o_ciclo()[0].empty:
        st.warning("A planilha master não foi encontrada no repositório (`Planilha_master_1o_ciclo.xlsx`): "
                   "turno e parte das séries ficam em branco. Suba a master no GitHub ou envie-a na aba 🧹 Limpeza do Redash.")
    est_x, comp_x = montar_tabelas(df_comp[df_comp["Escola"] == escola_x])
    if est_x.empty:
        st.info("Nenhum estudante nesta escola.")
        st.stop()

    vc_x = est_x["Situação do aluno"].value_counts()
    m_ = st.columns(8)
    m_[0].metric("Estudantes", len(est_x))
    m_[1].metric("Aprovados", int(vc_x.get(AP, 0)))
    m_[2].metric("Não aprovados", int(vc_x.get(NAP, 0)))
    m_[3].metric("Não avaliados", int(vc_x.get(NAV, 0)))
    m_[4].metric("🟦 EJA", int((est_x["EJA"] != "").sum()))
    m_[5].metric("🟨 Novatos", int((est_x["Novato"] != "").sum()))
    m_[6].metric("🩷 Busca ativa", int((est_x["Busca ativa"] != "").sum()))
    m_[7].metric("⬜ Não fazem RAPP", int(est_x["Pendência EJA"].str.startswith("Não faz RAPP").sum()),
                 help="EJA com pendência só na modalidade EJA (períodos)")

    f1, f2, f3 = st.columns([2, 2, 2])
    sits_x = f1.multiselect("Situação do estudante", ORDEM_SIT, default=ORDEM_SIT, key="x_sits")
    marcas_x = f2.multiselect("Mostrar só", ["EJA", "Novatos", "Busca ativa", "Não fazem RAPP (pendência EJA)"],
                              key="x_marcas")
    busca_x = f3.text_input("Buscar estudante (nome ou matrícula)", key="x_busca")
    filt = est_x["Situação do aluno"].isin(sits_x)
    if "EJA" in marcas_x:
        filt &= est_x["EJA"] != ""
    if "Novatos" in marcas_x:
        filt &= est_x["Novato"] != ""
    if "Busca ativa" in marcas_x:
        filt &= est_x["Busca ativa"] != ""
    if "Não fazem RAPP (pendência EJA)" in marcas_x:
        filt &= est_x["Pendência EJA"].str.startswith("Não faz RAPP")
    if busca_x:
        b_ = norm_txt(busca_x)
        filt &= est_x["Nome"].map(norm_txt).str.contains(b_, na=False) | est_x["Matrícula"].str.contains(b_, na=False)
    est_xf = est_x[filt]
    comp_xf = comp_x[comp_x["Matrícula"].isin(set(est_xf["Matrícula"]))]

    st.info(f"Exibindo {len(est_xf)} de {len(est_x)} estudantes.")
    ta, tb = st.tabs(["👤 Por estudante", "📚 Por componente (nota e situação)"])
    ta.dataframe(estilo_linhas(est_xf[["Matrícula", "Nome", "Série", "Turno", "EJA", "Novato", "Busca ativa",
                                       "Relato busca ativa", "Pendência EJA", "Situação do aluno",
                                       "Situação Plurall", "Situação Avalia", "Notas por componente", "Pendências"]]),
                 hide_index=True, use_container_width=True)
    tb.dataframe(estilo_linhas(comp_xf[["Matrícula", "Nome", "Série", "EJA", "Novato", "Faz RAPP?", "Plataforma", "Componente",
                                        "Nota", "Situação", "Status plataforma", "Prova", "Atualizado em"]]),
                 hide_index=True, use_container_width=True)

    ult_x = fmt_data_br(df_imports.sort_values("Data_Importacao").iloc[-1]["Data_Referencia"]) if len(df_imports) else ""
    xlsx_x = excel_rapp({
        "Resumo": resumo_geral(est_xf, escola_x, extras=[["Base do painel atualizada em", ult_x or "—"]]),
        "Estudantes": est_xf,
        "Componentes": comp_xf,
    })
    cd1, cd2 = st.columns(2)
    cd1.download_button("⬇️ Baixar planilha da escola (Excel)", xlsx_x, type="primary",
                        file_name=f"RAPP_{key_escola(escola_x)[:40].replace(' ', '_')}_{agora():%d.%m}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # ---------- PDF para o tutor enviar à escola ----------
    with cd2.container(border=True):
        st.markdown("**📄 PDF para enviar à escola**")
        st.caption("Uma linha por estudante e componente: matrícula, nome, série, turno, plataforma, componente, "
                   "nota e situação. Respeita os filtros acima.")
        sits_pdf = st.multiselect("Situações no PDF", ORDEM_SIT + [OPC_EVADIDO], default=ORDEM_SIT + [OPC_EVADIDO],
                                  key="pdf_sits",
                                  help=f"Tire '{OPC_EVADIDO}' para deixar fora os estudantes que a escola informou "
                                       "na busca ativa como evadidos ou que deixaram de frequentar. Deixe **só** "
                                       f"'{OPC_EVADIDO}' para gerar um PDF apenas com esses estudantes.")
        so_evad_x = OPC_EVADIDO in sits_pdf and not any(s_ in ORDEM_SIT for s_ in sits_pdf)
        if so_evad_x:  # só os evadidos / deixou de frequentar, com todos os componentes deles
            evad_x = set(est_xf.loc[est_xf["Busca ativa"].map(eh_evadido), "Matrícula"])
            comp_pdf = comp_xf[comp_xf["Matrícula"].isin(evad_x)].copy()
        else:
            comp_pdf = comp_xf[comp_xf["Situação"].isin(sits_pdf)].copy()
        comp_pdf["Busca ativa"] = comp_pdf["Matrícula"].map(
            est_xf.drop_duplicates("Matrícula").set_index("Matrícula")["Busca ativa"]).fillna("")
        if OPC_EVADIDO not in sits_pdf:
            evad_x = set(est_xf.loc[est_xf["Busca ativa"].map(eh_evadido), "Matrícula"])
            comp_pdf = comp_pdf[~comp_pdf["Matrícula"].isin(evad_x)]
            if evad_x:
                st.caption(f"{len(evad_x)} estudante(s) evadido(s) / que deixaram de frequentar ficaram fora do PDF.")
        if comp_pdf.empty:
            st.info("Nenhum estudante desta escola foi informado como evadido ou que deixou de frequentar na busca ativa."
                    if so_evad_x else "Nenhum componente com essas situações.")
        else:
            filtros = []
            if set(sits_x) != set(ORDEM_SIT):
                filtros.append("estudantes " + ", ".join(s.lower() for s in sits_x))
            if so_evad_x:
                filtros.append("somente evadidos/deixou de frequentar (busca ativa)")
            elif not set(ORDEM_SIT) <= set(sits_pdf):
                filtros.append("componentes " + ", ".join(s.lower() for s in sits_pdf if s in ORDEM_SIT))
            if OPC_EVADIDO not in sits_pdf:
                filtros.append("sem evadidos/deixou de frequentar")
            filtros += [m.lower() for m in marcas_x]
            if busca_x:
                filtros.append(f"busca '{busca_x}'")
            tutor_x = est_x["Professor tutor"].mode().iat[0] if len(est_x) else ""
            try:
                pdf_x = pdf_escola(escola_x, comp_pdf, tutor=tutor_x, base_em=ult_x, filtro_txt="; ".join(filtros))
                st.download_button(f"⬇️ Baixar PDF ({comp_pdf['Matrícula'].nunique()} estudantes, {len(comp_pdf)} componentes)",
                                   pdf_x, mime="application/pdf",
                                   file_name=f"RAPP_{key_escola(escola_x)[:40].replace(' ', '_')}_{agora():%d.%m}.pdf")
            except Exception as ex:
                st.error(f"Não foi possível gerar o PDF: {ex}")

# ==========================================
# ABA: PDFs POR PROFESSOR TUTOR / ASSESSOR
# ==========================================
elif aba == ABA_GRUPO:
    st.title("📄 PDFs por Professor Tutor / Assessor")
    st.markdown("Quantitativo de todas as escolas de um professor tutor ou assessor, num PDF só ou em um PDF por escola.")
    g1, g2 = st.columns([1, 2])
    tipo_g = g1.radio("Agrupar por", ["Professor tutor", "Assessor(a)"], horizontal=True, key="g_tipo")
    nomes_g = sorted(v for v in df_comp[tipo_g].dropna().astype(str).unique() if v.strip())
    nome_g = g2.selectbox(tipo_g, nomes_g, key=f"g_nome_{tipo_g}")
    escolas_g = sorted(df_comp.loc[df_comp[tipo_g] == nome_g, "Escola"].unique())
    sel_esc_g = st.multiselect(f"Escolas ({len(escolas_g)})", escolas_g, default=escolas_g,
                               key=f"g_esc_{tipo_g}_{nome_g}")
    h1, h2 = st.columns([2, 1])
    sits_g = h1.multiselect("Situações no PDF", ORDEM_SIT + [OPC_EVADIDO], default=ORDEM_SIT + [OPC_EVADIDO],
                            key="g_sits",
                            help=f"Situação = componentes listados por escola. Tire '{OPC_EVADIDO}' para deixar fora "
                                 "(do resumo e das listas) os estudantes que a escola informou na busca ativa "
                                 f"como evadidos ou que deixaram de frequentar. Deixe **só** '{OPC_EVADIDO}' para "
                                 "gerar o PDF apenas com esses estudantes.")
    so_evad_g = OPC_EVADIDO in sits_g and not any(s_ in ORDEM_SIT for s_ in sits_g)
    detalhar_g = h2.checkbox("Incluir a lista de estudantes de cada escola", value=True, key="g_det")
    if not sel_esc_g:
        st.info("Escolha ao menos uma escola.")
        st.stop()

    with st.spinner("Montando os dados das escolas..."):
        est_g, comp_g = montar_tabelas(df_comp[df_comp["Escola"].isin(sel_esc_g)])
    n_evad_g = 0
    if OPC_EVADIDO not in sits_g and len(est_g):
        evad_g = est_g["Busca ativa"].map(eh_evadido)
        n_evad_g = int(evad_g.sum())
        est_g = est_g[~evad_g]
        comp_g = comp_g[comp_g["Matrícula"].isin(set(est_g["Matrícula"]))]
    if so_evad_g and len(est_g):
        est_g = est_g[est_g["Busca ativa"].map(eh_evadido)]
        comp_g = comp_g[comp_g["Matrícula"].isin(set(est_g["Matrícula"]))]
        if est_g.empty:
            st.info("Nenhum estudante dessas escolas foi informado como evadido ou que deixou de frequentar na busca ativa.")
            st.stop()
        st.caption("Mostrando somente os estudantes informados na busca ativa como evadidos / que deixaram de frequentar.")
    resumo_g = resumo_escolas_grupo(est_g)
    tot_g = resumo_g.iloc[-1] if len(resumo_g) else None

    if tot_g is not None:
        mg = st.columns(5)
        mg[0].metric("Estudantes", f"{int(tot_g['Estudantes']):,}".replace(",", "."))
        mg[1].metric("Aprovados", f"{int(tot_g['Aprovados']):,}".replace(",", "."))
        mg[2].metric("Não aprovados", f"{int(tot_g['Não aprovados']):,}".replace(",", "."))
        mg[3].metric("Não avaliados", f"{int(tot_g['Não avaliados']):,}".replace(",", "."))
        mg[4].metric("Pendentes", f"{int(tot_g['Pendentes']):,}".replace(",", "."))
    if n_evad_g:
        st.caption(f"{n_evad_g} estudante(s) evadido(s) / que deixaram de frequentar ficaram fora das contagens e do PDF.")
    st.dataframe(resumo_g, hide_index=True, use_container_width=True)

    filtros_g = []
    if so_evad_g:
        filtros_g.append("somente evadidos/deixou de frequentar (busca ativa)")
    elif not set(ORDEM_SIT) <= set(sits_g):
        filtros_g.append("componentes " + ", ".join(s.lower() for s in sits_g if s in ORDEM_SIT))
    if OPC_EVADIDO not in sits_g:
        filtros_g.append("sem evadidos/deixou de frequentar")
    if len(sel_esc_g) < len(escolas_g):
        filtros_g.append(f"{len(sel_esc_g)} de {len(escolas_g)} escolas")
    ult_g = fmt_data_br(df_imports.sort_values("Data_Importacao").iloc[-1]["Data_Referencia"]) if len(df_imports) else ""
    comp_pdf_g = (comp_g.copy() if so_evad_g
                  else comp_g[comp_g["Situação"].isin([s_ for s_ in sits_g if s_ in ORDEM_SIT])].copy())
    _ba_g = est_g.drop_duplicates(["Escola", "Matrícula"]).set_index(["Escola", "Matrícula"])["Busca ativa"]
    comp_pdf_g["Busca ativa"] = [_ba_g.get((e_, m_), "") for e_, m_ in zip(comp_pdf_g["Escola"], comp_pdf_g["Matrícula"])]
    comp_pdf_g["Busca ativa"] = comp_pdf_g["Busca ativa"].fillna("")
    ordem_esc = [e for e in resumo_g["Escola"].tolist()[:-1]]
    tutor_por_esc = est_g.groupby("Escola")["Professor tutor"].agg(lambda x: x.mode().iat[0] if len(x.mode()) else "")
    chave_g = (tipo_g, nome_g, tuple(sel_esc_g), tuple(sits_g), detalhar_g, len(df_comp), ult_g)
    slug_g = key_escola(nome_g)[:30].replace(" ", "_") or "grupo"

    if st.button("🛠️ Gerar PDFs", type="primary", key="g_gerar"):
        with st.spinner("Gerando os PDFs..."):
            try:
                blocos = [(e, tutor_por_esc.get(e, ""), comp_pdf_g[comp_pdf_g["Escola"] == e]) for e in ordem_esc] \
                    if detalhar_g else []
                pdf_comp = pdf_grupo(tipo_g, nome_g, resumo_g, blocos, base_em=ult_g, filtro_txt="; ".join(filtros_g))
                import io
                import zipfile
                zbuf = io.BytesIO()
                with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
                    for e in ordem_esc:
                        ce = comp_pdf_g[comp_pdf_g["Escola"] == e]
                        if len(ce):
                            z.writestr(f"RAPP_{key_escola(e)[:40].replace(' ', '_')}.pdf",
                                       pdf_escola(e, ce, tutor=tutor_por_esc.get(e, ""), base_em=ult_g,
                                                  filtro_txt="; ".join(f for f in filtros_g if "escolas" not in f)))
                st.session_state["_g_pdfs"] = (chave_g, pdf_comp, zbuf.getvalue())
            except Exception as ex:
                st.error(f"Não foi possível gerar os PDFs: {ex}")
    pdfs_g = st.session_state.get("_g_pdfs")
    if pdfs_g and pdfs_g[0] == chave_g:
        d1, d2 = st.columns(2)
        d1.download_button("⬇️ PDF compilado (resumo + escolas)", pdfs_g[1], mime="application/pdf",
                           file_name=f"RAPP_{slug_g}_{agora():%d.%m}.pdf", key="g_dl_pdf")
        d2.download_button(f"⬇️ Um PDF por escola (.zip, {len(ordem_esc)} escolas)", pdfs_g[2],
                           mime="application/zip", file_name=f"RAPP_{slug_g}_escolas_{agora():%d.%m}.zip", key="g_dl_zip")
    elif pdfs_g:
        st.caption("Os filtros mudaram: clique em 🛠️ Gerar PDFs de novo.")

# ==========================================
# ABA 7: RELATÓRIO EXECUTIVO / WHATSAPP
# ==========================================
elif aba == "Relatório Executivo / WhatsApp":
    st.title("📄 Gerador de Resumo Executivo para WhatsApp")
    agora_txt = f"{agora():%d/%m/%Y às %Hh%M}"
    st.info(f"🕒 **Última verificação / Acesso à base:** {agora_txt}")

    total, ap, nap, nav = contar(alunos_f)
    pct = lambda x: f"{(100 * x / total):.1f}%".replace(".", ",") if total else "0%"
    v = visitas_filtradas()
    ev = evolucao_filtrada()
    linha_evol = ""
    if len(ev) >= 2:
        ini, fim = ev.iloc[0], ev.iloc[-1]
        linha_evol = (f"\n📈 *Evolução {ini['Data']:%d/%m} → {fim['Data']:%d/%m}:* "
                      f"Aprovados {int(ini['Aprovados'])} → {int(fim['Aprovados'])} "
                      f"({int(fim['Aprovados'] - ini['Aprovados']):+d})")
    resumo = resumo_escolas(cons_f, alunos_f)
    top5 = ""
    if not resumo.empty:
        t5 = resumo.sort_values("Total_Pendentes", ascending=False).head(5)
        top5 = "\n".join(f"  • {r.Escola.title()}: {r.Total_Pendentes} pendentes" for r in t5.itertuples())

    texto_whatsapp = f"""📊 *BOLETIM EXECUTIVO DE REDE - RAPP 2026 (1ª DIREC)*
🕒 *Atualizado em:* {agora_txt}

🏫 *Escolas Monitoradas:* {cons_f['Escola'].nunique()} unidades
👨‍🎓 *Total de Estudantes Únicos:* {total}
✅ *Aprovados/Liberados:* {ap} ({pct(ap)})
❌ *Não aprovados:* {nap} ({pct(nap)})
⏳ *Não avaliados:* {nav} ({pct(nav)}){linha_evol}

🚐 *Visitas Registradas:* {len(v)} visitas · {int(v['Atendidos'].sum()) if len(v) else 0} alunos atendidos

🔴 *Escolas com mais pendências:*
{top5}

📌 *Status Operacional:* acompanhamento de campo em andamento com foco nas unidades prioritárias e conclusão das avaliações Plural e Avalia."""

    st.text_area("Copie o texto abaixo para enviar no grupo de gestão do WhatsApp:", texto_whatsapp, height=380)
    st.success("Pronto! Basta selecionar o texto acima, copiar e colar no WhatsApp.")