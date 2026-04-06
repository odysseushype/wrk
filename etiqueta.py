import streamlit as st
import fitz  # PyMuPDF
from rapidocr_onnxruntime import RapidOCR
from PIL import Image
from datetime import datetime
import io
import re
import os
import shutil
import tempfile
import hashlib
import math
import win32com.client
import openpyxl

# ── Configuração da página ──────────────────────────────────────────────────────
st.set_page_config(page_title="Gerador de Etiquetas WRK", layout="wide")

st.markdown("""
<style>
/* ── Base ── */
.stApp { background-color: #EEF2F7; color: #1A1A2E; }

/* ── Forçar texto escuro no conteúdo principal ── */
.stApp p,
.stApp span,
.stApp label,
.stApp div:not([data-testid="stSidebar"]) > p,
[data-testid="stFileUploader"] label,
[data-testid="stFileUploader"] span,
[data-testid="stFileUploader"] p,
.stTextInput > label,
.stTextInput > div > label,
.stNumberInput > label,
.stMarkdown p,
.stMarkdown span {
    color: #1A1A2E !important;
}

/* Upload drag-drop hint text */
[data-testid="stFileUploaderDropzoneInstructions"] span,
[data-testid="stFileUploaderDropzoneInstructions"] p {
    color: #374151 !important;
}

/* ── Header ── */
.wrk-header {
    background: linear-gradient(135deg, #1A3A6B 0%, #1565C0 100%);
    border-radius: 12px;
    padding: 1.4rem 2rem;
    margin-bottom: 1.2rem;
    box-shadow: 0 4px 20px rgba(26,58,107,.25);
}
.wrk-header h1 {
    margin: 0 0 .25rem 0;
    font-size: 1.85rem;
    font-weight: 700;
    color: white !important;
}
.wrk-header p {
    margin: 0;
    font-size: 1rem;
    color: rgba(255,255,255,.88) !important;
}

/* ── Sidebar ── */
[data-testid="stSidebar"] { background-color: #1A3A6B !important; }
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3,
[data-testid="stSidebar"] label { color: #DCE9FF !important; }
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] span  { color: rgba(255,255,255,.82) !important; }
[data-testid="stSidebar"] .stNumberInput > div > div > input {
    background-color: rgba(255,255,255,.12) !important;
    color: white !important;
    border: 1px solid rgba(255,255,255,.28) !important;
    border-radius: 6px !important;
}
[data-testid="stSidebar"] hr { border-color: rgba(255,255,255,.18) !important; }

/* ── Sidebar summary box ── */
.sidebar-info {
    background: rgba(255,255,255,.1);
    border-radius: 8px;
    padding: .6rem .9rem;
    margin-bottom: .8rem;
    font-size: .88rem;
    line-height: 1.7;
}

/* ── Sidebar generate button ── */
[data-testid="stSidebar"] .stButton > button[kind="primary"] {
    background-color: #2563EB !important;
    color: white !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 700 !important;
    font-size: .95rem !important;
    letter-spacing: .3px;
    transition: background-color .2s, transform .15s, box-shadow .2s !important;
}
[data-testid="stSidebar"] .stButton > button[kind="primary"]:hover {
    background-color: #1D4ED8 !important;
    transform: translateY(-1px);
    box-shadow: 0 4px 14px rgba(37,99,235,.5) !important;
}

/* ── Section headers ── */
.section-header {
    font-size: .82rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 1.1px;
    color: #1A3A6B;
    border-bottom: 2px solid #1565C0;
    padding-bottom: .3rem;
    margin: 1.2rem 0 .9rem 0;
}

/* ── Text inputs (main) ── */
.stTextInput > div > div > input {
    border-radius: 7px !important;
    border-color: #C5D4E8 !important;
    background: white !important;
    transition: border-color .2s, box-shadow .2s !important;
}
.stTextInput > div > div > input:focus {
    border-color: #2563EB !important;
    box-shadow: 0 0 0 3px rgba(37,99,235,.15) !important;
}

/* ── Text inputs (sidebar) ── */
[data-testid="stSidebar"] .stTextInput > div > div > input {
    background-color: rgba(255,255,255,.1) !important;
    color: white !important;
    border: 1px solid rgba(255,255,255,.25) !important;
    border-radius: 6px !important;
    transition: border-color .2s, box-shadow .2s !important;
}
[data-testid="stSidebar"] .stTextInput > div > div > input:focus {
    border-color: rgba(100,160,255,.8) !important;
    box-shadow: 0 0 0 2px rgba(100,160,255,.2) !important;
    outline: none !important;
}
[data-testid="stSidebar"] .stTextInput > div > div > input::placeholder {
    color: rgba(255,255,255,.38) !important;
}

/* ── Sidebar section label ── */
.sidebar-section {
    font-size: .72rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 1px;
    color: rgba(255,255,255,.5);
    margin: .9rem 0 .3rem 0;
}

/* ── File uploader (painel principal) ── */
[data-testid="stFileUploader"] section {
    border: 2px dashed #1565C0 !important;
    border-radius: 10px !important;
    background: white !important;
    transition: border-color .2s !important;
}
[data-testid="stFileUploader"] section:hover {
    border-color: #2563EB !important;
}

/* ── File uploader (sidebar — fundo escuro) ── */
[data-testid="stSidebar"] [data-testid="stFileUploader"] section {
    background: rgba(255,255,255,.08) !important;
    border: 2px dashed rgba(255,255,255,.35) !important;
    border-radius: 10px !important;
}
[data-testid="stSidebar"] [data-testid="stFileUploader"] section:hover {
    border-color: rgba(255,255,255,.65) !important;
    background: rgba(255,255,255,.13) !important;
}
/* Ícone da nuvem */
[data-testid="stSidebar"] [data-testid="stFileUploader"] svg {
    fill: rgba(255,255,255,.7) !important;
    stroke: rgba(255,255,255,.7) !important;
}
/* Textos "Drag and drop" / "Limit" */
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] span,
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] p,
[data-testid="stSidebar"] [data-testid="stFileUploader"] span,
[data-testid="stSidebar"] [data-testid="stFileUploader"] small {
    color: rgba(255,255,255,.82) !important;
}
/* Botão "Browse files" */
[data-testid="stSidebar"] [data-testid="stFileUploader"] button {
    background-color: rgba(255,255,255,.15) !important;
    color: white !important;
    border: 1px solid rgba(255,255,255,.3) !important;
    border-radius: 6px !important;
    transition: background-color .2s !important;
}
[data-testid="stSidebar"] [data-testid="stFileUploader"] button:hover {
    background-color: rgba(255,255,255,.25) !important;
}
/* Nome do arquivo carregado */
[data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] span,
[data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] p,
[data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] small {
    color: rgba(255,255,255,.9) !important;
}
/* Ícone de arquivo e botão × */
[data-testid="stSidebar"] [data-testid="stFileUploaderDeleteBtn"] button,
[data-testid="stSidebar"] [data-testid="stFileUploader"] [aria-label="Remove file"] {
    color: rgba(255,255,255,.7) !important;
}
[data-testid="stSidebar"] [data-testid="stFileUploaderDeleteBtn"] button:hover {
    color: white !important;
}

/* ── Download buttons ── */
.stDownloadButton > button {
    background-color: #047857 !important;
    color: white !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    transition: background-color .2s, box-shadow .2s !important;
}
.stDownloadButton > button:hover {
    background-color: #065F46 !important;
    box-shadow: 0 4px 12px rgba(4,120,87,.35) !important;
}

/* ── Refresh / secondary buttons ── */
.stButton > button {
    border-radius: 7px !important;
    font-weight: 600 !important;
    transition: background-color .2s, box-shadow .2s, transform .15s !important;
}

/* ── Alerts smoother ── */
[data-testid="stAlert"] {
    border-radius: 10px !important;
}

/* ── Banner de saldo ── */
.saldo-banner {
    background: linear-gradient(135deg, #78350F 0%, #92400E 100%);
    border-left: 5px solid #F59E0B;
    border-radius: 10px;
    padding: 1rem 1.2rem;
    margin: .8rem 0 1rem 0;
    color: #FEF3C7 !important;
    box-shadow: 0 4px 16px rgba(245,158,11,.25);
}
.saldo-banner strong { color: #FDE68A !important; }
.saldo-banner .saldo-title {
    font-size: 1rem;
    font-weight: 700;
    letter-spacing: .3px;
    margin-bottom: .35rem;
    color: #FDE68A !important;
}

/* ── Banner de reimpressão ── */
.reimp-banner {
    background: linear-gradient(135deg, #7F1D1D 0%, #991B1B 100%);
    border-left: 5px solid #EF4444;
    border-radius: 10px;
    padding: 1rem 1.2rem;
    margin: .8rem 0 1rem 0;
    color: #FEE2E2 !important;
    box-shadow: 0 4px 16px rgba(239,68,68,.25);
}
.reimp-banner b { color: #FECACA !important; }

/* ── Tabs ── */
[data-testid="stTabs"] [data-baseweb="tab-list"] {
    gap: 4px;
    border-bottom: 2px solid #C5D4E8;
}
[data-testid="stTabs"] [data-baseweb="tab"] {
    border-radius: 8px 8px 0 0 !important;
    padding: .45rem 1rem !important;
    font-weight: 600 !important;
    color: #4B6A9B !important;
}
[data-testid="stTabs"] [aria-selected="true"] {
    background-color: white !important;
    color: #1A3A6B !important;
    border-bottom: 2px solid #1565C0 !important;
}
    color: #FDE68A !important;
}

/* ── Divider ── */
hr { border-color: #D1DCF0 !important; }
</style>
""", unsafe_allow_html=True)

# Header dinâmico — será renderizado depois de ler session_state
_HEADER_PLACEHOLDER = st.empty()

TEMPLATE_PATH    = os.path.join(os.path.dirname(__file__), "template", "etiqueta WRK.xlsx")
GRAFANA_CSV_PATH = os.path.join(os.path.dirname(__file__), "template", "data.csv")
LOG_PATH         = os.path.join(os.path.dirname(__file__), "log_etiquetas.xlsx")

LOG_COLUNAS = ["Data", "Hora", "OS", "OP", "Cliente", "Produto",
               "Pallet_Inicio", "Pallet_Fim", "Quantidade", "Caminhoes",
               "Ultimo_Saldo", "Tipo", "Motivo"]

# Quantidade padrão por cliente (detecção por substring, case-insensitive)
QTD_PADRAO_CLIENTE: dict[str, int] = {
    "heineken": 12180,
    "corona":   9600,
}
QTD_PADRAO_DEFAULT = 12180
MESES = {
    1: "JAN", 2: "FEV", 3: "MAR", 4: "ABR", 5: "MAI", 6: "JUN",
    7: "JUL", 8: "AGO", 9: "SET", 10: "OUT", 11: "NOV", 12: "DEZ",
}


# ── Email via Outlook ───────────────────────────────────────────────────────────

EMAIL_DESTINO = "ulisses.silva@brasilgrafica.com.br"

def enviar_email_outlook(
    subject: str,
    body: str,
    pdf_etiqueta: bytes,
    filename_etiqueta: str,
    pdf_os: bytes | None = None,
    filename_os: str = "OS.pdf",
) -> None:
    """Envia email via Outlook COM com os PDFs de etiqueta e OS como anexos."""
    tmp_files = []
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # 0 = olMailItem
        mail.To = EMAIL_DESTINO
        mail.Subject = subject
        mail.Body = body

        # Escreve anexos em arquivos temporários (Outlook exige path em disco)
        for pdf_data, fname in [(pdf_etiqueta, filename_etiqueta), (pdf_os, filename_os)]:
            if pdf_data:
                tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf", prefix=fname.replace(".pdf", "_"))
                tmp.write(pdf_data)
                tmp.close()
                tmp_files.append(tmp.name)
                mail.Attachments.Add(os.path.abspath(tmp.name))

        mail.Send()
    except Exception:
        pass  # Falha silenciosa — não bloqueia a geração
    finally:
        for f in tmp_files:
            try:
                os.unlink(f)
            except Exception:
                pass


# ── Validação Grafana ───────────────────────────────────────────────────────────

def validar_grafana(os_numero: str) -> dict | None:
    """Verifica o status da OS no Grafana via Selenium.

    Tenta conexão real com Selenium; em caso de falha cai no CSV de fallback.
    Retorna dict com 'status', 'recurso', 'em_producao' ou None.
    """
    # 1ª tentativa: Grafana via Selenium
    try:
        from grafana import verificar_os_grafana
        resultado = verificar_os_grafana(os_numero)
        if resultado is not None:
            return resultado
    except Exception:
        pass

    # 2ª tentativa: CSV de fallback (exportação local)
    try:
        import pandas as pd
        df = pd.read_csv(
            GRAFANA_CSV_PATH,
            sep=",",
            encoding="utf-8",
            engine="python",
            quotechar='"',
        )
        df.columns = df.columns.str.strip().str.replace('"', "").str.upper()
        if "OS" not in df.columns:
            return None
        df["OS_NORM"] = df["OS"].astype(str).str.replace(".", "", regex=False).str.strip()
        os_norm = str(os_numero).replace(".", "").strip()
        linha = df[df["OS_NORM"] == os_norm]
        if linha.empty:
            return None
        row = linha.iloc[0]
        status = str(row.get("STATUS", ""))
        return {
            "status": status,
            "recurso": str(row.get("RECURSO", "")),
            "em_producao": "PRODU" in status.upper(),
            "fonte": "csv",
        }
    except Exception:
        return None


# ── Log de Etiquetas ────────────────────────────────────────────────────────────

def registrar_log(entry: dict) -> None:
    """Registra uma geração no Excel de log, adicionando colunas novas se necessário."""
    try:
        if os.path.exists(LOG_PATH):
            wb = openpyxl.load_workbook(LOG_PATH)
            ws = wb.active
            # Compatibilidade: adiciona colunas ausentes no cabeçalho
            existing = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
            for col_name in LOG_COLUNAS:
                if col_name not in existing:
                    ws.cell(1, len(existing) + 1).value = col_name
                    existing.append(col_name)
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Log"
            ws.append(LOG_COLUNAS)
        ws.append([
            entry["data"],
            entry["hora"],
            entry["os_numero"],
            entry["op"],
            entry["cliente"],
            entry["produto"],
            int(entry["pallet_inicio"]),
            int(entry["pallet_fim"]),
            int(entry["quantidade"]),
            entry["caminhoes"],
            "SIM" if entry["ultimo_saldo"] else "NÃO",
            entry.get("tipo", "Normal"),
            entry.get("motivo", ""),
        ])
        wb.save(LOG_PATH)
    except Exception:
        pass


def _ler_log_os(os_numero: str) -> list:
    """Retorna todas as linhas do log para uma OS como lista de dicts."""
    if not os.path.exists(LOG_PATH):
        return []
    try:
        wb = openpyxl.load_workbook(LOG_PATH, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if len(rows) < 2:
            return []
        headers = [str(h) for h in rows[0]]
        if "OS" not in headers:
            return []
        idx = {h: i for i, h in enumerate(headers)}
        result = []
        for row in rows[1:]:
            val = row[idx["OS"]] if idx["OS"] < len(row) else None
            if val is not None and str(val).strip() == str(os_numero).strip():
                entry = {h: (row[i] if i < len(row) else None) for h, i in idx.items()}
                result.append(entry)
        return result
    except Exception:
        return []


def verificar_saldo_os(os_numero: str) -> dict | None:
    """Retorna o último registro ativo desta OS, ou None."""
    rows = _ler_log_os(os_numero)
    active = [r for r in rows if str(r.get("Tipo", "Normal")).strip() != "Excluída"]
    return active[-1] if active else None


def obter_ultimo_pallet_os(os_numero: str) -> int | None:
    """Retorna o maior Pallet_Fim ativo (não excluído) para uma OS."""
    rows = _ler_log_os(os_numero)
    max_fim = None
    for row in rows:
        if str(row.get("Tipo", "Normal")).strip() == "Excluída":
            continue
        try:
            fim = int(row.get("Pallet_Fim") or 0)
            if max_fim is None or fim > max_fim:
                max_fim = fim
        except (ValueError, TypeError):
            pass
    return max_fim


def obter_pallets_impressos_os(os_numero: str) -> list:
    """Retorna lista de (pallet_inicio, pallet_fim) de rows ativas para uma OS."""
    rows = _ler_log_os(os_numero)
    result = []
    for row in rows:
        if str(row.get("Tipo", "Normal")).strip() == "Excluída":
            continue
        try:
            ini = int(row.get("Pallet_Inicio") or 0)
            fim = int(row.get("Pallet_Fim") or 0)
            result.append((ini, fim))
        except (ValueError, TypeError):
            pass
    return result


def excluir_entrada_log(os_numero: str, pallet_inicio: int, pallet_fim: int) -> bool:
    """Marca a entrada correspondente como Excluída no log. Retorna True se encontrou."""
    if not os.path.exists(LOG_PATH):
        return False
    try:
        wb = openpyxl.load_workbook(LOG_PATH)
        ws = wb.active
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        if "OS" not in headers:
            return False
        # Garante coluna Tipo
        if "Tipo" not in headers:
            ws.cell(1, len(headers) + 1).value = "Tipo"
            headers.append("Tipo")
        idx = {h: i + 1 for i, h in enumerate(headers)}  # 1-based
        found = False
        for row_num in range(ws.max_row, 1, -1):
            r_os   = ws.cell(row_num, idx["OS"]).value
            r_ini  = ws.cell(row_num, idx["Pallet_Inicio"]).value
            r_fim  = ws.cell(row_num, idx["Pallet_Fim"]).value
            r_tipo = ws.cell(row_num, idx["Tipo"]).value or "Normal"
            if str(r_os or "").strip() != str(os_numero).strip():
                continue
            if str(r_tipo).strip() == "Excluída":
                continue
            try:
                if int(r_ini) == pallet_inicio and int(r_fim) == pallet_fim:
                    ws.cell(row_num, idx["Tipo"]).value = "Excluída"
                    found = True
                    break
            except (ValueError, TypeError):
                pass
        wb.save(LOG_PATH)
        return found
    except Exception:
        return False


def excluir_pallets_apos(os_numero: str, pallet_corte: int) -> None:
    """Marca como Excluída todas as entradas desta OS com Pallet_Inicio > pallet_corte."""
    if not os.path.exists(LOG_PATH):
        return
    try:
        wb = openpyxl.load_workbook(LOG_PATH)
        ws = wb.active
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        if "OS" not in headers:
            return
        if "Tipo" not in headers:
            ws.cell(1, len(headers) + 1).value = "Tipo"
            headers.append("Tipo")
        idx = {h: i + 1 for i, h in enumerate(headers)}
        for row_num in range(2, ws.max_row + 1):
            r_os   = ws.cell(row_num, idx["OS"]).value
            r_ini  = ws.cell(row_num, idx["Pallet_Inicio"]).value
            r_tipo = ws.cell(row_num, idx["Tipo"]).value or "Normal"
            if str(r_os or "").strip() != str(os_numero).strip():
                continue
            if str(r_tipo).strip() == "Excluída":
                continue
            try:
                # Exclui também entradas cujo range contém pallets após o corte
                r_fim = ws.cell(row_num, idx["Pallet_Fim"]).value
                if int(r_fim) > pallet_corte:
                    ws.cell(row_num, idx["Tipo"]).value = "Excluída"
            except (ValueError, TypeError):
                pass
        wb.save(LOG_PATH)
    except Exception:
        pass


# ── Funções de extração ─────────────────────────────────────────────────────────

@st.cache_resource
def get_ocr_engine():
    """Inicializa o motor OCR uma única vez."""
    return RapidOCR()


def _ocr_image(img: Image.Image) -> list:
    """Executa OCR em uma imagem PIL e retorna list de {'y', 'x', 'text', 'conf'}."""
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    ocr = get_ocr_engine()
    result, _ = ocr(buf.getvalue())
    if not result:
        return []
    items = [
        {"y": r[0][0][1], "x": r[0][0][0], "text": r[1], "conf": r[2]}
        for r in result
    ]
    items.sort(key=lambda i: (i["y"], i["x"]))
    return items


def _needs_rotation(page: fitz.Page) -> bool:
    """Retorna True se a página estiver em retrato (altura > largura),
    indicando que o conteúdo está rotacionado 90° CCW."""
    r = page.rect
    return r.height > r.width


def _extract_cartao(page: fitz.Page) -> str:
    """Tenta extrair a descrição do Papel/Cartão via crop direto no PDF original.

    Retorna 'KB 318' se identificar 318g no material, '' caso contrário.
    """
    # A célula Papel/Cartão está na área inferior da página original (não rotacionada)
    # Fazemos um crop horizontal largo na região onde o valor deve estar
    clip = fitz.Rect(55, 775, 400, 825)
    pix = page.get_pixmap(dpi=300, clip=clip)
    img = Image.open(io.BytesIO(pix.tobytes("png")))

    items = _ocr_image(img)
    combined = " ".join(i["text"] for i in items).upper()

    # Detectar 318g/m² ou fragmentos do nome KLAMULTI/DUPLEX
    if re.search(r"318\s*G|318\s*/|KLAM|DUPLEX|D3\s*WST|ARTAO\s*D|CARTAO\s*D", combined):
        return "KB 318"
    return ""


def _normalizar_compacto(texto: str) -> str:
    """Insere espaços em string OCR compacta sem separadores.

    Exemplo: '6GF330mlBWCORONACEROEXPORT240263' -> '6 GF 330ml BW CORONA CERO EXPORT 240263'
    """
    # 1) dígito antes de letra
    t = re.sub(r"(\d)(?=[A-Za-z])", r"\1 ", texto)
    # 2) letra antes de dígito
    t = re.sub(r"(?<=[A-Za-z])(\d)", r" \1", t)
    # 3) restaura abreviações de volume coladas (NNNml, NNLt)
    t = re.sub(r"(\d) (ml)", r"\1\2", t, flags=re.IGNORECASE)
    # 4) minúscula antes de maiúscula
    t = re.sub(r"(?<=[a-z])([A-Z])", r" \1", t)
    # 5) % imediatamente antes de dígito (ex: 0%6925 → 0% 6925)
    t = re.sub(r"(%)(\d)", r"\1 \2", t)
    # 6) abreviações conhecidas concatenadas (ex: LTFM → LT FM, BWCORONA → BW CORONA)
    for abrev in ("LT", "FM", "BW", "GF"):
        t = re.sub(rf"({abrev})([A-Z]{{2,}})", r"\1 \2", t)
    # 7) marcas e palavras conhecidas coladas em tudo-maiúsculo
    for palavra in ("HEINEKEN", "CORONA", "BRAHMA", "SKOL", "BUDWEISER",
                    "ANTARCTICA", "EXPORT", "CERO", "PURE", "MALT", "PURO"):
        t = re.sub(rf"(?<=[A-Z])({palavra})", r" \1", t, flags=re.IGNORECASE)
    return re.sub(r" {2,}", " ", t).strip()


def extract_os_data(pdf_bytes: bytes) -> dict:
    """Extrai as informações da Ordem de Serviço (página 1) via OCR."""

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page = doc[0]

    # Renderiza a página em alta resolução
    pix = page.get_pixmap(dpi=400)
    img_orig = Image.open(io.BytesIO(pix.tobytes("png")))

    # Detecta rotação pela proporção da página (retrato → girar 90°)
    if _needs_rotation(page):
        img_read = img_orig.rotate(90, expand=True)
    else:
        img_read = img_orig

    # Extração do Cartão direto na página original (não rotacionada)
    cartao = _extract_cartao(page)

    doc.close()

    # OCR principal na imagem orientada corretamente
    items = _ocr_image(img_read)
    if not items:
        return {}

    all_text = " ".join(i["text"] for i in items)

    # ── Extrair campos ──────────────────────────────────────────────────────

    data = {
        "cliente": "",
        "codigo": "",
        "produto": "",
        "op": "",
        "os_numero": "",
        "cartao": cartao,
        "emitente_valido": bool(re.search(r"WESTROCK", all_text, re.IGNORECASE)),
    }

    # PRODUTO — cascata de tentativas, da mais específica para a mais genérica

    BRANDS_COMPACT = re.compile(
        r"HEINEKEN|CORONA|BRAHMA|SKOL|BUDWEISER|STELLAARTOIS|STELLA|ANTARCTICA|BECKS|BECK",
        re.IGNORECASE,
    )

    # 1ª: item OCR que contenha marca + \d+ml no mesmo token (pode ser compacto ou com espaços)
    for item in sorted(items, key=lambda i: (i["y"], i["x"])):
        txt = item["text"]
        if re.search(r"\d+\s*ml", txt, re.IGNORECASE) and BRANDS_COMPACT.search(txt):
            # normaliza apenas se estiver sem espaços (compacto)
            data["produto"] = _normalizar_compacto(txt) if " " not in txt else txt.strip()
            break

    produto_patterns = [
        # formato padrão: 8 LT 269ml FM HEINEKEN 6925AH0004
        re.compile(r"(\d+\s*LT\s*\d+\s*ml\s*FM\s+[\w]+(?:\s+[\w]+)?)", re.IGNORECASE),
        # formato alternativo: 8 LT FM 4i 269ml  (FM vem antes do ml)
        re.compile(r"(\d+\s*LT\s*FM\s+[\w]+\s+\d+\s*ml)", re.IGNORECASE),
        # formato sem LT/FM: 6F GF 330ml BW CORONA CERO EXPORT 240263
        re.compile(r"(\w{1,5}\s+\w{1,5}\s+\d+\s*ml\s+\w+\s+\w+(?:\s+\w+){0,5})", re.IGNORECASE),
    ]

    # 2ª: padrões estruturais item por item
    if not data["produto"]:
        for pat in produto_patterns:
            for item in items:
                m = pat.search(item["text"])
                if m:
                    candidate = m.group(1).strip()
                    if len(candidate) > len(data["produto"]):
                        data["produto"] = candidate
            if data["produto"]:
                break

    # 3ª: padrões estruturais no texto completo (fragmentado entre itens)
    if not data["produto"]:
        for pat in produto_patterns:
            m = pat.search(all_text)
            if m:
                data["produto"] = m.group(1).strip()
                break

    # 4ª: marca + ml em qualquer posição no texto completo
    if not data["produto"]:
        BRAND_RE = r"(?:HEINEKEN|CORONA|BRAHMA|SKOL|BUDWEISER|STELLA\s*ARTOIS|ANTARCTICA|BECK'?S)"
        for brand_pat in [
            re.compile(r"(\w+\s+\d+\s*ml(?:\s+\w+){1,3}\s+" + BRAND_RE + r"(?:\s+\w+){0,4})", re.IGNORECASE),
            re.compile(r"(" + BRAND_RE + r"(?:\s+[\w%]+){1,6}\s+\d+\s*ml)", re.IGNORECASE),
        ]:
            m = brand_pat.search(all_text)
            if m:
                data["produto"] = m.group(1).strip()
                break

    # CLIENTE: mapeamento por palavra-chave em todo o texto OCR (tem prioridade)
    # Marcas que não aparecem após FM mas identificamos diretamente
    CLIENTE_MAP = [
        (r"CORONA",    "AMBEV"),
        (r"HEINEKEN",  "HEINEKEN"),
        (r"BUDWEISER", "AMBEV"),
        (r"BRAHMA",    "AMBEV"),
        (r"SKOL",      "AMBEV"),
        (r"STELLA\s*ARTOIS", "AMBEV"),
        (r"BECK'?S",   "AMBEV"),
        (r"ANTARCTICA", "AMBEV"),
    ]
    for keyword, nome_cliente in CLIENTE_MAP:
        if re.search(keyword, all_text, re.IGNORECASE):
            data["cliente"] = nome_cliente
            break

    # CLIENTE fallback: palavra após "FM" na descrição do produto
    if not data["cliente"] and data["produto"]:
        fm_match = re.search(r"FM\s+(\w+)", data["produto"], re.IGNORECASE)
        if fm_match:
            data["cliente"] = fm_match.group(1).upper()

    # CÓDIGO (Cód. No Parc.): número de 4-5 dígitos na mesma faixa x do label
    for item in items:
        if "Parc" in item["text"] and len(item["text"]) < 20:
            x_label = item["x"]
            y_label = item["y"]
            # Busca número inteiro de 3-5 dígitos na mesma faixa horizontal (±400px x) e ±300 y
            candidates = []
            for other in items:
                if abs(other["x"] - x_label) < 400 and abs(other["y"] - y_label) < 300:
                    m = re.match(r"^(\d{3,5})$", other["text"].strip())
                    if m:
                        candidates.append((abs(other["y"] - y_label), other["text"]))
            if candidates:
                candidates.sort()
                data["codigo"] = candidates[0][1]
            break

    # LOTE (OP): procura o label 'LOTE' e pega o número adjacente
    for item in items:
        t = item["text"].strip()
        # Formato inline: "LOTE: 581621"
        m = re.search(r"LOTE\s*:?\s*(\d{5,7})", t, re.IGNORECASE)
        if m:
            data["op"] = m.group(1)
            break
        # Label isolado: o valor está à esquerda do label (x < label_x), mesma linha
        if re.match(r"^LOTE\s*:?$", t, re.IGNORECASE):
            y_l = item["y"]
            x_l = item["x"]
            candidates = []
            for other in items:
                if abs(other["y"] - y_l) < 150 and other["x"] < x_l:
                    m2 = re.match(r"^(\d{5,7})$", other["text"].strip())
                    if m2:
                        candidates.append((abs(other["x"] - x_l), m2.group(1)))
            if candidates:
                candidates.sort()
                data["op"] = candidates[0][1]
            break

    # OS NUMBER: número da Ordem de Serviço lido diretamente do PDF
    # Busca padrões "OS:582068" ou números isolados de 6 dígitos começando com 5
    os_candidates = []
    for item in items:
        t = item["text"].strip()
        for m in re.finditer(r"O\.?S\.?\s*:?\s*(\d{5,7})", t, re.IGNORECASE):
            os_candidates.append(m.group(1))
        if re.match(r"^5\d{5}$", t):
            os_candidates.append(t)
    if os_candidates:
        # Pega o maior número único (desempata múltiplos OS na página)
        data["os_numero"] = sorted(set(os_candidates))[-1]

    return data


def generate_pdf(data: dict, pallet_inicio: int, pallet_fim: int,
                 quantidade: int, pallets_por_caminhao: int) -> bytes:
    """Preenche o template Excel via COM e exporta como PDF.

    Usa Excel diretamente para preservar a imagem WMF e toda a formatação.
    Exporta cada pallet individualmente e mescla em um único PDF.
    O número do caminhão é calculado automaticamente: ceil(pallet / pallets_por_caminhao).
    """
    hoje = datetime.now()
    data_str = hoje.strftime("%d/%m/%Y")
    oc_str = f"{MESES[hoje.month]}/{str(hoje.year)[2:]}"

    def op_para_pallet(num: int) -> str:
        if not data["op"]:
            return ""
        truck = math.ceil(num / pallets_por_caminhao)
        return f"{data['op']}-{truck:02d}"

    # Cria cópia temporária do template para não modificar o original
    tmp_xlsx = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
    shutil.copy(TEMPLATE_PATH, tmp_xlsx.name)
    tmp_xlsx.close()

    pdf_parts = []
    excel = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(os.path.abspath(tmp_xlsx.name))
        ws = wb.Sheets("Etiqueta de Palete (1x)")

        # Campos comuns a todos os pallets
        ws.Range("B4").Value = data.get("cliente", "")
        ws.Range("H4").Value = data.get("codigo", "")
        ws.Range("B7").Value = data.get("produto", "")
        ws.Range("H10").Value = data.get("cartao", "")
        ws.Range("B16").Value = data_str
        ws.Range("E16").Value = oc_str
        ws.Range("H16").Value = quantidade

        # Ajusta escala para preencher a página sem bordas extras
        # PrintCommunication=False evita erros COM ao configurar PageSetup
        try:
            excel.PrintCommunication = False
        except Exception:
            pass
        ps = ws.PageSetup
        ps.Zoom = False
        ps.FitToPagesWide = 1
        ps.FitToPagesTall = 1
        ps.CenterHorizontally = False
        ps.CenterVertically = False
        try:
            excel.PrintCommunication = True
        except Exception:
            pass

        # Exporta um PDF por pallet
        for pallet_num in range(pallet_inicio, pallet_fim + 1):
            ws.Range("H7").Value = op_para_pallet(pallet_num)
            ws.Range("H13").Value = pallet_num
            tmp_part = tmp_xlsx.name.replace(".xlsx", f"_p{pallet_num}.pdf")
            ws.ExportAsFixedFormat(
                Type=0,
                Filename=os.path.abspath(tmp_part),
                Quality=0,
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
            )
            pdf_parts.append(tmp_part)

        wb.Close(SaveChanges=False)
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        try:
            os.unlink(tmp_xlsx.name)
        except Exception:
            pass

    # Mescla todos os PDFs individuais em um único arquivo
    merged = fitz.open()
    for part in pdf_parts:
        with fitz.open(part) as doc:
            merged.insert_pdf(doc)
        try:
            os.unlink(part)
        except Exception:
            pass

    out_buf = io.BytesIO()
    merged.save(out_buf)
    merged.close()
    return out_buf.getvalue()


# ── Interface Streamlit ──────────────────────────────────────────────────────────

pallets_por_caminhao = 30  # fixo, não exposto na UI

_cached = st.session_state.get("os_data", {})

# ── Header dinâmico ───────────────────────────────────────────────────────────────
_produto_hdr = _cached.get("produto", "")
_os_num_hdr  = _cached.get("os_numero", "")
if _produto_hdr:
    _titulo    = _produto_hdr
    _subtitulo = f"OS {_os_num_hdr} &nbsp;·&nbsp; Westrock"
else:
    _titulo    = "Gerador de Etiquetas WRK"
    _subtitulo = "Faça o upload da <strong>Ordem de Serviço (PDF)</strong> na barra lateral para iniciar."

_HEADER_PLACEHOLDER.markdown(f"""
<div class="wrk-header">
    <h1>📦 {_titulo}</h1>
    <p>{_subtitulo}</p>
</div>
""", unsafe_allow_html=True)

# ── Sidebar: Upload + Histórico ──────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ⚙️ Configuração")
    st.divider()

    st.markdown('<p class="sidebar-section">📄 Ordem de Serviço</p>', unsafe_allow_html=True)
    uploaded_file = st.file_uploader("Upload (PDF)", type=["pdf"], label_visibility="collapsed")

    if uploaded_file:
        pdf_bytes = uploaded_file.read()
        file_hash = hashlib.md5(pdf_bytes).hexdigest()
        if st.session_state.get("file_hash") != file_hash:
            with st.spinner("🔍 Lendo OS..."):
                os_data_raw = extract_os_data(pdf_bytes)
            if not os_data_raw or not os_data_raw.get("op"):
                st.error("❌ Não foi possível extrair os dados. Verifique o PDF.")
                st.stop()
            st.session_state["file_hash"] = file_hash
            st.session_state["os_data"] = os_data_raw
            st.session_state["os_pdf_bytes"] = pdf_bytes  # salva para anexar no email
            # Auto-fill próximo pallet a partir do log (persiste entre sessões)
            _os_num_novo = os_data_raw.get("os_numero", "")
            _ultimo_log = obter_ultimo_pallet_os(_os_num_novo)
            if _ultimo_log is not None:
                st.session_state["next_pallet_inicio"] = _ultimo_log + 1
            else:
                st.session_state.pop("next_pallet_inicio", None)
            # Reseta caches ao trocar arquivo
            st.session_state.pop("grafana_cache", None)
            st.session_state.pop("grafana_os", None)
            st.session_state.pop("saldo_cache", None)
            st.session_state.pop("saldo_os", None)
            st.session_state.pop("reimp_pendente", None)
            st.rerun()

    # Histórico compacto na sidebar
    historico = st.session_state.get("historico", [])
    if historico:
        st.divider()
        st.markdown('<p class="sidebar-section">📜 Histórico</p>', unsafe_allow_html=True)
        for entry in reversed(historico):
            st.markdown(
                f'<div class="sidebar-info" style="margin-bottom:.4rem">'
                f'<b>{entry["hora"]}</b> &nbsp;·&nbsp; Pallets {entry["pallets"]}<br>'
                f'OP: {entry["op"]} &nbsp;|&nbsp; {entry["caminhoes"]}'
                f'</div>',
                unsafe_allow_html=True,
            )
            st.download_button(
                label="⬇️ PDF",
                data=entry["pdf"],
                file_name=entry["filename"],
                mime="application/pdf",
                use_container_width=True,
                key=f"dl_{entry['hora']}_{entry['pallets']}",
            )

# ── Painel principal ──────────────────────────────────────────────────────────────
os_data = st.session_state.get("os_data")

if not os_data:
    st.info("📄 Faça o upload de uma Ordem de Serviço na barra lateral para começar.")
else:
    # Validação do emitente — bloqueia se o PDF não for da Westrock
    if not os_data.get("emitente_valido", False):
        st.error("🚫 Documento não emitido pela **Westrock**. Impressão bloqueada.")
        st.stop()

    # ── Status Grafana ────────────────────────────────────────────────────────────
    os_numero = os_data.get("os_numero", "")
    grafana_pronto = True  # assume pronto se não há número de OS para verificar

    if os_numero:
        # Avalia se o cache já existe ANTES de qualquer fetch
        grafana_pronto = (
            "grafana_cache" in st.session_state
            and st.session_state.get("grafana_os") == os_numero
        )

        st.markdown('<p class="section-header">📡 Status no Grafana</p>', unsafe_allow_html=True)
        col_grf, col_btn = st.columns([8, 1])

        with col_btn:
            if st.button("🔄", help="Atualizar status no Grafana", use_container_width=True):
                st.session_state.pop("grafana_cache", None)
                grafana_pronto = False

        if not grafana_pronto:
            # Busca Grafana — botão ficará desabilitado neste render; rerun ao final
            with col_grf:
                with st.spinner("Consultando Grafana..."):
                    grafana = validar_grafana(os_numero)
            st.session_state["grafana_cache"] = grafana
            st.session_state["grafana_os"] = os_numero
            st.rerun()
        else:
            grafana = st.session_state["grafana_cache"]

        fonte = " *(fonte: CSV local)*" if (grafana or {}).get("fonte") == "csv" else ""
        with col_grf:
            if grafana is None:
                st.warning(f"⚠️ OS **{os_numero}** não encontrada no Grafana.")
            elif grafana["em_producao"]:
                st.success(f"✅ OS **{os_numero}** em **Produção** — Recurso: {grafana['recurso']}{fonte}")
            else:
                st.info(f"ℹ️ OS **{os_numero}** — Status: **{grafana['status']}** ({grafana['recurso']}){fonte}")

    # ── Aviso de Saldo ─────────────────────────────────────────────────────
    if os_numero:
        _log_mtime = os.path.getmtime(LOG_PATH) if os.path.exists(LOG_PATH) else 0
        if (
            "saldo_cache" not in st.session_state
            or st.session_state.get("saldo_os") != os_numero
            or st.session_state.get("saldo_log_mtime") != _log_mtime
        ):
            st.session_state["saldo_cache"] = verificar_saldo_os(os_numero)
            st.session_state["saldo_os"] = os_numero
            st.session_state["saldo_log_mtime"] = _log_mtime
        saldo_entry = st.session_state["saldo_cache"]
        if saldo_entry and saldo_entry.get("Ultimo_Saldo") == "SIM":
            _pallet_saldo = saldo_entry.get("Pallet_Fim", "?")
            _data_saldo   = saldo_entry.get("Data", "?")
            col_banner, col_reimp = st.columns([5, 1])
            with col_banner:
                st.markdown(
                    f'<div class="saldo-banner">'
                    f'<div class="saldo-title">⚠️ SALDO DETECTADO NESTA OS</div>'
                    f'A última produção em <strong>{_data_saldo}</strong> '
                    f'encerrou com o pallet <strong>{_pallet_saldo}</strong> '
                    f'marcado como <strong>incompleto</strong>.<br>'
                    f'→ <strong>Verifique se há saldo no sistema antes de imprimir as próximas etiquetas.</strong>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            with col_reimp:
                st.markdown("<div style='height:1.6rem'></div>", unsafe_allow_html=True)
                if st.button(
                    "🔁 Reimprimir saldo",
                    use_container_width=True,
                    help=f"Pré-preenche os campos com o pallet {_pallet_saldo} (saldo incompleto)",
                ):
                    try:
                        _n = int(_pallet_saldo)
                        # Vai direto ao fluxo de reimpressão pré-preenchido
                        st.session_state["reimp_pendente"] = {
                            "pallet_inicio": _n,
                            "pallet_fim":    _n,
                            "quantidade":    st.session_state.get("_qtd_last", 12180),
                            "ultimo_saldo":  True,
                            "last_next":     st.session_state.get("next_pallet_inicio", _n + 1),
                        }
                    except (ValueError, TypeError):
                        pass
                    st.rerun()

    # ── Dados da OS ───────────────────────────────────────────────────────────────
    st.markdown('<p class="section-header">📋 Dados da OS</p>', unsafe_allow_html=True)

    col1, col2, col3 = st.columns(3)
    with col1:
        cliente = st.text_input("Cliente", value=os_data.get("cliente", ""))
    with col2:
        codigo  = st.text_input("Código",  value=os_data.get("codigo",  ""))
    with col3:
        cartao  = st.text_input("Cartão",  value=os_data.get("cartao",  ""))

    col4, col5 = st.columns([3, 1])
    with col4:
        produto = st.text_input("Produto", value=os_data.get("produto", ""))
    with col5:
        op = st.text_input("OP (Lote)", value=os_data.get("op", ""))

    current_data = {
        "cliente": cliente,
        "produto": produto,
        "cartao":  cartao,
        "codigo":  codigo,
        "op":      op,
    }

    # ── Reimpressão pendente — exibe antes das abas ───────────────────────────────
    reimp = st.session_state.get("reimp_pendente")
    if reimp:
        st.markdown(
            f'<div class="reimp-banner">'
            f'<b>🔁 REIMPRESSÃO — Pallets {reimp["pallet_inicio"]}–{reimp["pallet_fim"]}</b><br>'
            f'Esses pallets já foram impressos. Descreva o motivo para continuar.'
            f'</div>',
            unsafe_allow_html=True,
        )
        motivo_reimp = st.text_area(
            "Motivo da reimpressão (obrigatório)",
            placeholder="Ex.: etiqueta rasgada, erro de impressão, solicitação da supervisão...",
            key="motivo_reimp_txt",
        )
        reimp_ainda_saldo = st.checkbox(
            "⚠️ Este pallet ainda é saldo (quantidade parcial)",
            value=False,
            key="reimp_ainda_saldo",
            help="Mantenha marcado se a reimpressão ainda não completa o pallet. Se desmarcado, o aviso de saldo será removido.",
        )
        ultimo_pallet_prod = st.checkbox(
            "🕚 Último pallet da produção",
            key="reimp_ultimo_pallet",
            help=(
                "Marque se este é o último pallet impresso da produção. "
                "Todos os registros de pallets posteriores serão anulados no log "
                "e o próximo a imprimir será definido como o pallet seguinte a este."
            ),
        )
        col_canc, col_conf = st.columns(2)
        with col_canc:
            if st.button("❌ Cancelar", use_container_width=True, key="canc_reimp"):
                st.session_state.pop("reimp_pendente", None)
                st.rerun()
        with col_conf:
            if st.button(
                "✅ Confirmar reimpressão", type="primary",
                use_container_width=True, key="conf_reimp",
                disabled=not (motivo_reimp or "").strip(),
            ):
                _r = st.session_state.pop("reimp_pendente")
                with st.spinner("⚙️ Gerando reimpressão..."):
                    _pdf_r = generate_pdf(
                        current_data, _r["pallet_inicio"], _r["pallet_fim"],
                        _r["quantidade"], pallets_por_caminhao,
                    )
                _ti = math.ceil(_r["pallet_inicio"] / pallets_por_caminhao)
                _tf = math.ceil(_r["pallet_fim"]    / pallets_por_caminhao)
                _ts = f"caminhão {_ti:02d}" if _ti == _tf else f"caminhões {_ti:02d} a {_tf:02d}"
                _os_num = os_data.get("os_numero", "")

                if ultimo_pallet_prod:
                    # Anula todos os registros com Pallet_Inicio > pallet_fim da reimpressão
                    excluir_pallets_apos(_os_num, _r["pallet_fim"])
                    st.session_state["next_pallet_inicio"] = _r["pallet_fim"] + 1
                else:
                    # Restaura próximo pallet para o que era antes da reimpressão
                    st.session_state["next_pallet_inicio"] = _r["last_next"]

                registrar_log({
                    "data": datetime.now().strftime("%d/%m/%Y"),
                    "hora": datetime.now().strftime("%H:%M:%S"),
                    "os_numero": _os_num,
                    "op": current_data["op"], "cliente": current_data["cliente"],
                    "produto": current_data["produto"],
                    "pallet_inicio": _r["pallet_inicio"], "pallet_fim": _r["pallet_fim"],
                    "quantidade": _r["quantidade"], "caminhoes": _ts,
                    "ultimo_saldo": reimp_ainda_saldo,
                    "tipo": "Reimpressão", "motivo": motivo_reimp.strip(),
                })
                st.session_state.pop("saldo_cache", None)
                if "historico" not in st.session_state:
                    st.session_state["historico"] = []
                st.session_state["historico"].append({
                    "hora": datetime.now().strftime("%H:%M:%S"),
                    "op": current_data["op"],
                    "pallets": f"{_r['pallet_inicio']}–{_r['pallet_fim']}",
                    "qtd": _r["quantidade"], "caminhoes": _ts, "pdf": _pdf_r,
                    "filename": (
                        f"Etiquetas_{current_data['op']}_p{_r['pallet_inicio']}"
                        f"-{_r['pallet_fim']}_{datetime.now().strftime('%Y%m%d')}_reimp.pdf"
                    ),
                })

                # Envia email de reimpressão
                _grf_r = st.session_state.get("grafana_cache")
                if _grf_r is None:
                    _grf_txt_r = "Não encontrada no Grafana"
                elif _grf_r.get("em_producao"):
                    _grf_txt_r = f"Em Produção — Recurso: {_grf_r.get('recurso', '')}"
                else:
                    _grf_txt_r = f"Status: {_grf_r.get('status', '')} ({_grf_r.get('recurso', '')})"
                _email_subj_r = (
                    f"REIMPRESSÃO — OS {_os_num} — "
                    f"Pallets {_r['pallet_inicio']}–{_r['pallet_fim']} — "
                    f"{_grf_txt_r}"
                )
                _email_body_r = (
                    f"REIMPRESSÃO\n\n"
                    f"OS: {_os_num}\n"
                    f"OP (Lote): {current_data['op']}\n"
                    f"Cliente: {current_data['cliente']}\n"
                    f"Produto: {current_data['produto']}\n"
                    f"Pallets: {_r['pallet_inicio']}–{_r['pallet_fim']} ({_ts})\n"
                    f"Quantidade por pallet: {_r['quantidade']}\n"
                    f"Motivo: {motivo_reimp.strip()}\n"
                    f"Grafana: {_grf_txt_r}\n"
                    f"Data/hora: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n"
                )
                _fname_r = (
                    f"Etiquetas_{current_data['op']}_p{_r['pallet_inicio']}"
                    f"-{_r['pallet_fim']}_{datetime.now().strftime('%Y%m%d')}_reimp.pdf"
                )
                enviar_email_outlook(
                    subject=_email_subj_r,
                    body=_email_body_r,
                    pdf_etiqueta=_pdf_r,
                    filename_etiqueta=_fname_r,
                    pdf_os=st.session_state.get("os_pdf_bytes"),
                    filename_os=f"OS_{_os_num}.pdf",
                )
                st.rerun()
        st.stop()

    # ── Abas de impressão ────────────────────────────────────────────────────────
    st.markdown('<p class="section-header">📦 Configuração de Pallets</p>', unsafe_allow_html=True)

    _next = st.session_state.get("next_pallet_inicio", 1)

    # Inicializa chaves dos widgets na primeira vez OU aplica reset pós-geração
    if st.session_state.pop("_pallet_reset", False) or "pal_tab_prox" not in st.session_state:
        _prox = int(_next)
        st.session_state["pal_tab_prox"]  = _prox
        st.session_state["ini_tab_range"] = _prox
        st.session_state["fim_tab_range"] = _prox + 9

    # Quantidade padrão baseada no cliente
    _cliente_lower = cliente.lower() if cliente else ""
    _qtd_default = next(
        (v for k, v in QTD_PADRAO_CLIENTE.items() if k in _cliente_lower),
        QTD_PADRAO_DEFAULT,
    )

    tab_prox, tab_range, tab_gerenciar = st.tabs([
        "🔖 Próxima Etiqueta", "📋 Range de Pallets", "🗑️ Gerenciar Impressões"
    ])

    # ── Tab: Próxima Etiqueta ──────────────────────────────────────────────────
    with tab_prox:
        col_tp1, col_tp2 = st.columns([2, 1])
        with col_tp1:
            _pallet_prox = st.number_input(
                "Nº do Pallet", min_value=1, step=1, key="pal_tab_prox",
            )
        with col_tp2:
            _qtd_prox = st.number_input(
                "Quantidade", min_value=1, value=_qtd_default, step=1, key="qtd_tab_prox",
            )
        _saldo_prox = st.checkbox(
            "Este pallet é um **saldo** (quantidade parcial)", key="saldo_tab_prox",
            help="Marca o pallet como incompleto — emite aviso na próxima produção desta OS.",
        )
        _gerar_prox = st.button(
            "🏷️ Gerar Etiqueta", type="primary", use_container_width=True,
            key="gerar_tab_prox", disabled=not grafana_pronto,
            help="Aguardando consulta ao Grafana..." if not grafana_pronto else None,
        )

    # ── Tab: Range de Pallets ──────────────────────────────────────────────────
    with tab_range:
        col_tr1, col_tr2, col_tr3 = st.columns(3)
        with col_tr1:
            _ini_range = st.number_input(
                "Pallet Inicial", min_value=1, step=1, key="ini_tab_range",
            )
        with col_tr2:
            _fim_range = st.number_input(
                "Pallet Final", min_value=1, step=1, key="fim_tab_range",
            )
        with col_tr3:
            _qtd_range = st.number_input(
                "Quantidade por Pallet", min_value=1, value=_qtd_default, step=1, key="qtd_tab_range",
            )
        _saldo_range = st.checkbox(
            "Último pallet é um **saldo** (quantidade parcial)", key="saldo_tab_range",
            help="Marca o último pallet do range como incompleto.",
        )
        _gerar_range = st.button(
            "🏷️ Gerar Range", type="primary", use_container_width=True,
            key="gerar_tab_range", disabled=not grafana_pronto,
            help="Aguardando consulta ao Grafana..." if not grafana_pronto else None,
        )

    # ── Tab: Gerenciar Impressões ──────────────────────────────────────────────
    with tab_gerenciar:
        _col_ger_title, _col_ger_dl = st.columns([4, 1])
        _col_ger_title.markdown("Histórico de etiquetas desta OS. Clique **🗑️** para anular uma impressão ativa.")
        _todas_rows = _ler_log_os(os_numero) if os_numero else []
        if not _todas_rows:
            st.info("Nenhuma etiqueta registrada para esta OS.")
        else:
            # Botão de exportação do log desta OS
            _wb_exp = openpyxl.Workbook()
            _ws_exp = _wb_exp.active
            _ws_exp.title = "Log OS"
            _ws_exp.append(LOG_COLUNAS)
            for _er in _todas_rows:
                _ws_exp.append([_er.get(c) for c in LOG_COLUNAS])
            _buf_exp = io.BytesIO()
            _wb_exp.save(_buf_exp)
            _buf_exp.seek(0)
            _col_ger_dl.download_button(
                "⬇️ Exportar",
                data=_buf_exp.getvalue(),
                file_name=f"log_OS_{os_numero}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_log_os",
            )
            _hdr = st.columns([1, 1, 2, 3, 1])
            _hdr[0].markdown("**Pallets**")
            _hdr[1].markdown("**Data**")
            _hdr[2].markdown("**Tipo**")
            _hdr[3].markdown("**Caminhão**")
            st.divider()
            for _i, _row in enumerate(reversed(_todas_rows)):
                _tipo_r = str(_row.get("Tipo", "Normal")).strip()
                _excluida = _tipo_r == "Excluída"
                _ci = st.columns([1, 1, 2, 3, 1])
                _pallets_txt = f"{_row.get('Pallet_Inicio','?')}–{_row.get('Pallet_Fim','?')}"
                _ci[0].write(f"~~{_pallets_txt}~~" if _excluida else _pallets_txt)
                _ci[1].write(str(_row.get("Data", "")))
                if _excluida:
                    _ci[2].write("🗑️ Excluída")
                elif _tipo_r == "Reimpressão":
                    _ci[2].write("🔁 Reimp.")
                else:
                    _ci[2].write("✅ Normal")
                _ci[3].write(str(_row.get("Caminhoes", "")))
                if not _excluida:
                    if _ci[4].button("🗑️", key=f"del_{_i}_{_row.get('Pallet_Inicio')}",
                                      help="Anular esta impressão no log"):
                        excluir_entrada_log(
                            os_numero,
                            int(_row.get("Pallet_Inicio", 0)),
                            int(_row.get("Pallet_Fim", 0)),
                        )
                        st.session_state.pop("saldo_cache", None)
                        st.rerun()
                else:
                    _ci[4].write("")

    # ── Resolve qual tab foi acionada e executa ───────────────────────────────────
    if _gerar_prox:
        pallet_inicio = pallet_fim = int(_pallet_prox)
        quantidade    = int(_qtd_prox)
        ultimo_saldo  = _saldo_prox
        gerar_btn     = True
    elif _gerar_range:
        pallet_inicio = int(_ini_range)
        pallet_fim    = int(_fim_range)
        quantidade    = int(_qtd_range)
        ultimo_saldo  = _saldo_range
        gerar_btn     = True
    else:
        pallet_inicio = pallet_fim = quantidade = 1
        ultimo_saldo  = False
        gerar_btn     = False

    if gerar_btn:
        if pallet_fim < pallet_inicio:
            st.error("❌ O pallet final deve ser maior ou igual ao pallet inicial.")
        else:
            # Detecta sobreposição com pallets já impressos
            _impressos = obter_pallets_impressos_os(os_numero) if os_numero else []
            _overlap = any(
                not (pallet_fim < ini or pallet_inicio > fim)
                for ini, fim in _impressos
            )
            if _overlap:
                st.session_state["reimp_pendente"] = {
                    "pallet_inicio": pallet_inicio,
                    "pallet_fim":    pallet_fim,
                    "quantidade":    quantidade,
                    "ultimo_saldo":  ultimo_saldo,
                    "last_next":     st.session_state.get("next_pallet_inicio", pallet_fim + 1),
                }
                st.rerun()

            with st.spinner("⚙️ Gerando etiquetas (abrindo Excel)..."):
                pdf_output = generate_pdf(
                    current_data, pallet_inicio, pallet_fim,
                    quantidade, pallets_por_caminhao,
                )

            truck_inicio = math.ceil(pallet_inicio / pallets_por_caminhao)
            truck_fim    = math.ceil(pallet_fim    / pallets_por_caminhao)
            trucks_str = (
                f"caminhão {truck_inicio:02d}"
                if truck_inicio == truck_fim
                else f"caminhões {truck_inicio:02d} a {truck_fim:02d}"
            )

            st.session_state["next_pallet_inicio"] = pallet_fim + 1
            st.session_state["_qtd_last"] = quantidade  # para reimprimir saldo

            registrar_log({
                "data":          datetime.now().strftime("%d/%m/%Y"),
                "hora":          datetime.now().strftime("%H:%M:%S"),
                "os_numero":     os_data.get("os_numero", ""),
                "op":            current_data["op"],
                "cliente":       current_data["cliente"],
                "produto":       current_data["produto"],
                "pallet_inicio": pallet_inicio,
                "pallet_fim":    pallet_fim,
                "quantidade":    quantidade,
                "caminhoes":     trucks_str,
                "ultimo_saldo":  ultimo_saldo,
                "tipo":          "Normal",
                "motivo":        "",
            })
            st.session_state.pop("saldo_cache", None)

            if "historico" not in st.session_state:
                st.session_state["historico"] = []
            st.session_state["historico"].append({
                "hora":      datetime.now().strftime("%H:%M:%S"),
                "op":        current_data["op"],
                "pallets":   f"{pallet_inicio}–{pallet_fim}",
                "qtd":       quantidade,
                "caminhoes": trucks_str,
                "pdf":       pdf_output,
                "filename":  (
                    f"Etiquetas_{current_data['op']}_p{pallet_inicio}-{pallet_fim}"
                    f"_{datetime.now().strftime('%Y%m%d')}.pdf"
                ),
            })
            # Sinaliza reset de widgets para o próximo render
            st.session_state["_pallet_reset"] = True

            # Envia email com os PDFs
            _grf = st.session_state.get("grafana_cache")
            if _grf is None:
                _grf_txt = "Não encontrada no Grafana"
            elif _grf.get("em_producao"):
                _grf_txt = f"Em Produção — Recurso: {_grf.get('recurso', '')}"
            else:
                _grf_txt = f"Status: {_grf.get('status', '')} ({_grf.get('recurso', '')})"
            _email_subject = (
                f"OS {os_data.get('os_numero', '')} — "
                f"Pallets {pallet_inicio}–{pallet_fim} — "
                f"{_grf_txt}"
            )
            _email_body = (
                f"OS: {os_data.get('os_numero', '')}\n"
                f"OP (Lote): {current_data['op']}\n"
                f"Cliente: {current_data['cliente']}\n"
                f"Produto: {current_data['produto']}\n"
                f"Pallets impressos: {pallet_inicio}–{pallet_fim} ({trucks_str})\n"
                f"Quantidade por pallet: {quantidade}\n"
                f"Grafana: {_grf_txt}\n"
                f"Data/hora: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n"
            )
            _fname_etiq = (
                f"Etiquetas_{current_data['op']}_p{pallet_inicio}-{pallet_fim}"
                f"_{datetime.now().strftime('%Y%m%d')}.pdf"
            )
            enviar_email_outlook(
                subject=_email_subject,
                body=_email_body,
                pdf_etiqueta=pdf_output,
                filename_etiqueta=_fname_etiq,
                pdf_os=st.session_state.get("os_pdf_bytes"),
                filename_os=f"OS_{os_data.get('os_numero', '')}.pdf",
            )

            st.rerun()

    # ── Download da última geração ────────────────────────────────────────────────
    if historico:
        ultima = historico[-1]
        col_msg, col_dl = st.columns([3, 1])
        with col_msg:
            st.success(f"✅ Última geração: pallets **{ultima['pallets']}** — {ultima['caminhoes']}")
        with col_dl:
            st.download_button(
                label="⬇️ Baixar PDF",
                data=ultima["pdf"],
                file_name=ultima["filename"],
                mime="application/pdf",
                use_container_width=True,
                key="dl_ultima",
            )
