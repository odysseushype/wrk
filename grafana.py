"""Módulo de integração com o Grafana via Selenium.

Abre o dashboard ANDON, autentica e coleta todas as linhas
da tabela retornando-as como lista de dicts.
"""
import time

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# ── Configuração ────────────────────────────────────────────────────────────────
GRAFANA_URL  = "http://localhost:3000/d/adz2ndb/new-dashboard?orgId=1&from=now-1h&to=now&timezone=browser"
GRAFANA_USER = "supervisores"
GRAFANA_PASS = "su1234"


# ── Helpers ─────────────────────────────────────────────────────────────────────

def _norm_os(texto: str) -> str:
    """Remove pontos e espaços do número de OS para comparação."""
    return texto.replace(".", "").strip()


def _criar_driver() -> webdriver.Chrome:
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--log-level=3")
    return webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options,
    )


def _fazer_login(driver: webdriver.Chrome, wait: WebDriverWait) -> None:
    try:
        campo_user = wait.until(EC.presence_of_element_located((By.NAME, "user")))
        campo_user.clear()
        campo_user.send_keys(GRAFANA_USER)
        campo_senha = driver.find_element(By.NAME, "password")
        campo_senha.clear()
        campo_senha.send_keys(GRAFANA_PASS)
        # Botão de submit (tenta seletor mais genérico para compatibilidade)
        btn = driver.find_element(By.CSS_SELECTOR, "button[type='submit'], button[aria-label*='Log in'], [data-testid*='login']")
        btn.click()
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        time.sleep(3)
    except Exception:
        pass  # página já autenticada


def _detectar_colunas(driver: webdriver.Chrome) -> dict:
    """Lê os cabeçalhos da tabela e retorna mapeamento nome→índice (case-insensitive)."""
    hdrs = driver.find_elements(By.CSS_SELECTOR, '[role="columnheader"]')
    return {h.text.strip().upper(): i for i, h in enumerate(hdrs)}


def _coletar_linhas(driver: webdriver.Chrome, col_map: dict, scroll_passos: int = 25) -> list[dict]:
    """Percorre a tabela com scroll e retorna todas as linhas únicas."""
    # Índices dinâmicos baseados nos cabeçalhos reais
    idx_os      = col_map.get("OS", 2)
    idx_status  = col_map.get("STATUS", 7)
    idx_recurso = col_map.get("RECURSO", 5)
    idx_codigo  = col_map.get("CODIGO", 0)
    max_col     = max(idx_os, idx_status, idx_recurso, idx_codigo)

    vistas: set = set()
    dados: list[dict] = []

    # Elemento scrollável: o grid ou o body da página
    try:
        scroll_el = driver.find_element(By.CSS_SELECTOR, '[role="grid"]')
    except Exception:
        scroll_el = None

    for _ in range(scroll_passos):
        rows = driver.find_elements(By.CSS_SELECTOR, '[role="row"]')
        for row in rows:
            cells = row.find_elements(By.CSS_SELECTOR, '[role="gridcell"]')
            if len(cells) <= max_col:
                continue

            os_raw  = cells[idx_os].text.strip()
            os_norm = _norm_os(os_raw)
            status  = cells[idx_status].text.strip()
            recurso = cells[idx_recurso].text.strip()
            codigo  = cells[idx_codigo].text.strip() if len(cells) > idx_codigo else ""

            chave = (os_norm, recurso)
            if os_norm and chave not in vistas:
                vistas.add(chave)
                dados.append({
                    "os_norm":     os_norm,
                    "os_raw":      os_raw,
                    "status":      status,
                    "recurso":     recurso,
                    "codigo":      codigo,
                    "em_producao": "PRODU" in status.upper(),
                })

        # Scroll
        if scroll_el:
            driver.execute_script("arguments[0].scrollTop += 300", scroll_el)
        else:
            driver.execute_script("window.scrollBy(0, 300)")
        time.sleep(0.8)

    return dados


# ── API pública ─────────────────────────────────────────────────────────────────

def buscar_dados_grafana(scroll_passos: int = 25, timeout: int = 20) -> list[dict]:
    """Abre o Grafana, autentica e retorna todas as linhas da tabela.

    Cada item da lista contém:
        os_norm, os_raw, status, recurso, codigo, em_producao
    """
    driver = _criar_driver()
    wait = WebDriverWait(driver, timeout)
    try:
        driver.get(GRAFANA_URL)
        _fazer_login(driver, wait)
        wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, '[role="row"]')))
        time.sleep(2)
        col_map = _detectar_colunas(driver)
        return _coletar_linhas(driver, col_map, scroll_passos)
    finally:
        driver.quit()


def verificar_os_grafana(os_numero: str) -> dict | None:
    """Verifica se a OS está no Grafana e retorna seu status.

    Retorna dict com 'status', 'recurso', 'em_producao'
    ou None se não encontrada / erro de conexão.
    """
    os_norm = _norm_os(str(os_numero))
    try:
        dados = buscar_dados_grafana()
    except Exception:
        return None
    for row in dados:
        if row["os_norm"] == os_norm:
            return {
                "status":      row["status"],
                "recurso":     row["recurso"],
                "em_producao": row["em_producao"],
            }
    return None
