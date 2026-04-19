# v360_open_sync_full.py
import sys
import os
import configparser
import time
import functools
import subprocess
import threading
from pathlib import Path
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

import re
import pandas as pd

# ===== Montagem de URL =====
from urllib.parse import urlencode, urlparse, parse_qs, urlunparse


# =========================
# AUTO-INSTALL DO CHROMIUM
# =========================
def _find_chromium_executable() -> bool:
    """Retorna True se o Chromium do Playwright já está instalado."""
    import glob
    # Diretório padrão do Playwright (Windows)
    browsers_base = os.environ.get(
        "PLAYWRIGHT_BROWSERS_PATH",
        os.path.join(os.path.expanduser("~"), "AppData", "Local", "ms-playwright")
    )
    pattern = os.path.join(browsers_base, "chromium-*", "chrome-win", "chrome.exe")
    return len(glob.glob(pattern)) > 0


def _run_playwright_install_with_progress(status_callback=None):
    """
    Instala o Chromium via subprocess em thread separada.
    Chama status_callback(text) com atualizações de progresso.
    Retorna True se sucesso, False se falhou.
    """
    def _cb(msg):
        if status_callback:
            status_callback(msg)
        else:
            print(msg)

    result = {"success": False}

    try:
        # Determina o executável correto do playwright
        if getattr(sys, "frozen", False):
            internal_python = os.path.join(os.path.dirname(sys.executable), "_internal", "python.exe")
            if os.path.exists(internal_python):
                cmd = [internal_python, "-m", "playwright", "install", "chromium"]
            else:
                try:
                    from playwright._impl._driver import compute_driver_executable
                    driver_exe = compute_driver_executable()
                    if isinstance(driver_exe, tuple):
                        cmd = list(driver_exe) + ["install", "chromium"]
                    else:
                        cmd = [str(driver_exe), "install", "chromium"]
                except Exception:
                    cmd = ["python.exe", "-m", "playwright", "install", "chromium"]
        else:
            cmd = [sys.executable, "-m", "playwright", "install", "chromium"]

        _cb(f"Executando: {' '.join(cmd)}")

        env = os.environ.copy()
        if getattr(sys, "frozen", False):
            browsers_path = os.path.join(
                os.path.dirname(sys.executable), "_internal", "playwright", "driver", "package", ".local-browsers"
            )
            env["PLAYWRIGHT_BROWSERS_PATH"] = browsers_path

        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            env=env,
            creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0,
        )

        for line in proc.stdout:
            line = line.strip()
            if line:
                _cb(line[:120])

        proc.wait()
        result["success"] = proc.returncode == 0
    except Exception as e:
        result["success"] = False
        _cb(f"Erro na instalação: {e}")

    return result["success"]


def ensure_chromium_installed():
    """
    Verifica se o Chromium está instalado. Se não estiver, instala automaticamente
    com uma janela de progresso. Encerra o programa se a instalação falhar.
    """
    if _find_chromium_executable():
        return  # já instalado, segue normalmente

    print(">>> Chromium não encontrado. Iniciando instalação automática...")
    success = _run_playwright_install_with_progress()

    if not success:
        print("!!! Falha ao instalar Chromium. Execute manualmente: python -m playwright install chromium")
        raise SystemExit(1)

    print(">>> Chromium instalado com sucesso!")


# =========================
# PYINSTALLER HELPER
# =========================
def resource_path(relative_path: str, writable: bool = False) -> str:
    """
    Resolve caminho de recursos para PyInstaller (frozen) e dev normal.

    - writable=False: retorna caminho dentro do bundle (_MEIPASS) quando frozen,
      ou relativo ao script em dev. Ideal para arquivos somente-leitura empacotados.
    - writable=True: sempre retorna caminho relativo ao diretório do executável
      (não ao _MEIPASS). Ideal para arquivos que o runtime precisa modificar
      (ex.: auth_state.json, fornecedores.xlsx, config.ini).
    """
    if writable or not getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
        return os.path.join(base, relative_path)
    return os.path.join(sys._MEIPASS, relative_path)


# =========================
# CARREGAMENTO DE CONFIG
# =========================
def load_config():
    """
    Lê config.ini e atualiza as variáveis globais de configuração.
    Se config.ini não existir, mantém os valores padrão definidos abaixo.
    """
    global URL, URL2, HEADLESS, LOGIN_WAIT_TIME_MS, NETWORK_TIMEOUT_MS
    global AUTH_STATE, AUTH_STATE2, USER_AGENT
    global CAPEX_THRESHOLD, SORT_FIELD, SORT_DIRECTION, CURRENT_USER

    cfg_path = resource_path("config.ini", writable=True)
    if not os.path.exists(cfg_path):
        return  # usa defaults definidos nas variáveis globais abaixo

    cfg = configparser.RawConfigParser()  # Use RawConfigParser to avoid interpolation errors with % in URLs
    cfg.read(cfg_path, encoding="utf-8")

    try:
        if cfg.has_option("GERAL", "headless"):
            HEADLESS = cfg.getboolean("GERAL", "headless")
    except ValueError as e:
        print(f"⚠️ config.ini: valor inválido para [GERAL] headless: {e}. Usando default.")
    try:
        if cfg.has_option("GERAL", "login_wait_mins"):
            LOGIN_WAIT_TIME_MS = int(cfg.getfloat("GERAL", "login_wait_mins") * 60_000)
    except ValueError as e:
        print(f"⚠️ config.ini: valor inválido para [GERAL] login_wait_mins: {e}. Usando default.")
    try:
        if cfg.has_option("GERAL", "network_timeout_mins"):
            NETWORK_TIMEOUT_MS = int(cfg.getfloat("GERAL", "network_timeout_mins") * 60_000)
    except ValueError as e:
        print(f"⚠️ config.ini: valor inválido para [GERAL] network_timeout_mins: {e}. Usando default.")

    if cfg.has_option("URLS", "url_v360"):
        URL = cfg.get("URLS", "url_v360")
    if cfg.has_option("URLS", "url_sap"):
        URL2 = cfg.get("URLS", "url_sap")

    if cfg.has_option("ARQUIVOS", "auth_state_file"):
        AUTH_STATE = Path(resource_path(cfg.get("ARQUIVOS", "auth_state_file"), writable=True))
    if cfg.has_option("ARQUIVOS", "auth_state2_file"):
        AUTH_STATE2 = Path(resource_path(cfg.get("ARQUIVOS", "auth_state2_file"), writable=True))

    try:
        if cfg.has_option("AVANCADO", "capex_threshold"):
            CAPEX_THRESHOLD = cfg.getfloat("AVANCADO", "capex_threshold")
    except ValueError as e:
        print(f"⚠️ config.ini: valor inválido para [AVANCADO] capex_threshold: {e}. Usando default.")
    if cfg.has_option("AVANCADO", "current_user"):
        CURRENT_USER = cfg.get("AVANCADO", "current_user")
    if cfg.has_option("AVANCADO", "sort_field"):
        SORT_FIELD = cfg.get("AVANCADO", "sort_field")
    if cfg.has_option("AVANCADO", "sort_direction"):
        SORT_DIRECTION = cfg.get("AVANCADO", "sort_direction")
    if cfg.has_option("AVANCADO", "user_agent"):
        USER_AGENT = cfg.get("AVANCADO", "user_agent")


def build_virtual360_url(
    base_url: str,
    business_units: list[str],
    sort_field: str = "net_due_date",
    sort_direction: str = "dsc",
) -> str:
    """
    Recebe a URL base e substitui os filtros filters[business_unit][]
    pela lista informada (business_units). Adiciona/atualiza o parâmetro de ordenação
    filters[sort] no formato "<campo> <direção>" (ex.: "net_due_date asc").

    Retorna a nova URL corretamente encodada.
    """
    if business_units is None:
        raise ValueError("business_units não pode ser None. Use lista vazia para remover o filtro de empresa.")

    # 1) Normalizar & HTML-encoded
    safe_url = (
        base_url
        .replace("&amp;amp;", "&")
        .replace("&amp;", "&")
    )

    # 2) Parsear URL e querystring
    parsed = urlparse(safe_url)
    qs = parse_qs(parsed.query, keep_blank_values=True)

    # 3) Atualizar business units
    qs.pop("filters[business_unit][]", None)
    if business_units:
        qs["filters[business_unit][]"] = business_units

    # 4) Atualizar ordenação: filters[sort] = "<campo> <direção>"
    sort_value = f"{sort_field} {sort_direction}".strip()
    qs["filters[sort]"] = [sort_value]

    # 5) Reconstruir querystring
    new_query = urlencode(qs, doseq=True, safe="[]:+")
    new_parsed = parsed._replace(query=new_query)
    return urlunparse(new_parsed)


# =========================
# CONFIGURAÇÕES (defaults)
# =========================
# ⚠️  Replace the placeholder values below with your actual system URLs and user ID.
#     These defaults are overridden by config.ini if present.
URL = (
    "https://yourcompany.virtual360.io/nf/tax_documents"
    "?current_user=YOUR_USER_ID"
    "&filters[assignedable_name][]=SampleCo+-+Finance"
    "&filters[filters_not][cf_installment_scenario_indicator]=1"
    "&filters[filters_not][process_instance_tags][]=Cen%C3%A1rio+de+Fundo+Fixo"
    "&filters[filters_not][process_instance_tags][]=Cen%C3%A1rio+com+Adiantamento"
    "&filters[filters_not][process_instance_tags][]=Cen%C3%A1rio+com+Reten%C3%A7%C3%A3o"
)

URL2 = (
    "https://fiori.sap.yourcompany.com/sap/bc/ui2/flp/FioriLaunchpad.html#ZSupplier-ZmanageLineItems"
)

HEADLESS = False  # deixe False para ver o navegador; True para headless
AUTH_STATE = Path(resource_path("auth_state.json", writable=True))
AUTH_STATE2 = Path(resource_path("auth_state2.json", writable=True))
LOGIN_WAIT_TIME_MS = 120_000       # tempo para você fazer login na primeira vez (2 min)
NETWORK_TIMEOUT_MS = 180_000       # timeout para operações de rede críticas (3 min)
CAPEX_THRESHOLD = 0.9              # limiar para classificação CAPEX
CURRENT_USER = "YOUR_USER_ID"
SORT_FIELD = "net_due_date"
SORT_DIRECTION = "dsc"
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/120.0.0.0 Safari/537.36"
)

# Carrega config.ini sobre os defaults (se existir)
load_config()

def _check_required_file(path: str, label: str):
    if not os.path.exists(path):
        print(f"!!! Arquivo obrigatório não encontrado: {path}")
        raise FileNotFoundError(f"Arquivo '{label}' não encontrado em: {path}")

_check_required_file(resource_path("base_empresas.xlsx"), "base_empresas.xlsx")
_check_required_file(resource_path("fornecedores.xlsx", writable=True), "fornecedores.xlsx")

df = pd.read_excel(resource_path("base_empresas.xlsx"), sheet_name="Plan1", engine="openpyxl")

fornecedores_table = pd.read_excel(resource_path("fornecedores.xlsx", writable=True), sheet_name="Sheet1", engine="openpyxl")

# Aviso sobre linhas com FORNECEDOR = NaN (dados malformados no Excel)
_nan_forn = fornecedores_table["FORNECEDOR"].isna().sum()
if _nan_forn > 0:
    print(f"⚠️ fornecedores.xlsx contém {_nan_forn} linha(s) sem FORNECEDOR. Serão ignoradas nas buscas.")


# =========================
# RETRY DECORATOR
# =========================
def with_retry(max_attempts: int = 3, delay_ms: int = 2000):
    """
    Decorator que re-executa a função em caso de exceção, com delay fixo entre tentativas.
    Útil para funções críticas sujeitas a erros de rede ou timeout.

    Parâmetros:
      - max_attempts: número máximo de tentativas (padrão 3)
      - delay_ms: espera em milissegundos entre tentativas (padrão 2000ms)
    """
    def decorator(func):
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            last_exc = None
            for attempt in range(1, max_attempts + 1):
                try:
                    return func(*args, **kwargs)
                except Exception as exc:
                    last_exc = exc
                    if attempt < max_attempts:
                        print(f"⚠️ [{func.__name__}] Tentativa {attempt}/{max_attempts} falhou: {exc}. Aguardando {delay_ms}ms...")
                        time.sleep(delay_ms / 1000.0)
                    else:
                        print(f"⚠️ [{func.__name__}] Todas as {max_attempts} tentativas falharam. Último erro: {exc}")
            raise last_exc
        return wrapper
    return decorator


# =========================
# HELPERS
# =========================
def smart_wait(page, selector: str, timeout_ms: int = 30_000):
    """
    Substituto inteligente para wait_for_timeout + verificação de seletor.
    Usa wait_for_selector em vez de sleep cego, tornando a automação mais resiliente.

    Parâmetros:
      - page: instância da Page do Playwright
      - selector: seletor CSS ou XPath a aguardar
      - timeout_ms: timeout máximo em ms (padrão 30s)
    """
    page.wait_for_selector(selector, timeout=timeout_ms)


def is_probably_login_page(page) -> bool:
    """Heurística simples para detectar tela de login."""
    url = (page.url or "").lower()
    print(f">>> URL atual: {url}")
    if any(x in url for x in ("login", "sign_in", "signin", "authenticate")):
        return True
    try:
        if page.locator("input[type='password']").first.is_visible(timeout=1500):
            return True
    except Exception as e:
        print(f"⚠️ Verificação de login page falhou (ignorado): {e}")
    return False

def wait_table_render(page, container_selector="#table_list", table_selector="table#tax_document-list", timeout_ms=120_000):
    """Espera o widget ficar loaded e a tabela estar no DOM."""
    page.wait_for_selector(f"{container_selector}.loaded", timeout=timeout_ms)
    page.wait_for_selector(f"{table_selector} thead th, {table_selector} tbody tr", timeout=timeout_ms)

def read_all_th(page, table_selector="table#tax_document-list"):
    """(Opcional) Lê todos os <th> do cabeçalho da tabela."""
    ths = page.query_selector_all(f"{table_selector} td")
    headers = []
    for th in ths:
        txt = (th.inner_text() or "").strip()
        if txt:
            headers.append(txt)
    return headers


def read_table_to_pandas(page, table_selector="table#tax_document-list"):
    import pandas as pd

    # headers
    page.wait_for_selector(f"{table_selector} thead th", timeout=60_000)
    ths = page.query_selector_all(f"{table_selector} thead th")
    headers = [(th.inner_text() or "").strip() for th in ths]
    headers = [h for h in headers if h]  # remove vazios

    # rows
    trs = page.query_selector_all(f"{table_selector} tbody tr")
    rows = []
    for tr in trs:
        tds = tr.query_selector_all("td")
        # Alinha removendo as 2 primeiras (checkbox/ações), se necessário
        offset = max(0, len(tds) - len(headers))
        cells = tds[offset:offset+len(headers)]
        row = [ (td.inner_text() or "").strip() for td in cells ]
        rows.append(row)

    df_result = pd.DataFrame(rows, columns=headers)
    return df_result


def read_accounting_table(page, tbody_id: str) -> pd.DataFrame:
    """
    Lê uma tabela de lançamento contábil SAP UI5 pelo ID do tbody e retorna DataFrame.
    Elimina duplicação de código entre blocos de CAPEX por percentual e CAPEX por PEP.

    Parâmetros:
      - page: instância da Page do Playwright
      - tbody_id: atributo id do elemento tbody a ser lido
    """
    # espera o tbody existir
    page.wait_for_selector(f"tbody#{tbody_id}", timeout=6000)
    print(f">>> Tabela de itens encontrada. Lendo dados...")

    rows = page.locator(f"tbody#{tbody_id} tr")
    print(f">>> Número de linhas na tabela de itens: {rows.count()}")

    data = []
    for i in range(rows.count()):
        row = rows.nth(i)
        cells = row.locator("td")
        row_values = []
        for j in range(cells.count()):
            txt = cells.nth(j).inner_text().strip()
            row_values.append(txt)
        data.append(row_values)

    df_result = pd.DataFrame(data)
    return df_result


def get_df_values(df_src: pd.DataFrame, rows_size):
    """
    Lê:
      - linha 1, coluna 4 (1-based) => iloc[0, 3]  -> Supplier
      - linha 1, coluna 3 (1-based) => iloc[0, 2]  -> CompanyCode
    Ajuste aqui se seu dataframe tiver outra estrutura.
    """
    supplier = str(df_src.iloc[rows_size, 3]).strip()   # row 1 col 4
    company  = str(df_src.iloc[rows_size, 2]).strip()   # row 1 col 3
    record  = str(df_src.iloc[rows_size, 4]).strip()   # row 1 col 4
    date_exp = str(df_src.iloc[rows_size, 1]).strip()   # row 1 col 1
    id = str(df_src.iloc[rows_size, 0]).strip()
    return supplier, company, record, date_exp, id


def get_house_bank_capex(company_value):
    row = df[df["EMPRESA"] == company_value]
    if row.empty:
        return None
    return row["CAPEX"].iloc[0]   # pode ser NaN


def get_house_bank(company_value):
    row = df[df["EMPRESA"] == company_value]
    if row.empty:
        return None
    return row["BANCO"].iloc[0]   # pode ser NaN


def get_method_payment(supplier_value):
    row = fornecedores_table[fornecedores_table["FORNECEDOR"] == supplier_value]
    if row.empty:
        return 'ND'
    return row["DEMAIS"].iloc[0]   # pode ser NaN

def get_method_payment_itau(supplier_value):
    row = fornecedores_table[fornecedores_table["FORNECEDOR"] == supplier_value]
    if row.empty:
        return 'ND'
    return row["ITAU"].iloc[0]   # pode ser NaN


def sapui5_fill_input(page, input_id_suffix: str, value: str, timeout_ms: int = 30_000):
    """
    Preenche um input SAPUI5 com id terminado em `input_id_suffix`.
    Ex.: input_id_suffix="Supplier-inner" ou "CompanyCode-inner"
    """
    # Seleciona pelo final do ID (estável mesmo que o prefixo varie)
    selector = f"input[id$='{input_id_suffix}']"
    page.wait_for_selector(selector, timeout=timeout_ms)

    el = page.locator(selector).first

    # Clica, limpa e digita
    el.click()
    # Limpa o campo: select-all + backspace garante limpar sapMInput
    el.press("Control+A")
    el.press("Backspace")
    # Digita o valor
    el.type(value, delay=50)

    # Muitos inputs SAPUI5 precisam confirmar com Enter/Tab para aplicar token/valor
    el.press("Enter")
    page.wait_for_timeout(250)  # pequena pausa para binding

def click_go_button(page, timeout_ms: int = 30_000):
    """
    Clica no botão 'Iniciar' do SmartFilterBar.
    Usamos o content-id para subir ao <button> ancestral.
    """
    content_id_suffix = "SmartFilterBar-btnGo-content"
    content_selector = f"[id$='{content_id_suffix}']"
    page.wait_for_selector(content_selector, timeout=timeout_ms)

    content_el = page.locator(content_selector).first
    try:
        content_el.locator("xpath=ancestor::button[1]").click()
    except Exception:
        page.get_by_role("button", name=re.compile(r"^Iniciar$", re.I)).click()


def append_supplier_bank_key_pandas(
    excel_path: str,
    sheet_name: str,
    supplier_value: str,
    chave_banco: str,
    flag1: str,
    flag2: str
):
    # Colunas desejadas
    cols = ["FORNECEDOR", "NOME", "BANCO", "DEMAIS", "ITAU"]

    # Lê ou cria DF
    if os.path.exists(excel_path):
        try:
            edit_fornecedores = pd.read_excel(excel_path, sheet_name=sheet_name, engine="openpyxl", dtype=str)
        except ValueError:
            # Aba não existe → cria df vazio
            edit_fornecedores = pd.DataFrame(columns=cols)
    else:
        edit_fornecedores = pd.DataFrame(columns=cols)

    # Garante colunas
    for c in cols:
        if c not in edit_fornecedores.columns:
            edit_fornecedores[c] = ""

    # Linha a anexar
    new_row = {
        "FORNECEDOR": str(supplier_value).strip(),
        "NOME": "",
        "BANCO": str(chave_banco).strip(),
        "DEMAIS": str(flag1).strip(),
        "ITAU": str(flag2).strip(),
    }

    # Append
    edit_fornecedores = pd.concat([edit_fornecedores, pd.DataFrame([new_row])], ignore_index=True)

    # Salva de volta (substitui a aba Sheet1 preservando as demais abas)
    with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a" if os.path.exists(excel_path) else "w", if_sheet_exists="replace") as writer:
        edit_fornecedores.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"✅ Gravado (pandas): fornecedor={supplier_value}, chave_banco={chave_banco}, flag=T em '{excel_path}' → '{sheet_name}'.")


def wait_ui5_idle(page, timeout=5000):
    """
    Espera os busy indicators do UI5 sumirem.
    """
    try:
        page.wait_for_selector(
            ".sapUiLocalBusyIndicator, .sapUiBusy",
            state="detached",
            timeout=timeout
        )
    except Exception:
        # Se não houver busy, seguimos em frente.
        pass

cache_banco = {}

# @with_retry removido desta função pois ela tem page.go_back() no finally.
# Com retry, cada tentativa falhada executaria go_back(), navegando múltiplos níveis de volta.
def coletar_e_salvar_chave_banco(
    page,
    supplier_value,
    excel_path=None,
    sheet_name="Sheet1",
    action_text=None
):
    """
    Fluxo:
      1) Clica no SmartLink do fornecedor
      2) Espera o popover abrir e clica na ação (padrão: supplier_value)
      3) Espera navegação/idle
      4) Espera o tbody da tabela de dados bancários
      5) Se "Nenhum item disponível" → retorna ""
      6) Senão, pega a 1ª célula (chave do banco), reduz para 3 chars e grava no Excel com flags:
           - '341' → flag1='T', flag2='D'
           - 'BR_' → flag1='X', flag2='X'
           - outro → flag1='T', flag2='T'
      7) Retorna a chave reduzida
      8) Dá go_back() no finally (apenas uma vez)
    """
    if excel_path is None:
        excel_path = resource_path("fornecedores.xlsx", writable=True)

    chave3 = ""

    try:
        print(f">>> Iniciando coleta para fornecedor '{supplier_value}'...")
        page.wait_for_timeout(1500)
        supplier_text = str(supplier_value).strip()

        # 1) SmartLink do fornecedor
        print(f">>> Coletando chave bancária para fornecedor '{supplier_text}'...")

        # Caso NÃO tenha supplier_value, vamos coletar o número diretamente da linha 0
        if supplier_text == "":
            print(">>> Nenhum fornecedor informado — coletando do SmartLink da linha 0...")

            page.wait_for_selector(
                "td[data-sap-ui-colid*='ColumnSupplier'] a.sapUiCompSmartLink",
                timeout=60000
            )

            supplier_text = page.locator(
                "td[data-sap-ui-colid*='ColumnSupplier'] a.sapUiCompSmartLink"
            ).first.inner_text().strip()

            print(f">>> Fornecedor detectado automaticamente: {supplier_text}")

        print(f">>> Continuando processamento para fornecedor {supplier_text}...")

        page.locator('a.sapMLnk.sapUiCompSmartLink', has_text=supplier_text).first.click()

        page.wait_for_timeout(1000)

        # 2) Popover
        popover = page.locator(
            ".sapMPopover:visible, "
            ".sapUiMdcLinkPopover:visible, "
            ".sapUiCompSmartLinkPopover:visible"
        ).first

        popover.wait_for(timeout=15000)

        # 3) Ação do popover (padrão: próprio supplier_value)
        if action_text is None:
            action_text = supplier_text
        popover.get_by_text(str(action_text), exact=False).first.click()

        # 4) Aguardar navegação/hash OU network idle + busy sumir
        try:
            page.wait_for_function("() => location.href.includes('C_SupplierFs')", timeout=30000)
        except Exception:
            page.wait_for_load_state("networkidle", timeout=30000)

        wait_ui5_idle(page, timeout=30000)

        # 5) ID do TBODY correto (Supplierbankdetails)
        tbody_id = (
            "mdm.cmd.supplier.ops1::sap.suite.ui.generic.template.ObjectPage.view.Details::"
            "C_SupplierFs--to_Supplierbankdetails::com.sap.vocabularies.UI.v1.LineItem::responsiveTable-tblBody"
        )

        # Espera o TBODY existir
        page.wait_for_selector(f'tbody[id="{tbody_id}"]', timeout=15000)

        # Checa "No data"
        no_data = page.locator(f'tbody[id="{tbody_id}"] td.sapMListTblCellNoData')
        if no_data.count() > 0:
            print("Nenhum item disponível — tabela vazia.")
            return ""

        # Linhas com dados reais
        data_rows = page.locator(
            f'tbody[id="{tbody_id}"] tr:has(td:not(.sapMListTblCellNoData))'
        )
        if data_rows.count() == 0:
            print("Tabela sem linhas reais — return ''.")
            cache_banco[supplier_value] = ""
            return ""

        # 6) Pega a 1ª célula da 1ª linha (Chave do banco)
        first_row = data_rows.first
        first_cell = first_row.locator("td.sapMListTblCell").nth(0)

        if first_cell.locator(".sapMText").count() > 0:
            chave_banco = first_cell.locator(".sapMText").first.inner_text().strip()
        else:
            chave_banco = first_cell.inner_text().strip()

        if not chave_banco:
            print("Chave vazia — return ''.")
            cache_banco[supplier_value] = ""  # cacheia como vazio para evitar futuras tentativas
            return ""

        chave3 = chave_banco[:3]

        # Flags conforme regra (ver fornecedores.xlsx para referência)
        if chave3 == "341":
            flag1, flag2 = "T", "T"
        elif chave3 == "BR_":
            flag1, flag2 = "X", "X"
        else:
            flag1, flag2 = "T", "D"

        # 7) Gravar no Excel
        append_supplier_bank_key_pandas(
            excel_path=excel_path,
            sheet_name=sheet_name,
            supplier_value=supplier_value,
            chave_banco=chave3,
            flag1=flag1,
            flag2=flag2
        )

        return chave3

    except Exception as e:
        print(f"⚠️ Erro em coletar_e_salvar_chave_banco: {e}")

    finally:
        # Garante apenas UM go_back() independente de sucesso ou falha
        try:
            page.go_back()
            page.wait_for_timeout(1000)
        except Exception as e:
            print(f"⚠️ Erro ao voltar página após coleta de chave banco: {e}")


def run_fill_and_go(page, df_tables: pd.DataFrame):
    id_sucesso = 0
    id_ja_processado = 0
    id_naoprocessado = 0
    id_erro = 0
    try:
        # Aguarda o SmartFilterBar (qualquer input)
        page.wait_for_selector("input.sapMInputBaseInner", timeout=60_000)
    except PlaywrightTimeoutError:
        print("!!! Inputs do SmartFilterBar não apareceram a tempo.")
        return

    print((len(df_tables)))

    # ID do tbody da tabela de lançamento contábil
    TBODY_ACCTG_ID = "application-AccountingDocument-manage-component---singleGLDocumentDisplay--lineItemTable-tblBody"

    for x in range(len(df_tables)):

        supplier_value = None
        company_value = None
        record_value = None
        date_exp_value = None
        id_value = None
        supplier_value, company_value, record_value, date_exp_value, id_value = get_df_values(df_tables, x)

        boleto = False
        supplier_value = supplier_value.lstrip("0")
        record_value = record_value.lstrip("0")

        if record_value == "":
            print(f">>> ({x+1}/{len(df_tables)}) Lançamento ID {id_value} da empresa {company_value} ignorado por ausência de número de lançamento.")
            id_naoprocessado += 1
            continue

        try:

            page.wait_for_timeout(1000)
            # Preenche Supplier
            if supplier_value == 0 or supplier_value == "0":
                supplier_value = ""

            sapui5_fill_input(
                page,
                input_id_suffix="fin.ap.lineitems.display.SmartFilterBar-filterItemControl_BASIC-Supplier-inner",
                value=supplier_value
            )

            # Preenche CompanyCode
            sapui5_fill_input(
                page,
                input_id_suffix="fin.ap.lineitems.display.SmartFilterBar-filterItemControl_BASIC-CompanyCode-inner",
                value=company_value
            )

            sapui5_fill_input(
                page,
                input_id_suffix="fin.ap.lineitems.display.SmartFilterBar-filterItemControlfin.ap.lineitems.display.AccountingDocumentGroup-AccountingDocument-inner",
                value=record_value
            )

            # Clica em 'Iniciar'
            click_go_button(page)

            page.wait_for_timeout(1000)  # pausa curta

            cell_selector = "[data-sap-ui-colid*='fin.ap.lineitems.display.ColumnDocumentItemText'][id*='-row0-']"

            cell_selector_boleto = "[data-sap-ui-colid='application-ZSupplier-ZmanageLineItems-component---fin.ap.lineitems.display.s1View--fin.ap.lineitems.display.SmartTableItems-ZZ_ESRRE'][id*='-row0-']"

            page.wait_for_selector(f"td{cell_selector}")
            page.wait_for_selector(f"td{cell_selector_boleto}")

            first_text = page.locator(f"td{cell_selector} span.sapMText").first.inner_text().strip()

            first_text_boleto = page.locator(f"td{cell_selector_boleto} span.sapMText").first.inner_text().strip()

            if first_text_boleto == "":
                print(f">>> ({x+1}/{len(df_tables)}) Usando Fornecedor='{supplier_value}' | Empresa='{company_value}' | Lançamento='{record_value}' | Data de Vencimento='{date_exp_value}' | ID='{id_value}' lançamento não encontrado.")
                id_naoprocessado += 1
                continue
            else:
                if first_text_boleto != "0":
                    boleto = True

            left = first_text.split('|', 1)[0].replace(' ', '')

            if left == id_value:
                print(f">>> ({x+1}/{len(df_tables)}) Usando Fornecedor='{supplier_value}' | Empresa='{company_value}' | Lançamento='{record_value}' | Data de Vencimento='{date_exp_value}' | ID='{id_value}' já processado anteriormente.")
                id_ja_processado += 1
                continue


            if boleto:
                print(f">>> ({x+1}/{len(df_tables)}) Usando Fornecedor='{supplier_value}' | Empresa='{company_value}' | Lançamento='{record_value}' | Data de Vencimento='{date_exp_value}' | ID='{id_value}' em processamento... (Boleto identificado no SAP)")
                id_sucesso += 1
            else:
                print(f">>> ({x+1}/{len(df_tables)}) Usando Fornecedor='{supplier_value}' | Empresa='{company_value}' | Lançamento='{record_value}' | ID='{id_value}' em processamento...")
                id_sucesso += 1

            capex = False

            # Companies C002/C003/C004: CAPEX when WBS Element share > threshold (default 90%)
            if company_value == "C002" or company_value == "C003" or company_value == "C004":
                try:
                    try:
                        page.get_by_role("link", name=record_value).click()
                        page.wait_for_timeout(1000)
                        page.get_by_role("link", name="Administrar lançamento contáb.").click()

                        page.wait_for_timeout(1000)
                    except Exception as e:
                        print(f">>> Erro ao determinar se é CAPEX: {e}")
                        id_erro += 1
                        continue

                    try:
                        print(">>> Tentando expandir tabela de itens para lançamento contábil...")
                        page.click('div.sapMGrowingListTriggerText', timeout=2000)
                    except Exception as e:
                        print(f">>> Nenhum botão de expandir encontrado ou tabela já expandida")

                    print(">>> Verificando tabela de itens para lançamento contábil...")
                    print(f">>> Tabela de itens encontrada para lançamento {record_value}. Lendo dados...")
                    df_acctg = read_accounting_table(page, TBODY_ACCTG_ID)

                    print(">>> Tabela lida para DataFrame:")
                    print(df_acctg)

                    # Remover últimos 3 caracteres (ex: ' BRL')
                    df_acctg[4] = df_acctg[4].str[:-3]
                    df_acctg[5] = df_acctg[5].str[:-3]

                    # Converter vírgula para ponto e transformar em float
                    df_acctg[4] = df_acctg[4].str.replace('.', '', regex=False).str.replace(',', '.', regex=False).astype(float)
                    df_acctg[5] = df_acctg[5].str.replace('.', '', regex=False).str.replace(',', '.', regex=False).astype(float)

                    sum_pep = df_acctg.loc[df_acctg[7].astype(str).str.strip() != "", 4].sum()

                    # Pegar o valor de referência (Accounts Payable) para calcular proporção CAPEX
                    try:
                        valor_ref = df_acctg.loc[df_acctg[2] == "40100001 (Accounts Payable)", 5].iloc[0]
                    except Exception as e:
                        print(f"⚠️ Conta '40100001 (Accounts Payable)' não encontrada, tentando fallback: {e}")
                        try:
                            valor_ref = df_acctg.loc[df_acctg[2] == "40100007 (Travel Payable)", 5].iloc[0]
                        except Exception as e2:
                            print(f"⚠️ Conta '40100007 (Travel Payable)' não encontrada, usando '40500001 (Intercompany Payable)': {e2}")
                            try:
                                valor_ref = df_acctg.loc[df_acctg[2] == "40500001 (Intercompany Payable)", 5].iloc[0]
                            except Exception as e3:
                                print(f"⚠️ Nenhuma conta de referência encontrada para cálculo CAPEX: {e3}")
                                page.go_back()
                                id_erro += 1
                                continue

                    import math as _math
                    if valor_ref != 0 and not (isinstance(valor_ref, float) and _math.isnan(valor_ref)):
                        resultado = sum_pep / valor_ref
                    else:
                        resultado = 0
                        print("⚠️ valor_ref é zero ou NaN — resultado CAPEX definido como 0")

                    print("sum_pep =", sum_pep)
                    print("valor referência =", valor_ref)
                    print("resultado =", resultado)

                    if resultado >= CAPEX_THRESHOLD:
                        capex = True
                        print(">>> Resultado >= 0.9, pagamento CAPEX")
                    else:
                        capex = False
                        print(">>> Resultado < 0.9, pagamento NÃO é CAPEX")
                    page.go_back()
                except Exception as e:
                    print(f">>> Erro ao determinar se é CAPEX: {e}")
                    page.go_back()
                    page.wait_for_timeout(2200)
                    id_erro += 1
                    continue

            # Company C001: CAPEX when a specific WBS Element code is present
            if company_value == "C001":
                try:
                    page.get_by_role("link", name=record_value).click()
                    page.wait_for_timeout(1000)
                    page.get_by_role("link", name="Administrar lançamento contáb.").click()

                    page.wait_for_timeout(1000)

                    try:
                        print(">>> Tentando expandir tabela de itens para lançamento contábil...")
                        page.click('div.sapMGrowingListTriggerText', timeout=2000)
                    except Exception as e:
                        print(f">>> Nenhum botão de expandir encontrado ou tabela já expandida: {e}")

                    print(">>> Verificando tabela de itens para lançamento contábil...")
                    df_acctg = read_accounting_table(page, TBODY_ACCTG_ID)

                    # Captura apenas os primeiros 11 caracteres da coluna 7 (WBS Element code)
                    df_acctg[7] = df_acctg[7].str[0:11]

                    for value in df_acctg[7]:
                        print(value)

                    # Replace CPAC001E001 with your company's actual CAPEX WBS Element prefix
                    capex = (df_acctg[7] == "CPAC001E001").any()
                    print(">>> Verificando CAPEX WBS Element for company C001")
                    print(">>> Capex:", capex)
                    page.go_back()
                except Exception as e:
                    print(f">>> Erro ao determinar se é CAPEX: {e}")
                    page.go_back()
                    page.wait_for_timeout(2200)
                    id_erro += 1
                    continue


            if capex == True:
                house_bank_value = get_house_bank_capex(company_value)
            else:
                house_bank_value = get_house_bank(company_value)

            if house_bank_value is None or (isinstance(house_bank_value, float) and pd.isna(house_bank_value)):
                print(f"⚠️ house_bank sem valor para empresa '{company_value}' — usando string vazia.")
                house_bank_value = ""

            # Inicializa variáveis de pagamento para evitar NameError
            payment_method = "ND"
            payment_method_itau = "ND"

            if boleto:
                pass
            else:
                if house_bank_value[0:3] == "ITA":
                    payment_method_itau = get_method_payment_itau(supplier_value)

                    if payment_method_itau == "ND":
                        if supplier_value in cache_banco:
                            print("chave banco para ITAÚ já coletada anteriormente, usando cache")
                            chave3 = cache_banco.get(supplier_value)
                            if chave3 == "341":
                                payment_method_itau = "T"   # TED
                            elif chave3 == "BR_":
                                payment_method_itau = "X"   # PIX
                            elif chave3 == "":
                                payment_method_itau = "ND"  # não tem dado bancário
                            else:
                                payment_method_itau = "D"   # fallback

                        else:

                            print("coletar chave banco específico para ITAÚ")

                            chave3 = coletar_e_salvar_chave_banco(page, supplier_value)
                            cache_banco[supplier_value] = chave3

                            if chave3 == "341":
                                payment_method_itau = "T"   # TED
                            elif chave3 == "BR_":
                                payment_method_itau = "X"   # PIX
                            elif chave3 == "":
                                payment_method_itau = "ND"  # não tem dado bancário
                            else:
                                payment_method_itau = "D"   # fallback


                else:
                    payment_method = get_method_payment(supplier_value)
                    if payment_method == "ND":
                        if supplier_value in cache_banco:
                            print("chave banco já coletada anteriormente, usando cache")
                            chave3 = cache_banco.get(supplier_value)
                            if chave3 == "341":
                                payment_method = "T"   # TED
                            elif chave3 == "BR_":
                                payment_method = "X"   # PIX
                            elif chave3 == "":
                                payment_method = "ND"  # não tem dado bancário
                            else:
                                payment_method = "T"   # fallback


                        else:
                            print("coletar chave banco para outros bancos")
                            chave3 = coletar_e_salvar_chave_banco(page, supplier_value)
                            if chave3 == "341":
                                payment_method = "T"   # TED
                            elif chave3 == "BR_":
                                payment_method = "X"   # PIX
                            elif chave3 == "":
                                payment_method = "ND"  # não tem dado bancário
                            else:
                                payment_method = "T"   # fallback


            page.wait_for_timeout(1200)
                            # 2) Selecionar a linha 0
            row_sel_cell = page.locator(
                'div.sapUiTableRowSelectionCell[role="gridcell"][aria-colindex="1"]'
                '#application-ZSupplier-ZmanageLineItems-component---fin\\.ap\\.lineitems\\.display\\.s1View--fin\\.ap\\.lineitems\\.display\\.TableItems-rowsel0'
            )
            cell = row_sel_cell.first
            cell.scroll_into_view_if_needed()
            cell.wait_for(state='visible', timeout=10000)
            cell.focus()

            # Seleção via Barra de espaço
            cell.press(' ')
            page.wait_for_timeout(250)
            # Clicar no botão "Processar partidas individuais"
            process_btn = page.get_by_role('button', name=re.compile(r'processar partidas individuais', re.I))
            process_bdi = page.locator(
                '#application-ZSupplier-ZmanageLineItems-component---fin\\.ap\\.lineitems\\.display\\.s1View--fin\\.ap\\.lineitems\\.display\\.ChangeButton-BDI-content'
            )

            if process_btn.count():
                process_btn.scroll_into_view_if_needed()
                process_btn.click()
            else:
                button_from_bdi = process_bdi.locator('xpath=ancestor-or-self::button[1]')
                if button_from_bdi.count():
                    button_from_bdi.scroll_into_view_if_needed()
                    button_from_bdi.click()
                else:
                    process_bdi.scroll_into_view_if_needed()
                    process_bdi.click()


            page.wait_for_timeout(250)
            date_input = page.locator('input.sapMInputBaseInner[id$="DatePickerChangeDocumentsBaselineDate-inner"]')
            if not date_input.count():
                date_input = page.locator(
                    'input.sapMInputBaseInner[aria-roledescription="Entrada de data"][aria-labelledby$="baselineDate"]'
                )

            date_input.first.wait_for(state='visible', timeout=10000)
            date_input = date_input.first
            date_input.click()
            page.wait_for_timeout(250)
            date_input.press('Control+A')
            page.wait_for_timeout(250)
            date_input.press('Delete')
            date_input.type(date_exp_value.replace('/', '.'))

            page.wait_for_timeout(250)
            locator = page.locator(
                'input.sapMInputBaseInner[id$="InputChangeDocumentsDays1-inner"], '
                'input.sapMInputBaseInner[aria-labelledby*="AriaLabelDays1"], '
                'input.sapMInputBaseInner[aria-labelledby*="conditions"]'
            ).first

            locator.wait_for(state='visible', timeout=10000)

            locator.click()
            locator.press('Control+A')
            locator.press('Delete')
            locator.type('0', delay=15)


            print("abrir seletor")
            page.locator('div.sapMSlt[id*="SelectChangeDocumentsPaymentMethod"]').click()

            if boleto:
                page.get_by_role("option", name="BR - P (P - Boleto a Pagar)").click()
            else:
                if house_bank_value[0:3] == "ITA":
                    if payment_method_itau == "D":
                        print("é transferência TED")
                        page.get_by_role("option", name="BR - D (Transfêrencia TED (Pagamento))").click()

                    elif payment_method_itau == "X":
                        print("é PIX")
                        page.get_by_role("option", name="BR - X (PAG. PIX C/ Chave)").click()

                    elif payment_method_itau == "ND":
                        print("método de pagamento específico para ITAÚ não encontrado, deixando vazio")

                        page.wait_for_timeout(300)
                        page.keyboard.press("Home")
                        page.keyboard.press("Enter")

                    else:
                        print("é transferência padrão para ITAÚ")
                        page.get_by_role("option", name="BR - T (TED/CREDITO EM CONTA - ITAÚ)").click()
                else:
                    print("procurando método de pagamento específico para outros bancos")

                    if payment_method == "X":
                        print("é PIX")
                        page.get_by_role("option", name="BR - X (PAG. PIX C/ Chave)").click()
                    elif payment_method == "ND":
                        print("método de pagamento específico para outros bancos não encontrado, deixando vazio")

                        page.wait_for_timeout(300)
                        page.keyboard.press("Home")
                        page.keyboard.press("Enter")

                    else:
                        print("é transferência padrão para outros bancos")
                        page.get_by_role("option", name="BR - T (TED/CREDITO EM CONTA - ITAÚ)").click()


            if pd.isna(house_bank_value):
                house_bank_value = ""

            page.wait_for_timeout(250)
            house_bank = page.locator('input.sapMInputBaseInner[id$="InputChangeHouseBank-inner"], '
                                    'input.sapMInputBaseInner[aria-labelledby$="houseBank"]')
            house_bank.first.wait_for(state='visible', timeout=10000)
            hb = house_bank.first
            hb.click()
            hb.press('Control+A')
            page.wait_for_timeout(250)
            hb.press('Delete')
            page.wait_for_timeout(250)
            hb.type(house_bank_value, delay=15)


            page.wait_for_timeout(250)
            digits = ''.join(ch for ch in date_exp_value if ch.isdigit())
            assignment_suffix = digits[:4]  # ddMM
            assignment_value = f"REM{assignment_suffix}"


            assignment = page.locator('input.sapMInputBaseInner[id$="InputChangeDocumentsAssignment-inner"], '
                                        'input.sapMInputBaseInner[aria-labelledby$="assignment"]')
            assignment.first.wait_for(state='visible', timeout=10000)
            asg = assignment.first
            asg.click()
            page.wait_for_timeout(250)
            asg.press('Control+A')
            page.wait_for_timeout(250)
            asg.press('Delete')
            page.wait_for_timeout(250)
            asg.type(assignment_value, delay=15)
            page.wait_for_timeout(250)

            textarea = page.locator('textarea[id$="TextAreaChangeDocumentsText-inner"]').first
            value = textarea.input_value()

            new_value = f'{id_value} | {value}'
            new_value = new_value[:50]  # limita a 50 caracteres
            textarea.click()
            page.wait_for_timeout(250)
            textarea.press('Control+A')
            page.wait_for_timeout(250)
            textarea.press('Delete')
            page.wait_for_timeout(250)
            textarea.type(new_value, delay=15)
            page.wait_for_timeout(250)

            page.click("//bdi[normalize-space()='OK']/ancestor::button[1]")

            page.wait_for_timeout(1000)  # pausa curta

        except Exception as e:
            print(f"!!! Erro ao processar Fornecedor='{supplier_value}' | Empresa='{company_value}': {e}")
            id_erro += 1
            pass

    return id_sucesso, id_ja_processado, id_naoprocessado, id_erro

def coletar_tabelas_paginadas(page):
    import pandas as pd
    dfs = []

    while True:
        # 1. Espera a tabela carregar
        wait_table_render(page)

        # 2. Lê a tabela atual
        df_page = read_table_to_pandas(page)
        dfs.append(df_page)
        print(f">>> Página capturada com {len(df_page)} linhas.")

        # 3. Procura o botão "Próxima"

        next_btn = page.locator("a.page-link[rel='next']").first

        # Se não existe no DOM → acabou mesmo
        if not next_btn or next_btn.count() == 0:
            print(">>> Botão 'Próxima' não está no DOM. Fim da paginação.")
            break

        # Garante que está visível na tela
        try:
            next_btn.scroll_into_view_if_needed()
        except Exception as e:
            print(f"⚠️ Não foi possível rolar até o botão 'Próxima': {e}")

        try:
            next_btn.click(force=True)
        except Exception as e:
            print(">>> Não consegui clicar no botão 'Próxima':", e)
            break

        # Espera a tabela atualizar
        wait_table_render(page)


    # Junta tudo
    df_final = pd.concat(dfs, ignore_index=True)
    print(f">>> Total final coletado: {len(df_final)} linhas.")
    return df_final


# =========================
# RECUPERAR ACESSO COM AUTH_STATE2
# =========================

def try_saml_login(page):
    try:
        saml_link = page.locator("a.saml-link")
        if saml_link.is_visible(timeout=3000):
            print(">>> Tentando login SAML com Azure (auth_state2)")
            saml_link.click()

            page.wait_for_url(
                lambda url: "virtual360.io" in url and "/users/sign_in" not in url,
                timeout=60_000,
            )
            return True
    except Exception:
        pass
    return False


# =========================
# FLUXO PRINCIPAL (APENAS CHROME DO PLAYWRIGHT + AUTH_STATE)
# =========================
def v360(url_v360: str):
    pw = sync_playwright().start()
    try:
        print(">>> Iniciando Chromium (Playwright)")
        browser = pw.chromium.launch(headless=HEADLESS, args=["--start-maximized"])

        # Se auth_state.json EXISTE -> usa direto, sem esperar login
        if AUTH_STATE.exists():
            tables_df = None
            print(f">>> auth_state.json encontrado: {AUTH_STATE.resolve()}")
            context = browser.new_context(
                viewport={"width": 1920, "height": 1080},
                ignore_https_errors=True,
                user_agent=USER_AGENT,
                storage_state=str(AUTH_STATE),  # reutiliza sessão existente
            )
            page = context.new_page()
            try:
                print(">>> Acessando URL com sessão salva…")
                page.goto(url_v360, wait_until="domcontentloaded", timeout=NETWORK_TIMEOUT_MS)

                if is_probably_login_page(page):
                    print("!!! Sessão do v360 expirada.")

                    # Remove APENAS o estado do v360
                    AUTH_STATE.unlink(missing_ok=True)

                    # Se temos auth_state2 (Azure), tentamos SAML
                    if AUTH_STATE2.exists():
                        print(">>> auth_state2 encontrado. Tentando login SAML automático.")

                        if try_saml_login(page):
                            print(">>> Login SAML bem-sucedido. Continuando…")

                            context.storage_state(path=str(AUTH_STATE))

                            page.goto(url_v360, wait_until="domcontentloaded")
                            return read_table_to_pandas(page)

                        else:
                            print("!!! Falhou login SAML. Azure pode ter expirado.")

                    # Se chegou aqui → SSO não funcionou
                    print("!!! Necessário login manual.")
                    context.close()
                    browser.close()
                    return v360(url_v360)



                # Aguarda a tabela (carregamento assíncrono do widget)
                print(">>> Aguardando widget/tabela…")
                wait_table_render(page)

                tables_df = read_table_to_pandas(page)
                print(">>> Tabela lida para DataFrame:")
                print(tables_df)

                # Refresh stored session with any updated cookies from this run
                context.storage_state(path=str(AUTH_STATE))

                print(">>> Página aberta com sessão reutilizada.")
            except PlaywrightTimeoutError:
                print("!!! Timeout ao carregar a página com a sessão salva. A sessão pode ter expirado.")
                print(">>> Dica: apague o auth_state.json e rode novamente para gravar um novo.")
            finally:
                try:
                    context.close()
                except Exception:
                    pass
                try:
                    browser.close()
                except Exception:
                    pass
                print(">>> Finalizado (com auth_state existente).")
            return tables_df  # encerra aqui

        # Se auth_state.json NÃO existe -> fluxo de login manual para gravar
        print(">>> auth_state.json NÃO encontrado. Vamos criar um novo após login manual.")
        context = browser.new_context(
            viewport={"width": 1920, "height": 1080},
            ignore_https_errors=True,
            user_agent=USER_AGENT,
        )
        page = context.new_page()
        try:
            print(">>> Acessando URL (pré-login)…")
            page.goto(url_v360, wait_until="domcontentloaded", timeout=NETWORK_TIMEOUT_MS)

            if is_probably_login_page(page):
                print(f">>> Faça o login agora. Aguardando {LOGIN_WAIT_TIME_MS//1000} segundos…")
                page.wait_for_timeout(LOGIN_WAIT_TIME_MS)

            if is_probably_login_page(page):
                print("!!! Ainda parece ser tela de login. Aumente LOGIN_WAIT_TIME_MS se precisar.")
            else:
                print(">>> Login concluído. Salvando sessão…")
                context.storage_state(path=str(AUTH_STATE))
                print(f">>> Sessão salva em: {AUTH_STATE.resolve()}")

                # Reabre com storage_state para navegação "limpa"
                context.close()
                context = browser.new_context(
                    viewport={"width": 1920, "height": 1080},
                    ignore_https_errors=True,
                    user_agent=USER_AGENT,
                    storage_state=str(AUTH_STATE),
                )
                page = context.new_page()
                print(">>> Reabrindo URL com sessão salva…")
                page.goto(url_v360, wait_until="domcontentloaded", timeout=NETWORK_TIMEOUT_MS)

                print(">>> Aguardando widget/tabela…")
                wait_table_render(page)
                tables_df = read_table_to_pandas(page)
                context.close()
                return tables_df

        except PlaywrightTimeoutError:
            print("!!! Tempo esgotado ao carregar a página. Verifique rede/autenticação.")
        finally:
            try:
                context.close()
            except Exception:
                pass
            try:
                browser.close()
            except Exception:
                pass
            print(">>> Finalizado (primeiro login).")
    finally:
        pw.stop()


def sap(tabela):
    counters = (0, 0, 0, 0)  # sucesso, ja_processado, naoprocessado, erro
    pw = sync_playwright().start()
    try:
        print(">>> Iniciando Chromium (Playwright)")
        browser = pw.chromium.launch(headless=HEADLESS, args=["--start-maximized"])

        # Se auth_state.json EXISTE -> usa direto, sem esperar login
        if AUTH_STATE2.exists():
            print(f">>> auth_state.json2 encontrado: {AUTH_STATE2.resolve()}")
            context = browser.new_context(
                viewport={"width": 1920, "height": 1080},
                ignore_https_errors=True,
                user_agent=USER_AGENT,
                storage_state=str(AUTH_STATE2),  # reutiliza sessão existente
            )
            page = context.new_page()
            try:
                print(">>> Acessando URL com sessão salva…")
                page.goto(URL2, wait_until="domcontentloaded", timeout=NETWORK_TIMEOUT_MS)

                if is_probably_login_page(page):
                    print("!!! Sessão expirada. Deletando auth_state2.json e solicitando novo login.")
                    AUTH_STATE2.unlink(missing_ok=True)
                    context.close()
                    browser.close()
                    return sap(tabela)

                id_sucesso, id_ja_processado, id_naoprocessado, id_erro = run_fill_and_go(page, tabela)
                counters = (id_sucesso, id_ja_processado, id_naoprocessado, id_erro)

                print(f">>> Processamento concluído. Sucesso: {id_sucesso} | Já processados: {id_ja_processado} | Não processados: {id_naoprocessado} | Erros: {id_erro}")

                # Refresh stored session with any updated cookies from this run
                context.storage_state(path=str(AUTH_STATE2))

                page.wait_for_timeout(500)
            except PlaywrightTimeoutError:
                print("!!! Timeout ao carregar a página com a sessão salva. A sessão pode ter expirado.")
                print(">>> Dica: apague o auth_state2.json e rode novamente para gravar um novo.")
            finally:
                try:
                    context.close()
                except Exception:
                    pass
                try:
                    browser.close()
                except Exception:
                    pass
                print(">>> Finalizado (com auth_state existente).")
            return counters  # encerra aqui

        # Se auth_state.json NÃO existe -> fluxo de login manual para gravar
        print(">>> auth_state.json NÃO encontrado. Vamos criar um novo após login manual.")
        context = browser.new_context(
            viewport={"width": 1920, "height": 1080},
            ignore_https_errors=True,
            user_agent=USER_AGENT,
        )
        page = context.new_page()
        try:
            print(">>> Acessando URL (pré-login)…")
            page.goto(URL2, wait_until="domcontentloaded", timeout=NETWORK_TIMEOUT_MS)


            # Dê tempo para os redirecionamentos iniciais:
            page.wait_for_timeout(5000)  # 5 segundos


            if is_probably_login_page(page):
                print(f">>> Faça o login agora. Aguardando {LOGIN_WAIT_TIME_MS//1000} segundos…")
                page.wait_for_timeout(LOGIN_WAIT_TIME_MS)

            if is_probably_login_page(page):
                print("!!! Ainda parece ser tela de login. Aumente LOGIN_WAIT_TIME_MS se necessar.")
            else:
                print(">>> Login concluído. Salvando sessão…")
                context.storage_state(path=str(AUTH_STATE2))
                print(f">>> Sessão salva em: {AUTH_STATE2.resolve()}")

                # Reabre com storage_state para navegação "limpa"
                context.close()
                context = browser.new_context(
                    viewport={"width": 1920, "height": 1080},
                    ignore_https_errors=True,
                    user_agent=USER_AGENT,
                    storage_state=str(AUTH_STATE2),
                )
                page = context.new_page()
                print(">>> Reabrindo URL com sessão salva…")
                page.goto(URL2, wait_until="domcontentloaded", timeout=NETWORK_TIMEOUT_MS)

                id_sucesso, id_ja_processado, id_naoprocessado, id_erro = run_fill_and_go(page, tabela)
                counters = (id_sucesso, id_ja_processado, id_naoprocessado, id_erro)
                print(f">>> Processamento concluído. Sucesso: {id_sucesso} | Já processados: {id_ja_processado} | Não processados: {id_naoprocessado} | Erros: {id_erro}")
                page.wait_for_timeout(3000)

        except PlaywrightTimeoutError:
            print("!!! Tempo esgotado ao carregar a página. Verifique rede/autenticação.")
        finally:
            try:
                context.close()
            except Exception:
                pass
            try:
                browser.close()
            except Exception:
                pass
            print(">>> Finalizado (primeiro login).")
    finally:
        pw.stop()
    return counters
