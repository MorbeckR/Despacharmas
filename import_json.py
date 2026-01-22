import json
import time
import traceback
import os
import logging
from pathlib import Path
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.keys import Keys


# Configurações
URL = "https://servicos.pf.gov.br/sisgcorp-cliente-web-externo/#/"
EXCEL_PATH = "dados.xlsx"
SELECTORS_PATH = "selectors.json"
HEADLESS = False
SCREENSHOT_DIR = "screenshots"
TIMEOUT = 15

OUTPUT_COLUMNS = ["D", "E", "F", "G", "H"]
STATUS_COLUMN = "I"

# Logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

os.makedirs(SCREENSHOT_DIR, exist_ok=True)

# ---------- Validações ----------
def validar_arquivos_existem():
    """Valida se os arquivos necessários existem."""
    arquivos = [EXCEL_PATH, SELECTORS_PATH]
    for arquivo in arquivos:
        if not Path(arquivo).exists():
            raise FileNotFoundError(f"Arquivo não encontrado: {arquivo}")
    logger.info("Arquivos validados com sucesso")

# ---------- Helpers ----------
def iniciar_driver(headless=False):
    """Inicia o driver do Chrome com tratamento de erro."""
    try:
        options = webdriver.ChromeOptions()
        if headless:
            options.add_argument("--headless=new")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--disable-blink-features=AutomationControlled")
        
        driver = webdriver.Chrome(
            service=Service(ChromeDriverManager().install()), 
            options=options
        )
        driver.set_page_load_timeout(TIMEOUT * 2)
        driver.maximize_window()
        logger.info("Driver iniciado com sucesso")
        return driver
    except Exception as e:
        logger.error(f"Erro ao iniciar driver: {e}")
        raise

def load_selectors(path):
    """Carrega seletores do JSON com validação."""
    try:
        with open(path, "r", encoding="utf-8") as f:
            selectors = json.load(f)
        logger.info("Seletores carregados com sucesso")
        return selectors
    except json.JSONDecodeError as e:
        logger.error(f"Erro ao decodificar JSON: {e}")
        raise
    except Exception as e:
        logger.error(f"Erro ao carregar seletores: {e}")
        raise

def get_by(by_str):
    """Retorna o tipo de localizador Selenium."""
    mapping = {
        "id": By.ID,
        "css": By.CSS_SELECTOR,
        "xpath": By.XPATH,
        "name": By.NAME
    }
    return mapping.get(by_str.lower(), By.CSS_SELECTOR)

def find_with_wait(driver, selector, timeout=TIMEOUT):
    """Encontra elemento com espera explícita."""
    by = get_by(selector["by"])
    value = selector["value"]
    wait = WebDriverWait(driver, timeout)
    try:
        return wait.until(EC.visibility_of_element_located((by, value)))
    except Exception:
        return wait.until(EC.presence_of_element_located((by, value)))

def safe_click(driver, selector, timeout=TIMEOUT):
    """Clica em um elemento com segurança."""
    elem = find_with_wait(driver, selector, timeout)
    driver.execute_script("arguments[0].scrollIntoView(true);", elem)
    time.sleep(0.2)
    elem.click()
    return elem

def safe_get_text(driver, selector, timeout=TIMEOUT):
    """Obtém texto de um elemento com segurança."""
    elem = find_with_wait(driver, selector, timeout)
    return elem.text.strip()

def validar_credenciais(usuario, senha):
    """Valida se as credenciais estão presentes."""
    if not usuario or not senha:
        logger.warning("Credenciais vazias detectadas")
        return False
    return True

def inserir_campo(driver, selector, valor):
    """Insere valor em um campo de forma reutilizável."""
    field = find_with_wait(driver, selector)
    field.clear()
    field.send_keys(str(valor))

def confirmar_campo(driver, confirm_selector):
    """Confirma campo ou usa Enter."""
    if confirm_selector:
        safe_click(driver, confirm_selector)
    else:
        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ENTER)

def fazer_login(driver, selectors, usuario, senha):
    """Realiza o login no sistema - simplificado."""
    try:
        # Login do usuário
        username_sel = selectors["login_page"]["username"]
        username_confirm_sel = selectors["login_page"].get("username_confirm")
        inserir_campo(driver, username_sel, usuario)
        confirmar_campo(driver, username_confirm_sel)
        time.sleep(1)

        # Login da senha
        password_sel = selectors["login_page"]["password"]
        password_confirm_sel = selectors["login_page"].get("password_confirm")
        inserir_campo(driver, password_sel, senha)
        confirmar_campo(driver, password_confirm_sel)
        time.sleep(2)
        
        logger.info("Login realizado com sucesso")
    except Exception as e:
        logger.error(f"Erro durante login: {e}")
        raise

def executar_sequencia_cliques(driver, clicks_sequence):
    """Executa uma sequência de cliques."""
    for i, click_sel in enumerate(clicks_sequence):
        try:
            safe_click(driver, click_sel)
            time.sleep(0.8)
        except Exception as e:
            logger.warning(f"Erro no clique {i+1}: {e}")
            raise

def capturar_textos(driver, texts_selectors):
    """Captura textos da página."""
    captured = []
    for i, t_sel in enumerate(texts_selectors):
        try:
            txt = safe_get_text(driver, t_sel, timeout=20)
            captured.append(txt)
        except Exception as e:
            logger.warning(f"Erro ao capturar texto {i+1}: {e}")
            captured.append("")
    return captured

def fazer_logout(driver, logout_sequence):
    """Realiza logout do sistema."""
    if not logout_sequence:
        logger.warning("Nenhuma sequência de logout definida")
        return
        
    for i, l_sel in enumerate(logout_sequence):
        try:
            safe_click(driver, l_sel)
            time.sleep(0.6)
        except Exception as e:
            logger.warning(f"Erro no logout {i+1}: {e}")

def salvar_dados_na_planilha(ws, row, captured_texts):
    """Salva os textos capturados na planilha."""
    if len(OUTPUT_COLUMNS) < len(captured_texts):
        raise ValueError("OUTPUT_COLUMNS não tem colunas suficientes")
    
    for i, val in enumerate(captured_texts):
        col = OUTPUT_COLUMNS[i]
        ws[f"{col}{row}"] = val

def tirar_screenshot_erro(driver, row):
    """Tira screenshot de erro."""
    ts = int(time.time())
    screenshot_path = os.path.join(SCREENSHOT_DIR, f"erro_row_{row}_{ts}.png")
    try:
        driver.save_screenshot(screenshot_path)
        logger.info(f"Screenshot salvo: {screenshot_path}")
    except Exception as e:
        logger.error(f"Erro ao salvar screenshot: {e}")

def processar_linha(driver, ws, row, usuario, senha, selectors):
    """Processa uma única linha da planilha."""
    if not validar_credenciais(usuario, senha):
        ws[f"{STATUS_COLUMN}{row}"] = "Credenciais faltando"
        return

    try:
        driver.get(URL)
        time.sleep(1)

        fazer_login(driver, selectors, usuario, senha)
        executar_sequencia_cliques(driver, selectors["post_login"]["clicks_sequence"])
        captured = capturar_textos(driver, selectors["post_login"]["texts_to_capture"])
        salvar_dados_na_planilha(ws, row, captured)
        
        logout_seq = selectors.get("post_login", {}).get("logout_sequence", [])
        fazer_logout(driver, logout_seq)

        ws[f"{STATUS_COLUMN}{row}"] = "OK"
        logger.info(f"Linha {row} processada com sucesso")

    except Exception as e:
        tirar_screenshot_erro(driver, row)
        ws[f"{STATUS_COLUMN}{row}"] = f"Erro: {str(e)[:200]}"
        logger.error(f"Erro na linha {row}: {e}")
        traceback.print_exc()

def processar_planilha(caminho_xlsx, selectors_path):
    """Processa a planilha Excel."""
    selectors = load_selectors(selectors_path)
    wb = load_workbook(caminho_xlsx)
    ws = wb.active

    driver = None
    try:
        driver = iniciar_driver(headless=HEADLESS)

        for row in range(2, ws.max_row + 1):
            usuario = ws[f"B{row}"].value
            senha = ws[f"C{row}"].value
            processar_linha(driver, ws, row, usuario, senha, selectors)

    finally:
        if driver:
            driver.quit()
        wb.save(caminho_xlsx)
        wb.close()
        logger.info("Planilha salva e conexão encerrada")

def main():
    """Função principal."""
    try:
        validar_arquivos_existem()
        processar_planilha(EXCEL_PATH, SELECTORS_PATH)
        logger.info("Processamento concluído com sucesso!")
    except Exception as e:
        logger.error(f"Erro fatal: {e}")
        raise

if __name__ == "__main__":
    main()