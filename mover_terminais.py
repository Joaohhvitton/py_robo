"""
Automação TEM - Mover Terminais para "Rollout: 27.04"
Lê os seriais do arquivo "Lista de Seriais.xlsx" e move cada terminal
para a pasta "Rollout: 27.04" via Advanced Search no TEM.
"""

import time
import logging
import openpyxl
from pathlib import Path
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from webdriver_manager.chrome import ChromeDriverManager

# ── Configuração ────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).parent
EXCEL_FILE = BASE_DIR / "Lista de Seriais.xlsx"
TEM_URL = (
    "https://redeflex.tem-lar.ingenico.com/emgui/mvc/vue/deviceManagement"
    "?currentEstate=f3b865b%3A19dba557c9a%3A-617c%3A0A760008"
)
TEM_URL_AUTOMACAO = (
    "https://redeflex.tem-lar.ingenico.com/emgui/mvc/vue/deviceManagement"
    "?currentEstate=cf14801%3A186cd00c1d6%3A3dd7%3A0A760004"
)
TARGET_ESTATE_NAME = "Rollout: 27.04"
WAIT_TIMEOUT = 30          # segundos para aguardar elementos
SCREENSHOTS_DIR = BASE_DIR / "screenshots_erros"

# ── Credenciais de acesso ────────────────────────────────────────────────────────
TEM_LOGIN = "apiprod"
TEM_SENHA = "TesteProd#2026"

# ── Logging ─────────────────────────────────────────────────────────────────────
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
log_file = BASE_DIR / f"log_{timestamp}.txt"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(log_file, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)


# ── Helpers ──────────────────────────────────────────────────────────────────────

def tirar_screenshot(driver: webdriver.Chrome, nome: str):
    SCREENSHOTS_DIR.mkdir(exist_ok=True)
    caminho = SCREENSHOTS_DIR / f"{nome}_{timestamp}.png"
    driver.save_screenshot(str(caminho))
    log.info(f"Screenshot salvo: {caminho.name}")


def aguardar_elemento(driver, wait: WebDriverWait, xpaths: list[str], descricao: str):
    """Tenta cada xpath da lista e retorna o primeiro elemento encontrado."""
    erros = []
    for xpath in xpaths:
        try:
            el = wait.until(EC.presence_of_element_located((By.XPATH, xpath)))
            return el
        except Exception as e:
            erros.append(f"  xpath={xpath!r} => {e}")
    raise RuntimeError(
        f"Não foi possível localizar '{descricao}'.\nTentativas:\n" + "\n".join(erros)
    )


def clicar_elemento(driver, wait: WebDriverWait, xpaths: list[str], descricao: str):
    """Tenta clicar no primeiro elemento encontrado entre os xpaths fornecidos.
    Se o clique normal for interceptado, tenta via JavaScript como fallback."""
    erros = []
    for xpath in xpaths:
        try:
            el = wait.until(EC.element_to_be_clickable((By.XPATH, xpath)))
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
            time.sleep(0.1)
            try:
                el.click()
            except Exception:
                # Fallback: clique via JavaScript quando interceptado por overlay
                driver.execute_script("arguments[0].click();", el)
            return el
        except Exception as e:
            erros.append(f"  xpath={xpath!r} => {e}")
    raise RuntimeError(
        f"Não foi possível clicar em '{descricao}'.\nTentativas:\n" + "\n".join(erros)
    )


def aguardar_sem_overlay(driver: webdriver.Chrome, timeout: int = 15):
    seletores = [
        (By.CSS_SELECTOR, ".v-overlay--active"),
        (By.CSS_SELECTOR, ".loading-overlay"),
        (By.XPATH, "//*[contains(@class,'spinner') and not(contains(@style,'display: none'))]"),
    ]
    fim = time.time() + timeout
    while time.time() < fim:
        ativos = False
        for by, sel in seletores:
            try:
                els = driver.find_elements(by, sel)
                if any(el.is_displayed() for el in els):
                    ativos = True
                    break
            except Exception:
                pass
        if not ativos:
            break
        time.sleep(0.2)
    time.sleep(0.3)


# ── Funções de fluxo ─────────────────────────────────────────────────────────────

def fazer_login(driver: webdriver.Chrome, wait: WebDriverWait):
    """Preenche usuário, senha e clica no botão de login."""
    log.info("Realizando login automático...")

    # O XPath fornecido aponta para o container div do Vuetify.
    # O input real fica dentro desse container — buscamos o input filho.
    container_login = wait.until(
        EC.presence_of_element_located(
            (By.XPATH, '//*[@id="content"]/div/div/form/div[1]/div/div[1]')
        )
    )
    try:
        campo_login = container_login.find_element(By.TAG_NAME, "input")
    except Exception:
        campo_login = container_login

    driver.execute_script("arguments[0].scrollIntoView(true);", campo_login)
    campo_login.click()
    campo_login.clear()
    campo_login.send_keys(TEM_LOGIN)
    time.sleep(0.3)

    campo_senha = wait.until(
        EC.presence_of_element_located((By.XPATH, '//*[@id="password"]'))
    )
    campo_senha.click()
    campo_senha.clear()
    campo_senha.send_keys(TEM_SENHA)
    time.sleep(0.3)

    clicar_elemento(driver, wait, ['//*[@id="emLogin"]'], "botão Login")

    # Aguarda o botão/formulário de login desaparecer — indica redirect bem-sucedido.
    # Não esperamos por "ADVANCED SEARCH" aqui pois a página pós-login pode ser outra.
    log.info("Aguardando redirecionamento após login...")
    WebDriverWait(driver, 30).until(
        EC.invisibility_of_element_located((By.XPATH, '//*[@id="emLogin"]'))
    )
    log.info("Login realizado com sucesso.")


def clicar_device_management(driver: webdriver.Chrome, wait: WebDriverWait):
    """Clica no item Device Management no menu lateral após o login."""
    log.info("Acessando Device Management...")
    clicar_elemento(driver, wait, [
        '//*[@id="sidebar"]/aside/div[1]/div[3]/div/div[2]/div[2]/div/div[2]/a/div',
        "//a[contains(@href,'deviceManagement')]//div",
        "//*[@id='sidebar']//*[contains(normalize-space(text()),'Device')]",
    ], "Device Management no sidebar")
    # Aguarda a aba Search aparecer, confirmando que a página carregou
    WebDriverWait(driver, 30).until(
        EC.presence_of_element_located((By.XPATH, '//*[@id="dms-tab-search"]'))
    )
    log.info("Device Management carregado.")


def clicar_aba_search(driver: webdriver.Chrome, wait: WebDriverWait):
    clicar_elemento(driver, wait, [
        '//*[@id="dms-tab-search"]/span/span',
        '//*[@id="dms-tab-search"]',
        "//button[.//span[contains(text(),'SEARCH')]]",
        "//*[@role='tab'][contains(normalize-space(.),'SEARCH')]",
    ], "aba SEARCH")
    time.sleep(0.3)


def preencher_serial_e_aplicar(driver: webdriver.Chrome, wait: WebDriverWait, serial: str):
    XPATH_LINHA_TABELA = '//*[@id="dms-search-general"]/div[1]/table/tbody/tr'

    # Campo Signature — o XPath aponta para um container div; o input fica dentro dele
    container_sig = aguardar_elemento(driver, wait, [
        '//*[@id="dms-search-signature"]',
        "//div[contains(@class,'v-field') or contains(@class,'v-input')]"
        "[.//label[contains(text(),'Signature')]]",
        "//label[contains(text(),'Signature')]/ancestor::div[contains(@class,'v-input')]",
    ], "campo Signature")

    try:
        sig_input = container_sig.find_element(By.TAG_NAME, "input")
    except Exception:
        sig_input = container_sig

    # Limpeza robusta do campo para Vuetify:
    # 1) CTRL+A + DELETE via teclado
    # 2) JS clear + disparo de evento "input" para o Vue reconhecer o estado vazio
    driver.execute_script("arguments[0].scrollIntoView(true);", sig_input)
    sig_input.click()
    time.sleep(0.1)
    sig_input.send_keys(Keys.CONTROL + "a")
    time.sleep(0.1)
    sig_input.send_keys(Keys.DELETE)
    driver.execute_script(
        "arguments[0].value = '';"
        "arguments[0].dispatchEvent(new Event('input', {bubbles:true}));",
        sig_input,
    )
    time.sleep(0.1)
    sig_input.send_keys(serial)
    time.sleep(0.2)

    # Salva referência à linha atual (se houver) para detectar quando a tabela atualizar.
    # Sem isso, a linha do serial anterior fica visível e é lida como resultado novo.
    linha_anterior = None
    texto_anterior = None
    try:
        linhas = driver.find_elements(By.XPATH, XPATH_LINHA_TABELA)
        if linhas:
            linha_anterior = linhas[0]
            texto_anterior = linhas[0].text
    except Exception:
        pass

    # Botão Apply — usa o ID do botão diretamente
    clicar_elemento(driver, wait, [
        '//*[@id="dms-search-applyBtn"]',
        '//*[@id="dms-search-applyBtn"]/span/span',
        "//button[normalize-space(.)='Apply']",
        "//button[contains(normalize-space(.),'Apply')]",
    ], "botão Apply")

    # Dá tempo para o Vue.js disparar o estado de loading
    time.sleep(0.5)

    # Aguarda a tabela mudar de estado antes de continuar:
    # - stale element  → linha foi removida e re-criada pelo Vue (re-render)
    # - texto diferente → linha foi atualizada in-place com novo conteúdo
    # - tabela vazia    → nova pesquisa ainda carregando (sem resultados ainda)
    if linha_anterior is not None:
        def _tabela_atualizada(d):
            try:
                linha_anterior.is_displayed()
            except Exception:
                return True  # elemento stale — DOM foi reconstruído
            els = d.find_elements(By.XPATH, XPATH_LINHA_TABELA)
            if not els:
                return True  # tabela ficou vazia aguardando novos resultados
            return els[0].text != texto_anterior  # conteúdo diferente do anterior

        try:
            WebDriverWait(driver, 15).until(_tabela_atualizada)
        except Exception:
            pass  # timeout: prossegue mesmo assim, verificar_resultado fará a checagem

    aguardar_sem_overlay(driver, timeout=25)


def verificar_resultado(driver: webdriver.Chrome, wait: WebDriverWait) -> str:
    """
    Aguarda a tabela carregar (máx 12s) e verifica se o serial foi encontrado.
    Retorna:
      'encontrado'         - registro apareceu com signature visível
      'ja_na_pasta'        - serial já está na pasta destino (skip)
      'nao_encontrado'     - sem resultados ou timeout de 12s
    """
    XPATH_LINHA         = '//*[@id="dms-search-general"]/div[1]/table/tbody/tr'
    XPATH_SIGNATURE_CEL = '//*[@id="dms-search-general"]/div[1]/table/tbody/tr/td[5]/a/span/p'

    def _signature_visivel(d):
        els = d.find_elements(By.XPATH, XPATH_SIGNATURE_CEL)
        if not els:
            return False
        return els[0] if els[0].text.strip() else False

    try:
        WebDriverWait(driver, 12).until(_signature_visivel)
    except Exception:
        return "nao_encontrado"

    # Verifica se o terminal já está na pasta destino pelo Path exibido na linha
    try:
        linhas = driver.find_elements(By.XPATH, XPATH_LINHA)
        if linhas and TARGET_ESTATE_NAME in linhas[0].text:
            return "ja_na_pasta"
    except Exception:
        pass

    return "encontrado"


def confirmar_serial_na_tabela(driver: webdriver.Chrome, serial: str):
    """
    Lê a coluna Signature (td[5]) do primeiro resultado e compara com o serial
    pesquisado. Lança RuntimeError se houver divergência, impedindo a movimentação
    de um terminal errado.
    """
    XPATH_SIGNATURE = (
        '//*[@id="dms-search-general"]/div[1]/table/tbody/tr[1]/td[5]/a/span/p'
    )

    serial_exibido = ""

    try:
        els = driver.find_elements(By.XPATH, XPATH_SIGNATURE)
        if els:
            serial_exibido = els[0].text.strip()
    except Exception:
        pass

    if not serial_exibido:
        raise RuntimeError(
            f"Não foi possível ler a coluna Signature na tabela de resultados "
            f"para confirmar o serial '{serial}'."
        )

    if serial_exibido.upper() != serial.upper():
        raise RuntimeError(
            f"Serial divergente — pesquisado: '{serial}' | "
            f"exibido na coluna Signature: '{serial_exibido}'. "
            f"Movimentação cancelada por segurança."
        )

    log.info(f"          Serial confirmado na tabela: {serial_exibido}")


def clicar_tres_pontos_e_mover(driver: webdriver.Chrome, wait: WebDriverWait):
    """Clica em '...' na linha de resultado e depois no botão de mover."""

    XPATH_TRES_PONTOS = '//*[@id="dms-search-general"]/div[1]/table/tbody/tr/td[7]/span/div[2]/button'
    XPATH_MOVER       = '//*[@id="defaultMenuId-moveId"]'
    XPATH_MOVER_ICON  = '//*[@id="defaultMenuId-moveId"]/span/i'

    # Botão "..." na linha de resultado
    clicar_elemento(driver, wait, [XPATH_TRES_PONTOS], "botão '...' (menu de ações)")

    # Aguarda o item de menu aparecer e estar clicável antes de tentar clicar
    WebDriverWait(driver, 10).until(
        EC.visibility_of_element_located((By.XPATH, XPATH_MOVER))
    )

    # Botão mover terminal no menu que se abriu
    clicar_elemento(driver, wait, [XPATH_MOVER_ICON, XPATH_MOVER], "botão Mover para estate")

    # Aguarda o diálogo de seleção de pasta aparecer em vez de sleep fixo
    WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.XPATH, '//*[@id="termPickerTree"]'))
    )


def selecionar_pasta_destino(driver: webdriver.Chrome, wait: WebDriverWait):
    """Seleciona 'Rollout: 27.04' no diálogo e clica OK."""

    # Clica na pasta Rollout: 27.04 na árvore de estates
    clicar_elemento(driver, wait, [
        '//*[@id="termPickerTree"]/div/div[2]/div[15]/div/div[3]/div[2]',
        f"//*[@id='termPickerTree']//*[normalize-space(text())='{TARGET_ESTATE_NAME}']",
        f"//*[@id='termPickerTree']//*[contains(normalize-space(text()),'{TARGET_ESTATE_NAME}')]",
    ], f"pasta '{TARGET_ESTATE_NAME}' no diálogo")

    # Clica OK no seletor de estate (termPickerDialogOk)
    clicar_elemento(driver, wait, [
        '//*[@id="termPickerDialogOk"]',
        "//button[normalize-space(text())='Ok']",
        "//button[normalize-space(text())='OK']",
    ], "botão OK (seletor de estate)")

    # Aguarda botão de confirmação final aparecer
    WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((By.XPATH, '//*[@id="confirmationMove_Ok"]/span/span'))
    )

    # Clica OK na confirmação final de movimentação
    clicar_elemento(driver, wait, [
        '//*[@id="confirmationMove_Ok"]/span/span',
        '//*[@id="confirmationMove_Ok"]',
    ], "botão OK (confirmação de movimentação)")
    aguardar_sem_overlay(driver)


# ── Fluxo principal por serial ────────────────────────────────────────────────────

def processar_serial(driver: webdriver.Chrome, wait: WebDriverWait, serial: str) -> str:
    """
    Executa o fluxo completo para um serial.
    Retorna: 'movido', 'ja_na_pasta', 'nao_encontrado' ou 'erro: <mensagem>'
    """
    try:
        clicar_aba_search(driver, wait)
        preencher_serial_e_aplicar(driver, wait, serial)

        status = verificar_resultado(driver, wait)

        if status == "nao_encontrado":
            return "nao_encontrado"
        if status == "ja_na_pasta":
            return "ja_na_pasta"

        confirmar_serial_na_tabela(driver, serial)
        clicar_tres_pontos_e_mover(driver, wait)
        selecionar_pasta_destino(driver, wait)
        aguardar_sem_overlay(driver)
        return "movido"

    except Exception as exc:
        tirar_screenshot(driver, f"erro_{serial}")
        return f"erro: {exc}"


# ── Leitura do Excel ──────────────────────────────────────────────────────────────

def ler_seriais() -> list[str]:
    wb = openpyxl.load_workbook(EXCEL_FILE, read_only=True, data_only=True)
    ws = wb.active
    seriais = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        valor = row[0]
        if valor:
            seriais.append(str(valor).strip())
    wb.close()
    return seriais


# ── Main ──────────────────────────────────────────────────────────────────────────

def main():
    log.info("=" * 60)
    log.info("Automação TEM - Mover Terminais para 'Rollout: 27.04'")
    log.info("=" * 60)
    log.info(f"Arquivo de seriais : {EXCEL_FILE}")
    log.info(f"URL TEM            : {TEM_URL}")

    seriais = ler_seriais()
    if not seriais:
        log.error("Nenhum serial encontrado no Excel. Verifique o arquivo.")
        return

    log.info(f"Total de seriais   : {len(seriais)}")
    log.info("")

    # Configura Chrome
    options = Options()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    wait = WebDriverWait(driver, WAIT_TIMEOUT)

    resultados = {"movido": [], "ja_na_pasta": [], "nao_encontrado": [], "erro": []}

    try:
        driver.get(TEM_URL)

        # Detecta separadamente se a página de login está visível
        pagina_login_presente = False
        try:
            WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((By.XPATH, '//*[@id="emLogin"]'))
            )
            pagina_login_presente = True
        except Exception:
            log.info("Página de login não detectada. Sessão já ativa.")

        # Executa login — exceções são logadas e relançadas para o try externo
        if pagina_login_presente:
            try:
                fazer_login(driver, wait)
            except Exception as exc:
                tirar_screenshot(driver, "erro_login")
                raise RuntimeError(f"Falha no login: {exc}") from exc

        # Navega para Device Management via sidebar e abre a aba Search
        try:
            clicar_device_management(driver, wait)
        except Exception as exc:
            tirar_screenshot(driver, "erro_device_management")
            raise RuntimeError(f"Falha ao acessar Device Management: {exc}") from exc

        log.info("")

        for i, serial in enumerate(seriais, start=1):
            log.info(f"[{i:3}/{len(seriais)}] Serial: {serial}")
            status = processar_serial(driver, wait, serial)
            log.info(f"          Status : {status}")

            if "erro" in status:
                resultados["erro"].append(f"{serial} | {status}")
            else:
                resultados[status].append(serial)

            time.sleep(0.5)

    except Exception as exc_principal:
        log.error(f"ERRO CRÍTICO — automação interrompida: {exc_principal}", exc_info=True)

    finally:
        # Resumo
        log.info("")
        log.info("=" * 60)
        log.info("RESUMO FINAL")
        log.info("=" * 60)
        log.info(f"  Movidos com sucesso  : {len(resultados['movido'])}")
        log.info(f"  Já na pasta destino  : {len(resultados['ja_na_pasta'])}")
        log.info(f"  Não encontrados      : {len(resultados['nao_encontrado'])}")
        log.info(f"  Erros                : {len(resultados['erro'])}")

        if resultados["nao_encontrado"]:
            log.info("\nNão encontrados:")
            for s in resultados["nao_encontrado"]:
                log.info(f"  - {s}")

        if resultados["erro"]:
            log.info("\nErros:")
            for e in resultados["erro"]:
                log.info(f"  - {e}")

        log.info(f"\nLog completo salvo em: {log_file}")
        if SCREENSHOTS_DIR.exists():
            log.info(f"Screenshots de erros : {SCREENSHOTS_DIR}")

        input("\nPressione ENTER para fechar o navegador...")
        driver.quit()


if __name__ == "__main__":
    main()
