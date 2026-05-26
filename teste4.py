from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from datetime import datetime, timedelta
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.keys import Keys
import time
import os

# ==========================================================
# 1. CONFIGURAÇÃO DE CAMINHOS E CÉREBRO DO CHROME
# ==========================================================
pasta_destino = r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER"

opcoes = Options()
prefs = {
    "credentials_enable_service": False,
    "profile.password_manager_enabled": False,
    "profile.default_content_setting_values.automatic_downloads": 1,
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "safebrowsing.enabled": True,
    "download.default_directory": pasta_destino  # O GPS mágico!
}

opcoes.add_experimental_option("prefs", prefs)
opcoes.add_argument("--disable-notifications")
opcoes.add_argument("--disable-save-password-bubble")

navegador = webdriver.Chrome(options=opcoes)

# ==========================================================
# 2. FUNÇÃO INTELIGENTE DE ESPERAR E RENOMEAR
# ==========================================================
# Colocamos ela aqui em cima para o código inteiro poder usar
def esperar_e_renomear(pasta, nome_final):
    print(f"Aguardando o download terminar direto no Drive...")
    
    # O FREIO: Fica olhando a pasta. Se tiver algum ".crdownload", ele espera (até 60 seg)
    tempo_espera = 0
    while any(arquivo.endswith(".crdownload") for arquivo in os.listdir(pasta)) and tempo_espera < 60:
        time.sleep(1)
        tempo_espera += 1

    time.sleep(2) # Garantia de segurança do Windows

    # Pega o arquivo que acabou de cair na pasta
    arquivos = [os.path.join(pasta, f) for f in os.listdir(pasta) if os.path.isfile(os.path.join(pasta, f))]
    arquivo_recente = max(arquivos, key=os.path.getctime)
    
    caminho_final = os.path.join(pasta, nome_final)
    
    # Se já existir um arquivo com o nome oficial, apaga ele primeiro
    if os.path.exists(caminho_final):
        os.remove(caminho_final)
    
    # Renomeia para o nome oficial
    os.rename(arquivo_recente, caminho_final)
    print(f"Sucesso! O arquivo foi salvo como: {nome_final}\n")
    return caminho_final

# ==========================================================
# 3. INÍCIO DO ROBÔ - NAVEGAÇÃO
# ==========================================================

navegador.get('https://portal.omie.com.br/meus-aplicativos')
navegador.maximize_window()
time.sleep(2)
navegador.find_element("id", "email").send_keys("ti1@brcosmetic.com")
navegador.find_element("id", "btn-continue").click()
time.sleep(2)
navegador.find_element("id", "current-password").send_keys("BRti@123!!")
navegador.find_element("id", "btn-login").click()
time.sleep(6)
botao = navegador.find_element(By.XPATH, "//button[normalize-space()='Acessar']")
botao.click()
time.sleep(2)

abas = navegador.window_handles
navegador.switch_to.window(abas[1])
time.sleep(13)
try:
    botao_depois = navegador.find_element(By.ID, "onesignal-slidedown-cancel-button")
    botao_depois.click()
except:
    pass
time.sleep(15)
botao_vendas = navegador.find_element(By.XPATH, "//a[p[text()='Vendas e NF-e']]")

botao_vendas.click()

time.sleep(5)
elemento = navegador.find_element(By.CSS_SELECTOR, "a[data-id='VPR']")
elemento.click()

time.sleep(1)
elemento = navegador.find_element(
    By.CSS_SELECTOR,
    "li[data-slug='rel-vpr-custom-vendas-por-cliente-base-de-dados-resumo-6487750503']"
)
elemento.click()

time.sleep(1)

navegador.find_element("id", "d50596c17").clear()
time.sleep(1)
navegador.find_element("id", "d50596c17").send_keys(Keys.HOME)
time.sleep(0.5)
navegador.find_element("id", "d50596c17").send_keys("01/01/2024")

time.sleep(1)
data_futura = (datetime.today() + timedelta(days=15)).strftime("%d/%m/%Y")
navegador.find_element("id", "d50596c18").clear()
navegador.find_element("id", "d50596c18").send_keys(Keys.HOME)
time.sleep(1)
navegador.find_element("id", "d50596c18").send_keys(data_futura)

time.sleep(1)
botao_executar = navegador.find_element(By.XPATH, "//span[contains(text(), 'Executar')]")
botao_executar.click()

time.sleep(1)
botao_consolidado = navegador.find_element(
    By.XPATH,
    "//button[contains(text(), 'Consolidado com o aplicativo ES COSMETIC')]"
)

botao_consolidado.click()
botao_consolidado.click()
#---------------------------------------------------------------------------------------------------------------------------------------
# ir para aba 0

abas = navegador.window_handles
navegador.switch_to.window(abas[0])
time.sleep(2)
botao = navegador.find_element(By.XPATH, "//button[normalize-space()='Acessar']")
botao.click()
time.sleep(2)
#--------------------------------------------------------------------------------------------------------------------------------------------
# ir para aba 2
abas = navegador.window_handles
navegador.switch_to.window(abas[2])
time.sleep(2)
# 1. Em vez de esperar ficar "clicável", a gente só espera ele "existir" no código
try:
    botao_depois = navegador.find_element(By.ID, "onesignal-slidedown-cancel-button")
    botao_depois.click()
except:
    pass
time.sleep(15)
botao_vendas = navegador.find_element(By.XPATH, "//a[p[text()='Vendas e NF-e']]")
botao_vendas.click()
time.sleep(5)
botao_menu_compras = navegador.find_element(
    By.CSS_SELECTOR,
    "a.ui-sidebar-list-link.COM[data-id='COM']"
)

# 2. Já vamos direto com a "Bazuca" do JavaScript para evitar qualquer bloqueio do menu do Omie!
navegador.execute_script("arguments[0].click();", botao_menu_compras)
time.sleep(1)
navegador.execute_script("arguments[0].click();", botao_menu_compras)

# 1. Manda o robô caçar o relatório exato pelo "RG" (data-slug) dele
botao_relatorio_devolucao = navegador.find_element(
    By.CSS_SELECTOR,
    "li[data-slug='rel-com-custom-devolucao-geral-12514506320']"
)

# 2. A nossa velha e confiável Bazuca do JavaScript para garantir o clique
navegador.execute_script("arguments[0].click();", botao_relatorio_devolucao)
time.sleep(1)
navegador.find_element("id", "d50596c17").clear()
time.sleep(1)
navegador.find_element("id", "d50596c17").send_keys(Keys.HOME)
time.sleep(0.5)
navegador.find_element("id", "d50596c17").send_keys("01/01/2024")


time.sleep(1)
data_futura = (datetime.today() + timedelta(days=15)).strftime("%d/%m/%Y")
navegador.find_element("id", "d50596c18").clear()
navegador.find_element("id", "d50596c18").send_keys(Keys.HOME)
time.sleep(1)
navegador.find_element("id", "d50596c18").send_keys(data_futura)

time.sleep(1)

botao_executar = navegador.find_element(By.XPATH, "//span[contains(text(), 'Executar')]")

botao_executar.click()

time.sleep(1)
botao_consolidado = navegador.find_element(
    By.XPATH,
    "//button[contains(text(), 'Consolidado com o aplicativo ES COSMETIC')]"
)

botao_consolidado.click()

#--------------------------------------------------------------------------------------------------------------------------------
# ir para aba 0

abas = navegador.window_handles
navegador.switch_to.window(abas[0])
time.sleep(2)
botao = navegador.find_element(By.XPATH, "//button[normalize-space()='Acessar']")
botao.click()
time.sleep(2)

#-------------------------------------------------------------------------------------------------------------------------------
# ir para aba 3
abas = navegador.window_handles
navegador.switch_to.window(abas[3])
time.sleep(2)

try:
    botao_depois = navegador.find_element(By.ID, "onesignal-slidedown-cancel-button")
    botao_depois.click()
except:
    pass
time.sleep(15)
botao_vendas = navegador.find_element(By.XPATH, "//a[p[text()='Vendas e NF-e']]")
botao_vendas.click()
time.sleep(5)
botao_menu_compras = navegador.find_element(
    By.CSS_SELECTOR,
    "a.ui-sidebar-list-link.COM[data-id='COM']"
)

navegador.execute_script("arguments[0].click();", botao_menu_compras)
time.sleep(1)
navegador.execute_script("arguments[0].click();", botao_menu_compras)

botao_relatorio_bonificacoes = navegador.find_element(
    By.CSS_SELECTOR,
    "li[data-slug='rel-com-custom-devolucoes-de-bonificacoes-12510379371']"
)

navegador.execute_script("arguments[0].click();", botao_relatorio_bonificacoes)

time.sleep(1)
navegador.find_element("id", "d50596c17").clear()
time.sleep(1)
navegador.find_element("id", "d50596c17").send_keys(Keys.HOME)
time.sleep(0.5)
navegador.find_element("id", "d50596c17").send_keys("01/01/2024")


time.sleep(1)
data_futura = (datetime.today() + timedelta(days=15)).strftime("%d/%m/%Y")
navegador.find_element("id", "d50596c18").clear()
navegador.find_element("id", "d50596c18").send_keys(Keys.HOME)
time.sleep(0.5)
navegador.find_element("id", "d50596c18").send_keys(data_futura)

time.sleep(1)

botao_executar = navegador.find_element(By.XPATH, "//span[contains(text(), 'Executar')]")
botao_executar.click()

time.sleep(1)
botao_consolidado = navegador.find_element(
    By.XPATH,
    "//button[contains(text(), 'Consolidado com o aplicativo ES COSMETIC')]"
)

botao_consolidado.click()
botao_consolidado.click()

# ==========================================================
# 4. EXPORTANDO E SALVANDO OS ARQUIVOS DIRETO NO DRIVE
# ==========================================================

#--------------------------------------------------------------------------------------------------------------------------------
# ABA 1: BASE TESTE
abas = navegador.window_handles
navegador.switch_to.window(abas[1])
time.sleep(1500)

botao_exportar = navegador.find_element(By.XPATH, "//a[.//span[text()='Exportar']]")
time.sleep(1)
botao_exportar.click()

time.sleep(1)
excel = navegador.find_element(By.ID, "fm-tab-export-excel")
navegador.execute_script("arguments[0].click();", excel)

# Espera um pouco para garantir que o download seja iniciado
time.sleep(450)

# MÁGICA: Espera terminar e renomeia direto no drive!
esperar_e_renomear(pasta_destino, "BaseTeste.xlsx")
time.sleep(5)

#-----------------------------------------------------------------------------------------------------------------------------------------
# ABA 2: DEVOLUÇÃO GERAL
abas = navegador.window_handles
navegador.switch_to.window(abas[2])
time.sleep(60)

botao_exportar = navegador.find_element(By.XPATH, "//a[.//span[text()='Exportar']]")
time.sleep(1)
botao_exportar.click()

time.sleep(1)
excel = navegador.find_element(By.ID, "fm-tab-export-excel")
navegador.execute_script("arguments[0].click();", excel)
time.sleep(60)

# MÁGICA: Espera terminar e renomeia direto no drive!
esperar_e_renomear(pasta_destino, "Devolucao_Geral.xlsx")
time.sleep(5)

#------------------------------------------------------------------------------------------------------------------------------------------
# ABA 3: DEVOLUÇÃO BONIFICAÇÃO
abas = navegador.window_handles
navegador.switch_to.window(abas[3])

botao_exportar = navegador.find_element(By.XPATH, "//a[.//span[text()='Exportar']]")
time.sleep(1)
botao_exportar.click()

time.sleep(1)
excel = navegador.find_element(By.ID, "fm-tab-export-excel")
navegador.execute_script("arguments[0].click();", excel)
time.sleep(60)

# MÁGICA: Espera terminar e renomeia direto no drive!
esperar_e_renomear(pasta_destino, "Devolucao_Bonificacao.xlsx")
time.sleep(5)

#------------------------------------------------------------------------------------------------------------------------------------------
navegador.quit()