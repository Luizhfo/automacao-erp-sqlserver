from pandas import options
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from datetime import datetime, timedelta
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import time
import os
import shutil 

# --- CONFIGURAÇÃO DE CAMINHOS ---
# Defini aqui no topo para facilitar sua vida
pasta_destino = r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER"

opcoes = Options()

# O CÉREBRO DO CHROME: Agora configurado para ignorar o "Downloads" e ir direto pro Drive
prefs = {
    "credentials_enable_service": False,
    "profile.password_manager_enabled": False,
    "profile.default_content_setting_values.automatic_downloads": 1,
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "safebrowsing.enabled": True,
    "download.default_directory": pasta_destino  # <--- A MÁGICA ACONTECE AQUI
}

opcoes.add_experimental_option("prefs", prefs)
opcoes.add_argument("--disable-notifications")
opcoes.add_argument("--disable-save-password-bubble")

navegador = webdriver.Chrome(options=opcoes)

# --- INÍCIO DO SEU PROCESSO ---

navegador.get('https://fbsmobile.fbsbrasil.com.br/backend_freya/login.jsf')
navegador.maximize_window()
time.sleep(2)

campo_usuario = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.ID, "j_idt7:usuario"))
)
campo_usuario.clear()
campo_usuario.send_keys("ti1@brcosmetic.com.br")

campo_senha = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.ID, "j_idt7:senha"))
)
campo_senha.clear()
campo_senha.send_keys("Brti@2025")
time.sleep(10)

botao_logar = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.ID, "j_idt7:loginForm:btnLogin"))
)
navegador.execute_script("arguments[0].click();", botao_logar)

submenu_pedidos = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.CSS_SELECTOR, "a[href='/backend_freya/COMERCIAL/pedidoLista.jsf']"))
)
navegador.execute_script("arguments[0].click();", submenu_pedidos)

campo_data = WebDriverWait(navegador, 15).until(
    EC.element_to_be_clickable((By.ID, "frmLista:j_idt65_input"))
)
campo_data.click()
time.sleep(0.5)

campo_data.send_keys(Keys.CONTROL, 'a')
campo_data.send_keys(Keys.BACKSPACE)
time.sleep(0.2)

campo_data.send_keys("01/04/2024")
campo_data.send_keys(Keys.TAB)

botao_pesquisar = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.CSS_SELECTOR, "span.ui-button-icon-left.fa-search"))
)
navegador.execute_script("arguments[0].click();", botao_pesquisar)

botao_relatorios = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.ID, "frmLista:tabelaPedidos:j_idt78_button"))
)
navegador.execute_script("arguments[0].click();", botao_relatorios)

botao_excel = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.XPATH, "//a[.//span[text()='Excel']]"))
)
navegador.execute_script("arguments[0].click();", botao_excel)

# --- FUNÇÃO DE ESPERA AJUSTADA ---
def esperar_e_renomear(pasta, nome_final):
    print(f"Aguardando o download direto em: {pasta}")
    
    # Espera o arquivo temporário do Chrome desaparecer da pasta do DRIVE
    tempo_espera = 0
    while any(arquivo.endswith(".crdownload") for arquivo in os.listdir(pasta)) and tempo_espera < 60:
        time.sleep(1)
        tempo_espera += 1
    
    time.sleep(2) # Garantia do Windows

    # Pega o arquivo que acabou de cair na pasta
    arquivos = [os.path.join(pasta, f) for f in os.listdir(pasta) if os.path.isfile(os.path.join(pasta, f))]
    arquivo_recente = max(arquivos, key=os.path.getctime)
    
    caminho_final = os.path.join(pasta, nome_final)
    
    # Se já existir um com o nome oficial, apaga para colocar o novo
    if os.path.exists(caminho_final):
        os.remove(caminho_final)
    
    os.rename(arquivo_recente, caminho_final)
    return caminho_final

# 1. Processando Pedidos
esperar_e_renomear(pasta_destino, "Pedidos_FBS_BR.xlsx")
print("Sucesso! Pedidos salvos direto no Drive.")

# --- PEGANDO RUPTURA ---

botao_relatorios = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.ID, "frmLista:tabelaPedidos:j_idt78_button"))
)
navegador.execute_script("arguments[0].click();", botao_relatorios)

botao_relatorio_falta = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.XPATH, "//a[.//span[text()='Relatório Itens em Falta']]"))
)
navegador.execute_script("arguments[0].click();", botao_relatorio_falta)

botao_opcao_pedido = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.XPATH, "//input[@value='PEDIDO']"))
)
navegador.execute_script("arguments[0].click();", botao_opcao_pedido)

botao_gerar_excel = WebDriverWait(navegador, 15).until(
    EC.presence_of_element_located((By.ID, "frmDialogItensFalta:btGerarExcel"))
)
navegador.execute_script("arguments[0].click();", botao_gerar_excel)

# 2. Processando Ruptura
esperar_e_renomear(pasta_destino, "Rupturas_BR.xlsx")
print("Sucesso! Rupturas salvas direto no Drive.")

navegador.quit()