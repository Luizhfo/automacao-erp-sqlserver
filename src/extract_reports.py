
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
def baixar_relatorios():
    # ==========================================================
    # 1. A PEÇA QUE FALTAVA: DEFINIR A PASTA ANTES DE USAR!
    # ==========================================================
    pasta_destino = os.getenv("DOWNLOAD_PATH")

    opcoes = Options()

    # O CÉREBRO DO CHROME: Aponta direto para a pasta destino
    prefs = {
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
        "profile.default_content_setting_values.automatic_downloads": 1,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
        "download.default_directory": pasta_destino,  # <--- Agora ele sabe pra onde ir!
        "signin.allowed_on_next_startup": False
    }

    opcoes.add_experimental_option("prefs", prefs)
    opcoes.add_argument("--disable-notifications")
    opcoes.add_argument("--disable-save-password-bubble")
    opcoes.add_argument("--disable-sync") # Tenta bloquear a tela de sincronização
    opcoes.add_argument("--no-first-run") # Diz pro Chrome que não é a primeira vez rodando
    opcoes.add_argument("--no-default-browser-check") # Não pergunta se quer ser o navegador padrão
    opcoes.add_argument("--disable-features=ChromeWhatsNewUI") # Mata a tela de novidades e perfis do Chrome
    opcoes.add_argument("--disable-save-password-bubble")
    opcoes.add_argument("--disable-features=ProfilePicker,SignInProfileCreation")



    navegador = webdriver.Chrome(options=opcoes)





    navegador.get('https://portal.omie.com.br/meus-aplicativos')
    navegador.maximize_window()
    time.sleep(2)
    navegador.find_element("id", "email").send_keys(os.getenv("ERP_EMAIL"))
    navegador.find_element("id", "btn-continue").click()
    time.sleep(2)


    navegador.find_element(By.XPATH, "//*[@id='identifierNext']//button").click()
    time.sleep(6)

    navegador.find_element("name", "Passwd").send_keys(os.getenv("ERP_PASSWORD"))
    time.sleep(0.5)
    navegador.find_element("xpath", "//*[@id='passwordNext']//button").click()
    time.sleep(6)
    try:
        # Procura o botão pelo texto exato dele
        botao_sem_conta = WebDriverWait(navegador, 5).until(
            EC.element_to_be_clickable((By.XPATH, "//*[text()='Usar o Chrome sem uma conta']"))
        )
        botao_sem_conta.click()
        print("Tela chata do Chrome ignorada com sucesso!")
    except:
        # Se a tela não apareceu, o robô finge demência e continua
        pass

    time.sleep(2)


    time.sleep(6)
    botao = navegador.find_element(By.XPATH, "//button[normalize-space()='Acessar']")
    botao.click()
    time.sleep(12)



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
    time.sleep(1)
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

    time.sleep(1)

    #--------------------------------------------------------------------------------------------------------------------------------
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

    # 2. Já vamos direto com a "Bazuca" do JavaScript para evitar qualquer bloqueio do menu do Omie!
    navegador.execute_script("arguments[0].click();", botao_menu_compras)
    time.sleep(1)
    navegador.execute_script("arguments[0].click();", botao_menu_compras)

    # 1. Manda o robô caçar o relatório de Bonificações pelo data-slug exclusivo dele
    botao_relatorio_bonificacoes = navegador.find_element(
        By.CSS_SELECTOR,
        "li[data-slug='rel-com-custom-devolucoes-de-bonificacoes-12510379371']"
    )

    # 2. O clique fantasma para furar qualquer bloqueio da tela do Omie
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
    time.sleep(1)



    #--------------------------------------------------------------------------------------------------------------------------------
    # voltar para aba 1
    abas = navegador.window_handles
    navegador.switch_to.window(abas[1])
    time.sleep(1500)

    # icone exportar
    botao_exportar = navegador.find_element(By.XPATH, "//a[.//span[text()='Exportar']]")

    time.sleep(1)
    botao_exportar.click()

    time.sleep(1)
    # icone excel
    excel = navegador.find_element(By.ID, "fm-tab-export-excel")
    navegador.execute_script("arguments[0].click();", excel)

    # Espera um pouco para garantir que o download seja iniciado
    time.sleep(450)

    # ==========================================================
    # A NOVA MÁGICA DE ESPERAR E RENOMEAR DIRETO NO DRIVE
    # ==========================================================
    pasta_destino = r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER"
    nome_oficial = "BaseTeste.xlsx"

    print(f"Aguardando o download terminar direto no Drive: {nome_oficial}...")

    # O FREIO: Fica olhando a pasta destino. Se tiver algum ".crdownload", ele espera
    tempo_espera = 0
    while any(arquivo.endswith(".crdownload") for arquivo in os.listdir(pasta_destino)) and tempo_espera < 60:
        time.sleep(1)
        tempo_espera += 1

    # Dá mais 2 segundinhos só por garantia de segurança do Windows
    time.sleep(2) 

    # Pega o arquivo que acabou de cair na pasta destino
    arquivos = [os.path.join(pasta_destino, f) for f in os.listdir(pasta_destino) if os.path.isfile(os.path.join(pasta_destino, f))]
    arquivo_baixado = max(arquivos, key=os.path.getctime)

    # Cria o endereço final (Pasta do Drive + Nome Oficial)
    caminho_final = os.path.join(pasta_destino, nome_oficial)

    # Escudo Anti-Erro: Se já existir um arquivo de ontem lá, apaga ele primeiro
    if os.path.exists(caminho_final):
        os.remove(caminho_final)
        print("Arquivo antigo apagado.")

    # Apenas RENOMEIA o arquivo (ele já está na pasta certa!)
    os.rename(arquivo_baixado, caminho_final)

    print(f"Sucesso! O arquivo foi salvo no Drive como: {nome_oficial}")


    time.sleep(5)
    #-----------------------------------------------------------------------------------------------------------------------------------------
    # voltar para aba 2
    abas = navegador.window_handles
    navegador.switch_to.window(abas[2])
    time.sleep(60)

    # icone exportar
    botao_exportar = navegador.find_element(By.XPATH, "//a[.//span[text()='Exportar']]")

    # botao_exportar.click()
    time.sleep(1)
    botao_exportar.click()
    #botao_exportar.click()


    time.sleep(1)
    # icone excel
    '''excel = WebDriverWait(navegador, 10).until(
        EC.presence_of_element_located((By.ID, "fm-tab-export-excel"))
    )

    navegador.execute_script("arguments[0].click();", excel)'''
    excel = navegador.find_element(By.ID, "fm-tab-export-excel")

    navegador.execute_script("arguments[0].click();", excel)
    time.sleep(60)

    # ==========================================================
    # A NOVA MÁGICA DE ESPERAR E RENOMEAR DIRETO NO DRIVE
    # ==========================================================
    pasta_destino = r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER"
    nome_oficial = "Devolucao_Geral.xlsx"

    print(f"Aguardando o download terminar direto no Drive: {nome_oficial}...")

    # O FREIO: Fica olhando a pasta destino. Se tiver algum ".crdownload", ele espera
    tempo_espera = 0
    while any(arquivo.endswith(".crdownload") for arquivo in os.listdir(pasta_destino)) and tempo_espera < 60:
        time.sleep(1)
        tempo_espera += 1

    # Dá mais 2 segundinhos só por garantia de segurança do Windows
    time.sleep(2) 

    # Pega o arquivo que acabou de cair na pasta destino
    arquivos = [os.path.join(pasta_destino, f) for f in os.listdir(pasta_destino) if os.path.isfile(os.path.join(pasta_destino, f))]
    arquivo_baixado = max(arquivos, key=os.path.getctime)

    # Cria o endereço final (Pasta do Drive + Nome Oficial)
    caminho_final = os.path.join(pasta_destino, nome_oficial)

    # Escudo Anti-Erro: Se já existir um arquivo de ontem lá, apaga ele primeiro
    if os.path.exists(caminho_final):
        os.remove(caminho_final)
        print("Arquivo antigo apagado.")

    # Apenas RENOMEIA o arquivo (ele já está na pasta certa!)
    os.rename(arquivo_baixado, caminho_final)

    print(f"Sucesso! O arquivo foi salvo no Drive como: {nome_oficial}")


    time.sleep(5)
    #------------------------------------------------------------------------------------------------------------------------------------------
    # voltar para aba 3
    abas = navegador.window_handles
    navegador.switch_to.window(abas[3])
    # icone exportar
    botao_exportar = navegador.find_element(By.XPATH, "//a[.//span[text()='Exportar']]")

    # botao_exportar.click()
    time.sleep(1)
    botao_exportar.click()
    #botao_exportar.click()


    time.sleep(1)
    # icone excel
    '''excel = WebDriverWait(navegador, 10).until(
        EC.presence_of_element_located((By.ID, "fm-tab-export-excel"))
    )

    navegador.execute_script("arguments[0].click();", excel)'''
    excel = navegador.find_element(By.ID, "fm-tab-export-excel")

    navegador.execute_script("arguments[0].click();", excel)
    time.sleep(60)

    # ==========================================================
    # A NOVA MÁGICA DE ESPERAR E RENOMEAR DIRETO NO DRIVE
    # ==========================================================
    pasta_destino = r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER"
    nome_oficial = "Devolucao_Bonificacao.xlsx"

    print(f"Aguardando o download terminar direto no Drive: {nome_oficial}...")

    # O FREIO: Fica olhando a pasta destino. Se tiver algum ".crdownload", ele espera
    tempo_espera = 0
    while any(arquivo.endswith(".crdownload") for arquivo in os.listdir(pasta_destino)) and tempo_espera < 60:
        time.sleep(1)
        tempo_espera += 1

    # Dá mais 2 segundinhos só por garantia de segurança do Windows
    time.sleep(2) 

    # Pega o arquivo que acabou de cair na pasta destino
    arquivos = [os.path.join(pasta_destino, f) for f in os.listdir(pasta_destino) if os.path.isfile(os.path.join(pasta_destino, f))]
    arquivo_baixado = max(arquivos, key=os.path.getctime)

    # Cria o endereço final (Pasta do Drive + Nome Oficial)
    caminho_final = os.path.join(pasta_destino, nome_oficial)

    # Escudo Anti-Erro: Se já existir um arquivo de ontem lá, apaga ele primeiro
    if os.path.exists(caminho_final):
        os.remove(caminho_final)
        print("Arquivo antigo apagado.")

    # Apenas RENOMEIA o arquivo (ele já está na pasta certa!)
    os.rename(arquivo_baixado, caminho_final)

    print(f"Sucesso! O arquivo foi salvo no Drive como: {nome_oficial}")




    time.sleep(5)

    #------------------------------------------------------------------------------------------------------------------------------------------
    navegador.quit()
if __name__ == "__main__":
    baixar_relatorios()

