import os
import time
from datetime import datetime, timedelta

from dotenv import load_dotenv

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options

# ==========================================================
# CARREGAR VARIÁVEIS DE AMBIENTE
# ==========================================================

load_dotenv()

ERP_URL = os.getenv("ERP_URL")
ERP_EMAIL = os.getenv("ERP_EMAIL")
ERP_PASSWORD = os.getenv("ERP_PASSWORD")
DOWNLOAD_PATH = os.getenv("DOWNLOAD_PATH")

# ==========================================================
# CONFIGURAÇÃO DO CHROME
# ==========================================================

def configurar_navegador():

    chrome_options = Options()

    prefs = {
        "download.default_directory": DOWNLOAD_PATH,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True
    }

    chrome_options.add_experimental_option("prefs", prefs)

    chrome_options.add_argument("--disable-notifications")
    chrome_options.add_argument("--disable-save-password-bubble")

    navegador = webdriver.Chrome(options=chrome_options)

    return navegador

# ==========================================================
# LOGIN ERP
# ==========================================================

def realizar_login(navegador):

    navegador.get(ERP_URL)

    navegador.maximize_window()

    time.sleep(2)

    navegador.find_element(By.ID, "email").send_keys(ERP_EMAIL)

    navegador.find_element(By.ID, "btn-continue").click()

    time.sleep(2)

    navegador.find_element(By.NAME, "password").send_keys(ERP_PASSWORD)

    navegador.find_element(By.ID, "btn-login").click()

    time.sleep(5)

# ==========================================================
# EXPORTAÇÃO DE RELATÓRIO
# ==========================================================

def exportar_relatorio(
    navegador,
    nome_relatorio,
    data_inicial,
    data_final
):

    print(f"Exportando relatório: {nome_relatorio}")

    campo_data_inicial = navegador.find_element(By.ID, "start_date")

    campo_data_inicial.clear()

    campo_data_inicial.send_keys(data_inicial)

    campo_data_final = navegador.find_element(By.ID, "end_date")

    campo_data_final.clear()

    campo_data_final.send_keys(data_final)

    botao_executar = navegador.find_element(
        By.XPATH,
        "//button[contains(text(),'Executar')]"
    )

    botao_executar.click()

    time.sleep(10)

    botao_exportar = navegador.find_element(
        By.XPATH,
        "//button[contains(text(),'Exportar')]"
    )

    botao_exportar.click()

    time.sleep(10)

# ==========================================================
# EXECUÇÃO PRINCIPAL
# ==========================================================

def baixar_relatorios():

    navegador = configurar_navegador()

    try:

        realizar_login(navegador)

        data_inicial = "01/01/2024"

        data_final = (
            datetime.today() + timedelta(days=15)
        ).strftime("%d/%m/%Y")

        relatorios = [
            "sales_report",
            "returns_report",
            "bonus_returns_report"
        ]

        for relatorio in relatorios:

            exportar_relatorio(
                navegador,
                relatorio,
                data_inicial,
                data_final
            )

        print("Relatórios exportados com sucesso!")

    finally:

        navegador.quit()

# ==========================================================
# START
# ==========================================================

if __name__ == "__main__":

    baixar_relatorios()