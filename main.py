import os
from dotenv import load_dotenv

load_dotenv()

EMAIL_ERP = os.getenv("EMAIL_ERP")
SENHA_ERP = os.getenv("SENHA_ERP")

PASTA_DESTINO = "data"