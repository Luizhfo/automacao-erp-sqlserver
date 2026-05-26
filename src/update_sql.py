import pandas as pd
import pyodbc
from dotenv import load_dotenv
import os
from pathlib import Path

# =========================
# CONFIGURAÇÕES
# =========================

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent
DATA_PATH = BASE_DIR / "data"

EXCEL_FILE = DATA_PATH / "sales_report.xlsx"

server = os.getenv("SQL_SERVER")
database = os.getenv("SQL_DATABASE")
username = os.getenv("SQL_USER")
password = os.getenv("SQL_PASSWORD")

# =========================
# LEITURA DO EXCEL
# =========================

print("Lendo arquivo Excel...")

df = pd.read_excel(EXCEL_FILE)

df.columns = (
    df.columns
    .str.lower()
    .str.strip()
)

print(f"Linhas carregadas: {len(df)}")

# =========================
# TRATAMENTO
# =========================

date_columns = [
    "sale_date",
    "created_at"
]

for col in date_columns:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], errors="coerce")

# =========================
# CONEXÃO SQL SERVER
# =========================

print("Conectando ao SQL Server...")

connection = pyodbc.connect(
    f"Driver={{ODBC Driver 17 for SQL Server}};"
    f"Server={server};"
    f"Database={database};"
    f"UID={username};"
    f"PWD={password};"
)

cursor = connection.cursor()

print("Conexão realizada!")

# =========================
# QUERY MERGE
# =========================

query_merge = """
MERGE Sales AS target
USING (VALUES (?, ?, ?, ?)) AS source (
    sale_id,
    customer_name,
    product_name,
    total_value
)

ON target.sale_id = source.sale_id

WHEN MATCHED THEN
UPDATE SET
    customer_name = source.customer_name,
    product_name = source.product_name,
    total_value = source.total_value

WHEN NOT MATCHED THEN
INSERT (
    sale_id,
    customer_name,
    product_name,
    total_value
)
VALUES (
    source.sale_id,
    source.customer_name,
    source.product_name,
    source.total_value
);
"""

# =========================
# PREPARAÇÃO DOS DADOS
# =========================

data_to_insert = []

for _, row in df.iterrows():

    values = (
        row.get("sale_id"),
        row.get("customer_name"),
        row.get("product_name"),
        row.get("total_value")
    )

    data_to_insert.append(values)

# =========================
# INSERT EM LOTE
# =========================

print(f"Inserindo {len(data_to_insert)} registros...")

cursor.executemany(query_merge, data_to_insert)

connection.commit()

print("Carga finalizada com sucesso!")

cursor.close()
connection.close()