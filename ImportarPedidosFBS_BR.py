import pandas as pd
import pyodbc 
import unidecode 

# 1. Leitura e limpeza inicial
print("Lendo o arquivo Excel de Pedidos BR...")
# Ajuste o caminho para o arquivo correto
df = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Pedidos_FBS_BR.xlsx", header=0) # Ajuste a linha do header se precisar

# Padronizando o nome das colunas (removendo acentos, espaços duplos e deixando minúsculo)
df.columns = [unidecode.unidecode(c).lower().strip() for c in df.columns]

print(f"Total de linhas e colunas: {df.shape}")

# 2. Tratamento das Datas
colunas_data = [
    'data pedido',
    'data de gravacao pedido'
]

print("Convertendo e formatando colunas de data para o SQL Server...")
limite_sql = pd.to_datetime('1753-01-01')

for col in colunas_data:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], dayfirst=True, errors="coerce")
        df.loc[df[col] < limite_sql, col] = pd.NaT
        # Formato YYYYMMDD HH:MM:SS para garantir que o SQL entenda a Data e Hora da Gravação
        df[col] = df[col].dt.strftime('%Y%m%d %H:%M:%S')

# 2.5 Tratamento de Valores Financeiros (Moeda/Texto para Número)
colunas_moeda = [
    'valor pedido total',
    'valor flex pedido total',
    'valor pedido total faturado'
]

print("Limpando e convertendo colunas de moeda...")
for col in colunas_moeda:
    if col in df.columns:
        # Garante que é tratado como texto para podermos usar os replaces
        df[col] = df[col].astype(str)
        # Remove o 'R$' e espaços
        df[col] = df[col].str.replace('R$', '', regex=False).str.strip()
        # Tira o ponto de milhar (ex: 2.861,95 -> 2861,95)
        df[col] = df[col].str.replace('.', '', regex=False)
        # Troca a vírgula decimal por ponto pro SQL entender (ex: 2861,95 -> 2861.95)
        df[col] = df[col].str.replace(',', '.', regex=False)
        # Converte finalmente para número, qualquer erro/vazio vira NaN (que nosso escudo final trata)
        df[col] = pd.to_numeric(df[col], errors='coerce')

# 3. Conexão com o Banco de Dados
print("Conectando ao banco de dados...")
conexao = pyodbc.connect(
    "Driver={ODBC Driver 17 for SQL Server};"
    "Server=192.168.1.141;"
    "Database=TESTE;"
    "UID=sa;"
    "PWD=Gin_adm1;"
)
cursor = conexao.cursor()
print("Conexão bem-sucedida!")

# 4. Preparação da Query SQL (INSERT SIMPLES)
query_insert = """
    INSERT INTO dbo.PedidosFBS_BR (
        codigo_pedido_fbs, codigo_pedido_faturado, numero_nota_fiscal, codigo_cliente,
        razao_social_cliente, nome_fantasia_cliente, cnpj_cliente, codigo_vendedor,
        nome_vendedor, nome_televenda, status_pedido, condicao_pagamento,
        data_pedido, data_gravacao_pedido, origem_pedido, valor_pedido_total,
        valor_flex_pedido_total, valor_pedido_total_faturado
    )
    VALUES (
        ?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?
    )
"""

# 5. Criar a lista de tuplas para inserir tudo de uma vez
dados_para_inserir = []

for index, row in df.iterrows():
    # Mapeando os nomes limpos das colunas
    tupla_bruta = (
        row.get("codigo pedido fbs"),
        row.get("codigo pedido faturado"),
        row.get("numero nota fiscal"),
        row.get("codigo cliente"),
        row.get("razao social cliente"),
        row.get("nome fantasia cliente"),
        row.get("cnpj cliente"),
        row.get("codigo vendedor"),
        row.get("nome vendedor"),
        row.get("nome televenda"),
        row.get("status pedido"),
        row.get("condicao de pagamento"),
        row.get("data pedido"),
        row.get("data de gravacao pedido"),
        row.get("origem pedido"),
        row.get("valor pedido total"),
        row.get("valor flex pedido total"),
        row.get("valor pedido total faturado")
    )
    
    # O ESCUDO FINAL: limpando lixos
    lixos_para_ignorar = ['', 'NAN', 'NAT', 'N/D', 'NONE', 'MÊS NÃO INFORMADO']
    
    tupla_limpa = tuple(
        None if pd.isna(valor) or str(valor).strip().upper() in lixos_para_ignorar else valor 
        for valor in tupla_bruta
    )
    
    dados_para_inserir.append(tupla_limpa)

# 6. Limpar a tabela e Executar a inserção em Lote
print("Limpando a tabela antiga (TRUNCATE)...")
# Se o TRUNCATE der erro de permissão ou chave estrangeira, mude a linha abaixo para: cursor.execute("DELETE FROM dbo.PedidosFBS_ES")
cursor.execute("TRUNCATE TABLE dbo.PedidosFBS_BR")
conexao.commit()

print(f"Inserindo {len(dados_para_inserir)} registros na tabela PedidosFBS_BR...")
cursor.executemany(query_insert, dados_para_inserir)
conexao.commit()

# 7. Fechar conexão
cursor.close()
conexao.close()
print("Processo de Limpeza e Inserção finalizado com sucesso! 🎉")