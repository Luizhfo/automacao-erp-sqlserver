import pandas as pd
import pyodbc 
import unidecode 

# 1. Leitura e limpeza inicial
print("Lendo o arquivo Excel...")
# Ajuste o nome do arquivo para o correto da Devolução de Bonificação
df = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Devolucao_Bonificacao.xlsx", header=5) 
df = df.drop(index=0)

# Padronizando o nome das colunas (removendo acentos, espaços e deixando minúsculo)
df.columns = [unidecode.unidecode(c).lower().strip() for c in df.columns]

print(f"Total de linhas e colunas: {df.shape}")

# 2. Tratamento das Datas
# Adaptado para a coluna correta desta tabela
colunas_data = [
    'data de emissao (completa)'
]

print("Convertendo e formatando colunas de data para o SQL Server...")
limite_sql = pd.to_datetime('1753-01-01')

for col in colunas_data:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], errors="coerce")
        df.loc[df[col] < limite_sql, col] = pd.NaT
        # Formato YYYYMMDD para o SQL não confundir os formatos
        df[col] = df[col].dt.strftime('%Y%m%d')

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

# 4. Preparação da Query SQL (MERGE)
# O MERGE vai procurar pela nota fiscal e código do produto
query_merge = """
    MERGE dbo.DevolucaoBonificacao AS destino
    USING (VALUES (
        ?,?,?,?,?,
        ?,?,?,?
    )) AS origem (
        data_emissao, nota_fiscal, minha_empresa_nome_fantasia, situacao, total_mercadoria,
        codigo_produto, dados_adicionais_nf, descricao_produto, quantidade
    )
    ON destino.nota_fiscal = origem.nota_fiscal
    AND destino.codigo_produto = origem.codigo_produto

    WHEN MATCHED THEN UPDATE SET
        data_emissao = origem.data_emissao,
        minha_empresa_nome_fantasia = origem.minha_empresa_nome_fantasia,
        situacao = origem.situacao,
        total_mercadoria = origem.total_mercadoria,
        dados_adicionais_nf = origem.dados_adicionais_nf,
        descricao_produto = origem.descricao_produto,
        quantidade = origem.quantidade

    WHEN NOT MATCHED THEN
        INSERT (
            data_emissao, nota_fiscal, minha_empresa_nome_fantasia, situacao, total_mercadoria,
            codigo_produto, dados_adicionais_nf, descricao_produto, quantidade
        )
        VALUES (
            origem.data_emissao, origem.nota_fiscal, origem.minha_empresa_nome_fantasia, origem.situacao, origem.total_mercadoria,
            origem.codigo_produto, origem.dados_adicionais_nf, origem.descricao_produto, origem.quantidade
        );
"""

# 5. Criar a lista de tuplas para inserir tudo de uma vez
dados_para_inserir = []

for index, row in df.iterrows():
    # Mapeando as colunas exatas para Bonificação
    tupla_bruta = (
        row.get("data de emissao (completa)"),
        row.get("nota fiscal"),
        row.get("minha empresa (nome fantasia)"),
        row.get("situacao"),
        row.get("total de mercadoria"),
        row.get("codigo do produto"),
        row.get("dados adicionais para a nota fiscal"),
        row.get("descricao do produto"),
        row.get("soma de quantidade")
    )
    
    # O ESCUDO FINAL: limpando lixos
    lixos_para_ignorar = ['', 'NAN', 'NAT', 'N/D', 'NONE', 'MÊS NÃO INFORMADO']
    
    tupla_limpa = tuple(
        None if pd.isna(valor) or str(valor).strip().upper() in lixos_para_ignorar else valor 
        for valor in tupla_bruta
    )
    
    dados_para_inserir.append(tupla_limpa)

# 6. Executar em Lote e comitar
print(f"Inserindo/Atualizando {len(dados_para_inserir)} registros na tabela DevolucaoBonificacao...")
cursor.executemany(query_merge, dados_para_inserir)
conexao.commit()

# 7. Fechar conexão
cursor.close()
conexao.close()
print("Processo finalizado com sucesso! 🎉")