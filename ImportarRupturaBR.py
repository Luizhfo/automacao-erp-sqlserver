import pandas as pd
import pyodbc 
import unidecode 

# 1. Leitura e limpeza inicial
print("Lendo o arquivo Excel de Ruptura BR...")
# Ajuste o caminho e o nome do arquivo para o correto
df = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Rupturas_BR.xlsx", header=0)

# Padronizando o nome das colunas (removendo acentos, espaços duplos e deixando minúsculo)
df.columns = [unidecode.unidecode(c).lower().strip() for c in df.columns]

print(f"Total de linhas e colunas: {df.shape}")

# 2. Tratamento das Datas
colunas_data = [
    'dthr_gravacao' # Nome baseado na sua lista
]

print("Convertendo e formatando colunas de data para o SQL Server...")
limite_sql = pd.to_datetime('1753-01-01')

for col in colunas_data:
    if col in df.columns:
        # A MÁGICA DO dayfirst=True
        df[col] = pd.to_datetime(df[col], dayfirst=True, errors="coerce")
        df.loc[df[col] < limite_sql, col] = pd.NaT
        # Formato YYYYMMDD HH:MM:SS
        df[col] = df[col].dt.strftime('%Y%m%d %H:%M:%S')

# 3. Tratamento de Valores Financeiros e Quantidades (Moeda/Texto para Número)
# Adicionei todas as colunas de QTD e Valor aqui para blindar contra textos
colunas_numericas = [
    'qtd_digitada', 'qtd_pedida', 'qtd_falta_total', 'qtd_falta_venda', 
    'qtd_falta_bnf', 'qtd_estoque', 'vl_unitario', 'pr_condicao'
]

print("Limpando e convertendo colunas numéricas...")
for col in colunas_numericas:
    if col in df.columns:
        df[col] = df[col].astype(str)
        # Limpa possível R$
        df[col] = df[col].str.replace('R$', '', regex=False).str.strip()
        # Tira o ponto de milhar
        df[col] = df[col].str.replace('.', '', regex=False)
        # Troca a vírgula decimal por ponto
        df[col] = df[col].str.replace(',', '.', regex=False)
        # Converte para número
        df[col] = pd.to_numeric(df[col], errors='coerce')

# 4. Conexão com o Banco de Dados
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

# 5. Preparação da Query SQL (MERGE)
query_merge = """
    MERGE dbo.RupturaBR AS destino
    USING (VALUES (
        ?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?
    )) AS origem (
        id_pedido, id_cliente, razao_social, id_vendedor, vendedor, cod_externo, 
        id_produto, descricao_produto, qtd_digitada, qtd_pedida, qtd_falta_total, 
        qtd_falta_venda, qtd_falta_bnf, qtd_estoque, vl_unitario, pr_condicao, dthr_gravacao
    )
    ON destino.id_pedido = origem.id_pedido 
    AND destino.id_produto = origem.id_produto

    WHEN MATCHED THEN UPDATE SET
        id_cliente = origem.id_cliente,
        razao_social = origem.razao_social,
        id_vendedor = origem.id_vendedor,
        vendedor = origem.vendedor,
        cod_externo = origem.cod_externo,
        descricao_produto = origem.descricao_produto,
        qtd_digitada = origem.qtd_digitada,
        qtd_pedida = origem.qtd_pedida,
        qtd_falta_total = origem.qtd_falta_total,
        qtd_falta_venda = origem.qtd_falta_venda,
        qtd_falta_bnf = origem.qtd_falta_bnf,
        qtd_estoque = origem.qtd_estoque,
        vl_unitario = origem.vl_unitario,
        pr_condicao = origem.pr_condicao,
        dthr_gravacao = origem.dthr_gravacao

    WHEN NOT MATCHED THEN
        INSERT (
            id_pedido, id_cliente, razao_social, id_vendedor, vendedor, cod_externo, 
            id_produto, descricao_produto, qtd_digitada, qtd_pedida, qtd_falta_total, 
            qtd_falta_venda, qtd_falta_bnf, qtd_estoque, vl_unitario, pr_condicao, dthr_gravacao
        )
        VALUES (
            origem.id_pedido, origem.id_cliente, origem.razao_social, origem.id_vendedor, origem.vendedor, origem.cod_externo, 
            origem.id_produto, origem.descricao_produto, origem.qtd_digitada, origem.qtd_pedida, origem.qtd_falta_total, 
            origem.qtd_falta_venda, origem.qtd_falta_bnf, origem.qtd_estoque, origem.vl_unitario, origem.pr_condicao, origem.dthr_gravacao
        );
"""

# 6. Criar a lista de tuplas para inserir tudo de uma vez
dados_para_inserir = []

for index, row in df.iterrows():
    # Usei os nomes com base na sua lista original (pós unidecode/lower)
    # Lembre-se: se a descrição falhar, pode ser porque o seu Excel tem "Ddescirção" (com erro de digitação),
    # então o row.get precisaria ser "ddescircao_produto". Ajuste se necessário!
    tupla_bruta = (
        row.get("id_pedido"),
        row.get("id_cliente"),
        row.get("razao_social"),
        row.get("id_vendedor"),
        row.get("nm_vendedor"),
        row.get("cod_externo"),
        row.get("id_produto"),
        row.get("ds_produto"), # Se der vazio, mude para "ddescircao_produto"
        row.get("qtd_digitada"),
        row.get("qtd_pedida"),
        row.get("qtd_falta_total"),
        row.get("qtd_falta"),
        row.get("qtd_falta_bnf"),
        row.get("qtd_estoque"),
        row.get("vl_unitario"),
        row.get("pr_condicao"),
        row.get("dthr_gravacao")
    )
    
    # O ESCUDO FINAL: limpando lixos
    lixos_para_ignorar = ['', 'NAN', 'NAT', 'N/D', 'NONE', 'MÊS NÃO INFORMADO']
    
    tupla_limpa = tuple(
        None if pd.isna(valor) or str(valor).strip().upper() in lixos_para_ignorar else valor 
        for valor in tupla_bruta
    )
    
    dados_para_inserir.append(tupla_limpa)

# 7. Executar em Lote e comitar
print(f"Inserindo/Atualizando {len(dados_para_inserir)} registros na tabela RupturaBR...")
cursor.executemany(query_merge, dados_para_inserir)
conexao.commit()

# 8. Fechar conexão
cursor.close()
conexao.close()
print("Processo de Ruptura finalizado com sucesso! 🎉")