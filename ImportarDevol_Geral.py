import pandas as pd
import pyodbc 
import unidecode 

# =====================================================================
# 1. LEITURA E LIMPEZA DO EXCEL
# =====================================================================
print("Lendo o arquivo Excel baixado pelo Selenium...")
# Caminho do Excel novo que o Selenium baixa
df = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Devolucao_Geral.xlsx", header=5) 
df = df.drop(index=0)

# Padronizando o nome das colunas
df.columns = [unidecode.unidecode(c).lower().strip() for c in df.columns]
print(f"Total de linhas lidas no Excel: {df.shape[0]}")

# =====================================================================
# 2. TRATAMENTO DE DATAS
# =====================================================================
colunas_data = ['data de registro (completa)']
limite_sql = pd.to_datetime('1753-01-01')

print("Formatando colunas de data...")
for col in colunas_data:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], errors="coerce")
        df.loc[df[col] < limite_sql, col] = pd.NaT
        df[col] = df[col].dt.strftime('%Y%m%d')

# =====================================================================
# 3. CONEXÃO COM O BANCO DE DADOS
# =====================================================================
print("Conectando ao SQL Server...")
conexao = pyodbc.connect(
    "Driver={ODBC Driver 17 for SQL Server};"
    "Server=192.168.1.141;"
    "Database=TESTE;"
    "UID=sa;"
    "PWD=Gin_adm1;"
)
cursor = conexao.cursor()
print("Conexão bem-sucedida!")

# =====================================================================
# 4. A MÁGICA: INSERIR APENAS O QUE NÃO EXISTE (Sem apagar nada!)
# =====================================================================
query_insert_if_not_exists = """
    MERGE dbo.DevolucaoGeral AS destino
    USING (VALUES (
        ?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?
    )) AS origem (
        data_registro, nome_fantasia_cliente, nota_fiscal, conhecimento_transporte, minha_empresa, operacao,
        situacao, total_mercadoria, desconto, valor_icms_st, frete, seguro, outras_despesas, valor_ipi, total_documento, 
        valor_aprox_impostos, valor_icms, valor_pis, valor_cofins, valor_ipi_devolvido, dados_adicionais_nf, dados_adicionais_item,
        nota_devolucao, codigo_produto, descricao_produto, quantidade, valor_unitario, cnpj_cpf
    )
    ON destino.nota_fiscal = origem.nota_fiscal
    AND destino.codigo_produto = origem.codigo_produto

    -- SE NÃO EXISTIR NO BANCO, ELE INSERE A LINHA NOVA
    WHEN NOT MATCHED THEN
        INSERT (
            data_registro, nome_fantasia_cliente, nota_fiscal, conhecimento_transporte, minha_empresa, operacao,
            situacao, total_mercadoria, desconto, valor_icms_st, frete, seguro, outras_despesas, valor_ipi, total_documento, 
            valor_aprox_impostos, valor_icms, valor_pis, valor_cofins, valor_ipi_devolvido, dados_adicionais_nf, dados_adicionais_item,
            nota_devolucao, codigo_produto, descricao_produto, quantidade, valor_unitario, cnpj_cpf
        )
        VALUES (
            origem.data_registro, origem.nome_fantasia_cliente, origem.nota_fiscal, origem.conhecimento_transporte, origem.minha_empresa, origem.operacao,
            origem.situacao, origem.total_mercadoria, origem.desconto, origem.valor_icms_st, origem.frete, origem.seguro, origem.outras_despesas, origem.valor_ipi, origem.total_documento, 
            origem.valor_aprox_impostos, origem.valor_icms, origem.valor_pis, origem.valor_cofins, origem.valor_ipi_devolvido, origem.dados_adicionais_nf, origem.dados_adicionais_item,
            origem.nota_devolucao, origem.codigo_produto, origem.descricao_produto, origem.quantidade, origem.valor_unitario, origem.cnpj_cpf
        );
"""

# =====================================================================
# 5. MONTAGEM DA LISTA E BLINDAGEM DE DADOS
# =====================================================================
dados_para_inserir = []

for index, row in df.iterrows():
    
    # Blindagem de Nota e Produto
    nota_bruta = row.get("nota fiscal")
    if pd.isna(nota_bruta) or str(nota_bruta).strip().upper() in ['', 'NAN', 'NAT', 'NONE']:
        nota_fiscal_limpa = None
    else:
        try:
            nota_fiscal_limpa = str(int(float(nota_bruta))).zfill(8)
        except:
            nota_fiscal_limpa = str(nota_bruta).strip().zfill(8)

    cod_bruto = row.get("codigo do produto")
    if pd.isna(cod_bruto) or str(cod_bruto).strip().upper() in ['', 'NAN', 'NAT', 'NONE']:
        codigo_produto_limpo = None
    else:
        codigo_produto_limpo = str(cod_bruto).strip().replace(".0", "")

    # Mapeamento da Tupla
    tupla_bruta = (
        row.get("data de registro (completa)"),
        row.get("fornecedor/cliente (nome fantasia)"),
        nota_fiscal_limpa,
        row.get("conhecimento de transporte"),
        row.get("minha empresa (nome fantasia)"),
        row.get("operacao"),
        row.get("situacao"),
        row.get("total de mercadoria"),
        row.get("desconto"),
        row.get("valor do icms st"),
        row.get("frete"),
        row.get("seguro"),
        row.get("outras despesas acessorias"),
        row.get("valor do ipi"),
        row.get("total do documento fiscal"),
        row.get("valor aprox. dos impostos"),
        row.get("valor do icms"),
        row.get("valor do pis"),
        row.get("valor do cofins"),
        row.get("valor do ipi devolvido"),
        row.get("dados adicionais para a nota fiscal"),
        row.get("dados adicionais para o item da nota fiscal"),
        row.get("nota de devolucao"),
        codigo_produto_limpo,
        row.get("descricao do produto"),
        row.get("quantidade"),
        row.get("valor unitario"),
        row.get("fornecedor/cliente (cnpj/cpf)")
    )
    
    lixos_para_ignorar = ['', 'NAN', 'NAT', 'N/D', 'NONE', 'MÊS NÃO INFORMADO']
    tupla_limpa = tuple(
        None if pd.isna(valor) or str(valor).strip().upper() in lixos_para_ignorar else valor 
        for valor in tupla_bruta
    )
    
    dados_para_inserir.append(tupla_limpa)

# =====================================================================
# 6. ENVIO PARA O BANCO DE DADOS
# =====================================================================
print("Analisando o que é novo e inserindo no banco...")
cursor.executemany(query_insert_if_not_exists, dados_para_inserir)
conexao.commit()

cursor.close()
conexao.close()
print("🎉 Processo finalizado! O banco manteve o que já tinha e só guardou as novidades.")