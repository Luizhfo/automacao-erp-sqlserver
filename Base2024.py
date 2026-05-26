import pandas as pd
import pyodbc 
import unidecode 

# =====================================================================
# FUNÇÃO ESCUDO PARA NÚMEROS (Limpa sujeira e vírgulas do Excel)
# =====================================================================
def limpar_numero(valor):
    if pd.isna(valor) or str(valor).strip().upper() in ['', 'NAN', 'NAT', 'N/D', 'NONE', '-']:
        return None
    try:
        return float(valor) # Se já for um número puro, beleza
    except:
        # Se for texto, tenta limpar o padrão brasileiro (1.500,50 vira 1500.50)
        v_str = str(valor).strip().replace('R$', '').replace(' ', '')
        if ',' in v_str and '.' in v_str:
            v_str = v_str.replace('.', '').replace(',', '.')
        elif ',' in v_str:
            v_str = v_str.replace(',', '.')
        try:
            return float(v_str)
        except:
            return None # Se for um texto muito louco, manda vazio pro banco não quebrar

# =====================================================================
# 1. LEITURA E LIMPEZA DO EXCEL
# =====================================================================
print("Lendo o arquivo Excel do novo relatório...")
df = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Automações em python\atualizar BI novo\Base Primam 2024 NÃO MEXER.xlsx", header=0) 

# Padronizando o nome das colunas
df.columns = [unidecode.unidecode(str(c)).lower().strip() for c in df.columns]
print(f"Total de linhas lidas no Excel: {df.shape[0]}")

# =====================================================================
# 2. TRATAMENTO DE DATAS (Com correção para o formato Brasileiro)
# =====================================================================
colunas_data = ['data', 'prev. entrega', 'entrega', 'nf-e emissao', 'nfs-e emissao']
limite_sql = pd.to_datetime('1753-01-01')

print("Formatando colunas de data...")
for col in colunas_data:
    if col in df.columns:
        # O dayfirst=True resolve aquele aviso chato que deu no seu terminal
        df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=True)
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
# 4. A MÁGICA: MERGE 
# =====================================================================
query_insert_if_not_exists = """
    MERGE dbo.Base2024 AS destino
    USING (VALUES (
        ?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?
    )) AS origem (
        produto, produto_servico_composicao, documento, nr_documento, cliente, nome_fantasia, descricao_reduzida,
        produto_servico_composicao_2, referencia, custo_unitario, valor_unitario_sub, total, quantidade, desconto,
        valor_total, custo_total, perc_margem, valor_devolucao, vendedor, parceria, data_registro, empresa_cadastro,
        finalidade, prev_entrega, entrega, nr_nfe, nr_nfse, classificacao, marca, colecao, tipo_cliente, aplicacao,
        num_cfe_sat, ramo_atividade, unid, obra, obra_descricao, etapa, etapa_descricao, movimentacao, custo_medio,
        custo_aquisicao, custo_medio_total, custo_aquisicao_total, email, nfe_emissao, nfse_emissao, nr_caixa, cnpj,
        empresa_cadastro_2, cidade_uf, codigo_transportadora, transportadora, tag, k, ean, tag1, tag2, tag3, tag4, tag5, g
    )
    ON destino.nr_documento = origem.nr_documento
    AND destino.produto = origem.produto

    WHEN NOT MATCHED THEN
        INSERT (
            produto, produto_servico_composicao, documento, nr_documento, cliente, nome_fantasia, descricao_reduzida,
            produto_servico_composicao_2, referencia, custo_unitario, valor_unitario_sub, total, quantidade, desconto,
            valor_total, custo_total, perc_margem, valor_devolucao, vendedor, parceria, data_registro, empresa_cadastro,
            finalidade, prev_entrega, entrega, nr_nfe, nr_nfse, classificacao, marca, colecao, tipo_cliente, aplicacao,
            num_cfe_sat, ramo_atividade, unid, obra, obra_descricao, etapa, etapa_descricao, movimentacao, custo_medio,
            custo_aquisicao, custo_medio_total, custo_aquisicao_total, email, nfe_emissao, nfse_emissao, nr_caixa, cnpj,
            empresa_cadastro_2, cidade_uf, codigo_transportadora, transportadora, tag, k, ean, tag1, tag2, tag3, tag4, tag5, g
        )
        VALUES (
            origem.produto, origem.produto_servico_composicao, origem.documento, origem.nr_documento, origem.cliente, origem.nome_fantasia, origem.descricao_reduzida,
            origem.produto_servico_composicao_2, origem.referencia, origem.custo_unitario, origem.valor_unitario_sub, origem.total, origem.quantidade, origem.desconto,
            origem.valor_total, origem.custo_total, origem.perc_margem, origem.valor_devolucao, origem.vendedor, origem.parceria, origem.data_registro, origem.empresa_cadastro,
            origem.finalidade, origem.prev_entrega, origem.entrega, origem.nr_nfe, origem.nr_nfse, origem.classificacao, origem.marca, origem.colecao, origem.tipo_cliente, origem.aplicacao,
            origem.num_cfe_sat, origem.ramo_atividade, origem.unid, origem.obra, origem.obra_descricao, origem.etapa, origem.etapa_descricao, origem.movimentacao, origem.custo_medio,
            origem.custo_aquisicao, origem.custo_medio_total, origem.custo_aquisicao_total, origem.email, origem.nfe_emissao, origem.nfse_emissao, origem.nr_caixa, origem.cnpj,
            origem.empresa_cadastro_2, origem.cidade_uf, origem.codigo_transportadora, origem.transportadora, origem.tag, origem.k, origem.ean, origem.tag1, origem.tag2, origem.tag3, origem.tag4, origem.tag5, origem.g
        );
"""

# =====================================================================
# 5. MONTAGEM DA LISTA E BLINDAGEM DE DADOS
# =====================================================================
dados_para_inserir = []

for index, row in df.iterrows():
    
    doc_bruto = row.get("nr. documento")
    nr_documento_limpo = None if pd.isna(doc_bruto) else str(doc_bruto).strip().replace(".0", "")
    
    prod_bruto = row.get("produto")
    produto_limpo = None if pd.isna(prod_bruto) else str(prod_bruto).strip().replace(".0", "")

    # Mapeamento Gigante das 62 Colunas - AGORA BLINDANDO OS NÚMEROS!
    tupla_bruta = (
        produto_limpo,
        row.get("produto/servico/composicao"),
        row.get("documento"),
        nr_documento_limpo,
        row.get("cliente"),
        row.get("nome fantasia"),
        row.get("descricao reduzida"),
        row.get("produto/servico/composicao.1"), 
        row.get("referencia"),
        
        # --- APLICANDO A LIMPEZA DE NÚMEROS AQUI ---
        limpar_numero(row.get("custo unitario")),
        limpar_numero(row.get("valor unitario sub")),
        limpar_numero(row.get("total")),
        limpar_numero(row.get("quantidade")),
        limpar_numero(row.get("desconto")),
        limpar_numero(row.get("valor total")),
        limpar_numero(row.get("custo total")),
        limpar_numero(row.get("% margem")),
        limpar_numero(row.get("valor devolucao")),
        # -------------------------------------------
        
        row.get("vendedor"),
        row.get("parceria"),
        row.get("data"),
        row.get("empresa cadastro"),
        row.get("finalidade"),
        row.get("prev. entrega"),
        row.get("entrega"),
        row.get("nr. nf-e"),
        row.get("nr. nfs-e"),
        row.get("classificacao"),
        row.get("marca"),
        row.get("colecao"),
        row.get("tipo cliente"),
        row.get("aplicacao"),
        row.get("num. cfe/sat"),
        row.get("ramo de atividade"),
        row.get("unid."),
        row.get("obra"),
        row.get("obra descricao"),
        row.get("etapa"),
        row.get("etapa descricao"),
        row.get("movimentacao"),
        
        # --- MAIS NÚMEROS BLINDADOS ---
        limpar_numero(row.get("custo medio")),
        limpar_numero(row.get("custo aquisicao")),
        limpar_numero(row.get("custo medio total")),
        limpar_numero(row.get("custo aquisicao total")),
        # ------------------------------
        
        row.get("e-mail"),
        row.get("nf-e emissao"),
        row.get("nfs-e emissao"),
        row.get("nr. caixa"),
        row.get("cnpj"),
        row.get("empresa cadastro.1"), 
        row.get("cidade uf"),
        row.get("codigo da transportadora"),
        row.get("transportadora"),
        row.get("tag"),
        row.get("k"),
        row.get("ean"),
        row.get("tag1"),
        row.get("tag2"),
        row.get("tag3"),
        row.get("tag4"),
        row.get("tag5"),
        row.get("g")
    )
    
    lixos_para_ignorar = ['', 'NAN', 'NAT', 'N/D', 'NONE']
    tupla_limpa = tuple(
        None if pd.isna(valor) or str(valor).strip().upper() in lixos_para_ignorar else valor 
        for valor in tupla_bruta
    )
    
    dados_para_inserir.append(tupla_limpa)

# =====================================================================
# 6. ENVIO PARA O BANCO DE DADOS
# =====================================================================
print(f"Analisando e inserindo {len(dados_para_inserir)} registros...")
cursor.executemany(query_insert_if_not_exists, dados_para_inserir)
conexao.commit()

cursor.close()
conexao.close()
print("🎉 Processo finalizado com sucesso! Novo relatório blindado e atualizado.")