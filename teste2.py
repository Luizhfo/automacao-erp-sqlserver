import pandas as pd
import pyodbc 
import unidecode
import os

# =====================================================================
# FUNÇÃO DE HIGIENIZAÇÃO UNIVERSAL (VACINA CONTRA NUMPY, NAN E LIXOS)
# =====================================================================
def tratar_tupla_para_sql(tupla_bruta):
    lixos = ['', 'NAN', 'NAT', 'N/D', 'NONE', 'MÊS NÃO INFORMADO']
    tupla_limpa = []
    for v in tupla_bruta:
        # 1. Trata nulos do Pandas/Numpy
        if pd.isna(v) or str(v).strip().upper() in lixos:
            tupla_limpa.append(None)
        # 2. Converte tipos nativos do Numpy (int64, float64) para Python puro
        elif hasattr(v, 'item'):  
            tupla_limpa.append(v.item())
        else:
            tupla_limpa.append(v)
    return tuple(tupla_limpa)


# 1. Conexão com o Banco de Dados
print("Conectando ao banco de dados...")
conexao = pyodbc.connect(
    "Driver={ODBC Driver 17 for SQL Server};"
    "Server=192.168.1.141;"
    "Database=TESTE;"
    "UID=sa;"
    "PWD=Gin_adm1;"
)
cursor = conexao.cursor()
cursor.fast_executemany = True # Turbo ativado!
print("Conexão bem-sucedida com Turbo Ativado!")

limite_sql = pd.to_datetime('1753-01-01')

# =====================================================================
# 1. CARGA: BASE TESTE
# =====================================================================
print("\n--- INICIANDO BASE TESTE ---")
df_base = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\BaseTeste.xlsx", header=4)
if 0 in df_base.index:
    df_base = df_base.drop(index=0)
df_base = df_base.dropna(how='all')
df_base.columns = [unidecode.unidecode(str(c)).lower().strip() for c in df_base.columns]
print(f"Total de linhas lidas no Excel: {df_base.shape[0]}")

colunas_data = ['data da devolucao (completa)', 'data de inclusao (completa)', 'data do cancelamento (completa)', 
                'data do faturamento (completa)', 'lote e validade - data de fabricacao/producao (completa)', 
                'lote e validade - data de validade (completa)']

# CORREÇÃO COERCITIVA DE DATAS: Força virar data real ou NaT (que vira None na nossa função)
for col in colunas_data:
    if col in df_base.columns:
        df_base[col] = pd.to_datetime(df_base[col], errors="coerce")
        df_base.loc[df_base[col] < limite_sql, col] = pd.NaT
        # IMPORTANTE: Removido o .dt.strftime para enviar o objeto de data puro ou timestamp para o SQL

print("Limpando tabela BaseTeste...")
cursor.execute("TRUNCATE TABLE dbo.BaseTeste")
conexao.commit()

query_insert_base = """
    INSERT INTO dbo.BaseTeste (
        EmValidacao, NotaFiscal, ClienteNomeFantasia, Operacao, Situacao, Quantidade, CaracteristicaClienteRamoAtividade, CenarioFiscal, CFOP, DataDevolucao,
        DataInclusao, DataCancelamento, DataFaturamento, Tags, TotalNotaFiscal, Vendedor, TotalMercadoria, CodigoProduto, DescricaoProduto, Bairro,
        CaracteristicaLinhasProdutos, CEP, Cidade, ClienteRazaoSocial, CNPJ_CPF, CodigoEAN_GTIN, CodigoNCM, DataInclusaoAno, DataInclusaoDia, DataInclusaoMes,
        DataFaturamentoAno, DataFaturamentoDia, DataFaturamentoMes, EnderecoCompleto, EntregaEnderecoCompleto, Etapa, FamiliaProduto, DataFabricacao, DataValidade,
        NumeroLote, Marca, MinhaEmpresaCNPJ, MinhaEmpresaRazaoSocial, PesoBrutoItem, PesoLiquidoItem, QuantidadeVolumes, TransportadoraCNPJ_CPF,
        TransportadoraNomeFantasia, TransportadoraRazaoSocial, CaracteristicaLinhasProdutos2, Estado, ObservacoesPedido
    ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
"""

dados_base = []
for index, row in df_base.iterrows():
    v_em_val = row.get("em validacao")
    v_nf = row.get("nota fiscal")
    v_cod_prod = row.get("codigo do produto")
    v_lote = row.get("lote e validade - numero do lote")
    
    # Tratamento específico para as datas aceitarem None/NaT corretamente antes de ir para o higienizador
    def tratar_data(val):
        if pd.isna(val) or str(val).strip().upper() in ['NAN', 'NAT', 'N/D', 'NONE']:
            return None
        return val

    tupla_bruta = (
        None if pd.isna(v_em_val) else str(v_em_val).strip(), 
        None if pd.isna(v_nf) else str(v_nf).strip(), 
        row.get("cliente (nome fantasia)"), row.get("operacao"), row.get("situacao"), row.get("quantidade"), 
        row.get("caracteristica do cliente - ramo de atividade"), row.get("cenario fiscal"), row.get("cfop"), 
        tratar_data(row.get("data da devolucao (completa)")), 
        tratar_data(row.get("data de inclusao (completa)")), 
        tratar_data(row.get("data do cancelamento (completa)")), 
        tratar_data(row.get("data do faturamento (completa)")), 
        row.get("tags"), row.get("total da nota fiscal"), row.get("vendedor"), 
        row.get("total de mercadoria"), None if pd.isna(v_cod_prod) else str(v_cod_prod).strip(), row.get("descricao do produto"), row.get("bairro"),
        row.get("caracteristica - linhas dos produtos"), row.get("cep"), row.get("cidade"), row.get("cliente (razao social)"), 
        row.get("cnpj/cpf"), row.get("codigo ean (gtin)"), row.get("codigo ncm"), row.get("data de inclusao.ano"), 
        row.get("data de inclusao.dia"), row.get("data de inclusao.mes"), row.get("data do faturamento.ano"),
        row.get("data do faturamento.dia"), row.get("data do faturamento.mes"), row.get("endereco completo"), 
        row.get("entrega - endereco completo"), row.get("etapa"), row.get("familia de produto"), 
        tratar_data(row.get("lote e validade - data de fabricacao/producao (completa)")), 
        tratar_data(row.get("lote e validade - data de validade (completa)")), 
        None if pd.isna(v_lote) else str(v_lote).strip(), row.get("marca"), row.get("minha empresa (cnpj)"), 
        row.get("minha empresa (razao social)"), row.get("peso bruto do item (kg)"), row.get("peso liquido do item (kg)"), 
        row.get("quantidade de volumes"), row.get("transportadora (cnpj/cpf)"), row.get("transportadora (nome fantasia)"), 
        row.get("transportadora (razao social)"), row.get("caracteristica - linhas produtos"), row.get("estado"), 
        row.get("observacoes do pedido")
    )
    dados_base.append(tratar_tupla_para_sql(tupla_bruta))

print(f"Inserindo {len(dados_base)} registros na BaseTeste...")
cursor.executemany(query_insert_base, dados_base)
conexao.commit()
print("BaseTeste atualizada com sucesso!")

# =====================================================================
# 2. CARGA: DEVOLUÇÃO GERAL
# =====================================================================
print("\n--- INICIANDO DEVOLUÇÃO GERAL ---")
df_dev_geral = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Devolucao_Geral.xlsx", header=5) 

if 0 in df_dev_geral.index:
    df_dev_geral = df_dev_geral.drop(index=0)

df_dev_geral = df_dev_geral.dropna(how='all')
df_dev_geral.columns = [unidecode.unidecode(str(c)).lower().strip() for c in df_dev_geral.columns]
print(f"Total de linhas lidas no Excel: {df_dev_geral.shape[0]}")

colunas_data = ['data de registro (completa)']
for col in colunas_data:
    if col in df_dev_geral.columns:
        df_dev_geral[col] = pd.to_datetime(df_dev_geral[col], errors="coerce")
        df_dev_geral.loc[df_dev_geral[col] < limite_sql, col] = pd.NaT
        df_dev_geral[col] = df_dev_geral[col].dt.strftime('%Y%m%d')

print("Limpando tabela DevolucaoGeral...")
cursor.execute("TRUNCATE TABLE dbo.DevolucaoGeral")
conexao.commit()

query_insert_dev = """
    INSERT INTO dbo.DevolucaoGeral (
        nota_fiscal, codigo_produto, data_registro, nome_fantasia_cliente, conhecimento_transporte, minha_empresa, operacao, situacao,
        nota_devolucao, descricao_produto, cnpj_cpf, dados_adicionais_nf, dados_adicionais_item, total_mercadoria, desconto, valor_icms_st,
        frete, seguro, outras_despesas, valor_ipi, total_documento, valor_aprox_impostos, valor_icms, valor_pis, valor_cofins,
        valor_ipi_devolvido, quantity, valor_unitario
    ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
"""

dados_dev_geral = []
for index, row in df_dev_geral.iterrows():
    nota_bruta = row.get("nota fiscal")
    nota_fiscal_limpa = None if pd.isna(nota_bruta) else str(int(float(nota_bruta))).zfill(8) if str(nota_bruta).replace('.','',1).isdigit() else str(nota_bruta).strip().zfill(8)

    cod_bruto = row.get("codigo do produto")
    codigo_produto_limpo = None if pd.isna(cod_bruto) else str(int(float(cod_bruto))) if str(cod_bruto).replace('.','',1).isdigit() else str(cod_bruto).strip()

    tupla_bruta = (
        nota_fiscal_limpa, codigo_produto_limpo, row.get("data de registro (completa)"),
        row.get("fornecedor/cliente (nome fantasia)"), row.get("conhecimento de transporte"),
        row.get("minha empresa (nome fantasia)"), row.get("operacao"), row.get("situacao"),
        row.get("nota de devolucao"), row.get("descricao do produto"), row.get("fornecedor/cliente (cnpj/cpf)"),
        row.get("dados adicionais para a nota fiscal"), row.get("dados adicionais para o item da nota fiscal"),
        row.get("total de mercadoria"), row.get("desconto"), row.get("valor do icms st"),
        row.get("frete"), row.get("seguro"), row.get("outras despesas acessorias"),
        row.get("valor do ipi"), row.get("total do documento fiscal"), row.get("valor aprox. dos impostos"),
        row.get("valor do icms"), row.get("valor do pis"), row.get("valor do cofins"),
        row.get("valor do ipi devolvido"), row.get("quantidade"), row.get("valor unitario")
    )
    dados_dev_geral.append(tratar_tupla_para_sql(tupla_bruta))

print(f"Inserindo {len(dados_dev_geral)} registros na DevolucaoGeral...")
cursor.executemany(query_insert_dev, dados_dev_geral)
conexao.commit()
print("DevolucaoGeral atualizada com sucesso!")

# =====================================================================
# 3. CARGA: DEVOLUÇÃO BONIFICAÇÃO
# =====================================================================
print("\n--- INICIANDO DEVOLUÇÃO BONIFICAÇÃO ---")
df_dev_bonif = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Devolucao_Bonificacao.xlsx", header=5) 
if 0 in df_dev_bonif.index:
    df_dev_bonif = df_dev_bonif.drop(index=0)
df_dev_bonif = df_dev_bonif.dropna(how='all')
df_dev_bonif.columns = [unidecode.unidecode(str(c)).lower().strip() for c in df_dev_bonif.columns]
print(f"Total de linhas lidas no Excel: {df_dev_bonif.shape[0]}")

colunas_data = ['data de emissao (completa)']
for col in colunas_data:
    if col in df_dev_bonif.columns:
        df_dev_bonif[col] = pd.to_datetime(df_dev_bonif[col], errors="coerce")
        df_dev_bonif.loc[df_dev_bonif[col] < limite_sql, col] = pd.NaT
        df_dev_bonif[col] = df_dev_bonif[col].dt.strftime('%Y%m%d')

print("Limpando tabela DevolucaoBonificacao...")
cursor.execute("TRUNCATE TABLE dbo.DevolucaoBonificacao")
conexao.commit()

query_insert_bonif = """
    INSERT INTO dbo.DevolucaoBonificacao (
        data_emissao, nota_fiscal, minha_empresa_nome_fantasia, situacao, total_mercadoria,
        codigo_produto, dados_adicionais_nf, descricao_produto, quantidade
    ) VALUES (?,?,?,?,?,?,?,?,?)
"""

dados_dev_bonif = []
for index, row in df_dev_bonif.iterrows():
    nota_bruta = row.get("nota fiscal")
    nota_fiscal_limpa = None if pd.isna(nota_bruta) else str(int(float(nota_bruta))).zfill(8) if str(nota_bruta).replace('.','',1).isdigit() else str(nota_bruta).strip().zfill(8)

    cod_bruto = row.get("codigo do produto")
    codigo_produto_limpo = None if pd.isna(cod_bruto) else str(int(float(cod_bruto))) if str(cod_bruto).replace('.','',1).isdigit() else str(cod_bruto).strip()

    tupla_bruta = (
        row.get("data de emissao (completa)"), nota_fiscal_limpa, row.get("minha empresa (nome fantasia)"),
        row.get("situacao"), row.get("total de mercadoria"), codigo_produto_limpo, 
        row.get("dados adicionais para a nota fiscal"), row.get("descricao do produto"), row.get("soma de quantidade")
    )
    dados_dev_bonif.append(tratar_tupla_para_sql(tupla_bruta))

print(f"Inserindo {len(dados_dev_bonif)} registros na DevolucaoBonificacao...")
cursor.executemany(query_insert_bonif, dados_dev_bonif)
conexao.commit()
print("DevolucaoBonificacao atualizada com sucesso!")

# =====================================================================
# 4. CARGA: PEDIDOS FBS BR
# =====================================================================
print("\n--- INICIANDO PEDIDOS FBS BR ---")
df_ped_br = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Pedidos_FBS_BR.xlsx", header=0)
df_ped_br = df_ped_br.dropna(how='all')
df_ped_br.columns = [unidecode.unidecode(str(c)).lower().strip() for c in df_ped_br.columns]

colunas_data_ped = ['data pedido', 'data de gravacao pedido']
for col in colunas_data_ped:
    if col in df_ped_br.columns:
        df_ped_br[col] = pd.to_datetime(df_ped_br[col], dayfirst=True, errors="coerce")
        df_ped_br.loc[df_ped_br[col] < limite_sql, col] = pd.NaT
        df_ped_br[col] = df_ped_br[col].dt.strftime('%Y%m%d %H:%M:%S')

colunas_moeda = ['valor pedido total', 'valor flex pedido total', 'valor pedido total faturado']
for col in colunas_moeda:
    if col in df_ped_br.columns:
        df_ped_br[col] = df_ped_br[col].astype(str).str.replace('R$', '', regex=False).str.strip().str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
        df_ped_br[col] = pd.to_numeric(df_ped_br[col], errors='coerce')

query_merge_ped_br = """
    MERGE dbo.PedidosFBS_BR AS destino
    USING (VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)) AS origem (
        codigo_pedido_fbs, codigo_pedido_faturado, numero_nota_fiscal, codigo_cliente, razao_social_cliente, nome_fantasia_cliente, cnpj_cliente, codigo_vendedor,
        nome_vendedor, nome_televenda, status_pedido, condicao_pagamento, data_pedido, data_gravacao_pedido, origem_pedido, valor_pedido_total,
        valor_flex_pedido_total, valor_pedido_total_faturado
    ) ON destino.codigo_pedido_fbs = origem.codigo_pedido_fbs

    WHEN MATCHED THEN UPDATE SET
        codigo_pedido_faturado = origem.codigo_pedido_faturado, numero_nota_fiscal = origem.numero_nota_fiscal, codigo_cliente = origem.codigo_cliente,
        razao_social_cliente = origem.razao_social_cliente, nome_fantasia_cliente = origem.nome_fantasia_cliente, cnpj_cliente = origem.cnpj_cliente,
        codigo_vendedor = origem.codigo_vendedor, nome_vendedor = origem.nome_vendedor, nome_televenda = origem.nome_televenda, status_pedido = origem.status_pedido,
        condicao_pagamento = origem.condicao_pagamento, data_pedido = origem.data_pedido, data_gravacao_pedido = origem.data_gravacao_pedido,
        origem_pedido = origem.origem_pedido, valor_pedido_total = origem.valor_pedido_total, valor_flex_pedido_total = origem.valor_flex_pedido_total,
        valor_pedido_total_faturado = origem.valor_pedido_total_faturado
    WHEN NOT MATCHED THEN INSERT (
        codigo_pedido_fbs, codigo_pedido_faturado, numero_nota_fiscal, codigo_cliente, razao_social_cliente, nome_fantasia_cliente, cnpj_cliente, codigo_vendedor,
        nome_vendedor, nome_televenda, status_pedido, condicao_pagamento, data_pedido, data_gravacao_pedido, origem_pedido, valor_pedido_total,
        valor_flex_pedido_total, valor_pedido_total_faturado
    ) VALUES (
        origem.codigo_pedido_fbs, origem.codigo_pedido_faturado, origem.numero_nota_fiscal, origem.codigo_cliente, origem.razao_social_cliente, origem.nome_fantasia_cliente, origem.cnpj_cliente, origem.codigo_vendedor,
        origem.nome_vendedor, origem.nome_televenda, origem.status_pedido, origem.condicao_pagamento, origem.data_pedido, origem.data_gravacao_pedido, origem.origem_pedido, origem.valor_pedido_total,
        origem.valor_flex_pedido_total, origem.valor_pedido_total_faturado
    );
"""

dados_ped_br = []
for index, row in df_ped_br.iterrows():
    tupla_bruta = (
        row.get("codigo pedido fbs"), row.get("codigo pedido faturado"), row.get("numero nota fiscal"), row.get("codigo cliente"),
        row.get("razao social cliente"), row.get("nome fantasia cliente"), row.get("cnpj cliente"), row.get("codigo vendedor"),
        row.get("nome vendedor"), row.get("nome televenda"), row.get("status pedido"), row.get("condicao de pagamento"),
        row.get("data pedido"), row.get("data de gravacao pedido"), row.get("origem pedido"), row.get("valor pedido total"),
        row.get("valor flex pedido total"), row.get("valor pedido total faturado")
    )
    dados_ped_br.append(tratar_tupla_para_sql(tupla_bruta))

print(f"Mergeando {len(dados_ped_br)} registros em PedidosFBS_BR...")
cursor.executemany(query_merge_ped_br, dados_ped_br)
conexao.commit()
print("PedidosFBS_BR atualizada com sucesso!")

# =====================================================================
# 5. CARGA: PEDIDOS FBS ES
# =====================================================================
print("\n--- INICIANDO PEDIDOS FBS ES ---")
df_ped_es = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Pedidos_FBS_ES.xlsx", header=0)
df_ped_es = df_ped_es.dropna(how='all')
df_ped_es.columns = [unidecode.unidecode(str(c)).lower().strip() for c in df_ped_es.columns]

for col in colunas_data_ped:
    if col in df_ped_es.columns:
        df_ped_es[col] = pd.to_datetime(df_ped_es[col], dayfirst=True, errors="coerce")
        df_ped_es.loc[df_ped_es[col] < limite_sql, col] = pd.NaT
        df_ped_es[col] = df_ped_es[col].dt.strftime('%Y%m%d %H:%M:%S')

for col in colunas_moeda:
    if col in df_ped_es.columns:
        df_ped_es[col] = df_ped_es[col].astype(str).str.replace('R$', '', regex=False).str.strip().str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
        df_ped_es[col] = pd.to_numeric(df_ped_es[col], errors='coerce')

query_merge_ped_es = query_merge_ped_br.replace("PedidosFBS_BR", "PedidosFBS_ES")

dados_ped_es = []
for index, row in df_ped_es.iterrows():
    tupla_bruta = (
        row.get("codigo pedido fbs"), row.get("codigo pedido faturado"), row.get("numero nota fiscal"), row.get("codigo cliente"),
        row.get("razao social cliente"), row.get("nome fantasia cliente"), row.get("cnpj cliente"), row.get("codigo vendedor"),
        row.get("nome vendedor"), row.get("nome televenda"), row.get("status pedido"), row.get("condicao de pagamento"),
        row.get("data pedido"), row.get("data de gravacao pedido"), row.get("origem pedido"), row.get("valor pedido total"),
        row.get("valor flex pedido total"), row.get("valor pedido total faturado")
    )
    dados_ped_es.append(tratar_tupla_para_sql(tupla_bruta))

print(f"Mergeando {len(dados_ped_es)} registros em PedidosFBS_ES...")
cursor.executemany(query_merge_ped_es, dados_ped_es)
conexao.commit()
print("PedidosFBS_ES atualizada com sucesso!")

# =====================================================================
# 6. CARGA: RUPTURAS BR
# =====================================================================
print("\n--- INICIANDO RUPTURAS BR ---")
df_rup_br = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Rupturas_BR.xlsx", header=0)
df_rup_br = df_rup_br.dropna(how='all')
df_rup_br.columns = [unidecode.unidecode(str(c)).lower().strip() for c in df_rup_br.columns]

colunas_data_rup = ['dthr_gravacao']
for col in colunas_data_rup:
    if col in df_rup_br.columns:
        df_rup_br[col] = pd.to_datetime(df_rup_br[col], dayfirst=True, errors="coerce")
        df_rup_br.loc[df_rup_br[col] < limite_sql, col] = pd.NaT
        df_rup_br[col] = df_rup_br[col].dt.strftime('%Y%m%d %H:%M:%S')

colunas_numericas = ['qtd_digitada', 'qtd_pedida', 'qtd_falta_total', 'qtd_falta_venda', 'qtd_falta_bnf', 'qtd_estoque', 'vl_unitario', 'pr_condicao']
for col in colunas_numericas:
    if col in df_rup_br.columns:
        df_rup_br[col] = df_rup_br[col].astype(str).str.replace('R$', '', regex=False).str.strip().str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
        df_rup_br[col] = pd.to_numeric(df_rup_br[col], errors='coerce')

query_merge_rup_br = """
    MERGE dbo.RupturaBR AS destino
    USING (VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)) AS origem (
        id_pedido, id_cliente, razao_social, id_vendedor, vendedor, cod_externo, id_produto, descricao_produto, qtd_digitada, qtd_pedida, 
        qtd_falta_total, qtd_falta_venda, qtd_falta_bnf, qtd_estoque, vl_unitario, pr_condicao, dthr_gravacao
    ) ON destino.id_pedido = origem.id_pedido AND destino.id_produto = origem.id_produto

    WHEN MATCHED THEN UPDATE SET
        id_cliente = origem.id_cliente, razao_social = origem.razao_social, id_vendedor = origem.id_vendedor, vendedor = origem.vendedor,
        cod_externo = origem.cod_externo, descricao_produto = origem.descricao_produto, qtd_digitada = origem.qtd_digitada, qtd_pedida = origem.qtd_pedida,
        qtd_falta_total = origem.qtd_falta_total, qtd_falta_venda = origem.qtd_falta_venda, qtd_falta_bnf = origem.qtd_falta_bnf, qtd_estoque = origem.qtd_estoque,
        vl_unitario = origem.vl_unitario, pr_condicao = origem.pr_condicao, dthr_gravacao = origem.dthr_gravacao
    WHEN NOT MATCHED THEN INSERT (
        id_pedido, id_cliente, razao_social, id_vendedor, vendedor, cod_externo, id_produto, descricao_produto, qtd_digitada, qtd_pedida, 
        qtd_falta_total, qtd_falta_venda, qtd_falta_bnf, qtd_estoque, vl_unitario, pr_condicao, dthr_gravacao
    ) VALUES (
        origem.id_pedido, origem.id_cliente, origem.razao_social, origem.id_vendedor, origem.vendedor, origem.cod_externo, origem.id_produto, origem.descricao_produto, origem.qtd_digitada, origem.qtd_pedida, 
        origem.qtd_falta_total, origem.qtd_falta_venda, origem.qtd_falta_bnf, origem.qtd_estoque, origem.vl_unitario, origem.pr_condicao, origem.dthr_gravacao
    );
"""

dados_rup_br = []
for index, row in df_rup_br.iterrows():
    tupla_bruta = (
        row.get("id_pedido"), row.get("id_cliente"), row.get("razao_social"), row.get("id_vendedor"), row.get("nm_vendedor"), row.get("cod_externo"),
        row.get("id_produto"), row.get("ds_produto"), row.get("qtd_digitada"), row.get("qtd_pedida"), row.get("qtd_falta_total"), row.get("qtd_falta"),
        row.get("qtd_falta_bnf"), row.get("qtd_estoque"), row.get("vl_unitario"), row.get("pr_condicao"), row.get("dthr_gravacao")
    )
    dados_rup_br.append(tratar_tupla_para_sql(tupla_bruta))

print(f"Mergeando {len(dados_rup_br)} registros na RupturaBR...")
cursor.executemany(query_merge_rup_br, dados_rup_br)
conexao.commit()
print("RupturaBR atualizada com sucesso!")

# =====================================================================
# 7. CARGA: RUPTURAS ES
# =====================================================================
print("\n--- INICIANDO RUPTURAS ES ---")
df_rup_es = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\Rupturas_ES.xlsx", header=0)
df_rup_es = df_rup_es.dropna(how='all')
df_rup_es.columns = [unidecode.unidecode(str(c)).lower().strip() for c in df_rup_es.columns]

for col in colunas_data_rup:
    if col in df_rup_es.columns:
        df_rup_es[col] = pd.to_datetime(df_rup_es[col], dayfirst=True, errors="coerce")
        df_rup_es.loc[df_rup_es[col] < limite_sql, col] = pd.NaT
        df_rup_es[col] = df_rup_es[col].dt.strftime('%Y%m%d %H:%M:%S')

for col in colunas_numericas:
    if col in df_rup_es.columns:
        df_rup_es[col] = df_rup_es[col].astype(str).str.replace('R$', '', regex=False).str.strip().str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
        df_rup_es[col] = pd.to_numeric(df_rup_es[col], errors='coerce')

query_merge_rup_es = query_merge_rup_br.replace("RupturaBR", "RupturaES")

dados_rup_es = []
for index, row in df_rup_es.iterrows():
    tupla_bruta = (
        row.get("id_pedido"), row.get("id_cliente"), row.get("razao_social"), row.get("id_vendedor"), row.get("nm_vendedor"), row.get("cod_externo"),
        row.get("id_produto"), row.get("ds_produto"), row.get("qtd_digitada"), row.get("qtd_pedida"), row.get("qtd_falta_total"), row.get("qtd_falta"),
        row.get("qtd_falta_bnf"), row.get("qtd_estoque"), row.get("vl_unitario"), row.get("pr_condicao"), row.get("dthr_gravacao")
    )
    dados_rup_es.append(tratar_tupla_para_sql(tupla_bruta))

print(f"Mergeando {len(dados_rup_es)} registros na RupturaES...")
cursor.executemany(query_merge_rup_es, dados_rup_es)
conexao.commit()
print("RupturaES updated!")

# =====================================================================
# FINALIZAÇÃO
# =====================================================================
cursor.close()
conexao.close()
print("\n🎉 Processo Megazord finalizado com sucesso e SEM FANTASMAS! 🎉")