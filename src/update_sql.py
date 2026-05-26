import pandas as pd
import pyodbc
import unidecode
from dotenv import load_dotenv
import os
from pathlib import Path
BASE_DIR = Path(__file__).resolve().parent.parent
PASTA_DADOS = BASE_DIR / "data"

pasta_destino = str(PASTA_DADOS)
# Carrega variáveis do .env

load_dotenv()

# =========================
# CONFIGURAÇÕES
# =========================

ARQUIVO_EXCEL = "BaseTeste.xlsx"

server = os.getenv("SQL_SERVER")
database = os.getenv("SQL_DATABASE")
username = os.getenv("SQL_USER")
password = os.getenv("SQL_PASSWORD")

# =========================
# LEITURA DO EXCEL
# =========================

print("Lendo o arquivo Excel...")

df = pd.read_excel(
    f"{BASE_DIR}/BaseTeste.xlsx",
    header=4
)

df = df.drop(index=0)

df.columns = [
    unidecode.unidecode(c).lower().strip()
    for c in df.columns
]

print(f"Total de linhas e colunas: {df.shape}")

# =========================
# TRATAMENTO DAS DATAS
# =========================

colunas_data = [
    'data da devolucao (completa)',
    'data de inclusao (completa)',
    'data do cancelamento (completa)',
    'data do faturamento (completa)',
    'lote e validade - data de fabricacao/producao (completa)',
    'lote e validade - data de validade (completa)'
]

print("Convertendo e formatando colunas de data para o SQL Server...")

limite_sql = pd.to_datetime('1753-01-01')

for col in colunas_data:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], errors="coerce")
        df.loc[df[col] < limite_sql, col] = pd.NaT
        df[col] = df[col].dt.strftime('%Y%m%d')

# =========================
# CONEXÃO SQL SERVER
# =========================

print("Conectando ao banco de dados...")

conexao = pyodbc.connect(
    f"Driver={{ODBC Driver 17 for SQL Server}};"
    f"Server={server};"
    f"Database={database};"
    f"UID={username};"
    f"PWD={password};"
)

cursor = conexao.cursor()

print("Conexão bem-sucedida!")

# 4. Preparação da Query SQL
query_merge = """
    MERGE BaseTeste AS destino
    USING (VALUES (
        ?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,
        ?,?)) AS origem (
        EmValidacao, NotaFiscal, ClienteNomeFantasia, Operacao, Situacao, Quantidade,
        CaracteristicaClienteRamoAtividade, CenarioFiscal, CFOP, DataDevolucao,
        DataInclusao, DataCancelamento, DataFaturamento, Tags, TotalNotaFiscal,
        Vendedor, TotalMercadoria, CodigoProduto, DescricaoProduto, Bairro,
        CaracteristicaLinhasProdutos, CEP, Cidade, ClienteRazaoSocial, CNPJ_CPF,
        CodigoEAN_GTIN, CodigoNCM, DataInclusaoAno, DataInclusaoDia, DataInclusaoMes,
        DataFaturamentoAno, DataFaturamentoDia, DataFaturamentoMes, EnderecoCompleto,
        EntregaEnderecoCompleto, Etapa, FamiliaProduto, DataFabricacao, DataValidade,
        NumeroLote, Marca, MinhaEmpresaCNPJ, MinhaEmpresaRazaoSocial, PesoBrutoItem,
        PesoLiquidoItem, QuantidadeVolumes, TransportadoraCNPJ_CPF,
        TransportadoraNomeFantasia, TransportadoraRazaoSocial,
        CaracteristicaLinhasProdutos2, Estado, ObservacoesPedido
    )
    ON destino.EmValidacao = origem.EmValidacao
    AND destino.ClienteNomeFantasia = origem.ClienteNomeFantasia
    AND destino.CodigoProduto = origem.CodigoProduto
    -- O ESCUDO ANTI-NULL DO LOTE E DA VALIDADE:
    AND ISNULL(destino.NumeroLote, '') = ISNULL(origem.NumeroLote, '')
    AND ISNULL(destino.DataValidade, '1900-01-01') = ISNULL(origem.DataValidade, '1900-01-01')

    

    WHEN MATCHED THEN UPDATE SET
        NotaFiscal = origem.NotaFiscal,
        Operacao = origem.Operacao,
        Situacao = origem.Situacao,
        Quantidade = origem.Quantidade,
        CaracteristicaClienteRamoAtividade = origem.CaracteristicaClienteRamoAtividade,
        CenarioFiscal = origem.CenarioFiscal,
        CFOP = origem.CFOP,
        DataDevolucao = origem.DataDevolucao,
        DataInclusao = origem.DataInclusao,
        DataCancelamento = origem.DataCancelamento,
        DataFaturamento = origem.DataFaturamento,
        Tags = origem.Tags,
        TotalNotaFiscal = origem.TotalNotaFiscal,
        Vendedor = origem.Vendedor,
        TotalMercadoria = origem.TotalMercadoria,
        DescricaoProduto = origem.DescricaoProduto,
        Bairro = origem.Bairro,
        CaracteristicaLinhasProdutos = origem.CaracteristicaLinhasProdutos,
        CEP = origem.CEP,
        Cidade = origem.Cidade,
        ClienteRazaoSocial = origem.ClienteRazaoSocial,
        CNPJ_CPF = origem.CNPJ_CPF,
        CodigoEAN_GTIN = origem.CodigoEAN_GTIN,
        CodigoNCM = origem.CodigoNCM,
        DataInclusaoAno = origem.DataInclusaoAno,
        DataInclusaoDia = origem.DataInclusaoDia,
        DataInclusaoMes = origem.DataInclusaoMes,
        DataFaturamentoAno = origem.DataFaturamentoAno,
        DataFaturamentoDia = origem.DataFaturamentoDia,
        DataFaturamentoMes = origem.DataFaturamentoMes,
        EnderecoCompleto = origem.EnderecoCompleto,
        EntregaEnderecoCompleto = origem.EntregaEnderecoCompleto,
        Etapa = origem.Etapa,
        FamiliaProduto = origem.FamiliaProduto,
        DataFabricacao = origem.DataFabricacao,
        DataValidade = origem.DataValidade,
        NumeroLote = origem.NumeroLote,
        Marca = origem.Marca,
        MinhaEmpresaCNPJ = origem.MinhaEmpresaCNPJ,
        MinhaEmpresaRazaoSocial = origem.MinhaEmpresaRazaoSocial,
        PesoBrutoItem = origem.PesoBrutoItem,
        PesoLiquidoItem = origem.PesoLiquidoItem,
        QuantidadeVolumes = origem.QuantidadeVolumes,
        TransportadoraCNPJ_CPF = origem.TransportadoraCNPJ_CPF,
        TransportadoraNomeFantasia = origem.TransportadoraNomeFantasia,
        TransportadoraRazaoSocial = origem.TransportadoraRazaoSocial,
        CaracteristicaLinhasProdutos2 = origem.CaracteristicaLinhasProdutos2,
        Estado = origem.Estado,
        ObservacoesPedido = origem.ObservacoesPedido

    WHEN NOT MATCHED THEN
        INSERT (
            EmValidacao, NotaFiscal, ClienteNomeFantasia, Operacao, Situacao, Quantidade,
            CaracteristicaClienteRamoAtividade, CenarioFiscal, CFOP, DataDevolucao,
            DataInclusao, DataCancelamento, DataFaturamento, Tags, TotalNotaFiscal,
            Vendedor, TotalMercadoria, CodigoProduto, DescricaoProduto, Bairro,
            CaracteristicaLinhasProdutos, CEP, Cidade, ClienteRazaoSocial, CNPJ_CPF,
            CodigoEAN_GTIN, CodigoNCM, DataInclusaoAno, DataInclusaoDia, DataInclusaoMes,
            DataFaturamentoAno, DataFaturamentoDia, DataFaturamentoMes, EnderecoCompleto,
            EntregaEnderecoCompleto, Etapa, FamiliaProduto, DataFabricacao, DataValidade,
            NumeroLote, Marca, MinhaEmpresaCNPJ, MinhaEmpresaRazaoSocial, PesoBrutoItem,
            PesoLiquidoItem, QuantidadeVolumes, TransportadoraCNPJ_CPF,
            TransportadoraNomeFantasia, TransportadoraRazaoSocial,
            CaracteristicaLinhasProdutos2, Estado, ObservacoesPedido
        )
        VALUES (
            origem.EmValidacao, origem.NotaFiscal, origem.ClienteNomeFantasia,
            origem.Operacao, origem.Situacao, origem.Quantidade,
            origem.CaracteristicaClienteRamoAtividade, origem.CenarioFiscal,
            origem.CFOP, origem.DataDevolucao, origem.DataInclusao,
            origem.DataCancelamento, origem.DataFaturamento, origem.Tags,
            origem.TotalNotaFiscal, origem.Vendedor, origem.TotalMercadoria,
            origem.CodigoProduto, origem.DescricaoProduto, origem.Bairro,
            origem.CaracteristicaLinhasProdutos, origem.CEP, origem.Cidade,
            origem.ClienteRazaoSocial, origem.CNPJ_CPF, origem.CodigoEAN_GTIN,
            origem.CodigoNCM, origem.DataInclusaoAno, origem.DataInclusaoDia,
            origem.DataInclusaoMes, origem.DataFaturamentoAno,
            origem.DataFaturamentoDia, origem.DataFaturamentoMes,
            origem.EnderecoCompleto, origem.EntregaEnderecoCompleto,
            origem.Etapa, origem.FamiliaProduto, origem.DataFabricacao,
            origem.DataValidade, origem.NumeroLote, origem.Marca,
            origem.MinhaEmpresaCNPJ, origem.MinhaEmpresaRazaoSocial,
            origem.PesoBrutoItem, origem.PesoLiquidoItem, origem.QuantidadeVolumes,
            origem.TransportadoraCNPJ_CPF, origem.TransportadoraNomeFantasia,
            origem.TransportadoraRazaoSocial, origem.CaracteristicaLinhasProdutos2,
            origem.Estado, origem.ObservacoesPedido
        );
"""

# 5. Criar a lista de tuplas para inserir tudo de uma vez
dados_para_inserir = []

for index, row in df.iterrows():
    tupla_bruta = (
        row["em validacao"], row["nota fiscal"], row["cliente (nome fantasia)"],
        row["operacao"], row["situacao"], row["quantidade"],
        row["caracteristica do cliente - ramo de atividade"], row["cenario fiscal"],
        row["cfop"], row["data da devolucao (completa)"], row["data de inclusao (completa)"],
        row["data do cancelamento (completa)"], row["data do faturamento (completa)"],
        row["tags"], row["total da nota fiscal"], row["vendedor"], row["total de mercadoria"],
        row["codigo do produto"], row["descricao do produto"], row["bairro"],
        row["caracteristica - linhas dos produtos"], row["cep"], row["cidade"],
        row["cliente (razao social)"], row["cnpj/cpf"], row["codigo ean (gtin)"],
        row["codigo ncm"], row["data de inclusao.ano"], row["data de inclusao.dia"],
        row["data de inclusao.mes"], row["data do faturamento.ano"],
        row["data do faturamento.dia"], row["data do faturamento.mes"],
        row["endereco completo"], row["entrega - endereco completo"], row["etapa"],
        row["familia de produto"], row["lote e validade - data de fabricacao/producao (completa)"],
        row["lote e validade - data de validade (completa)"], row["lote e validade - numero do lote"],
        row["marca"], row["minha empresa (cnpj)"], row["minha empresa (razao social)"],
        row["peso bruto do item (kg)"], row["peso liquido do item (kg)"],
        row["quantidade de volumes"], row["transportadora (cnpj/cpf)"],
        row["transportadora (nome fantasia)"], row["transportadora (razao social)"],
        row["caracteristica - linhas produtos"], row["estado"], row["observacoes do pedido"]
    )
    
    # ----------------------------------------------------------------------------------
    # O ESCUDO FINAL: Agora bloqueia também textos muito grandes que não servem pra nada
    # ----------------------------------------------------------------------------------
    lixos_para_ignorar = ['', 'NAN', 'NAT', 'N/D', 'NONE', 'MÊS NÃO INFORMADO']
    
    tupla_limpa = tuple(
        None if pd.isna(valor) or str(valor).strip().upper() in lixos_para_ignorar else valor 
        for valor in tupla_bruta
    )
    
    dados_para_inserir.append(tupla_limpa)

# 6. Executar em Lote e comitar
print(f"Inserindo/Atualizando {len(dados_para_inserir)} registros no SQL Server...")
cursor.executemany(query_merge, dados_para_inserir)
conexao.commit()
print("Processo de inserção/atualização da Base finalizado com sucesso! 🎉" )
#-------------------------------------------------------------------------------------------------------------------------------------
# Inserindo devolução Geral

print("Lendo o arquivo Excel...")
# Altere o caminho abaixo para o arquivo correto da Devolução Geral no seu Drive
df = pd.read_excel(f"{BASE_DIR}/Devolucao_Geral.xlsx", header=5) # Ajuste o header se o cabeçalho não estiver na linha 1
df = df.drop(index=0)
# Padronizando o nome das colunas (removendo acentos, espaços e deixando minúsculo)
df.columns = [unidecode.unidecode(c).lower().strip() for c in df.columns]

print(f"Total de linhas e colunas: {df.shape}")

# 2. Tratamento das Datas
colunas_data = [
    'data do recebimento (completa)'
]

print("Convertendo e formatando colunas de data para o SQL Server...")
limite_sql = pd.to_datetime('1753-01-01')

for col in colunas_data:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], errors="coerce")
        df.loc[df[col] < limite_sql, col] = pd.NaT
        # Formato YYYYMMDD para o SQL não confundir os formatos
        df[col] = df[col].dt.strftime('%Y%m%d')

print("Processando inserção/atualização de devoluções gerais...")
query_merge = """
    MERGE dbo.DevolucaoGeral AS destino
    USING (VALUES (
        ?,?,?,?,?,?,?,
        ?,?,?,?,?,?
    )) AS origem (
        data_recebimento, nota_fiscal, minha_empresa_nome_fantasia, operacao,
        situacao, valor_unitario, quantidade, total_mercadoria, dados_adicionais_nf,
        codigo_produto, descricao_produto, ramo_atividade_fornecedor, cnpj_cpf_fornecedor_cliente
    )
    ON destino.nota_fiscal = origem.nota_fiscal
    AND destino.codigo_produto = origem.codigo_produto

    WHEN MATCHED THEN UPDATE SET
        data_recebimento = origem.data_recebimento,
        minha_empresa_nome_fantasia = origem.minha_empresa_nome_fantasia,
        operacao = origem.operacao,
        situacao = origem.situacao,
        valor_unitario = origem.valor_unitario,
        quantidade = origem.quantidade,
        total_mercadoria = origem.total_mercadoria,
        dados_adicionais_nf = origem.dados_adicionais_nf,
        descricao_produto = origem.descricao_produto,
        ramo_atividade_fornecedor = origem.ramo_atividade_fornecedor,
        cnpj_cpf_fornecedor_cliente = origem.cnpj_cpf_fornecedor_cliente

    WHEN NOT MATCHED THEN
        INSERT (
            data_recebimento, nota_fiscal, minha_empresa_nome_fantasia, operacao,
            situacao, valor_unitario, quantidade, total_mercadoria, dados_adicionais_nf,
            codigo_produto, descricao_produto, ramo_atividade_fornecedor, cnpj_cpf_fornecedor_cliente
        )
        VALUES (
            origem.data_recebimento, origem.nota_fiscal, origem.minha_empresa_nome_fantasia, origem.operacao,
            origem.situacao, origem.valor_unitario, origem.quantidade, origem.total_mercadoria, origem.dados_adicionais_nf,
            origem.codigo_produto, origem.descricao_produto, origem.ramo_atividade_fornecedor, origem.cnpj_cpf_fornecedor_cliente
        );
"""

# 5. Criar a lista de tuplas para inserir tudo de uma vez
dados_para_inserir = []

for index, row in df.iterrows():
    
    # -------------------------------------------------------------------
    # ESCUDO ANTI-NOTAÇÃO CIENTÍFICA (Blindagem máxima)
    # -------------------------------------------------------------------
    nota_bruta = row.get("nota fiscal")
    if pd.isna(nota_bruta) or str(nota_bruta).strip().upper() in ['', 'NAN', 'NAT', 'NONE']:
        nota_fiscal_limpa = None
    else:
        try:
            # Se for número científico (float), converte pra INT pra matar o formato e depois pra STRING
            nota_fiscal_limpa = str(int(float(nota_bruta))).zfill(8)
        except:
            # Se já for um texto normal, só limpa os espaços
            nota_fiscal_limpa = str(nota_bruta).strip().zfill(8)

    cod_bruto = row.get("codigo do produto")
    if pd.isna(cod_bruto) or str(cod_bruto).strip().upper() in ['', 'NAN', 'NAT', 'NONE']:
        codigo_produto_limpo = None
    else:
        try:
            codigo_produto_limpo = str(int(float(cod_bruto)))
        except:
            codigo_produto_limpo = str(cod_bruto).strip()
    # -------------------------------------------------------------------

    # Mapeando as colunas e usando nossas variáveis blindadas
    tupla_bruta = (
        row.get("data do recebimento (completa)"),
        nota_fiscal_limpa,                  # <<< Usando a nota perfeita
        row.get("minha empresa (nome fantasia)"),
        row.get("operacao"),
        row.get("situacao"),
        row.get("valor unitario"),
        row.get("quantidade"),
        row.get("total de mercadoria"),
        row.get("dados adicionais para a nota fiscal"),
        codigo_produto_limpo,               # <<< Usando o código perfeito
        row.get("descricao do produto"),
        row.get("caracteristica do fornecedor - ramo de atividade"),
        row.get("fornecedor/cliente (cnpj/cpf)")
    )
    
    # ... aqui o código continua igualzinho você já fez (tupla_limpa, etc)
    
    tupla_limpa = tuple(
        None if pd.isna(valor) or str(valor).strip().upper() in lixos_para_ignorar else valor 
        for valor in tupla_bruta
    )
    
    dados_para_inserir.append(tupla_limpa)

# 6. Executar em Lote e comitar
print(f"Inserindo/Atualizando {len(dados_para_inserir)} registros no SQL Server...")
cursor.executemany(query_merge, dados_para_inserir)
conexao.commit()
print("Processo de devoluções parciais finalizado com sucesso! 🎉" )

#--------------------------------------------------------------------------------------------------------------------------------------
# inserindo Devolução Bonificação
print("Lendo o arquivo Excel...")
# Ajuste o nome do arquivo para o correto da Devolução de Bonificação
df = pd.read_excel(f"{BASE_DIR}/Devolucao_Bonificacao.xlsx", header=5) 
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

print("Processando inserção/atualização de devoluções bonificação...")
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
print("Processo de devoluções bonificação finalizado com sucesso! 🎉" )

#------------------------------------------------------------------------------------------------------------------------------------------
# Inserindo Pedidos FBS BR


print("Lendo o arquivo Excel de Pedidos BR...")
# Ajuste o caminho para o arquivo correto
df = pd.read_excel(f"{BASE_DIR}/Pedidos_FBS_BR.xlsx", header=0) # Ajuste a linha do header se precisar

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

print("Processando inserção/atualização de Pedidos FBS BR...")
query_merge = """
    MERGE dbo.PedidosFBS_BR AS destino
    USING (VALUES (
        ?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?
    )) AS origem (
        codigo_pedido_fbs, codigo_pedido_faturado, numero_nota_fiscal, codigo_cliente,
        razao_social_cliente, nome_fantasia_cliente, cnpj_cliente, codigo_vendedor,
        nome_vendedor, nome_televenda, status_pedido, condicao_pagamento,
        data_pedido, data_gravacao_pedido, origem_pedido, valor_pedido_total,
        valor_flex_pedido_total, valor_pedido_total_faturado
    )
    ON destino.codigo_pedido_fbs = origem.codigo_pedido_fbs

    WHEN MATCHED THEN UPDATE SET
        codigo_pedido_faturado = origem.codigo_pedido_faturado,
        numero_nota_fiscal = origem.numero_nota_fiscal,
        codigo_cliente = origem.codigo_cliente,
        razao_social_cliente = origem.razao_social_cliente,
        nome_fantasia_cliente = origem.nome_fantasia_cliente,
        cnpj_cliente = origem.cnpj_cliente,
        codigo_vendedor = origem.codigo_vendedor,
        nome_vendedor = origem.nome_vendedor,
        nome_televenda = origem.nome_televenda,
        status_pedido = origem.status_pedido,
        condicao_pagamento = origem.condicao_pagamento,
        data_pedido = origem.data_pedido,
        data_gravacao_pedido = origem.data_gravacao_pedido,
        origem_pedido = origem.origem_pedido,
        valor_pedido_total = origem.valor_pedido_total,
        valor_flex_pedido_total = origem.valor_flex_pedido_total,
        valor_pedido_total_faturado = origem.valor_pedido_total_faturado

    WHEN NOT MATCHED THEN
        INSERT (
            codigo_pedido_fbs, codigo_pedido_faturado, numero_nota_fiscal, codigo_cliente,
            razao_social_cliente, nome_fantasia_cliente, cnpj_cliente, codigo_vendedor,
            nome_vendedor, nome_televenda, status_pedido, condicao_pagamento,
            data_pedido, data_gravacao_pedido, origem_pedido, valor_pedido_total,
            valor_flex_pedido_total, valor_pedido_total_faturado
        )
        VALUES (
            origem.codigo_pedido_fbs, origem.codigo_pedido_faturado, origem.numero_nota_fiscal, origem.codigo_cliente,
            origem.razao_social_cliente, origem.nome_fantasia_cliente, origem.cnpj_cliente, origem.codigo_vendedor,
            origem.nome_vendedor, origem.nome_televenda, origem.status_pedido, origem.condicao_pagamento,
            origem.data_pedido, origem.data_gravacao_pedido, origem.origem_pedido, origem.valor_pedido_total,
            origem.valor_flex_pedido_total, origem.valor_pedido_total_faturado
        );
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

# 6. Executar em Lote e comitar
print(f"Inserindo/Atualizando {len(dados_para_inserir)} registros na tabela PedidosFBS_BR...")
cursor.executemany(query_merge, dados_para_inserir)
conexao.commit()
#---------------------------------------------------------------------------------------------------------------------------------------
# inserindo pedidos FBS ES
print("Lendo o arquivo Excel de Pedidos ES...")
# Ajuste o caminho para o arquivo correto
df = pd.read_excel(f"{BASE_DIR}/Pedidos_FBS_ES.xlsx", header=0) # Ajuste a linha do header se precisar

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

query_merge = """
    MERGE dbo.PedidosFBS_ES AS destino
    USING (VALUES (
        ?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?
    )) AS origem (
        codigo_pedido_fbs, codigo_pedido_faturado, numero_nota_fiscal, codigo_cliente,
        razao_social_cliente, nome_fantasia_cliente, cnpj_cliente, codigo_vendedor,
        nome_vendedor, nome_televenda, status_pedido, condicao_pagamento,
        data_pedido, data_gravacao_pedido, origem_pedido, valor_pedido_total,
        valor_flex_pedido_total, valor_pedido_total_faturado
    )
    ON destino.codigo_pedido_fbs = origem.codigo_pedido_fbs

    WHEN MATCHED THEN UPDATE SET
        codigo_pedido_faturado = origem.codigo_pedido_faturado,
        numero_nota_fiscal = origem.numero_nota_fiscal,
        codigo_cliente = origem.codigo_cliente,
        razao_social_cliente = origem.razao_social_cliente,
        nome_fantasia_cliente = origem.nome_fantasia_cliente,
        cnpj_cliente = origem.cnpj_cliente,
        codigo_vendedor = origem.codigo_vendedor,
        nome_vendedor = origem.nome_vendedor,
        nome_televenda = origem.nome_televenda,
        status_pedido = origem.status_pedido,
        condicao_pagamento = origem.condicao_pagamento,
        data_pedido = origem.data_pedido,
        data_gravacao_pedido = origem.data_gravacao_pedido,
        origem_pedido = origem.origem_pedido,
        valor_pedido_total = origem.valor_pedido_total,
        valor_flex_pedido_total = origem.valor_flex_pedido_total,
        valor_pedido_total_faturado = origem.valor_pedido_total_faturado

    WHEN NOT MATCHED THEN
        INSERT (
            codigo_pedido_fbs, codigo_pedido_faturado, numero_nota_fiscal, codigo_cliente,
            razao_social_cliente, nome_fantasia_cliente, cnpj_cliente, codigo_vendedor,
            nome_vendedor, nome_televenda, status_pedido, condicao_pagamento,
            data_pedido, data_gravacao_pedido, origem_pedido, valor_pedido_total,
            valor_flex_pedido_total, valor_pedido_total_faturado
        )
        VALUES (
            origem.codigo_pedido_fbs, origem.codigo_pedido_faturado, origem.numero_nota_fiscal, origem.codigo_cliente,
            origem.razao_social_cliente, origem.nome_fantasia_cliente, origem.cnpj_cliente, origem.codigo_vendedor,
            origem.nome_vendedor, origem.nome_televenda, origem.status_pedido, origem.condicao_pagamento,
            origem.data_pedido, origem.data_gravacao_pedido, origem.origem_pedido, origem.valor_pedido_total,
            origem.valor_flex_pedido_total, origem.valor_pedido_total_faturado
        );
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

# 6. Executar em Lote e comitar
print(f"Inserindo/Atualizando {len(dados_para_inserir)} registros na tabela PedidosFBS_ES...")
cursor.executemany(query_merge, dados_para_inserir)
conexao.commit()
#---------------------------------------------------------------------------------------------------------------------------------------
# Inserindo Rupturas BR
df = pd.read_excel(f"{BASE_DIR}/Rupturas_BR.xlsx", header=0)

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
#---------------------------------------------------------------------------------------------------------------------------------------
#inserindo Rupturas ES
df = pd.read_excel(f"{BASE_DIR}/Rupturas_ES.xlsx", header=0)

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
query_merge = """
    MERGE dbo.RupturaES AS destino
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
print(f"Inserindo/Atualizando {len(dados_para_inserir)} registros na tabela RupturaES...")
cursor.executemany(query_merge, dados_para_inserir)
conexao.commit()




# 7. Fechar conexão
cursor.close()
conexao.close()
print("Processo finalizado com sucesso! 🎉")