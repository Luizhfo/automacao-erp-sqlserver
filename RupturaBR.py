import pandas as pd
import pyodbc 
import unidecode 
# pivot - 2026-03-17T153833.228.xlsx excel do desde abril de 2025 para subir depois 



# 1. Leitura e limpeza inicial
print("Lendo o arquivo Excel...")
df = pd.read_excel(r"H:\Drives compartilhados\TI BR Cosmetic\Pasta teste NÃO MEXER\BaseTeste.xlsx", header=4)
df = df.drop(index=0)
df.columns = [unidecode.unidecode(c).lower().strip() for c in df.columns]

print(f"Total de linhas e colunas: {df.shape}")

# 2. Tratamento das Datas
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
        # A SOLUÇÃO: Formato YYYYMMDD (Sem traços, impossível do SQL Server confundir dia com mês)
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

# 7. Fechar conexão
cursor.close()
conexao.close()
print("Processo finalizado com sucesso! 🎉")