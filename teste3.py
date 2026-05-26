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

# 4. Preparação da Query SQL (MODO FORÇA BRUTA - APENAS INSERT)
print("Preparando a query de inserção direta...")
query_insert = """
    INSERT INTO dbo.BaseTeste (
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
        ?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,
        ?,?,?,?,?,?,?,?,?,?,
        ?,?
    );
"""

# 5. Criar a lista de tuplas para inserir tudo de uma vez
dados_para_inserir = []

for index, row in df.iterrows():
    # Usando o .get() para evitar que o código quebre caso alguma coluna não exista
    tupla_bruta = (
        row.get("em validacao"), row.get("nota fiscal"), row.get("cliente (nome fantasia)"),
        row.get("operacao"), row.get("situacao"), row.get("quantidade"),
        row.get("caracteristica do cliente - ramo de atividade"), row.get("cenario fiscal"),
        row.get("cfop"), row.get("data da devolucao (completa)"), row.get("data de inclusao (completa)"),
        row.get("data do cancelamento (completa)"), row.get("data do faturamento (completa)"),
        row.get("tags"), row.get("total da nota fiscal"), row.get("vendedor"), row.get("total de mercadoria"),
        row.get("codigo do produto"), row.get("descricao do produto"), row.get("bairro"),
        row.get("caracteristica - linhas dos produtos"), row.get("cep"), row.get("cidade"),
        row.get("cliente (razao social)"), row.get("cnpj/cpf"), row.get("codigo ean (gtin)"),
        row.get("codigo ncm"), row.get("data de inclusao.ano"), row.get("data de inclusao.dia"),
        row.get("data de inclusao.mes"), row.get("data do faturamento.ano"),
        row.get("data do faturamento.dia"), row.get("data do faturamento.mes"),
        row.get("endereco completo"), row.get("entrega - endereco completo"), row.get("etapa"),
        row.get("familia de produto"), row.get("lote e validade - data de fabricacao/producao (completa)"),
        row.get("lote e validade - data de validade (completa)"), row.get("lote e validade - numero do lote"),
        row.get("marca"), row.get("minha empresa (cnpj)"), row.get("minha empresa (razao social)"),
        row.get("peso bruto do item (kg)"), row.get("peso liquido do item (kg)"),
        row.get("quantidade de volumes"), row.get("transportadora (cnpj/cpf)"),
        row.get("transportadora (nome fantasia)"), row.get("transportadora (razao social)"),
        row.get("caracteristica - linhas produtos"), row.get("estado"), row.get("observacoes do pedido")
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
print(f"Inserindo {len(dados_para_inserir)} registros no SQL Server no modo Força Bruta...")
cursor.executemany(query_insert, dados_para_inserir)
conexao.commit()

# 7. Fechar conexão
cursor.close()
conexao.close()
print("Processo de inserção da Base finalizado com sucesso! 🎉")