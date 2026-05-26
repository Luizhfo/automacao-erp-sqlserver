# Automação ERP + SQL Server

Projeto de automação desenvolvido em Python para:

- Extração automática de relatórios ERP
- Download automatizado de planilhas Excel
- Tratamento e limpeza de dados
- Integração com SQL Server
- UPSERT utilizando MERGE
- Atualização automatizada de bases analíticas

## Tecnologias utilizadas

- Python
- Selenium
- Pandas
- SQL Server
- PyODBC

## Funcionalidades

- Login automatizado no ERP
- Download automático de relatórios
- Tratamento de datas e valores monetários
- Inserção em lote no SQL Server
- Tratamento de duplicidade
- Blindagem contra NULL e erros de conversão

## Estrutura

```bash
src/
data/
```

## Como executar

```bash
pip install -r requirements.txt
python src/mais.py
python src/teste2.py
```