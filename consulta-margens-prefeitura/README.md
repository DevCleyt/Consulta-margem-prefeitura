# Consulta de margens consignáveis

Demonstração local e independente de um fluxo de consulta de margens consignáveis em contexto municipal. O projeto processa registros fictícios em lotes, registra o resultado no SQLite e gera uma planilha acumulada com três categorias de margem.

A fonte simulada permite executar o fluxo sem acesso à rede, ao portal municipal ou ao Google Sheets. O projeto é uma demonstração técnica independente, sem vínculo oficial com uma prefeitura.

## Como executar

Requer Python 3.10 ou superior. No PowerShell, a partir da pasta do projeto:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe consulta.py
```

A entrada está em `exemplo.csv`. Na primeira execução, dois registros retornam valores simulados e um retorna uma falha intencional. Um valor zero representa uma margem consultada. Uma célula vazia indica que o valor não pôde ser obtido.

| Modo | Registros processados |
| --- | --- |
| `novas` | Registros ainda ausentes do banco |
| `falhas` | Registros com falha na última tentativa |
| `todas` | Todos os registros do exemplo, até o limite informado |

```powershell
.\.venv\Scripts\python.exe consulta.py --modo falhas --limite 10
```

Use `--saida` para selecionar outro diretório de resultados. O padrão é `saida/`.

## Resultados

- `saida/consultas.sqlite3` mantém a última situação de cada identificador e permite retomar o processamento.
- `saida/consultas.xlsx` apresenta a visão acumulada, com valores em reais. Feche a planilha antes de executar novamente para permitir a substituição do arquivo.

## Dados da demonstração

Os identificadores `DEMO-*` e os valores foram criados para este exemplo. O repositório contém somente código, documentação e a entrada fictícia. Arquivos de trabalho com dados pessoais ou credenciais devem permanecer no ambiente autorizado.

## Configuração ilustrativa

Os valores abaixo são marcadores de documentação. A demonstração roda sem autenticação.

```dotenv
SENHA=senha
CREDENCIAL=credencial
```
