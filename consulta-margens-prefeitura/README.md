# Consulta de margens consignáveis

Automação em Python e Selenium para consultar margens consignáveis em um portal municipal autorizado. O script original sanitizado, `pref_poa.py`, lê uma base local, processa consultas em lote, registra sucessos e falhas no SQLite e exporta os resultados para Excel. A sincronização com o Google Sheets é opcional.

## Demonstração local

Para experimentar o fluxo com dados inteiramente fictícios, execute `python consulta.py` a partir desta pasta. A demonstração processa três identificadores de exemplo e gera `saida/consultas.sqlite3` e `saida/consultas.xlsx`. Use `--modo novas`, `--modo falhas` ou `--modo todas` para escolher o lote.

## Instalação

Requer Python 3.11 ou superior. A automação Selenium também requer o Chrome. No PowerShell, a partir desta pasta:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe consulta.py
```

## Automação com Selenium

Em um ambiente autorizado, forneça uma base local chamada `base_local.csv` com os cabeçalhos `Nome` e `Matrícula`. O script elimina matrículas repetidas e lê somente os campos usados na consulta. Configure os valores abaixo no ambiente local. `senha` e `credencial` são marcadores ilustrativos.

| Variável | Uso |
| --- | --- |
| `PORTAL_URL` | URL de login do ambiente autorizado |
| `PORTAL_USUARIO` | Usuário autorizado |
| `PORTAL_SENHA` | Senha local. O marcador `senha` impede o início da consulta |
| `SINCRONIZAR_GOOGLE` | Defina como `1` para habilitar o envio ao Google Sheets |
| `GOOGLE_PLANILHA_ID` | Identificador da planilha autorizada |
| `GOOGLE_ABA_ID` | Identificador numérico da aba |
| `GOOGLE_CREDENCIAL` | Caminho do arquivo de conta de serviço local. O marcador padrão é `credencial` |

```powershell
.\.venv\Scripts\python.exe pref_poa.py
```

As opções `MODO` e `QUANTIDADE_POR_EXECUCAO` no script controlam o lote. O arquivo `consulta_margens.sqlite3` mantém o estado das consultas, e `consulta_margens.xlsx` contém os resultados acumulados. Com o Google Sheets já configurado, use `--sincronizar-google` para enviar resultados pendentes do SQLite sem abrir o portal.

Mantenha a base real, os resultados e o arquivo da conta de serviço no ambiente autorizado. A autenticação e os seletores Selenium dependem da interface do portal. Esta versão foi validada localmente sem acesso ao portal ou ao Google Sheets.
