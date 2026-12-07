# 🏛️ Consulta de Margens Consignáveis — Prefeitura

Automação desenvolvida em **Python** para apoiar consultas de margens consignáveis em um portal municipal autorizado, com processamento em lote, persistência dos resultados e exportação de dados.

O projeto combina automação web, tratamento de dados e organização de informações para reduzir etapas operacionais repetitivas e facilitar o acompanhamento das consultas.

## 🎯 Objetivo

Automatizar o processo de consulta de margens consignáveis, mantendo um histórico local das operações e permitindo consolidar os resultados para análise ou integração com outras ferramentas.

## ⚙️ Funcionalidades

- **Automação web:** interação com o portal autorizado utilizando Selenium.
- **Processamento em lote:** leitura de uma base local e execução de múltiplas consultas.
- **Tratamento de dados:** remoção de matrículas duplicadas e leitura dos campos necessários.
- **Persistência:** armazenamento do histórico e do status das consultas em banco SQLite.
- **Exportação:** geração de planilha Excel com os resultados acumulados.
- **Sincronização opcional:** envio de resultados pendentes para o Google Sheets.
- **Demonstração local:** execução de exemplo com dados inteiramente fictícios, sem necessidade de acessar o portal.

## 🧰 Tecnologias utilizadas

| Tecnologia | Aplicação |
| --- | --- |
| Python | Lógica principal e processamento |
| Selenium | Automação do navegador |
| SQLite | Persistência e controle das consultas |
| Excel | Organização e exportação dos resultados |
| Google Sheets API | Sincronização opcional |

## 🔄 Visão geral do processo

```text
Base local (CSV)
      │
      ▼
Leitura e validação dos dados
      │
      ▼
Remoção de registros duplicados
      │
      ▼
Consulta no portal autorizado
      │
      ▼
Registro de sucessos e falhas
      │
      ▼
Banco SQLite
      │
      ├──────────────► Exportação Excel
      │
      └──────────────► Google Sheets (opcional)
```

## ▶️ Como executar

O projeto possui uma demonstração local com dados fictícios e instruções para configurar a automação Selenium em ambiente autorizado.

Consulte o guia completo para instalação, dependências, variáveis de ambiente e execução:

➡️ **[Acessar documentação e instruções de execução](consulta-margens-prefeitura/README.md)**

## 🔐 Segurança e uso responsável

- Utilize a automação somente em ambiente para o qual você possua autorização.
- Mantenha credenciais, bases reais e arquivos de conta de serviço fora do repositório.
- Os dados da demonstração são fictícios.
- A versão disponibilizada foi validada localmente; a autenticação e os seletores Selenium dependem da interface do portal autorizado.

## 👨‍💻 Autor

**Cleyton Pereira dos Santos**

[GitHub](https://github.com/DevCleyt) · [LinkedIn](https://www.linkedin.com/in/cleyton-pereira-santos-1b869a190/)
