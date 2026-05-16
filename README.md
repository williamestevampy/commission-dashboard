# Dashboard de Comissões

Dashboard interativo de análise de comissões em Python/Streamlit, com suporte a 7 fontes de dados.

## Instalação rápida

```bash
git clone <url-do-repo>
cd "Dashboard Comissão"
py -m pip install -r requirements.txt
py -m streamlit run dashboard.py
```

## Fontes de dados suportadas

| Fonte | Dependência extra |
|---|---|
| Excel (.xlsx) | — (já incluído) |
| SQLite | — (já incluído) |
| CSV | — (já incluído) |
| MySQL / MariaDB | `py -m pip install mysql-connector-python` |
| PostgreSQL | `py -m pip install psycopg2-binary` |
| Google Sheets | `py -m pip install gspread google-auth` |
| API REST | `py -m pip install requests` |

## Primeiros passos com seus dados

1. Coloque seu arquivo CSV ou Excel na pasta do projeto
2. Abra o dashboard e clique em **⚙️ Fonte de Dados** na sidebar
3. Selecione o tipo de fonte e configure o caminho
4. Clique em **💾 Salvar** — o dashboard recarrega com seus dados

### Estrutura mínima esperada no CSV / banco de dados

| Coluna | Tipo | Descrição |
|---|---|---|
| `cliente` | texto | Nome do cliente |
| `valor` | número | Valor da venda |
| `empresa` | texto | Nome da empresa (ex: JURATOYS) |
| `comissao_pct` | número | Percentual de comissão (ex: 8 para 8%) |
| `valor_comissao` | número | Valor da comissão |
| `faturado` | número | Valor faturado |
| `saldo` | número | Saldo a receber |
| `total_faturado` | número | Total faturado acumulado |
| `MAIO/25` ... | número | Projeção por mês (uma coluna por mês) |

## Configurar via painel

- **⚙️ Fonte de Dados** — trocar entre 7 fontes sem tocar no código
- **🏢 Empresas & Período** — selecionar quais empresas analisar

## Rodar os testes

```bash
py -m pytest tests/ -v
```

## Dados de demonstração

O arquivo `sample_data.csv` contém dados fictícios para testar o dashboard sem configuração adicional.