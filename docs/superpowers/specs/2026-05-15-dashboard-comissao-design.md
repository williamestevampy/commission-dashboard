# Design: Dashboard de Comissões

**Data:** 2026-05-15  
**Projeto:** Dashboard Comissão  
**Pasta:** `C:\Users\William Estevam\Desktop\Codigos\ClaudeCode_Projetos\Dashboard Comissão`

---

## 1. Objetivo

Criar um dashboard local em Python/Streamlit que lê o arquivo Excel de controle de comissões e exibe KPIs, gráficos e projeções mensais em tempo quase-real, com visual dark inspirado no Power BI. Inclui exportação de projeção mensal em PDF.

---

## 2. Fonte de Dados

**Arquivo:** `D:\Downloads\CONTROLE DE COMISSÃO.xlsx atual.xlsx`  
**Aba:** `Planilha1`  

### Estrutura de colunas

| Índice | Nome | Descrição |
|--------|------|-----------|
| 0 | CLIENTE | Nome do cliente |
| 1 | DATA PEDIDO | Data do pedido |
| 2 | VALOR | Valor bruto da venda |
| 3 | FATURADO | Valor já faturado |
| 4 | SALDO | Saldo a faturar |
| 5 | DATA DO SALDO | Data do saldo |
| 6 | TOTAL FATURADO | Total faturado acumulado |
| 7 | COMISSÃO % | Taxa de comissão (0.04 a 0.08) |
| 8 | VALOR COMISSÃO | Valor calculado da comissão |
| 9 | EMPRESA | JURATOYS ou MAPED |
| 10 | FATURADO? | SIM / NÃO / None |
| 11 | FATURAMENTO | Data do faturamento |
| 12 | PARCELAS | Número de parcelas |
| 13–26 | MAIO/25 … JUNHO/26 | Comissão a receber em cada mês |

### Linha TOTAL

A planilha contém uma linha especial com `CLIENTE = 'TOTAL'` que possui os valores agregados calculados pelo Excel. Esta linha é usada como fonte autoritativa para os KPIs principais.

### Taxas de comissão existentes

| Taxa | Pedidos | Vendas | Comissão | Empresa |
|------|---------|--------|----------|---------|
| 4% | 51 | R$ 219.705,87 | R$ 8.788,23 | MAPED |
| 5% | 8 | R$ 379.213,82 | R$ 13.480,36 | MAPED |
| 6% | 1 | R$ 1.891,34 | R$ 113,48 | MAPED |
| 7% | 107 | R$ 461.285,98 | R$ 27.929,44 | MAPED + JURATOYS |
| 8% | 81 | R$ 416.745,49 | R$ 32.319,22 | JURATOYS |

### KPIs da linha TOTAL

- **Total Vendido:** R$ 1.415.671,85
- **Total Faturado:** R$ 1.059.097,62
- **Saldo a Receber:** R$ 92.981,54
- **Total Comissão:** R$ 78.095,95
- **Nº Clientes:** contagem de linhas com EMPRESA in (JURATOYS, MAPED)

---

## 3. Arquitetura

```
Excel (D:\Downloads\...) 
    → openpyxl (leitura a cada 30s via @st.cache_data(ttl=30))
    → Streamlit (interface web, porta 8501)
        → Plotly (gráficos interativos)
        → fpdf2 (geração de PDF)
```

**Arquivo único:** `dashboard.py` na raiz do projeto.  
**Execução:** `py dashboard.py` (abre o navegador automaticamente).  
**Auto-atualização:** cache TTL de 30 segundos + botão "Atualizar agora".  

### Dependências

```
streamlit>=1.35
openpyxl>=3.1
plotly>=5.20
fpdf2>=2.7
kaleido>=0.2
Pillow>=10.0
```

Arquivo `requirements.txt` gerado na raiz do projeto.  
Script `instalar.bat` para instalar as dependências com um clique duplo.  
Script `iniciar.bat` para abrir o dashboard com um clique duplo.

---

## 4. Interface — Tema Visual

- **Fundo:** dark navy (#0D1117 / #1A1F2E)
- **Accent:** azul brilhante (#4F8EF7) e roxo (#7C3AED)
- **Cards KPI:** fundo com gradiente, ícone + número grande + label
- **Fonte:** sans-serif, números em negrito
- CSS customizado via `st.markdown` com `unsafe_allow_html=True`
- Inspirado no layout Power BI da imagem de referência

---

## 5. Abas e Conteúdo

### Aba 1 — Resumo Geral

**Cards KPI (linha superior, 5 cards):**
- Total Vendido (da linha TOTAL)
- Total Comissão (da linha TOTAL)
- Total Faturado (da linha TOTAL)
- Saldo a Receber (da linha TOTAL)
- Nº de Clientes (contagem de linhas válidas)

**Gráfico 1 — Comissões Mensais Totais (barras verticais)**  
Eixo X: meses (MAIO/25 → JUNHO/26)  
Eixo Y: valor de comissão (da linha TOTAL, colunas 13–26)  
Cor: azul com destaque no mês de maior valor

**Gráfico 2 — Distribuição JURATOYS vs MAPED (rosca)**  
Valores: soma de VALOR por empresa  
Cores: azul (JURATOYS) / roxo (MAPED)

**Gráfico 3 — Vendas e Comissão por % de Comissão (barras agrupadas)**  
Eixo X: taxas (4%, 5%, 6%, 7%, 8%)  
Duas barras por taxa: Valor Vendido e Valor Comissão  
Permite ver qual taxa gera mais resultado

---

### Aba 2 — JURATOYS

**Cards KPI (3 cards):**
- Total Vendido JURATOYS
- Total Comissão JURATOYS
- Nº Pedidos JURATOYS

**Gráfico 1 — Comissões por Mês JURATOYS (barras verticais)**  
Soma das colunas mensais apenas para linhas JURATOYS  
Mês com maior valor destacado em cor diferente (amarelo/laranja)

**Gráfico 2 — Top 10 Clientes JURATOYS (barras horizontais)**  
Ordenado por VALOR decrescente

**Tabela — Detalhamento Clientes JURATOYS**  
Colunas: Cliente | Data Pedido | Valor | Comissão % | Valor Comissão | Parcelas | Faturamento  
Ordenável por qualquer coluna

---

### Aba 3 — MAPED

**Cards KPI (3 cards):**
- Total Vendido MAPED
- Total Comissão MAPED
- Nº Pedidos MAPED

**Gráfico 1 — Comissões por Mês MAPED (barras verticais)**  
Soma das colunas mensais apenas para linhas MAPED  
Mês com maior valor destacado

**Gráfico 2 — Distribuição por Taxa de Comissão MAPED (pizza)**  
Fatias: 4%, 5%, 6%, 7% — mostra o peso de cada taxa dentro da MAPED

**Gráfico 3 — Top 10 Clientes MAPED (barras horizontais)**  
Ordenado por VALOR decrescente

**Tabela — Detalhamento Clientes MAPED**  
Mesmas colunas da aba JURATOYS

---

### Aba 4 — Projeção Mensal

**Gráfico 1 — Linha Comparativa JURATOYS vs MAPED por Mês**  
Duas linhas no mesmo gráfico  
Eixo X: meses | Eixo Y: comissão a receber  
Permite comparar sazonalidade entre as duas empresas

**Tabela — Projeção Detalhada por Mês**  
Colunas: Mês | JURATOYS | MAPED | Total  
Linha de total no rodapé  
Valores formatados em R$

**Botão "Baixar PDF"**  
Gera PDF com:
- Cabeçalho: título, data de geração
- Tabela de projeção mensal (Mês | JURATOYS | MAPED | Total)
- Gráfico de barras da projeção (embutido no PDF como imagem)
- Rodapé com total geral de comissões
- Download direto pelo navegador (st.download_button)

---

## 6. Lógica de Dados

### Filtragem de linhas válidas
- `EMPRESA in ('JURATOYS', 'MAPED')`
- `isinstance(VALOR, (int, float))` — exclui linhas vazias e linhas de totais
- A linha `CLIENTE == 'TOTAL'` é lida separadamente e usada apenas para os KPIs do Resumo

### Colunas mensais
- Índices 13 a 26: `['MAIO/25','JUNHO/25','JULHO/25','AGOSTO/25','SETEMBRO/25','OUTUBRO/25','NOVEMBRO/25','DEZEMBRO/25','JAN/26','FEV/26','MARÇO/26','ABRIL/26','MAIO/26','JUNHO/26']`
- Valores `None` tratados como `0`

### Comissão por % (Aba 1, Gráfico 3)
- Agrupamento: `COMISSÃO %` arredondada para inteiro (ex: 0.08 → 8%)
- Soma de `VALOR` e `VALOR COMISSÃO` por grupo

---

## 7. PDF — Estrutura

1. **Capa:** título "Projeção de Comissões", período (MAIO/25–JUNHO/26), data de geração
2. **Resumo executivo:** Total Vendido, Total Comissão, Total a Receber
3. **Tabela de projeção:** uma linha por mês com JURATOYS | MAPED | Total
4. **Gráfico:** imagem do gráfico de barras gerada com Plotly (kaleido) exportada como PNG e embutida
5. **Rodapé:** total acumulado

---

## 8. Scripts auxiliares

**`instalar.bat`** — instala dependências:
```bat
py -m pip install -r requirements.txt
pause
```

**`iniciar.bat`** — abre o dashboard:
```bat
py -m streamlit run dashboard.py
pause
```

---

## 9. Logo WBL PRIME

**Arquivo:** `logo_wbl.png` (na raiz do projeto)  
**Original:** fundo branco, logo navy (#1B3A6B)

### Processamento automático com Pillow
Ao iniciar o dashboard, o logo é processado uma vez:
1. Abrir `logo_wbl.png` com PIL
2. Converter para RGBA
3. Substituir pixels com luminância > 240 (fundo branco/quase-branco) por transparente
4. Salvar como `logo_wbl_transparente.png` em cache de sessão (memória, não em disco)

### Posicionamento no Dashboard
- **Sidebar do Streamlit** — topo, antes de qualquer outro elemento
- Largura: 200px (via `st.sidebar.image(use_column_width=True)`)
- Abaixo do logo: nome da empresa em texto pequeno cinza claro (opcional, já está no logo)
- Separador visual (`st.sidebar.divider()`) entre logo e navegação

### Posicionamento no PDF
- **Cabeçalho de cada página** — canto superior esquerdo
- Dimensões no PDF: 45mm × 20mm (proporcional)
- Ao lado do cabeçalho: título "Projeção de Comissões — WBL PRIME" centralizado
- Linha horizontal separadora abaixo do cabeçalho

---

## 10. Fora de escopo

- Autenticação/login
- Edição de dados pelo dashboard
- Suporte a múltiplos arquivos Excel simultâneos
- Deploy em servidor remoto
