# MAXPAR · Análise de Compras · Colômbia
### Sistema inteligente de gestão de compras

---

## Como usar localmente

```bash
pip install -r requirements.txt
streamlit run app.py
```

---

## Como publicar no Streamlit Cloud (gratuito)

### Passo 1 — GitHub
1. Crie uma conta em [github.com](https://github.com) (gratuito)
2. Crie um novo repositório chamado `maxpar-compras`
3. Faça upload dos arquivos `app.py` e `requirements.txt`

### Passo 2 — Streamlit Cloud
1. Acesse [share.streamlit.io](https://share.streamlit.io)
2. Faça login com sua conta GitHub
3. Clique em **"New app"**
4. Selecione o repositório `maxpar-compras`
5. Arquivo principal: `app.py`
6. Clique em **"Deploy"**

### Passo 3 — Compartilhar
Após o deploy (≈2 minutos), você receberá um link como:
`https://maxpar-compras.streamlit.app`

Compartilhe com seu time — qualquer pessoa com o link acessa pelo navegador.

---

## Como atualizar os dados

1. Exporte o estoque do OASIS → `Estoque_COLÔMBIA.xlsx`
2. Exporte as vendas → `VendasGeral.xlsx`
3. Acesse o app pelo link
4. Na barra lateral, carregue os dois arquivos
5. O sistema processa automaticamente

---

## Estrutura dos arquivos de dados

### Estoque (aba: `Base_Estoque`)
| Coluna | Descrição |
|--------|-----------|
| Cód. Produto | Código interno OASIS |
| Descrição | Nome do produto |
| Estoque LV | Estoque disponível |
| Estoque VD | Estoque defeituoso |
| Custo | Custo médio unitário (COP) |

### Vendas (abas: `Vendas_Final` + `Vendas_Puras`)
- `Vendas_Final`: histórico consolidado por produto
- `Vendas_Puras`: vendas do mês atual (mai/2026)

---

## Funcionalidades

### Dashboard executivo
- 5 KPIs: SKUs ativos, críticos, atenção, cobertura média, valor sugerido
- Distribuição do estoque por status (crítico/atenção/normal/excesso)
- Curva ABC por agrupamento
- Urgência de compra por prioridade
- Cobertura média por agrupamento (gráfico horizontal)
- Ranking de urgência de compra
- Filtros por agrupamento, curva e status

### Análise do comprador
- Tabela completa com 18 colunas
- Semáforos automáticos por nível de estoque, curva e prioridade
- Indicador de tendência da demanda (▲/▼/●)
- Filtros por agrupamento, curva, status e sugestão
- Exportação em CSV

---

Desenvolvido para MAXPAR · Operação Colômbia · v1.0 · Mai/2026
