# ⚡ Gerador de Painel Rápido

App web **self-contained** (um único arquivo HTML, sem dependências, sem CDN) que
monta um dashboard automaticamente a partir de um arquivo ou de uma API.

## Como usar

1. Abra o arquivo **`index.html`** no navegador (duplo clique, ou arraste pra uma aba).
2. Escolha a fonte dos dados:
   - **📁 Arquivo** — arraste ou selecione um `.csv`, `.tsv` ou `.json` (array de objetos).
   - **🔌 API / Banco** — informe a URL de um endpoint que retorna JSON. Suporta
     `GET`/`POST`, headers customizados (ex.: `Authorization: Bearer <token>`) e um
     caminho opcional pro array (ex.: `data.rows`).
3. O painel se monta sozinho: detecta os tipos das colunas, gera KPIs e gráficos.
4. Ajuste **Dimensão**, **Medida**, **Agregação** e **Top N** na barra de controles.

## O que ele faz automaticamente

- **Detecção de tipos**: número (aceita `R$`, `%`, `1.234,56`), data (`YYYY-MM-DD`,
  `DD/MM/YYYY`) e texto/categoria.
- **KPIs**: total de registros, nº de colunas e somatório das principais medidas.
- **Gráficos** (Canvas nativo): linha para séries temporais, barras (vertical/horizontal)
  para categorias, donut de participação e tabela.
- Agrupa a cauda longa em **"Outros"** quando há muitos grupos.

## Gráficos disponíveis

| Situação | Gráfico |
|---|---|
| Dimensão de data | Linha (série temporal) |
| Categoria com ≤ 8 grupos | Barras verticais + donut de share |
| Categoria com muitos grupos | Barras horizontais (Top N) |
| Sempre | Tabela com os valores agregados |

## Notas

- **API / fetch**: abra o `index.html` **localmente** (não como Artifact) para o
  `fetch` a endpoints externos funcionar. A API precisa liberar **CORS** para a origem.
- Nenhum dado sai do navegador — todo o processamento é client-side.
- Paleta *Dark Premium*; responsivo a partir de 800px.
