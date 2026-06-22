# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Commands

Run the Streamlit app:
```
streamlit run app.py
```

Run the batch script (reads `data/pedidos_vendas.csv`, writes `data/pedidos_vendas_corrigido.xlsx`):
```
python corrigir_pedidos.py
```

Run all tests:
```
pytest test_corrigir_pedidos.py -v
```

Run a single test class:
```
pytest test_corrigir_pedidos.py::TestNormalizarData -v
```

**Important:** The pipeline integration tests (`TestArquivoExcel`, `TestRemocaoDuplicata`, `TestNormalizacaoDatasPipeline`, etc.) require `data/pedidos_vendas_corrigido.xlsx` to exist. Run `python corrigir_pedidos.py` before running those test classes.

## Architecture

There are two entry points that share the same cleaning logic:

- **`corrigir_pedidos.py`** — standalone batch script. Reads the CSV directly from `data/`, applies all cleaning steps inline, and writes the formatted Excel output. No reusable functions are exported.
- **`app.py`** — Streamlit web app. Re-implements the same cleaning logic as importable functions (`normalizar_data`, `title_safe`, `executar_limpeza`, `gerar_excel`). Users upload a CSV, see a before/after preview with metrics, and download the result as CSV or formatted Excel.

**`test_corrigir_pedidos.py`** duplicates the helper functions (`normalizar_data`, `title_safe`, `normalizar_status`) locally instead of importing them, because `corrigir_pedidos.py` runs I/O at module level and cannot be safely imported. Tests are split into unit tests (pure functions) and pipeline integration tests (run against the actual generated Excel file).

## Data model

Input CSV columns: `ID Pedido`, `Data do Pedido`, `Nome do Cliente`, `Região`, `Representante`, `Receita`, `Produto`, `Status`, `Observações`.

Cleaning pipeline (same in both scripts):
1. Normalize dates to `DD/MM/YYYY` (handles ISO and Portuguese text formats)
2. Title-case `Nome do Cliente`, `Região`, `Representante` (preserves hyphens and accents)
3. Normalize `Status` to `"Fechado Ganho"` / `"Fechado Perdido"`, translating English variants; infers from `Observações` if status is blank
4. Fill empty `Região`, `Representante`, `Receita` with `"N/A"`
5. Remove confirmed duplicate IDs (hardcoded: `["1005"]`); flag possible duplicates in `Observações` (hardcoded pairs: 1004/1017, 1007/1025)

Output Excel has two sheets: `"Pedidos Corrigidos"` and `"Log de Alterações"`, both with conditional formatting applied via openpyxl.
