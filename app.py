import io
import re
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# CONSTANTES
# ─────────────────────────────────────────────
MESES_PT = {
    "jan": "01", "fev": "02", "mar": "03", "abr": "04",
    "mai": "05", "jun": "06", "jul": "07", "ago": "08",
    "set": "09", "out": "10", "nov": "11", "dez": "12",
    "janeiro": "01", "fevereiro": "02", "março": "03", "abril": "04",
    "maio": "05", "junho": "06", "julho": "07", "agosto": "08",
    "setembro": "09", "outubro": "10", "novembro": "11", "dezembro": "12",
}

MAPA_STATUS = {
    "fechado ganho": "Fechado Ganho",
    "closed won":    "Fechado Ganho",
    "fechado perdido": "Fechado Perdido",
    "closed lost":   "Fechado Perdido",
}

CAMPOS_TITLE = ["Nome do Cliente", "Região", "Representante"]
CAMPOS_OBRIGATORIOS = ["Região", "Representante", "Receita"]
DUPLICATAS_CONFIRMADAS = ["1005"]
PARES_POSSIVEIS = {
    "1004": "possível duplicado de 1017 (mesmo cliente, valor e produto)",
    "1017": "possível duplicado de 1004 (mesmo cliente, valor e produto)",
    "1007": "possível duplicado de 1025 (mesmo cliente, valor e produto)",
    "1025": "possível duplicado de 1007 (mesmo cliente, valor e produto)",
}

# ─────────────────────────────────────────────
# FUNÇÕES DE LIMPEZA
# ─────────────────────────────────────────────

def normalizar_data(texto: str) -> str:
    texto = str(texto).strip()
    if re.match(r"^\d{2}/\d{2}/\d{4}$", texto):
        return texto
    if re.match(r"^\d{4}-\d{2}-\d{2}$", texto):
        return datetime.strptime(texto, "%Y-%m-%d").strftime("%d/%m/%Y")
    m = re.match(r"(\d{1,2})\s+([a-záéíóúâêîôûãõç\.]+)\s+(\d{4})", texto, re.IGNORECASE)
    if m:
        dia, mes_txt, ano = m.groups()
        mes_txt = mes_txt.replace(".", "").strip().lower()
        mes_num = MESES_PT.get(mes_txt)
        if mes_num:
            return f"{int(dia):02d}/{mes_num}/{ano}"
    return texto


def title_safe(texto: str) -> str:
    if not texto or not texto.strip():
        return texto
    return " ".join(
        "-".join(p.capitalize() for p in palavra.split("-"))
        for palavra in texto.strip().split()
    )


def executar_limpeza(df: pd.DataFrame) -> tuple[pd.DataFrame, list[dict]]:
    df = df.copy()
    log: list[dict] = []

    def registrar(pedido, campo, antes, depois, categoria):
        if str(antes).strip() != str(depois).strip():
            log.append({
                "ID Pedido": pedido,
                "Campo": campo,
                "Antes": antes,
                "Depois": depois,
                "Categoria": categoria,
            })

    # 1. Datas
    if "Data do Pedido" in df.columns:
        for i, row in df.iterrows():
            original = row["Data do Pedido"]
            corrigido = normalizar_data(original)
            registrar(row.get("ID Pedido", i), "Data do Pedido", original, corrigido, "Data")
            df.at[i, "Data do Pedido"] = corrigido

    # 2. Title Case
    for campo in CAMPOS_TITLE:
        if campo not in df.columns:
            continue
        for i, row in df.iterrows():
            original = row[campo]
            corrigido = title_safe(original)
            registrar(row.get("ID Pedido", i), campo, original, corrigido, "Capitalização")
            df.at[i, campo] = corrigido

    # 3. Status
    if "Status" in df.columns:
        for i, row in df.iterrows():
            original = row["Status"]
            chave = original.strip().lower()
            corrigido = MAPA_STATUS.get(chave, title_safe(original))
            if not corrigido.strip():
                obs = str(row.get("Observações", "")).strip().lower()
                if "fechado perdido" in obs or "closed lost" in obs:
                    corrigido = "Fechado Perdido"
                elif "fechado ganho" in obs or "closed won" in obs:
                    corrigido = "Fechado Ganho"
            registrar(row.get("ID Pedido", i), "Status", original, corrigido, "Status")
            df.at[i, "Status"] = corrigido

    # 4. Campos nulos
    for campo in CAMPOS_OBRIGATORIOS:
        if campo not in df.columns:
            continue
        for i, row in df.iterrows():
            valor = str(row[campo]).strip()
            if valor == "" or valor.lower() == "nan":
                registrar(row.get("ID Pedido", i), campo, valor, "N/A", "Nulo preenchido")
                df.at[i, campo] = "N/A"

    # 5. Duplicatas
    id_col = "ID Pedido" if "ID Pedido" in df.columns else None
    if id_col:
        dup_encontradas = [d for d in DUPLICATAS_CONFIRMADAS if d in df[id_col].astype(str).values]
        for dup in dup_encontradas:
            log.append({
                "ID Pedido": dup,
                "Campo": "Registro",
                "Antes": "Linha existente (duplicata confirmada)",
                "Depois": "REMOVIDO",
                "Categoria": "Duplicata removida",
            })
        df = df[~df[id_col].astype(str).isin(DUPLICATAS_CONFIRMADAS)].copy()

        # Sinalizar possíveis duplicatas
        if "Observações" in df.columns:
            for i, row in df.iterrows():
                pid = str(row[id_col]).strip()
                if pid in PARES_POSSIVEIS:
                    obs_atual = str(row["Observações"]).strip()
                    nova_obs = PARES_POSSIVEIS[pid]
                    if nova_obs not in obs_atual:
                        obs_final = f"{obs_atual}; {nova_obs}".lstrip("; ")
                        registrar(pid, "Observações", obs_atual, obs_final, "Duplicata sinalizada")
                        df.at[i, "Observações"] = obs_final

    return df.reset_index(drop=True), log


def gerar_excel(df_final: pd.DataFrame, log: list[dict]) -> bytes:
    buffer = io.BytesIO()
    df_log = pd.DataFrame(log)

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_final.to_excel(writer, sheet_name="Pedidos Corrigidos", index=False)
        df_log.to_excel(writer, sheet_name="Log de Alterações", index=False)

        wb = writer.book

        AZUL_ESCURO = "1F3864"
        AZUL_CLARO  = "DCE6F1"
        LARANJA     = "FCE4D6"
        CINZA       = "F2F2F2"

        borda = Border(
            left=Side(style="thin", color="BFBFBF"),
            right=Side(style="thin", color="BFBFBF"),
            top=Side(style="thin", color="BFBFBF"),
            bottom=Side(style="thin", color="BFBFBF"),
        )

        ws = wb["Pedidos Corrigidos"]
        for cell in ws[1]:
            cell.font      = Font(bold=True, color="FFFFFF", size=11)
            cell.fill      = PatternFill("solid", fgColor=AZUL_ESCURO)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border    = borda
        ws.row_dimensions[1].height = 30

        col_status = col_receita = col_obs = None
        for idx, cell in enumerate(ws[1], start=1):
            if cell.value == "Status":      col_status  = idx
            if cell.value == "Receita":     col_receita = idx
            if cell.value == "Observações": col_obs     = idx

        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            status_val  = ws.cell(row=row_idx, column=col_status).value  if col_status  else ""
            receita_val = ws.cell(row=row_idx, column=col_receita).value if col_receita else ""
            obs_val     = ws.cell(row=row_idx, column=col_obs).value     if col_obs     else ""

            if receita_val == "N/A":
                fill = PatternFill("solid", fgColor=LARANJA)
            elif status_val == "Fechado Perdido":
                fill = PatternFill("solid", fgColor=CINZA)
            elif obs_val and "duplicado" in str(obs_val).lower():
                fill = PatternFill("solid", fgColor="FFF2CC")
            elif row_idx % 2 == 0:
                fill = PatternFill("solid", fgColor=AZUL_CLARO)
            else:
                fill = PatternFill("solid", fgColor="FFFFFF")

            for cell in row:
                cell.fill      = fill
                cell.border    = borda
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[row_idx].height = 18

        larguras = [10, 22, 14, 18, 14, 14, 20, 16, 30]
        for i, w in enumerate(larguras, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"

        ws_log = wb["Log de Alterações"]
        for cell in ws_log[1]:
            cell.font      = Font(bold=True, color="FFFFFF", size=11)
            cell.fill      = PatternFill("solid", fgColor="375623")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border    = borda
        for row_idx, row in enumerate(ws_log.iter_rows(min_row=2), start=2):
            depois_val = ws_log.cell(row=row_idx, column=4).value
            if str(depois_val).upper() == "REMOVIDO":
                fill = PatternFill("solid", fgColor="FFB3B3")
            elif row_idx % 2 == 0:
                fill = PatternFill("solid", fgColor="EBF1DE")
            else:
                fill = PatternFill("solid", fgColor="FFFFFF")
            for cell in row:
                cell.fill      = fill
                cell.border    = borda
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        for i, w in enumerate([12, 20, 35, 35, 22], start=1):
            ws_log.column_dimensions[get_column_letter(i)].width = w
        ws_log.freeze_panes = "A2"

    return buffer.getvalue()


# ─────────────────────────────────────────────
# INTERFACE STREAMLIT
# ─────────────────────────────────────────────

st.set_page_config(
    page_title="Limpeza de Pedidos",
    page_icon="🧹",
    layout="wide",
)

st.title("🧹 Limpeza Automática de Pedidos")
st.markdown(
    "Faça upload de um arquivo **CSV de pedidos** para limpar e corrigir os dados automaticamente. "
    "Ao final, baixe o resultado em **CSV** ou **Excel formatado**."
)

uploaded_file = st.file_uploader("Escolha um arquivo CSV", type=["csv"])

if uploaded_file is None:
    st.info("Aguardando upload do arquivo CSV...")
    st.stop()

# Leitura
df_original = pd.read_csv(uploaded_file, dtype=str, keep_default_na=False)
df_original.columns = df_original.columns.str.strip()

st.divider()
st.subheader("Dados Originais")
st.dataframe(df_original, use_container_width=True)

# Limpeza
df_limpo, log = executar_limpeza(df_original)
df_log = pd.DataFrame(log)

# ── Métricas ──────────────────────────────────────────────────────────────────
st.divider()
st.subheader("Resumo das Correções")

total_erros    = len(df_log)
total_removidos = len(df_log[df_log["Depois"].astype(str).str.upper() == "REMOVIDO"]) if not df_log.empty else 0
total_reais    = total_erros - total_removidos
linhas_antes   = len(df_original)
linhas_depois  = len(df_limpo)

col1, col2, col3, col4, col5 = st.columns(5)
col1.metric("Linhas originais",   linhas_antes)
col2.metric("Linhas após limpeza", linhas_depois, delta=f"{linhas_depois - linhas_antes}")
col3.metric("Total de correções", total_reais)
col4.metric("Registros removidos", total_removidos)
col5.metric("Campos preenchidos (N/A)",
            len(df_log[df_log["Categoria"] == "Nulo preenchido"]) if not df_log.empty else 0)

# Gráfico de categorias
if not df_log.empty:
    st.markdown("**Correções por categoria:**")
    cats = df_log["Categoria"].value_counts().rename_axis("Categoria").reset_index(name="Quantidade")
    st.bar_chart(cats.set_index("Categoria"))

# ── Dados limpos ──────────────────────────────────────────────────────────────
st.divider()
st.subheader("Dados Após Limpeza")
st.dataframe(df_limpo, use_container_width=True)

# ── Log de alterações ─────────────────────────────────────────────────────────
with st.expander("Ver log completo de alterações", expanded=False):
    if df_log.empty:
        st.success("Nenhuma alteração necessária — os dados já estavam limpos!")
    else:
        st.dataframe(df_log, use_container_width=True)

# ── Downloads ─────────────────────────────────────────────────────────────────
st.divider()
st.subheader("Download")

col_csv, col_xlsx = st.columns(2)

csv_bytes = df_limpo.to_csv(index=False).encode("utf-8-sig")
col_csv.download_button(
    label="⬇️ Baixar como CSV",
    data=csv_bytes,
    file_name="pedidos_limpos.csv",
    mime="text/csv",
    use_container_width=True,
)

xlsx_bytes = gerar_excel(df_limpo, log)
col_xlsx.download_button(
    label="⬇️ Baixar como Excel (formatado)",
    data=xlsx_bytes,
    file_name="pedidos_limpos.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)
