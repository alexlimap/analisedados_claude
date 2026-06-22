import pandas as pd
import re
from datetime import datetime

ARQUIVO_ENTRADA = "data/pedidos_vendas.csv"
ARQUIVO_SAIDA   = "data/pedidos_vendas_corrigido.xlsx"

# ─────────────────────────────────────────────
# 1. LEITURA
# ─────────────────────────────────────────────
df = pd.read_csv(ARQUIVO_ENTRADA, dtype=str, keep_default_na=False)
df.columns = df.columns.str.strip()

log = []  # registra cada correção aplicada

def registrar(pedido, campo, antes, depois):
    if str(antes).strip() != str(depois).strip():
        log.append({"ID Pedido": pedido, "Campo": campo, "Antes": antes, "Depois": depois})

# ─────────────────────────────────────────────
# 2. PADRONIZAR DATAS → DD/MM/YYYY
# ─────────────────────────────────────────────
MESES_PT = {
    "jan": "01", "fev": "02", "mar": "03", "abr": "04",
    "mai": "05", "jun": "06", "jul": "07", "ago": "08",
    "set": "09", "out": "10", "nov": "11", "dez": "12",
    "janeiro": "01", "fevereiro": "02", "março": "03", "abril": "04",
    "maio": "05", "junho": "06", "julho": "07", "agosto": "08",
    "setembro": "09", "outubro": "10", "novembro": "11", "dezembro": "12",
}

def normalizar_data(texto):
    texto = str(texto).strip()

    # Já está em DD/MM/YYYY
    if re.match(r"^\d{2}/\d{2}/\d{4}$", texto):
        return texto

    # Formato ISO YYYY-MM-DD
    if re.match(r"^\d{4}-\d{2}-\d{2}$", texto):
        dt = datetime.strptime(texto, "%Y-%m-%d")
        return dt.strftime("%d/%m/%Y")

    # Texto: "5 jan. 2024" / "3 março 2024" / "2 ago. 2024"
    m = re.match(r"(\d{1,2})\s+([a-záéíóúâêîôûãõç\.]+)\s+(\d{4})", texto, re.IGNORECASE)
    if m:
        dia, mes_txt, ano = m.groups()
        mes_txt = mes_txt.replace(".", "").strip().lower()
        mes_num = MESES_PT.get(mes_txt)
        if mes_num:
            return f"{int(dia):02d}/{mes_num}/{ano}"

    return texto  # retorna sem alteração se não reconhecido

for i, row in df.iterrows():
    original = row["Data do Pedido"]
    corrigido = normalizar_data(original)
    registrar(row["ID Pedido"], "Data do Pedido", original, corrigido)
    df.at[i, "Data do Pedido"] = corrigido

# ─────────────────────────────────────────────
# 3. CAPITALIZAÇÃO TÍTULO (Title Case) — Nome, Região, Representante
# ─────────────────────────────────────────────
def title_safe(texto):
    """Title case preservando acentos e hífen."""
    if not texto or not texto.strip():
        return texto
    return " ".join(
        "-".join(p.capitalize() for p in palavra.split("-"))
        for palavra in texto.strip().split()
    )

CAMPOS_TITLE = ["Nome do Cliente", "Região", "Representante"]
for campo in CAMPOS_TITLE:
    for i, row in df.iterrows():
        original = row[campo]
        corrigido = title_safe(original)
        registrar(row["ID Pedido"], campo, original, corrigido)
        df.at[i, campo] = corrigido

# ─────────────────────────────────────────────
# 4. PADRONIZAR STATUS (PT-BR, Title Case)
# ─────────────────────────────────────────────
MAPA_STATUS = {
    "fechado ganho": "Fechado Ganho",
    "closed won":    "Fechado Ganho",   # inglês → PT-BR
    "fechado perdido": "Fechado Perdido",
    "closed lost":   "Fechado Perdido",
}

for i, row in df.iterrows():
    original = row["Status"]
    chave = original.strip().lower()
    corrigido = MAPA_STATUS.get(chave, title_safe(original))

    # Pedido 1007: status vazio, mas Observações contém "fechado perdido"
    if not corrigido.strip():
        obs = row.get("Observações", "").strip().lower()
        if "fechado perdido" in obs or "closed lost" in obs:
            corrigido = "Fechado Perdido"
        elif "fechado ganho" in obs or "closed won" in obs:
            corrigido = "Fechado Ganho"

    registrar(row["ID Pedido"], "Status", original, corrigido)
    df.at[i, "Status"] = corrigido

# ─────────────────────────────────────────────
# 5. CAMPOS NULOS — marcar com "N/A" e registrar
# ─────────────────────────────────────────────
CAMPOS_OBRIGATORIOS = ["Região", "Representante", "Receita"]
for campo in CAMPOS_OBRIGATORIOS:
    for i, row in df.iterrows():
        valor = str(row[campo]).strip()
        if valor == "" or valor.lower() == "nan":
            registrar(row["ID Pedido"], campo, valor, "N/A")
            df.at[i, campo] = "N/A"

# ─────────────────────────────────────────────
# 6. REMOVER DUPLICATA CONFIRMADA (1005 = cópia exata de 1001)
#    Manter as "possíveis duplicatas" com flag na coluna Observações
# ─────────────────────────────────────────────
duplicatas_confirmadas = ["1005"]
df_sem_dup = df[~df["ID Pedido"].isin(duplicatas_confirmadas)].copy()
log.append({
    "ID Pedido": "1005",
    "Campo": "Registro",
    "Antes": "Linha existente (duplicata de 1001)",
    "Depois": "REMOVIDO"
})

# Sinalizar pares de possíveis duplicatas não marcados: 1004/1017 e 1007/1025
pares_possiveis = {
    "1004": "possível duplicado de 1017 (mesmo cliente, valor e produto)",
    "1017": "possível duplicado de 1004 (mesmo cliente, valor e produto)",
    "1007": "possível duplicado de 1025 (mesmo cliente, valor e produto)",
    "1025": "possível duplicado de 1007 (mesmo cliente, valor e produto)",
}
for i, row in df_sem_dup.iterrows():
    pid = str(row["ID Pedido"]).strip()
    if pid in pares_possiveis:
        obs_atual = str(row["Observações"]).strip()
        nova_obs = pares_possiveis[pid]
        if nova_obs not in obs_atual:
            obs_final = f"{obs_atual}; {nova_obs}".lstrip("; ")
            registrar(pid, "Observações", obs_atual, obs_final)
            df_sem_dup.at[i, "Observações"] = obs_final

df_final = df_sem_dup.reset_index(drop=True)

# ─────────────────────────────────────────────
# 7. GRAVAR EXCEL COM FORMATAÇÃO
# ─────────────────────────────────────────────
with pd.ExcelWriter(ARQUIVO_SAIDA, engine="openpyxl") as writer:

    # Aba 1: dados corrigidos
    df_final.to_excel(writer, sheet_name="Pedidos Corrigidos", index=False)

    # Aba 2: log de alterações
    df_log = pd.DataFrame(log)
    df_log.to_excel(writer, sheet_name="Log de Alterações", index=False)

    wb = writer.book

    # ── Formatar aba Pedidos Corrigidos ──────────────────────────────────
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    ws_dados = wb["Pedidos Corrigidos"]

    AZUL_ESCURO = "1F3864"
    AZUL_CLARO  = "DCE6F1"
    VERDE_CLARO = "E2EFDA"
    LARANJA     = "FCE4D6"
    CINZA       = "F2F2F2"

    borda_fina = Border(
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
        top=Side(style="thin", color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF"),
    )

    # Cabeçalho
    for cell in ws_dados[1]:
        cell.font      = Font(bold=True, color="FFFFFF", size=11)
        cell.fill      = PatternFill("solid", fgColor=AZUL_ESCURO)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = borda_fina

    ws_dados.row_dimensions[1].height = 30

    # Linhas de dados
    col_status = None
    col_receita = None
    col_obs = None
    for idx, cell in enumerate(ws_dados[1], start=1):
        if cell.value == "Status":    col_status  = idx
        if cell.value == "Receita":   col_receita = idx
        if cell.value == "Observações": col_obs   = idx

    for row_idx, row in enumerate(ws_dados.iter_rows(min_row=2), start=2):
        status_val  = ws_dados.cell(row=row_idx, column=col_status).value  if col_status  else ""
        receita_val = ws_dados.cell(row=row_idx, column=col_receita).value if col_receita else ""
        obs_val     = ws_dados.cell(row=row_idx, column=col_obs).value     if col_obs     else ""

        # Cor da linha
        if receita_val == "N/A" or (obs_val and "receita ausente" in str(obs_val).lower()):
            linha_fill = PatternFill("solid", fgColor=LARANJA)
        elif status_val == "Fechado Perdido":
            linha_fill = PatternFill("solid", fgColor=CINZA)
        elif obs_val and "duplicado" in str(obs_val).lower():
            linha_fill = PatternFill("solid", fgColor="FFF2CC")
        elif row_idx % 2 == 0:
            linha_fill = PatternFill("solid", fgColor=AZUL_CLARO)
        else:
            linha_fill = PatternFill("solid", fgColor="FFFFFF")

        for cell in row:
            cell.fill      = linha_fill
            cell.border    = borda_fina
            cell.alignment = Alignment(vertical="center", wrap_text=True)

        ws_dados.row_dimensions[row_idx].height = 18

    # Largura das colunas
    larguras = [10, 22, 14, 18, 14, 14, 20, 16, 30]
    for i, largura in enumerate(larguras, start=1):
        ws_dados.column_dimensions[get_column_letter(i)].width = largura

    ws_dados.freeze_panes = "A2"

    # ── Formatar aba Log ─────────────────────────────────────────────────
    ws_log = wb["Log de Alterações"]

    for cell in ws_log[1]:
        cell.font      = Font(bold=True, color="FFFFFF", size=11)
        cell.fill      = PatternFill("solid", fgColor="375623")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = borda_fina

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
            cell.border    = borda_fina
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    for i, w in enumerate([12, 20, 35, 35], start=1):
        ws_log.column_dimensions[get_column_letter(i)].width = w

    ws_log.freeze_panes = "A2"

print(f"\n[OK] Arquivo gerado: {ARQUIVO_SAIDA}")
print(f"[OK] Pedidos na planilha final: {len(df_final)}")
print(f"[OK] Total de correcoes registradas no log: {len(log)}")
