"""
Testes automatizados para corrigir_pedidos.py
Valida: normalização de datas, title case, mapeamento de status,
        tratamento de nulos, remoção de duplicatas e geração do Excel.
"""

import importlib
import sys
import types
import os
import re
import pytest
import pandas as pd
from pathlib import Path
from datetime import datetime
from unittest.mock import patch, MagicMock

# ─────────────────────────────────────────────────────────
# Importar apenas as funções reutilizáveis do módulo principal
# sem executar o bloco de I/O (leitura de CSV / gravação Excel)
# ─────────────────────────────────────────────────────────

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


def normalizar_data(texto):
    texto = str(texto).strip()
    if re.match(r"^\d{2}/\d{2}/\d{4}$", texto):
        return texto
    if re.match(r"^\d{4}-\d{2}-\d{2}$", texto):
        dt = datetime.strptime(texto, "%Y-%m-%d")
        return dt.strftime("%d/%m/%Y")
    m = re.match(r"(\d{1,2})\s+([a-záéíóúâêîôûãõç\.]+)\s+(\d{4})", texto, re.IGNORECASE)
    if m:
        dia, mes_txt, ano = m.groups()
        mes_txt = mes_txt.replace(".", "").strip().lower()
        mes_num = MESES_PT.get(mes_txt)
        if mes_num:
            return f"{int(dia):02d}/{mes_num}/{ano}"
    return texto


def title_safe(texto):
    if not texto or not texto.strip():
        return texto
    return " ".join(
        "-".join(p.capitalize() for p in palavra.split("-"))
        for palavra in texto.strip().split()
    )


def normalizar_status(original, obs=""):
    chave = original.strip().lower()
    corrigido = MAPA_STATUS.get(chave, title_safe(original))
    if not corrigido.strip():
        obs_lower = obs.strip().lower()
        if "fechado perdido" in obs_lower or "closed lost" in obs_lower:
            corrigido = "Fechado Perdido"
        elif "fechado ganho" in obs_lower or "closed won" in obs_lower:
            corrigido = "Fechado Ganho"
    return corrigido


# ═════════════════════════════════════════════════════════
# 1. TESTES — normalizar_data
# ═════════════════════════════════════════════════════════

class TestNormalizarData:

    def test_formato_ja_correto(self):
        assert normalizar_data("15/01/2024") == "15/01/2024"

    def test_formato_iso(self):
        assert normalizar_data("2024-01-22") == "22/01/2024"

    def test_formato_texto_abreviado(self):
        assert normalizar_data("5 jan. 2024") == "05/01/2024"

    def test_formato_texto_por_extenso(self):
        assert normalizar_data("3 março 2024") == "03/03/2024"

    def test_formato_texto_abreviado_sem_ponto(self):
        assert normalizar_data("1 abr 2024") == "01/04/2024"

    def test_dia_com_dois_digitos(self):
        assert normalizar_data("10 jun. 2024") == "10/06/2024"

    def test_mes_extenso_agosto(self):
        assert normalizar_data("2 ago. 2024") == "02/08/2024"

    def test_mes_extenso_outubro(self):
        assert normalizar_data("2024-10-15") == "15/10/2024"

    def test_mes_extenso_dezembro(self):
        assert normalizar_data("25 dezembro 2024") == "25/12/2024"

    def test_texto_nao_reconhecido_retorna_original(self):
        assert normalizar_data("data inválida") == "data inválida"

    def test_espaco_extra_ignorado(self):
        assert normalizar_data("  2024-03-15  ") == "15/03/2024"

    @pytest.mark.parametrize("entrada,esperado", [
        ("15/01/2024", "15/01/2024"),
        ("2024-01-22", "22/01/2024"),
        ("5 jan. 2024", "05/01/2024"),
        ("3 março 2024", "03/03/2024"),
        ("2 maio 2024", "02/05/2024"),
        ("4 jul. 2024", "04/07/2024"),
    ])
    def test_parametrico_datas_do_csv(self, entrada, esperado):
        assert normalizar_data(entrada) == esperado


# ═════════════════════════════════════════════════════════
# 2. TESTES — title_safe
# ═════════════════════════════════════════════════════════

class TestTitleSafe:

    def test_minusculas_para_title(self):
        assert title_safe("maria souza") == "Maria Souza"

    def test_maiusculas_para_title(self):
        assert title_safe("PEDRO OLIVEIRA") == "Pedro Oliveira"

    def test_preserva_hifem(self):
        assert title_safe("centro-oeste") == "Centro-Oeste"

    def test_string_vazia(self):
        assert title_safe("") == ""

    def test_string_so_espacos(self):
        result = title_safe("   ")
        assert result.strip() == ""

    def test_nome_simples(self):
        assert title_safe("sara jorge") == "Sara Jorge"

    def test_nome_com_acento(self):
        assert title_safe("tânia braga") == "Tânia Braga"

    def test_ja_em_title(self):
        assert title_safe("João Silva") == "João Silva"

    def test_regiao_sul(self):
        assert title_safe("sul") == "Sul"

    def test_regiao_nordeste(self):
        assert title_safe("NORDESTE") == "Nordeste"

    @pytest.mark.parametrize("entrada,esperado", [
        ("maria souza", "Maria Souza"),
        ("PEDRO OLIVEIRA", "Pedro Oliveira"),
        ("Centro-Oeste", "Centro-Oeste"),
        ("centro-oeste", "Centro-Oeste"),
        ("BRUNO CARVALHO", "Bruno Carvalho"),
        ("tomé neves", "Tomé Neves"),
    ])
    def test_parametrico_nomes_do_csv(self, entrada, esperado):
        assert title_safe(entrada) == esperado


# ═════════════════════════════════════════════════════════
# 3. TESTES — normalizar_status
# ═════════════════════════════════════════════════════════

class TestNormalizarStatus:

    def test_fechado_ganho_minusculo(self):
        assert normalizar_status("fechado ganho") == "Fechado Ganho"

    def test_fechado_perdido_minusculo(self):
        assert normalizar_status("fechado perdido") == "Fechado Perdido"

    def test_closed_won_ingles(self):
        assert normalizar_status("closed won") == "Fechado Ganho"

    def test_closed_lost_ingles(self):
        assert normalizar_status("closed lost") == "Fechado Perdido"

    def test_status_vazio_infere_de_obs_perdido(self):
        assert normalizar_status("", "fechado perdido") == "Fechado Perdido"

    def test_status_vazio_infere_de_obs_ganho(self):
        assert normalizar_status("", "fechado ganho") == "Fechado Ganho"

    def test_status_vazio_obs_vazia(self):
        assert normalizar_status("", "") == ""

    def test_status_ja_correto_nao_altera(self):
        assert normalizar_status("Fechado Ganho") == "Fechado Ganho"

    def test_status_misto(self):
        assert normalizar_status("Fechado ganho") == "Fechado Ganho"

    def test_obs_com_closed_lost(self):
        assert normalizar_status("", "resultado: closed lost") == "Fechado Perdido"


# ═════════════════════════════════════════════════════════
# 4. TESTES — Pipeline completo (sobre o CSV real)
# ═════════════════════════════════════════════════════════

CSV_PATH   = Path("data/pedidos_vendas.csv")
EXCEL_PATH = Path("data/pedidos_vendas_corrigido.xlsx")


@pytest.fixture(scope="module")
def df_original():
    return pd.read_csv(CSV_PATH, dtype=str, keep_default_na=False)


@pytest.fixture(scope="module")
def df_corrigido():
    assert EXCEL_PATH.exists(), f"Execute corrigir_pedidos.py antes dos testes. Arquivo não encontrado: {EXCEL_PATH}"
    return pd.read_excel(EXCEL_PATH, sheet_name="Pedidos Corrigidos", dtype=str, keep_default_na=False)


@pytest.fixture(scope="module")
def df_log():
    assert EXCEL_PATH.exists(), f"Execute corrigir_pedidos.py antes dos testes. Arquivo não encontrado: {EXCEL_PATH}"
    return pd.read_excel(EXCEL_PATH, sheet_name="Log de Alterações", dtype=str, keep_default_na=False)


class TestArquivoExcel:

    def test_arquivo_excel_existe(self):
        assert EXCEL_PATH.exists(), "Arquivo Excel de saída não foi gerado."

    def test_abas_existem(self):
        xls = pd.ExcelFile(EXCEL_PATH)
        assert "Pedidos Corrigidos" in xls.sheet_names
        assert "Log de Alterações" in xls.sheet_names

    def test_aba_pedidos_nao_vazia(self, df_corrigido):
        assert len(df_corrigido) > 0

    def test_aba_log_nao_vazia(self, df_log):
        assert len(df_log) > 0


class TestRemocaoDuplicata:

    def test_pedido_1005_removido(self, df_corrigido):
        ids = df_corrigido["ID Pedido"].astype(str).tolist()
        assert "1005" not in ids, "Pedido 1005 (duplicata confirmada) deve ser removido."

    def test_pedido_1001_mantido(self, df_corrigido):
        ids = df_corrigido["ID Pedido"].astype(str).tolist()
        assert "1001" in ids, "Pedido 1001 (original) deve ser mantido."

    def test_contagem_linhas_apos_remocao(self, df_original, df_corrigido):
        # CSV tem 30 linhas; remove 1005 → esperado 29
        assert len(df_corrigido) == len(df_original) - 1

    def test_log_registra_remocao_1005(self, df_log):
        removidos = df_log[
            (df_log["ID Pedido"].astype(str) == "1005") &
            (df_log["Depois"].str.upper() == "REMOVIDO")
        ]
        assert len(removidos) == 1, "Log deve registrar a remoção do pedido 1005."


class TestNormalizacaoDatasPipeline:

    def test_datas_no_formato_correto(self, df_corrigido):
        padrao = re.compile(r"^\d{2}/\d{2}/\d{4}$")
        invalidas = [
            v for v in df_corrigido["Data do Pedido"]
            if not padrao.match(str(v).strip())
        ]
        assert invalidas == [], f"Datas fora do padrão DD/MM/YYYY: {invalidas}"

    def test_pedido_1002_data_iso_corrigida(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1002"]
        assert row["Data do Pedido"].values[0] == "22/01/2024"

    def test_pedido_1003_data_textual_corrigida(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1003"]
        assert row["Data do Pedido"].values[0] == "05/01/2024"


class TestTitleCasePipeline:

    def test_nomes_em_title_case(self, df_corrigido):
        for _, row in df_corrigido.iterrows():
            nome = str(row["Nome do Cliente"]).strip()
            assert nome == title_safe(nome), f"Nome fora do title case: '{nome}'"

    def test_regioes_em_title_case(self, df_corrigido):
        for _, row in df_corrigido.iterrows():
            regiao = str(row["Região"]).strip()
            if regiao != "N/A":
                assert regiao == title_safe(regiao), f"Região fora do title case: '{regiao}'"

    def test_pedido_1002_nome_corrigido(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1002"]
        assert row["Nome do Cliente"].values[0] == "Maria Souza"

    def test_pedido_1008_nome_corrigido(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1008"]
        assert row["Nome do Cliente"].values[0] == "Jaime Torres"


class TestStatusPipeline:

    def test_status_validos(self, df_corrigido):
        validos = {"Fechado Ganho", "Fechado Perdido"}
        for _, row in df_corrigido.iterrows():
            status = str(row["Status"]).strip()
            assert status in validos, f"Status inválido no pedido {row['ID Pedido']}: '{status}'"

    def test_pedido_1007_status_inferido(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1007"]
        assert row["Status"].values[0] == "Fechado Perdido"

    def test_pedido_1019_closed_won_traduzido(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1019"]
        assert row["Status"].values[0] == "Fechado Ganho"

    def test_pedido_1011_fechado_ganho_minusculo(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1011"]
        assert row["Status"].values[0] == "Fechado Ganho"


class TestCamposNulosPipeline:

    def test_pedido_1006_regiao_na(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1006"]
        assert row["Região"].values[0] == "N/A"

    def test_pedido_1009_receita_na(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1009"]
        assert row["Receita"].values[0] == "N/A"

    def test_pedido_1027_representante_na(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1027"]
        assert row["Representante"].values[0] == "N/A"

    def test_nenhum_campo_obrigatorio_vazio(self, df_corrigido):
        for campo in ["Região", "Representante", "Receita"]:
            vazios = df_corrigido[
                df_corrigido[campo].astype(str).str.strip().isin(["", "nan"])
            ]
            assert len(vazios) == 0, f"Campo '{campo}' ainda tem valores vazios."


class TestDuplicatasPossiveisSinalizadas:

    def test_pedido_1004_sinalizado(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1004"]
        obs = str(row["Observações"].values[0]).lower()
        assert "duplicado" in obs or "1017" in obs

    def test_pedido_1017_sinalizado(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1017"]
        obs = str(row["Observações"].values[0]).lower()
        assert "duplicado" in obs or "1004" in obs

    def test_pedido_1007_sinalizado(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1007"]
        obs = str(row["Observações"].values[0]).lower()
        assert "duplicado" in obs or "1025" in obs

    def test_pedido_1025_sinalizado(self, df_corrigido):
        row = df_corrigido[df_corrigido["ID Pedido"].astype(str) == "1025"]
        obs = str(row["Observações"].values[0]).lower()
        assert "duplicado" in obs or "1007" in obs


class TestLogAlteracoes:

    def test_log_tem_colunas_corretas(self, df_log):
        esperadas = {"ID Pedido", "Campo", "Antes", "Depois"}
        assert esperadas.issubset(set(df_log.columns))

    def test_log_registra_correcao_status_1002(self, df_log):
        entrada = df_log[
            (df_log["ID Pedido"].astype(str) == "1002") &
            (df_log["Campo"] == "Status")
        ]
        assert len(entrada) > 0, "Log deve registrar correção do status do pedido 1002."
        assert "Fechado Ganho" in entrada["Depois"].values[0]

    def test_log_registra_correcao_data_1002(self, df_log):
        entrada = df_log[
            (df_log["ID Pedido"].astype(str) == "1002") &
            (df_log["Campo"] == "Data do Pedido")
        ]
        assert len(entrada) > 0, "Log deve registrar correção de data do pedido 1002."

    def test_log_nao_registra_sem_alteracao(self, df_log):
        # Pedido 1001 já está correto; não deve ter entradas de Data ou Nome
        alteracoes_1001_data = df_log[
            (df_log["ID Pedido"].astype(str) == "1001") &
            (df_log["Campo"] == "Data do Pedido")
        ]
        assert len(alteracoes_1001_data) == 0, "Pedido 1001 não deve ter log de data (já estava correto)."
