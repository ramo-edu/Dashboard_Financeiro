"""Testes da leitura: cada regra de limpeza e a conferência com a planilha original."""
import io
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from financeiro.leitura import Mapa, ler_extratos, para_centavos, para_data

EXEMPLO = Path(__file__).parent.parent / "exemplo" / "extrato_exemplo.xlsx"


def planilha(**abas):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for nome, linhas in abas.items():
        ws = wb.create_sheet(nome)
        for linha in linhas:
            ws.append(linha)
    saida = io.BytesIO()
    wb.save(saida)
    return saida.getvalue()


CAB = ["Data", "Descrição", "Documento", "Valor", "Saldo"]


@pytest.mark.parametrize("entrada, centavos", [
    (10.1, 1010), (-0.29, -29), (5, 500), ("1.234,56", 123456), ("-1.234,56", -123456),
    ("R$ 10,00", 1000), ("- R$ 10,00", -1000), ("10,00-", -1000), ("(10,00)", -1000),
    ("10,00 D", -1000), ("10,00 C", 1000), ("1234.56", 123456), ("1,234.56", 123456),
    ("1.234", 123400), ("1.234.567", 123456700), ("\u22125,00", -500),
    ("", None), (None, None), (float("nan"), None), ("abc", None), (True, None),
])
def test_para_centavos(entrada, centavos):
    assert para_centavos(entrada) == centavos


@pytest.mark.parametrize("entrada, dia", [
    ("03/02/2026", "2026-02-03"), ("03/02/26", "2026-02-03"), ("2026-02-03", "2026-02-03"),
    ("03/02/2026 14:30", "2026-02-03"), (datetime(2026, 2, 3, 9), "2026-02-03"),
])
def test_para_data(entrada, dia):
    assert para_data(entrada) == pd.Timestamp(dia)


@pytest.mark.parametrize("entrada", ["31/02/2026", "total", None, 46000, float("nan"), pd.NaT])
def test_data_invalida(entrada):
    assert para_data(entrada) is None


def test_exemplo_confere_com_a_planilha_original():
    """Soma as células direto com openpyxl, sem passar pelo leitor."""
    esperado = {}
    wb = openpyxl.load_workbook(EXEMPLO, data_only=True)
    for ws in wb:
        for data, desc, doc, valor, _ in ws.iter_rows(min_row=5, values_only=True):
            if doc is None:
                continue
            if isinstance(valor, str):
                valor = float(valor.replace(".", "").replace(",", "."))
            esperado[doc] = round(valor * 100)  # o documento é único: a repetida entra uma vez
    e = ler_extratos([("exemplo.xlsx", EXEMPLO.read_bytes())])
    assert len(e.transacoes) == len(esperado) == 155
    assert dict(zip(e.transacoes["documento"], e.transacoes["centavos"])) == esperado
    assert e.transacoes["centavos"].sum() == 317730
    assert e.transacoes["saldo_centavos"].iloc[-1] == 467730
    assert e.descartes["motivo"].value_counts().to_dict() == {
        "Linha vazia": 2, "Linha de saldo": 2, "Repetida em outra aba ou arquivo": 1}
    assert e.saldo_verificado == 154 and e.saldo_divergente.empty
    assert e.lidas == len(e.transacoes) + len(e.descartes)


def test_nao_altera_a_planilha():
    antes = EXEMPLO.read_bytes()
    ler_extratos([("a.xlsx", antes)])
    assert EXEMPLO.read_bytes() == antes


def test_iguais_na_mesma_aba_sao_duas_transacoes():
    linha = ["16/01/2026", "TARIFA PIX", None, -1.5, None]
    dados = planilha(A=[CAB, linha, linha])
    assert len(ler_extratos([("a.xlsx", dados)]).transacoes) == 2
    # O mesmo arquivo enviado duas vezes não dobra nada.
    assert len(ler_extratos([("a.xlsx", dados), ("b.xlsx", dados)]).transacoes) == 2


def test_linha_ilegivel_e_avisada_e_nao_some():
    e = ler_extratos([("a.xlsx", planilha(A=[CAB, ["01/01/2026", "OK", 1, 10, 10], ["01/01/2026", "RUIM", 2, "?", 10]]))])
    assert len(e.transacoes) == 1
    assert e.ilegiveis["descricao"].tolist() == ["RUIM"]


def test_credito_e_debito_em_colunas_separadas():
    e = ler_extratos([("a.xlsx", planilha(A=[["Data", "Histórico", "Crédito", "Débito"], ["01/01/2026", "V", 10, None], ["02/01/2026", "G", None, 4]]))])
    assert e.transacoes["centavos"].tolist() == [1000, -400]


def test_coluna_de_natureza_da_o_sinal():
    e = ler_extratos([("a.xlsx", planilha(A=[["Data", "Lançamento", "Valor", "D/C"], ["01/01/2026", "V", 10, "C"], ["02/01/2026", "G", 4, "D"]]))])
    assert e.transacoes["centavos"].tolist() == [1000, -400]


def test_extrato_do_mais_novo_para_o_mais_velho():
    e = ler_extratos([("a.xlsx", planilha(A=[CAB, ["02/01/2026", "C", 3, 1, 16], ["01/01/2026", "B", 2, 5, 15], ["01/01/2026", "A", 1, 10, 10]]))])
    assert e.transacoes["descricao"].tolist() == ["A", "B", "C"]
    assert e.saldo_divergente.empty


def test_saldo_que_nao_bate_e_apontado():
    e = ler_extratos([("a.xlsx", planilha(A=[CAB, ["01/01/2026", "A", 1, 10, 10], ["02/01/2026", "B", 2, 5, 99]]))])
    assert e.saldo_divergente["descricao"].tolist() == ["B"]


def test_saldo_so_no_fim_do_dia():
    e = ler_extratos([("a.xlsx", planilha(A=[CAB, ["01/01/2026", "A", 1, 10, 10], ["02/01/2026", "B", 2, 5, None], ["02/01/2026", "C", 3, 5, 20]]))])
    assert e.saldo_verificado == 1 and e.saldo_divergente.empty


def test_aba_desconhecida_pede_as_colunas():
    dados = planilha(A=[["Quando", "O quê", "Quanto"], ["01/01/2026", "X", 10]])
    e = ler_extratos([("a.xlsx", dados)])
    assert e.transacoes.empty and list(e.nao_reconhecidas) == [("a.xlsx", "A")]
    e = ler_extratos([("a.xlsx", dados)], {("a.xlsx", "A"): Mapa(0, {"data": 0, "descricao": 1, "valor": 2})})
    assert e.transacoes["centavos"].tolist() == [1000] and not e.nao_reconhecidas


def test_arquivo_invalido():
    with pytest.raises(ValueError, match="nota.xlsx"):
        ler_extratos([("nota.xlsx", b"nao sou planilha")])
