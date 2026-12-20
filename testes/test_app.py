"""Abre o app inteiro sem navegador e confere o que aparece na tela."""
from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

RAIZ = Path(__file__).parent.parent
pytestmark = pytest.mark.skipif(any((RAIZ / "dados").glob("*.xlsx")), reason="há extratos em dados/; estes testes usam o exemplo")


def abrir():
    at = AppTest.from_file(str(RAIZ / "app.py"), default_timeout=30).run()
    assert not at.exception
    return at


def cartoes(at):
    return {m.label: m.value for m in at.metric}


def campo(lista, rotulo):
    return next(x for x in lista if x.label == rotulo)


def test_abre_com_o_exemplo_avisando_que_e_ficticio():
    at = abrir()
    assert "Dados fictícios" in at.warning[0].value
    assert cartoes(at) == {"Entradas": "R$ 16.043,50", "Saídas": "R$ 12.866,20", "Resultado": "R$ 3.177,30",
                           "Sem aportes": "R$ 177,30", "Saldo final": "R$ 4.677,30"}


def test_filtro_de_mes_compara_com_o_mesmo_trecho_do_mes_anterior():
    at = abrir()
    campo(at.selectbox, "Período").select("Dezembro de 2026").run()
    assert not at.exception
    assert cartoes(at)["Entradas"] == "R$ 959,50"
    assert any("01/11/2026 a 18/11/2026" in c.value for c in at.caption)
    assert all(m.delta for m in at.metric)


def test_todos_os_periodos_e_tipos_abrem():
    at = abrir()
    for opcao in campo(at.selectbox, "Período").options:
        campo(at.selectbox, "Período").select(opcao).run()
        assert not at.exception, opcao
    for tipo in ("Entradas", "Saídas"):
        campo(at.selectbox, "Tipo").select(tipo).run()
        assert not at.exception, tipo


def test_categoria_e_busca():
    at = abrir()
    at.multiselect[0].select("Contabilidade").run()
    assert cartoes(at)["Saídas"] == "R$ 3.000,00"
    at.text_input[0].input("nada parecido").run()
    assert not at.exception and not at.metric
    assert any("Nenhuma transação" in i.value for i in at.info)
