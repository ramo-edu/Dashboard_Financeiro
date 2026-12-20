from pathlib import Path

import pandas as pd

from financeiro import indicadores as ind
from financeiro.leitura import ler_extratos

RAIZ = Path(__file__).parent.parent
REGRAS = ind.ler_regras(RAIZ / "categorias.csv")
T = ind.categorizar(ler_extratos([("e", (RAIZ / "exemplo/extrato_exemplo.xlsx").read_bytes())]).transacoes, REGRAS)
D = pd.Timestamp


def test_indicadores_do_exemplo():
    r = ind.resumo(T)
    assert (r.entradas, r.saidas, r.resultado, r.sem_aportes) == (1604350, 1286620, 317730, 17730)


def test_por_mes_e_por_categoria_somam_o_total():
    m = ind.por_mes(T)
    assert len(m) == 12 and m["entradas"].sum() == 1604350 and m["saidas"].sum() == 1286620
    c = ind.gastos_por_categoria(T)
    assert c["centavos"].sum() == 1286620
    assert dict(zip(c["categoria"], c["centavos"]))["Contabilidade"] == 300000


def test_mes_sem_movimento_aparece_zerado():
    t = T[T["data"].dt.month.isin([1, 3])]
    assert ind.por_mes(t)["entradas"].tolist()[1] == 0


def test_categoria_respeita_palavra_inteira_tipo_e_acento():
    t = pd.DataFrame({"descricao": ["METALURGICA", "Conta META", "PGTO DOMÍNIO", "PAGTO MERCADO PAGO"], "centavos": [-1, -1, -1, -1]})
    regras = [("META", "saida", "Marketing"), ("DOMINIO", "qualquer", "Infra"), ("MERCADO PAGO", "entrada", "Vendas")]
    assert ind.categorizar(t, regras)["categoria"].tolist() == ["Sem categoria", "Marketing", "Infra", "Sem categoria"]


def test_periodo_anterior():
    ini, fim = T["data"].min(), T["data"].max()
    # dezembro vai só até o dia 18: compara com 1 a 18 de novembro
    assert ind.periodo_anterior(D("2026-12-01"), fim, ini) == (D("2026-11-01"), D("2026-11-18"))
    assert ind.periodo_anterior(D("2026-03-01"), D("2026-03-31"), ini) == (D("2026-02-01"), D("2026-02-28"))
    assert ind.periodo_anterior(D("2026-04-01"), D("2026-06-30"), ini) == (D("2026-01-01"), D("2026-03-31"))
    assert ind.periodo_anterior(D("2026-03-10"), D("2026-03-19"), ini) == (D("2026-02-28"), D("2026-03-09"))
    assert ind.periodo_anterior(D("2026-01-01"), D("2026-01-31"), ini) is None


def test_moeda():
    assert ind.moeda(123456) == "R$ 1.234,56"
    assert ind.moeda(-5) == "-R$ 0,05"


def test_csv_nao_vira_formula():
    t = T.head(1).assign(descricao="=1+1")
    texto = ind.para_csv(t).decode("utf-8-sig")
    assert "'=1+1" in texto and texto.startswith("Data;")
