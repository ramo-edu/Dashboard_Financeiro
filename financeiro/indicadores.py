"""Categorias, indicadores e agrupamentos. Tudo em centavos inteiros; só ``moeda`` formata."""
from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from pathlib import Path

import pandas as pd

from .leitura import normalizar

SEM_CATEGORIA = "Sem categoria"
APORTES = "Aportes de sócios"  # entra na conta, mas não é receita
MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


@dataclass(frozen=True)
class Resumo:
    entradas: int
    saidas: int
    resultado: int
    sem_aportes: int


def moeda(centavos: int) -> str:
    texto = f"{abs(int(centavos)) / 100:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return f"{'-' if centavos < 0 else ''}R$ {texto}"


def ler_regras(caminho: Path) -> list[tuple[str, str, str]]:
    """Lê categorias.csv (contem;tipo;categoria). Vale a primeira regra que casar."""
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        return [(r["contem"].strip(), normalizar(r["tipo"] or "qualquer"), r["categoria"].strip())
                for r in csv.DictReader(f, delimiter=";") if r["contem"] and r["categoria"]]


def categorizar(t: pd.DataFrame, regras: list[tuple[str, str, str]]) -> pd.DataFrame:
    prontas = [(re.compile(rf"(?<!\w){re.escape(normalizar(c))}(?!\w)"), tipo, cat) for c, tipo, cat in regras]

    def categoria(descricao: str, centavos: int) -> str:
        texto, sentido = normalizar(descricao), "entrada" if centavos > 0 else "saida"
        for padrao, tipo, cat in prontas:
            if tipo in (sentido, "qualquer") and padrao.search(texto):
                return cat
        return SEM_CATEGORIA

    return t.assign(categoria=[categoria(d, c) for d, c in zip(t["descricao"], t["centavos"])])


def resumo(t: pd.DataFrame) -> Resumo:
    v = t["centavos"]
    aportes = int(v[(t["categoria"] == APORTES) & (v > 0)].sum())
    total = int(v.sum())
    return Resumo(int(v[v > 0].sum()), -int(v[v < 0].sum()), total, total - aportes)


def por_mes(t: pd.DataFrame) -> pd.DataFrame:
    """Entradas e saídas (positivas) por mês; mês sem movimento aparece com zero."""
    mes = t["data"].dt.to_period("M")
    tabela = pd.DataFrame({"entradas": t["centavos"].clip(lower=0).groupby(mes).sum(),
                           "saidas": -t["centavos"].clip(upper=0).groupby(mes).sum()})
    todos = pd.period_range(mes.min(), mes.max(), freq="M")
    tabela = tabela.reindex(todos, fill_value=0)
    tabela["rotulo"] = [f"{MESES[p.month - 1]}/{p.year % 100:02d}" for p in tabela.index]
    return tabela


def saldo_por_dia(t: pd.DataFrame) -> pd.Series:
    """Último saldo informado pelo banco em cada dia."""
    return t.dropna(subset=["saldo_centavos"]).groupby("data")["saldo_centavos"].last()


def gastos_por_categoria(t: pd.DataFrame) -> pd.DataFrame:
    g = -t[t["centavos"] < 0].groupby("categoria")["centavos"].sum()
    return g.sort_values(ascending=False).reset_index()


def maiores_gastos(t: pd.DataFrame, n: int = 8) -> pd.DataFrame:
    g = t[t["centavos"] < 0].nsmallest(n, "centavos")
    return g.assign(centavos=-g["centavos"])


def periodo_anterior(ini: pd.Timestamp, fim: pd.Timestamp, primeiro: pd.Timestamp):
    """Período de mesmo tamanho logo antes, ou None se o extrato não o cobre.

    Começando no dia 1º, compara meses: 1 a 18/dez com 1 a 18/nov. Senão, compara dias corridos.
    """
    if ini.day == 1:
        n = (fim.year - ini.year) * 12 + fim.month - ini.month + 1
        a, b = ini - pd.DateOffset(months=n), fim - pd.DateOffset(months=n)
        if fim.is_month_end:
            b = b + pd.offsets.MonthEnd(0)
    else:
        b = ini - pd.Timedelta(days=1)
        a = b - (fim - ini)
    # O extrato cobre o mês se começa nele: a 1ª transação raramente cai no dia 1º.
    coberto = a >= primeiro or (a.day == 1 and a.to_period("M") == primeiro.to_period("M"))
    return (a, b) if coberto else None


def para_csv(t: pd.DataFrame) -> bytes:
    """CSV para o Excel brasileiro. Texto que pareceria fórmula ganha um apóstrofo."""
    seguro = lambda x: f"'{x}" if str(x).startswith(("=", "+", "-", "@")) else x
    reais = lambda c: "" if pd.isna(c) else f"{int(c) / 100:.2f}".replace(".", ",")
    saida = pd.DataFrame({
        "Data": t["data"].dt.strftime("%d/%m/%Y"), "Descrição": t["descricao"].map(seguro), "Categoria": t["categoria"],
        "Documento": t["documento"].map(seguro), "Valor": t["centavos"].map(reais), "Saldo": t["saldo_centavos"].map(reais),
    })
    return saida.to_csv(index=False, sep=";").encode("utf-8-sig")
