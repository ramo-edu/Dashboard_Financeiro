"""Gráficos Plotly. A cor segue o significado: violeta é entrada ou saldo, laranja é saída."""
from __future__ import annotations

import pandas as pd
import plotly.graph_objects as go

from .indicadores import moeda

ENTRADA, SAIDA = "#5B4FE0", "#D9692B"  # par validado para daltonismo e contraste sobre branco
TINTA, TINTA_SUAVE, GRADE = "#1F1D36", "#5F5D75", "#E9E8F1"
CONFIG = {"displayModeBar": False, "scrollZoom": False}


def _base(altura: int) -> go.Figure:
    fig = go.Figure()
    fig.update_layout(
        height=altura, margin=dict(l=0, r=8, t=8, b=0), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=TINTA_SUAVE, size=13), separators=",.", dragmode=False,
        hoverlabel=dict(bgcolor="white", bordercolor=GRADE, font=dict(color=TINTA, size=13)),
        legend=dict(orientation="h", x=0, y=1.02, yanchor="bottom"), barcornerradius=4,
    )
    # Eixos fixos: arrastar o dedo no celular rola a página em vez de mexer no gráfico.
    fig.update_xaxes(fixedrange=True, showgrid=False, linecolor=GRADE, automargin=True)
    fig.update_yaxes(fixedrange=True, gridcolor=GRADE, zerolinecolor=GRADE, automargin=True)
    return fig


def entradas_saidas(meses: pd.DataFrame) -> go.Figure:
    fig = _base(320)
    for coluna, nome, cor in (("entradas", "Entradas", ENTRADA), ("saidas", "Saídas", SAIDA)):
        fig.add_bar(x=meses["rotulo"], y=meses[coluna] / 100, name=nome, marker_color=cor,
                    customdata=meses[coluna].map(moeda), hovertemplate="%{customdata}")
    fig.update_layout(barmode="group", bargap=0.35 if len(meses) > 3 else 0.75, bargroupgap=0.08, hovermode="x unified")
    fig.update_yaxes(tickprefix="R$ ", tickformat=",.0f", nticks=6)
    fig.update_xaxes(type="category")
    return fig


def saldo(serie: pd.Series) -> go.Figure:
    fig = _base(320)
    fig.add_scatter(x=serie.index, y=serie.astype("float64") / 100, mode="lines", line=dict(color=ENTRADA, width=2, shape="hv"),
                    customdata=[f"{d:%d/%m/%Y}<br><b>{moeda(v)}</b>" for d, v in serie.items()],
                    hovertemplate="%{customdata}<extra></extra>", showlegend=False)
    fig.add_scatter(x=serie.index[-1:], y=serie.astype("float64").iloc[-1:] / 100, mode="markers",
                    marker=dict(color=ENTRADA, size=9, line=dict(color="white", width=2)), hoverinfo="skip", showlegend=False)
    fig.update_layout(hovermode="x")
    fig.update_xaxes(tickformat="%d/%m/%y", nticks=6, hoverformat=" ")
    fig.update_yaxes(tickprefix="R$ ", tickformat=",.0f", nticks=6)
    return fig


def barras_de_gasto(rotulos: list[str], centavos: pd.Series, detalhes: list[str]) -> go.Figure:
    """Barras horizontais, da maior para a menor, com o valor escrito na ponta."""
    fig = _base(max(180, 38 * len(rotulos) + 20))
    posicoes = list(range(len(rotulos)))
    valores = centavos / 100
    fig.add_bar(x=valores, y=posicoes, orientation="h", marker_color=SAIDA, width=0.55,
                text=[moeda(v) for v in centavos], textposition="outside", textfont=dict(color=TINTA),
                cliponaxis=False, customdata=detalhes, hovertemplate="%{customdata}<extra></extra>")
    fig.update_xaxes(visible=False, range=[0, float(valores.max()) * 1.8])
    fig.update_yaxes(tickvals=posicoes, ticktext=rotulos, autorange="reversed", showgrid=False, zeroline=False)
    return fig
