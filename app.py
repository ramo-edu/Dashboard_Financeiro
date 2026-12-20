"""ramo · Financeiro: dashboard a partir do extrato bancário em Excel.

Aqui fica só a tela. A leitura está em financeiro/leitura.py, os cálculos em
financeiro/indicadores.py e os gráficos em financeiro/graficos.py.
"""
from __future__ import annotations

import hashlib
from html import escape
from pathlib import Path

import pandas as pd
import streamlit as st

from financeiro import graficos, indicadores as ind
from financeiro.leitura import Extrato, Mapa, ler_extratos

RAIZ = Path(__file__).parent
EXEMPLO = RAIZ / "exemplo" / "extrato_exemplo.xlsx"
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
LARGURA = 171  # dois cartões por linha no celular, cinco no computador
TUDO, PERSONALIZADO = "Todo o período", "Personalizado"


def texto_md(x) -> str:
    """Texto vindo da planilha, seguro para usar em Markdown."""
    return "".join(f"\\{c}" if c in r"\`*_{}[]()#+-.!|$<>~:" else c for c in str(x))


def origem_dos_dados(enviados) -> tuple[str, list[tuple[str, bytes]]]:
    """Ordem: arquivos enviados na tela, pasta dados/ (só no computador) e, por fim, o exemplo."""
    if enviados:
        # Dois arquivos com o mesmo nome continuam sendo dois arquivos.
        nomes: dict[str, int] = {}
        lista = []
        for a in enviados:
            nomes[a.name] = nomes.get(a.name, 0) + 1
            lista.append((a.name if nomes[a.name] == 1 else f"{a.name} ({nomes[a.name]})", a.getvalue()))
        return "enviado", lista
    locais = [p for p in sorted((RAIZ / "dados").glob("*.xlsx")) if not p.name.startswith("~$")]
    if locais:
        return "local", [(p.name, p.read_bytes()) for p in locais]
    return "exemplo", [(EXEMPLO.name, EXEMPLO.read_bytes())]


def carregar(arquivos: list[tuple[str, bytes]]) -> Extrato:
    """Guarda a leitura só na sessão deste visitante, nunca num cache comum a todos."""
    mapas = st.session_state.get("mapas", {})
    marca = hashlib.sha256()
    for nome, conteudo in arquivos:
        marca.update(nome.encode() + hashlib.sha256(conteudo).digest())
    chave = (marca.hexdigest(), repr(sorted(mapas.items())))
    if st.session_state.get("chave") != chave:
        st.session_state.extrato = ler_extratos(arquivos, mapas)
        st.session_state.chave = chave
    return st.session_state.extrato


def pedir_colunas(extrato: Extrato) -> None:
    """Formulário para abas cujo cabeçalho não foi reconhecido."""
    for (arquivo, aba), bruto in extrato.nao_reconhecidas.items():
        with st.expander(f"Não reconheci as colunas da aba “{texto_md(aba)}” ({texto_md(arquivo)})", expanded=extrato.transacoes.empty):
            st.caption("Esta aba ficou fora dos cálculos. Indique as colunas para incluí-la.")
            st.dataframe(bruto.head(12).astype("string"), width="stretch")
            chave = f"{arquivo}|{aba}"
            linha = st.number_input("Linha do cabeçalho (número à esquerda na prévia)", 0, len(bruto) - 1, 0, key=f"linha|{chave}")
            nomes = [f"{i + 1}: {'' if pd.isna(c) else c}" for i, c in enumerate(bruto.iloc[int(linha)])]
            opcoes = [None, *range(len(nomes))]
            escolhas = {}
            campos = {"data": "Data", "descricao": "Descrição", "valor": "Valor", "credito": "Crédito", "debito": "Débito",
                      "documento": "Documento (opcional)", "saldo": "Saldo (opcional)"}
            with st.container(horizontal=True):
                for campo, rotulo in campos.items():
                    escolhas[campo] = st.selectbox(rotulo, opcoes, format_func=lambda i, n=nomes: "Não há" if i is None else n[i],
                                                   key=f"{campo}|{chave}", width=200)
            colunas = {c: i for c, i in escolhas.items() if i is not None}
            pronto = {"data", "descricao"} <= colunas.keys() and ("valor" in colunas or {"credito", "debito"} <= colunas.keys())
            if st.button("Usar estas colunas", key=f"usar|{chave}", disabled=not pronto, type="primary"):
                st.session_state.setdefault("mapas", {})[(arquivo, aba)] = Mapa(int(linha), colunas)
                st.rerun()
            if not pronto:
                st.caption("Escolha Data, Descrição e Valor, ou Crédito e Débito no lugar de Valor.")


def escolher_periodo(t: pd.DataFrame) -> tuple[pd.Timestamp, pd.Timestamp] | None:
    primeiro, ultimo = t["data"].min(), t["data"].max()
    meses = {f"{MESES[p.month - 1].capitalize()} de {p.year}": p for p in sorted(t["data"].dt.to_period("M").unique(), reverse=True)}
    atalhos = {"Últimos 3 meses": 3, "Últimos 6 meses": 6}
    escolha = st.selectbox("Período", [TUDO, *atalhos, *meses, PERSONALIZADO], width=210)
    if escolha == TUDO:
        return primeiro, ultimo
    if escolha in atalhos:
        inicio = (ultimo.to_period("M") - (atalhos[escolha] - 1)).to_timestamp()
        return inicio, ultimo
    if escolha in meses:
        mes = meses[escolha]
        return mes.to_timestamp(), min(mes.to_timestamp() + pd.offsets.MonthEnd(0), ultimo)
    dias = st.date_input("De / até", (primeiro.date(), ultimo.date()), primeiro.date(), ultimo.date(), format="DD/MM/YYYY", width=230)
    return (pd.Timestamp(dias[0]), pd.Timestamp(dias[1])) if len(dias) == 2 else None


def filtrar(t: pd.DataFrame, categorias: list[str], sentido: str, busca: str) -> pd.DataFrame:
    if categorias:
        t = t[t["categoria"].isin(categorias)]
    if sentido != "Todas":
        t = t[t["centavos"] > 0] if sentido == "Entradas" else t[t["centavos"] < 0]
    if busca.strip():
        t = t[t["descricao"].map(ind.normalizar).str.contains(ind.normalizar(busca), regex=False)]
    return t


def mostrar_indicadores(atual: pd.DataFrame, antes: pd.DataFrame | None, saldo: pd.Series, saldo_antes: pd.Series | None) -> None:
    r, a = ind.resumo(atual), None if antes is None else ind.resumo(antes)

    def variacao(campo):
        return None if a is None else ind.moeda(getattr(r, campo) - getattr(a, campo))

    with st.container(horizontal=True):
        st.metric("Entradas", ind.moeda(r.entradas), variacao("entradas"), border=True, width=LARGURA)
        st.metric("Saídas", ind.moeda(r.saidas), variacao("saidas"), delta_color="inverse", border=True, width=LARGURA)
        st.metric("Resultado", ind.moeda(r.resultado), variacao("resultado"), border=True, width=LARGURA,
                  help="Entradas menos saídas.")
        st.metric("Sem aportes", ind.moeda(r.sem_aportes), variacao("sem_aportes"), border=True, width=LARGURA,
                  help="Resultado sem o dinheiro que os sócios puseram na conta, que não é venda.")
        if not saldo.empty:
            dif = None if saldo_antes is None or saldo_antes.empty else ind.moeda(saldo.iloc[-1] - saldo_antes.iloc[-1])
            st.metric("Saldo final", ind.moeda(saldo.iloc[-1]), dif, border=True, width=LARGURA,
                      help="Último saldo do período, informado pelo banco. Só o filtro de período muda este número.")


def cartao(titulo: str, figura, nota: str | None = None) -> None:
    with st.container(border=True):
        st.markdown(f"**{titulo}**")
        st.plotly_chart(figura, config=graficos.CONFIG, width="stretch", key=titulo)
        if nota:
            st.caption(nota)


def curto(texto: str, n: int = 22) -> str:
    return texto if len(texto) <= n else texto[: n - 1].rstrip() + "…"


def mostrar_graficos(t: pd.DataFrame, saldo: pd.Series) -> None:
    a, b = st.columns(2)
    with a:
        cartao("Entradas e saídas por mês", graficos.entradas_saidas(ind.por_mes(t)))
    with b:
        if saldo.empty:
            st.info("O extrato não traz saldo neste período.")
        else:
            cartao("Evolução do saldo", graficos.saldo(saldo))
    if not (t["centavos"] < 0).any():
        return
    c, d = st.columns(2)
    with c:
        g = ind.gastos_por_categoria(t)
        total = g["centavos"].sum()
        fatia = [f"{v / total * 100:.1f}".replace(".", ",") for v in g["centavos"]]
        detalhes = [f"{escape(n)}<br><b>{ind.moeda(v)}</b> · {p}% das saídas" for n, v, p in zip(g["categoria"], g["centavos"], fatia)]
        cartao("Gastos por categoria", graficos.barras_de_gasto([escape(curto(n)) for n in g["categoria"]], g["centavos"], detalhes))
    with d:
        m = ind.maiores_gastos(t, min(max(len(g), 5), 10))  # mesma altura do gráfico ao lado
        rotulos = [f"{escape(curto(x, 16))} · {dia:%d/%m}" for x, dia in zip(m["descricao"], m["data"])]
        detalhes = [f"{escape(x)}<br>{dia:%d/%m/%Y}<br><b>{ind.moeda(v)}</b>" for x, dia, v in zip(m["descricao"], m["data"], m["centavos"])]
        cartao("Maiores gastos", graficos.barras_de_gasto(rotulos, m["centavos"], detalhes))


def mostrar_tabela(t: pd.DataFrame) -> None:
    with st.container(border=True):
        with st.container(horizontal=True, horizontal_alignment="distribute", vertical_alignment="center"):
            st.markdown(f"**Transações** ({len(t)})", width="content")
            st.download_button("Baixar CSV", ind.para_csv(t), "transacoes.csv", "text/csv", icon=":material/download:")
        t = t.iloc[::-1]
        tabela = pd.DataFrame({"Data": t["data"], "Descrição": t["descricao"], "Categoria": t["categoria"],
                               "Valor": t["centavos"], "Saldo": t["saldo_centavos"], "Documento": t["documento"]})
        # O Styler muda só o texto mostrado: ordenar pela coluna continua usando o número.
        pd.set_option("styler.render.max_elements", max(tabela.size, 262144))
        st.dataframe(tabela.style.format({"Valor": ind.moeda, "Saldo": ind.moeda}, na_rep=""),
                     hide_index=True, width="stretch", height=min(420, 38 + 35 * len(tabela)), placeholder="",
                     column_config={"Data": st.column_config.DateColumn(format="DD/MM/YYYY")})


def mostrar_conferencia(e: Extrato) -> None:
    with st.expander("Conferência dos dados", icon=":material/fact_check:"):
        st.markdown(f"**{e.lidas}** linhas lidas, **{len(e.transacoes)}** transações usadas e **{len(e.descartes)}** linhas deixadas de fora.")
        if not e.descartes.empty:
            st.dataframe(e.descartes.rename(columns={"arquivo": "Arquivo", "aba": "Aba", "linha": "Linha", "descricao": "Descrição", "motivo": "Motivo"}),
                         hide_index=True, width="stretch")
        if not e.saldo_verificado:
            st.markdown("O extrato não traz saldo suficiente para conferir a soma das transações.")
        elif e.saldo_divergente.empty:
            st.markdown(f"O saldo do banco bate com as transações nas **{e.saldo_verificado}** conferências.")
        else:
            st.markdown("O saldo do banco não bate nestas transações:")
            d = e.saldo_divergente
            st.dataframe(pd.DataFrame({"Data": d["data"].dt.strftime("%d/%m/%Y"), "Descrição": d["descricao"], "Arquivo": d["arquivo"],
                                       "Aba": d["aba"], "Linha": d["linha"]}), hide_index=True, width="stretch")
        st.markdown("**Colunas reconhecidas**")
        st.dataframe(pd.DataFrame([{"Arquivo": a, "Aba": b, "Linha do cabeçalho": m.linha + 1, "Colunas": ", ".join(m.colunas)}
                                   for (a, b), m in e.mapas.items()]), hide_index=True, width="stretch")


def main() -> None:
    st.set_page_config("ramo · Financeiro", ":material/account_balance_wallet:", "wide", initial_sidebar_state="collapsed")
    with st.container(horizontal=True, horizontal_alignment="distribute", vertical_alignment="center"):
        st.title("ramo · Financeiro", anchor=False, width="content")
        with st.container(horizontal=True, width="content"):
            with st.popover("Enviar extrato", icon=":material/upload_file:", type="primary"):
                enviados = st.file_uploader("Extrato em Excel (.xlsx)", "xlsx", accept_multiple_files=True,
                                            help="Pode enviar vários meses de uma vez, da mesma conta.")
                st.caption("O arquivo é lido na memória desta sessão. O app não o grava nem o altera.")
            if st.button("Atualizar", icon=":material/refresh:", help="Lê os arquivos e as regras de categoria de novo."):
                st.session_state.pop("chave", None)

    origem, arquivos = origem_dos_dados(enviados)
    try:
        extrato = carregar(arquivos)
    except ValueError as erro:
        st.error(texto_md(erro))
        st.stop()
    if origem == "exemplo":
        st.warning("**Dados fictícios.** Este é um extrato de exemplo. Use “Enviar extrato” para ver os seus números.", icon=":material/science:")

    pedir_colunas(extrato)
    if not extrato.ilegiveis.empty:
        st.warning(f"{len(extrato.ilegiveis)} linha(s) com data ou valor ilegível ficaram fora dos cálculos. Veja quais em “Conferência dos dados”.")
    if not extrato.saldo_divergente.empty:
        st.warning("O saldo do banco não bate com a soma das transações. Pode faltar um período ou haver mais de uma conta. Veja em “Conferência dos dados”.")
    if extrato.transacoes.empty:
        st.info("Nenhuma transação encontrada.")
        mostrar_conferencia(extrato)
        st.stop()

    t = ind.categorizar(extrato.transacoes, ind.ler_regras(RAIZ / "categorias.csv"))
    with st.container(horizontal=True, vertical_alignment="bottom"):
        periodo = escolher_periodo(t)
        categorias = st.multiselect("Categoria", sorted(t["categoria"].unique()), placeholder="Todas", width=260)
        sentido = st.selectbox("Tipo", ["Todas", "Entradas", "Saídas"], width=130)
        busca = st.text_input("Buscar na descrição", placeholder="Ex.: tarifa", width=220)
    if periodo is None:
        st.info("Escolha também a data final.")
        st.stop()

    ini, fim = periodo
    no_periodo = t[t["data"].between(ini, fim)]
    atual = filtrar(no_periodo, categorias, sentido, busca)
    anterior = ind.periodo_anterior(ini, fim, t["data"].min())
    antes = t[t["data"].between(*anterior)] if anterior else None
    nota = f"De {ini:%d/%m/%Y} a {fim:%d/%m/%Y}"
    if anterior:
        nota += f", comparado a {anterior[0]:%d/%m/%Y} a {anterior[1]:%d/%m/%Y}"
    st.caption(nota + ".")

    if atual.empty:
        st.info("Nenhuma transação com estes filtros.")
    else:
        saldo = ind.saldo_por_dia(no_periodo)
        mostrar_indicadores(atual, None if antes is None else filtrar(antes, categorias, sentido, busca),
                            saldo, None if antes is None else ind.saldo_por_dia(antes))
        mostrar_graficos(atual, saldo)
        mostrar_tabela(atual)
    mostrar_conferencia(extrato)


main()
