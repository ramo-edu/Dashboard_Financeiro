"""Leitura e limpeza do extrato em Excel.

O arquivo original nunca é alterado: tudo é lido da memória. Os valores ficam em centavos
inteiros, para as somas não terem erro de arredondamento. Nenhuma linha some em silêncio:
o que não vira transação vai para ``Extrato.descartes`` com o motivo.
"""
from __future__ import annotations

import io
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime

import pandas as pd

VAZIA = "Linha vazia"
SALDO = "Linha de saldo"
REPETIDA = "Repetida em outra aba ou arquivo"
ILEGIVEL = "Data ou valor ilegível"

# Nomes de coluna aceitos, já normalizados (sem acento, parênteses nem maiúsculas).
SINONIMOS = {
    "data": {"data", "dt", "data lancamento", "data do lancamento", "data da transacao", "data transacao",
             "data movimento", "data mov", "data da movimentacao"},
    "descricao": {"descricao", "historico", "lancamento", "lancamentos", "detalhe", "detalhes", "transacao",
                  "movimentacao", "estabelecimento", "titulo", "descricao do lancamento"},
    "valor": {"valor", "valor r$", "quantia", "montante", "valor do lancamento", "valor da transacao"},
    "credito": {"credito", "creditos", "entrada", "entradas", "credito r$"},
    "debito": {"debito", "debitos", "saida", "saidas", "debito r$"},
    "natureza": {"d/c", "c/d", "dc", "natureza", "tipo", "tipo de lancamento"},
    "documento": {"documento", "doc", "n documento", "no documento", "numero do documento", "identificador",
                  "id", "id da transacao", "codigo", "dcto", "docto"},
    "saldo": {"saldo", "saldo r$", "saldo final", "saldo do dia"},
}
COLUNAS = ["data", "descricao", "documento", "centavos", "saldo_centavos", "arquivo", "aba", "linha"]


@dataclass(frozen=True)
class Mapa:
    """Onde está o cabeçalho (linha, a partir de 0) e cada campo (posição da coluna) numa aba."""
    linha: int
    colunas: dict[str, int]


@dataclass
class Extrato:
    transacoes: pd.DataFrame
    descartes: pd.DataFrame
    lidas: int
    saldo_verificado: int
    saldo_divergente: pd.DataFrame
    mapas: dict[tuple[str, str], Mapa] = field(default_factory=dict)
    nao_reconhecidas: dict[tuple[str, str], pd.DataFrame] = field(default_factory=dict)

    @property
    def ilegiveis(self) -> pd.DataFrame:
        return self.descartes[self.descartes["motivo"] == ILEGIVEL]


def normalizar(texto) -> str:
    """Minúsculas, sem acento e com espaços simples."""
    sem_acento = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return " ".join(sem_acento.lower().split())


def _vazio(x) -> bool:
    return x is None or x is pd.NaT or (isinstance(x, float) and x != x) or (isinstance(x, str) and not x.strip())


def para_centavos(x) -> int | None:
    """Converte número ou texto ('1.234,56', 'R$ 10,00', '10,00-', '(10,00)', '10,00 D') em centavos."""
    if _vazio(x) or isinstance(x, bool):
        return None
    if not isinstance(x, str):
        try:
            return round(float(x) * 100)
        except (TypeError, ValueError, OverflowError):
            return None
    t = re.sub(r"\s|R\$", "", x.upper().replace("\u2212", "-"))
    negativo = t.startswith(("-", "(")) or t.endswith(("-", "D"))
    t = re.sub(r"^[-+(]+|[-+)DC]+$", "", t)
    if not re.fullmatch(r"\d[\d.,]*", t):
        return None
    if "," in t and "." in t:  # o separador que aparece por último é o decimal
        milhar, decimal = (".", ",") if t.rfind(",") > t.rfind(".") else (",", ".")
        t = t.replace(milhar, "").replace(decimal, ".")
    elif "," in t:
        t = t.replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", t):  # '1.234' num extrato brasileiro é mil e duzentos
        t = t.replace(".", "")
    try:
        centavos = round(float(t) * 100)
    except ValueError:
        return None
    return -centavos if negativo else centavos


def para_data(x) -> pd.Timestamp | None:
    """Converte data do Excel ou texto com o dia primeiro. Número solto não é aceito como data."""
    if _vazio(x):
        return None
    if isinstance(x, (datetime, date)):
        return pd.Timestamp(x).normalize()
    if isinstance(x, str):
        partes = x.split()[0].split("T")[0]
        for formato in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%d-%m-%Y", "%d.%m.%Y"):
            try:
                return pd.Timestamp(datetime.strptime(partes, formato))
            except ValueError:
                continue
    return None


def achar_cabecalho(bruto: pd.DataFrame) -> Mapa | None:
    """Procura nas 40 primeiras linhas uma que tenha data, descrição e valor (ou crédito/débito)."""
    for i in range(min(40, len(bruto))):
        achadas: dict[str, int] = {}
        for pos, celula in enumerate(bruto.iloc[i]):
            if not isinstance(celula, str):
                continue
            nome = normalizar(re.sub(r"\(.*?\)", " ", celula)).strip(" .:")
            for campo, nomes in SINONIMOS.items():
                if nome in nomes and campo not in achadas:
                    achadas[campo] = pos
                    break
        if {"data", "descricao"} <= achadas.keys() and ("valor" in achadas or {"credito", "debito"} <= achadas.keys()):
            return Mapa(i, achadas)
    return None


def _valor_da_linha(pega) -> int | None:
    valor = para_centavos(pega("valor"))
    if valor is None:
        credito, debito = para_centavos(pega("credito")), para_centavos(pega("debito"))
        if credito is None and debito is None:
            return None
        return abs(credito or 0) - abs(debito or 0)
    natureza = pega("natureza")
    if isinstance(natureza, str):
        n = normalizar(natureza)
        if n in {"d", "debito", "saida"}:
            return -abs(valor)
        if n in {"c", "credito", "entrada"}:
            return abs(valor)
    return valor


def _texto(x) -> str:
    if _vazio(x):
        return ""
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return " ".join(str(x).split())


def _ler_aba(bruto: pd.DataFrame, mapa: Mapa, arquivo: str, aba: str) -> tuple[list[dict], list[dict]]:
    boas, fora = [], []
    for i in range(mapa.linha + 1, len(bruto)):
        celulas = bruto.iloc[i]

        def pega(campo):
            pos = mapa.colunas.get(campo)
            return None if pos is None else celulas.iloc[pos]

        descricao = _texto(pega("descricao")).upper()
        origem = {"arquivo": arquivo, "aba": aba, "linha": i + 1}
        if all(_vazio(c) for c in celulas):
            fora.append({**origem, "descricao": "", "motivo": VAZIA})
            continue
        if re.match(r"(saldo|s a l d o)\b", normalizar(descricao)):
            fora.append({**origem, "descricao": descricao, "motivo": SALDO})
            continue
        data, centavos = para_data(pega("data")), _valor_da_linha(pega)
        if data is None or centavos is None:
            fora.append({**origem, "descricao": descricao, "motivo": ILEGIVEL})
            continue
        boas.append({"data": data, "descricao": descricao, "documento": _texto(pega("documento")),
                     "centavos": centavos, "saldo_centavos": para_centavos(pega("saldo")), **origem})
    if boas and boas[0]["data"] > boas[-1]["data"]:  # extrato do mais novo para o mais velho
        boas.reverse()
    return boas, fora


def _marcar_repetidas(t: pd.DataFrame) -> pd.Series:
    """Repetição só conta entre abas ou arquivos: duas tarifas iguais na mesma aba são duas transações."""
    chave = ["data", "descricao", "documento", "centavos", "saldo_centavos"]
    vez = t.groupby(["arquivo", "aba", *chave], dropna=False).cumcount()
    return t[chave].assign(vez=vez).duplicated()


def _conferir_saldo(t: pd.DataFrame) -> tuple[int, pd.DataFrame]:
    """Saldo anterior + transações = saldo informado pelo banco, sempre que houver saldo."""
    anterior, acumulado, verificados, erradas = None, 0, 0, []
    for i, (centavos, saldo) in enumerate(zip(t["centavos"], t["saldo_centavos"])):
        acumulado += centavos
        if pd.isna(saldo):
            continue
        if anterior is not None:
            verificados += 1
            if anterior + acumulado != saldo:
                erradas.append(i)
        anterior, acumulado = saldo, 0
    return verificados, t.iloc[erradas]


def ler_extratos(arquivos: list[tuple[str, bytes]], mapas: dict[tuple[str, str], Mapa] | None = None) -> Extrato:
    """Lê todas as abas de todos os arquivos. ``mapas`` traz as colunas indicadas à mão."""
    mapas = mapas or {}
    boas, fora, usados, desconhecidas = [], [], {}, {}
    for arquivo, conteudo in arquivos:
        try:
            abas = pd.read_excel(io.BytesIO(conteudo), sheet_name=None, header=None, dtype=object, engine="openpyxl")
        except Exception as erro:
            raise ValueError(f"Não consegui abrir “{arquivo}”. Confira se é um .xlsx válido e sem senha.") from erro
        for aba, bruto in abas.items():
            if bruto.dropna(how="all").empty:
                continue
            mapa = mapas.get((arquivo, aba)) or achar_cabecalho(bruto)
            if mapa is None:
                desconhecidas[(arquivo, aba)] = bruto
                continue
            usados[(arquivo, aba)] = mapa
            b, f = _ler_aba(bruto, mapa, arquivo, aba)
            boas += b
            fora += f
    t = pd.DataFrame(boas, columns=COLUNAS)
    t["data"] = pd.to_datetime(t["data"])
    t["centavos"] = t["centavos"].astype("int64")
    t["saldo_centavos"] = t["saldo_centavos"].astype("Int64")
    descartes = pd.DataFrame(fora, columns=["arquivo", "aba", "linha", "descricao", "motivo"])
    if not t.empty:
        repetidas = _marcar_repetidas(t)
        descartes = pd.concat([descartes, t.loc[repetidas, ["arquivo", "aba", "linha", "descricao"]].assign(motivo=REPETIDA)],
                              ignore_index=True)
        t = t[~repetidas].sort_values("data", kind="stable", ignore_index=True)
    verificados, divergente = _conferir_saldo(t)
    return Extrato(t, descartes, len(boas) + len(fora), verificados, divergente, usados, desconhecidas)
