# ramo · Financeiro

Dashboard que lê o extrato bancário em Excel (`.xlsx`) e mostra entradas, saídas, resultado, saldo e gastos por categoria. Feito com Python, Streamlit, Pandas, Plotly e OpenPyXL.

Sem um extrato seu, o app abre com [exemplo/extrato_exemplo.xlsx](exemplo/extrato_exemplo.xlsx), que tem **dados fictícios**, e avisa isso na tela.

## Rodar no computador

Precisa de Python 3.12 ou mais novo.

```bash
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

## Usar o seu extrato

- **Pela tela:** clique em "Enviar extrato". Pode enviar vários arquivos da mesma conta. Para atualizar os dados, envie a versão nova.
- **Pela pasta (só no computador):** salve os `.xlsx` em `dados/`. O app os lê ao abrir, e "Atualizar" lê de novo. O Git ignora essa pasta.

Os arquivos enviados pela tela têm prioridade sobre a pasta `dados/`, e ela sobre o exemplo.

## Como o extrato é lido

O app procura em cada aba uma linha de cabeçalho com Data, Descrição e Valor (ou Crédito e Débito). Documento, Saldo e D/C são opcionais. Se não reconhecer uma aba, pede que você indique as colunas.

- Datas e valores em texto, como `1.234,56` ou `10,00 D`, são convertidos.
- Linhas vazias e de saldo não contam como transação.
- Transação repetida entre abas ou arquivos conta uma vez. Duas iguais na mesma aba contam como duas.
- Linhas ilegíveis ficam de fora dos cálculos, com aviso na tela.

"Conferência dos dados", no fim da página, lista cada linha deixada de fora e o motivo, e compara a soma das transações com o saldo do banco. O arquivo original nunca é alterado.

## Indicadores

| Indicador | Cálculo |
|---|---|
| Entradas | Soma dos valores positivos |
| Saídas | Soma dos valores negativos, mostrada sem o sinal |
| Resultado | Entradas menos saídas |
| Sem aportes | Resultado sem as entradas da categoria "Aportes de sócios" |
| Saldo final | Último saldo do banco no período; só muda com o filtro de período |

As variações são em reais e comparam com o período anterior de mesmo tamanho. Um mês incompleto é comparado com o mesmo trecho do mês anterior. Se o extrato não cobre o período anterior, nenhuma variação aparece.

## Categorias

Ficam em [categorias.csv](categorias.csv), com as colunas `contem;tipo;categoria`. Vale a primeira regra cujo texto aparece na descrição como palavra inteira, sem diferenciar acentos nem maiúsculas. O `tipo` é `entrada`, `saida` ou `qualquer`. O que não casar vira "Sem categoria".

Esse arquivo vai para o GitHub: não escreva nele nomes de pessoas nem outros dados sensíveis. Não renomeie "Aportes de sócios", porque o indicador "Sem aportes" depende desse nome.

## Publicar no Streamlit Community Cloud

1. Envie o projeto ao GitHub.
2. Em [share.streamlit.io](https://share.streamlit.io), crie um app com este repositório, a branch `main` e o arquivo `app.py`.
3. Nas configurações avançadas, escolha Python 3.12 ou mais novo. O app não precisa de credenciais.
4. Nas configurações de compartilhamento, restrinja o acesso às pessoas convidadas.

O extrato enviado na tela passa pelos servidores do Streamlit e fica na memória da sessão. O app não o grava. Se ele não puder sair do seu computador, use o app só localmente.

## Código

| Caminho | Conteúdo |
|---|---|
| `app.py` | Tela, filtros e envio de arquivos |
| `financeiro/leitura.py` | Leitura, limpeza e conferência do saldo |
| `financeiro/indicadores.py` | Categorias, indicadores e agrupamentos |
| `financeiro/graficos.py` | Gráficos |
| `testes/` | Testes, incluindo a conferência com a planilha original |

```bash
pip install -r requirements-dev.txt
python -m pytest testes
```
