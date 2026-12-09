# 📊 Dashboard Financeiro em Excel

![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue)
![Licença MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-green)
![Testes pytest](https://img.shields.io/badge/testes-pytest-brightgreen)

> Planilha de controle financeiro pronta para usar: lançamentos, contas a pagar e receber, fluxo de caixa e dashboard que se atualizam sozinhos. Só precisa do Excel.

<!-- Quando o GIF existir, descomente a linha abaixo (roteiro em docs/portfolio.md): -->
<!-- ![Demonstração](docs/img/demo.gif) -->

## O problema
Pequenos negócios controlam as contas num caderno ou numa planilha solta. Não sabem quanto vai entrar e sair no mês, esquecem vencimentos e não enxergam para onde vai o dinheiro. O Studio Bem Estar (estúdio de pilates fictício) é o exemplo desta demonstração.

## A solução
- **Lançamentos** numa Tabela do Excel, com listas e validações. A lista de categorias muda conforme o Tipo (Receita ou Despesa).
- **Contas a pagar e a receber** ordenadas por vencimento, com totais, alertas de atraso e de vencimento em 7 dias.
- **Fluxo de caixa** mensal (realizado e previsto) com saldo acumulado.
- **Dashboard** com 6 cards, seletor de mês e 3 gráficos. Adicionar um lançamento atualiza tudo sozinho.

> **O cliente só precisa do Excel.** O produto é o arquivo `.xlsx`: sem Python, sem instalar nada. O Python existe só para **gerar a planilha de forma reproduzível** (a fôrma do bolo; o `.xlsx` é o bolo), e assim criar variações para outros clientes rapidamente.

## Antes x Depois
| Antes (caderno / planilha solta) | Depois (esta planilha) |
|---|---|
| Não se sabe quanto vai entrar e sair | Fluxo de caixa com previsto e saldo acumulado |
| Vencimentos esquecidos | Linha vermelha (atrasado) e amarela (vence em 7 dias) |
| Totais feitos à mão | Dashboard atualizado ao lançar |

## Resultado
Baixe sem instalar nada:
- [`exemplos/Controle_Financeiro_DEMO.xlsx`](exemplos/Controle_Financeiro_DEMO.xlsx): com ~250 lançamentos fictícios de janeiro a dezembro de 2026.
- [`exemplos/Controle_Financeiro_MODELO.xlsx`](exemplos/Controle_Financeiro_MODELO.xlsx): vazia, pronta para usar (nenhum dado fictício).

![Dashboard](docs/img/dashboard.png)
![Fluxo de caixa](docs/img/fluxo.png)
<!-- ![Lançamentos](docs/img/lancamentos.png) -->

| Aba | Conteúdo |
|---|---|
| `Instruções` | Como usar em 5 passos, legenda de cores e avisos |
| `Config` | Empresa, mês/ano de referência, saldo inicial e listas (categorias, contas) como intervalos nomeados |
| `Lançamentos` | Tabela `tbLanc`: validações, categoria dependente do Tipo, `Valor com sinal` e `Situação` automáticos |
| `Contas_a_Pagar_Receber` | Pendentes por vencimento, totais a pagar/receber e atrasados |
| `Fluxo_de_Caixa` | Categorias x Jan..Dez: realizado (pago, por data de pagamento) e previsto (inclui pendentes por vencimento). Há 2 linhas livres por bloco, em cinza claro ("linha livre para nova categoria"): uma categoria nova cadastrada na Config aparece ali sozinha |
| `Dashboard` | Seletor de mês, cards (Receitas, Despesas, Resultado, Saldo atual, A pagar em 7 dias, Em atraso) e gráficos (o de categorias mostra só as com valor no mês: top 8 + "Demais") |

Decisões de projeto:
- Fórmulas só com `SUMIFS`, `COUNTIFS`, `INDEX`, `MATCH`, `SMALL`: funcionam em qualquer versão do Excel (sem `FILTER`/`XLOOKUP`). A lista de pendentes é ordenada por uma coluna auxiliar oculta (`Chave de ordem`).
- Todas as fórmulas usam referências estruturadas (`tbLanc[Valor]`), então novas linhas entram nos cálculos automaticamente.
- Abas de fórmula protegidas **sem senha** (Revisão > Desproteger Planilha). A aba `Lançamentos` não é protegida, porque o Excel não deixa a tabela crescer em planilha protegida.
- A coluna "Valor c/ sinal" da spec se chama `Valor com sinal` (a barra atrapalha referências estruturadas).

## Conferência manual
O resultado de um mês no Dashboard deve ser igual à soma feita com filtro na aba Lançamentos:
1. Abra `Controle_Financeiro_DEMO.xlsx`; o Dashboard abre em **Novembro**.
2. Em `Lançamentos`, filtre `Status = Pago` e `Data pagamento` entre 01/11/2026 e 30/11/2026.
3. Some `Valor com sinal`: deve dar o **Resultado** do card (**R$ -52,74**), com Receitas **R$ 13.310,00** e Despesas **R$ 13.362,74**.

O arquivo [`exemplos/Controle_Financeiro_DEMO.gabarito.json`](exemplos/Controle_Financeiro_DEMO.gabarito.json) traz os valores esperados de todos os meses, calculados em Python. Os cards "Saldo atual", "A pagar (7 dias)" e "Em atraso" dependem da data de hoje (`TODAY()`); o gabarito os traz para a data `2026-12-08`.

## Como usar (para gerar a planilha)
```powershell
git clone https://github.com/PEDRO-DEL-COL/dashboard-financeiro-excel.git
cd dashboard-financeiro-excel
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python -m gerador_planilha
```
Isso gera `Controle_Financeiro_DEMO.xlsx` e `Controle_Financeiro_MODELO.xlsx` em `exemplos/`.

| Parâmetro | Descrição | Padrão |
|---|---|---|
| `--config`, `-c` | YAML do negócio (nome, cor, categorias, contas) | `config/studio.yaml` |
| `--saida`, `-s` | Pasta de saída | `exemplos/` |
| `--hoje` | Data de referência da DEMO (`AAAA-MM-DD`); fixe para gerar sempre o mesmo arquivo | hoje |

Para outro cliente, copie `config/studio.yaml`, troque nome, cor e categorias e rode `python -m gerador_planilha --config config/meu_cliente.yaml`.

## Rodar os testes
```powershell
pytest
```
Os testes geram as planilhas e conferem: abas, tabela `tbLanc` e colunas calculadas, intervalos nomeados, validações de dados, formatação condicional, proteção, MODELO sem dados, geração determinística e uma análise estática de **todas** as fórmulas (funções em inglês e conhecidas, parênteses, colunas, nomes e abas existentes). O `openpyxl` não calcula fórmulas e este ambiente de testes não usa LibreOffice/Excel: **a conferência de valores é feita abrindo o arquivo no Excel** (ver acima).

## Tecnologias
Python · openpyxl · PyYAML · Faker · pytest

## Estrutura do projeto
```
config/studio.yaml               # negócio fictício (nome, cor, categorias, contas)
docs/SPEC.md                     # especificação
docs/portfolio.md                # roteiro do material de portfólio (GIF, prints, textos)
docs/img/                        # imagens do README
exemplos/                        # DEMO, MODELO e gabarito da DEMO
scripts/gerar_dados.py           # atalho para gerar as planilhas
src/gerador_planilha/
  main.py                        # monta o workbook e CLI
  estilos.py                     # cores, fontes, formatos
  modelo.py                      # configuração YAML e posições das abas
  dados_demo.py                  # lançamentos fictícios (Faker pt_BR, seed 42) e gabarito
  abas/                          # instrucoes, config, lancamentos, contas, fluxo, dashboard
tests/                           # testes (pytest)
```

## Adaptável para o seu negócio
Precisa de algo parecido? Esta planilha pode ser adaptada para as suas categorias, o seu visual e os seus relatórios.

---
Feito por **Pedro** · Automação de planilhas e processos com Python e Excel
