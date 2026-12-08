# Projeto 03: Dashboard Financeiro em Excel

| Item | Valor |
|---|---|
| Repositório | `dashboard-financeiro-excel` |
| Pacote Python | `gerador_planilha` (só para **gerar** a planilha) |
| Negócio fictício | **Studio Bem Estar**: estúdio de pilates com receitas de mensalidades e despesas fixas/variáveis |
| Dificuldade | ⭐⭐ |
| Categoria 99Freelas | Financeiro · Análise de Dados |
| Topics GitHub | `excel` `dashboard` `financeiro` `fluxo-de-caixa` `openpyxl` `python` `portfolio` |

> Leia antes o `00-GUIA-GERAL.md`.

---

## 1. O problema do cliente

Pequenos negócios controlam contas num caderno ou numa planilha solta. Não sabem quanto vai entrar e sair no mês, esquecem vencimentos e não enxergam para onde vai o dinheiro.

**Pitch:** "Planilha de controle financeiro pronta para usar: lançamentos, contas a pagar e receber, fluxo de caixa e dashboard que se atualizam sozinhos."

### Diferença deste projeto
O **produto final é a planilha `.xlsx`**, que funciona **só com Excel, sem Python**. É isso que o cliente compra. O Python entra só para **gerar a planilha de forma reproduzível** (o "molde"). Assim o código fica versionado e você gera variações para outros clientes rapidamente.

> Analogia: o Python é a fôrma do bolo e o `.xlsx` é o bolo. O cliente come o bolo; você guarda a fôrma para fazer outros.

---

## 2. Escopo (MVP): abas da planilha

### `Instruções`
Como usar em 5 passos, legenda de cores e aviso para não apagar as colunas com fórmula.

### `Config`
- Nome da empresa, mês/ano de referência, saldo inicial
- Lista de **Categorias** (Receita: Mensalidades, Aulas avulsas, Venda de produtos; Despesa: Aluguel, Salários, Energia, Água, Internet, Marketing, Manutenção, Impostos, Outros)
- Lista de **Contas/Formas** (Conta corrente, Caixa, Cartão)
- Use **intervalos nomeados** para as listas.

### `Lançamentos` (Tabela do Excel `tbLanc`)
| Coluna | Tipo | Regra |
|---|---|---|
| Data competência | data | validação: data |
| Vencimento | data | |
| Descrição | texto | |
| Tipo | lista | Receita / Despesa (validação de dados) |
| Categoria | lista | depende do Tipo (**lista dependente** com INDIRETO ou FILTRO) |
| Conta | lista | |
| Valor | moeda | > 0 |
| Status | lista | Pago / Pendente |
| Data pagamento | data | obrigatória se Pago |
| Valor c/ sinal | **fórmula** | + para receita, − para despesa |
| Situação | **fórmula** | "Atrasado" se Pendente e vencimento < HOJE(); "Vence em 7 dias"; "OK" |

Formatação condicional: linha vermelha clara se Atrasado; amarela se vence em 7 dias.

### `Contas_a_Pagar_Receber`
Visão filtrada (com `FILTRO()` do Excel 365, ou tabela com fórmulas compatíveis) dos pendentes, ordenados por vencimento, com totais a pagar e a receber.

### `Fluxo_de_Caixa`
- Linhas: categorias; colunas: Jan…Dez
- `SOMASES` sobre `tbLanc` (realizado = Pago, por data de pagamento)
- Totais de receitas, despesas, resultado do mês e **saldo acumulado** (partindo do saldo inicial)
- Linha de "Previsto" (inclui pendentes por vencimento)

### `Dashboard`
- Cards: Receitas do mês, Despesas do mês, Resultado, Saldo atual, A pagar (7 dias), Em atraso
- Seletor de mês (célula com validação de lista) que atualiza os cards
- Gráficos: receitas x despesas por mês (colunas), despesas por categoria (pizza ou barras), saldo acumulado (linha)

### Regras gerais
- Todas as fórmulas devem continuar funcionando ao adicionar linhas na tabela (use referências estruturadas `tbLanc[Valor]`).
- Proteger as abas de fórmula (sem senha, ou senha documentada no README) e deixar desbloqueadas as células de entrada.
- Visual limpo: 1 cor principal + cinzas, fonte padrão, sem bordas pesadas.

### Extras
- Versão com **macro VBA** (`.xlsm`) com o botão "Novo lançamento" (formulário). Só se você souber VBA.
- Aba `DRE` simplificada.
- Gerar variações com outra marca e categorias via `config/*.yaml` (ex.: `oficina.yaml`, `salao.yaml`).

---

## 3. Dados de exemplo
O gerador preenche ~120 lançamentos fictícios de 6 meses (mensalidades de ~40 alunos, despesas fixas e algumas variáveis), com alguns pendentes e atrasados para o dashboard ficar interessante. Gere também uma versão **vazia** (template limpo) para venda.

Saídas:
- `exemplos/Controle_Financeiro_DEMO.xlsx` (com dados)
- `exemplos/Controle_Financeiro_MODELO.xlsx` (vazia, pronta para usar)

---

## 4. Uso
```powershell
python -m gerador_planilha                     # gera DEMO e MODELO em exemplos/
python -m gerador_planilha --config config/salao.yaml
```

## 5. Stack
- **`openpyxl`** (tabelas, validação de dados, formatação condicional, gráficos, intervalos nomeados, proteção)
- `pyyaml`, `faker`, `pytest`

### Atenção às fórmulas
- O `openpyxl` grava fórmulas **em inglês** (`SUMIFS`, `IF`, `TODAY`) e o Excel em português traduz sozinho ao abrir. Não escreva `SOMASES` no código.
- Funções novas (`FILTER`, `XLOOKUP`) precisam do prefixo `_xlfn.`/`_xlws.` no openpyxl, senão aparecem como `#NOME?`. Se der dor de cabeça, use alternativas compatíveis (`SUMIFS`, `INDEX/MATCH`).
- O openpyxl **não calcula** fórmulas. Para testar valores, abra no Excel ou use LibreOffice em modo headless para recalcular nos testes (opcional).

## 6. Estrutura
```
src/gerador_planilha/
├── __main__.py
├── main.py
├── estilos.py        # cores, fontes, formatos numéricos
├── abas/
│   ├── config.py
│   ├── lancamentos.py
│   ├── contas.py
│   ├── fluxo.py
│   └── dashboard.py
└── dados_demo.py     # gera lançamentos fictícios
config/studio.yaml
```

---

## 7. Critérios de aceite
- [ ] Abre no Excel (Windows, PT-BR) sem aviso de reparo e sem `#NOME?`, `#REF!` ou `#VALOR!`.
- [ ] Adicionar um lançamento novo no fim da tabela atualiza fluxo e dashboard automaticamente.
- [ ] Lista de categorias muda conforme o Tipo escolhido.
- [ ] Trocar o mês no seletor do Dashboard atualiza todos os cards.
- [ ] Atrasados ficam destacados com base na data de hoje.
- [ ] A versão MODELO não tem nenhum dado fictício.
- [ ] Conferência manual: resultado de um mês no dashboard = soma feita com filtro na aba Lançamentos (documente essa conferência no README).

## 8. Testes mínimos
- O arquivo gerado tem todas as abas, tabelas e intervalos nomeados esperados.
- As validações de dados existem nas colunas certas.
- As fórmulas-chave estão nas células certas (testar a string da fórmula).
- A versão MODELO tem `tbLanc` com 0 linhas de dados (ou 1 linha vazia).

---

## 9. Plano de implementação
1. Estrutura, `estilos.py` e aba `Config` com intervalos nomeados.
2. Aba `Lançamentos` (tabela, validações, lista dependente, fórmulas, formatação condicional).
3. `Fluxo_de_Caixa`. **Abra no Excel e confira antes de seguir.**
4. `Contas_a_Pagar_Receber` + `Dashboard` (cards, seletor, gráficos).
5. Dados demo, proteção, aba Instruções, versões DEMO e MODELO.
6. README com GIF; extras.

> Dica: nesta fase, **abra o arquivo no Excel a cada etapa**. Bugs de planilha só aparecem abrindo.

---

## 10. Material de portfólio
- **GIF:** adicionar um lançamento novo → o dashboard muda sozinho; trocar o mês no seletor.
- **Prints:** Dashboard; Fluxo de Caixa; Lançamentos com atrasados destacados.
- **Descrição para o 99Freelas:**
  > Planilha de controle financeiro completa para pequenos negócios: lançamentos com listas e validações, contas a pagar e receber com alerta de vencimento, fluxo de caixa mensal e dashboard automático. Funciona só no Excel, sem instalar nada. Personalizo categorias, visual e relatórios para o seu negócio.
