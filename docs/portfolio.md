# Material de portfólio

Roteiro para o GIF, os prints e os textos do 99Freelas. Tudo fica em `docs/img/`.

## 1. GIF de demonstração (10 a 20 s) com o ScreenToGif

**Preparação**
1. Rode `python -m gerador_planilha` para regenerar `exemplos/`. Abra `Controle_Financeiro_DEMO.xlsx` no Excel (zoom 100%, tema claro) e, se aparecer, clique em Habilitar Edição.
2. Janela de gravação sugerida: 1280 x 720, 15 fps.

**Roteiro**
1. **Dashboard (3 s):** mostre os cards e os gráficos do mês aberto.
2. **Novo lançamento (6 s):** vá em `Lançamentos`, vá até a primeira linha vazia abaixo da tabela e digite uma despesa: Tipo = Despesa, Categoria (a lista mostra só categorias de despesa), Valor, Status = Pago e Data pagamento dentro do mês do Dashboard.
3. **Dashboard muda sozinho (4 s):** volte ao `Dashboard`; Despesas e Resultado mudaram.
4. **Seletor de mês (4 s):** troque o mês na célula amarela e mostre os cards atualizando.
5. **Fecho (3 s):** `Contas_a_Pagar_Receber` com atrasados e vencimentos próximos.

Exporte em GIF de até 3 MB como `docs/img/demo.gif` e descomente a linha no `README.md`.

## 2. Prints e capa

Salve em `docs/img/` (e descomente no README):
- `dashboard.png`: aba `Dashboard`.
- `fluxo.png`: aba `Fluxo_de_Caixa`.
- `lancamentos.png`: aba `Lançamentos` com atrasados (vermelho) e a vencer (amarelo) destacados.
- `capa.png` (**1200 x 800**): print do Dashboard com um título grande feito no Canva, como "Controle financeiro em Excel".

## 3. Descrição para o 99Freelas

> Planilha de controle financeiro completa para pequenos negócios: lançamentos com listas e validações, contas a pagar e receber com alerta de vencimento, fluxo de caixa mensal e dashboard automático. Funciona só no Excel, sem instalar nada. Personalizo categorias, visual e relatórios para o seu negócio.

**Antes x Depois**
- Antes: contas num caderno, vencimentos esquecidos, sem noção do saldo do mês.
- Depois: lançou, o fluxo de caixa e o dashboard atualizam sozinhos; o que está atrasado fica em destaque.

## 4. Repositório

- Nome: `dashboard-financeiro-excel`. Topics: `excel` `dashboard` `financeiro` `fluxo-de-caixa` `openpyxl` `python` `portfolio`.
- Descrição sugerida: "Planilha de controle financeiro em Excel (lançamentos, fluxo de caixa e dashboard), gerada de forma reproduzível com Python."
