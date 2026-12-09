"""Aba Instruções: como usar em 5 passos, legenda de cores e avisos."""
from __future__ import annotations

from openpyxl import Workbook

from gerador_planilha import estilos as E
from gerador_planilha.modelo import ABA_INSTRUCOES

PASSOS = [
    ("1. Configure", "Na aba Config, preencha o nome da empresa, o mês/ano de referência e o saldo inicial. "
                     "Ajuste as listas de categorias e contas se precisar."),
    ("2. Lance", "Na aba Lançamentos, digite cada receita ou despesa na primeira linha vazia abaixo da tabela "
                 "(ela cresce sozinha). Escolha o Tipo antes da Categoria: a lista de categorias muda conforme o Tipo."),
    ("3. Dê baixa", "Quando uma conta for paga ou recebida, mude o Status para Pago e informe a Data pagamento."),
    ("4. Acompanhe", "Contas_a_Pagar_Receber lista o que está pendente por vencimento. Fluxo_de_Caixa mostra o "
                     "realizado e o previsto, mês a mês, com o saldo acumulado."),
    ("5. Decida", "No Dashboard, escolha o mês na célula amarela e veja os cards e os gráficos atualizarem."),
]

LEGENDA = [
    (E.ENTRADA, "Amarelo claro: célula de entrada (você preenche)."),
    (E.CINZA_CLARO, "Cinza: fórmula ou resultado automático. Não digite nem apague."),
    (E.VERMELHO_CLARO, "Linha vermelha clara: conta Atrasada (pendente e vencida)."),
    (E.AMARELO_CLARO, "Linha amarela: conta que Vence em 7 dias."),
    (E.LARANJA_CLARO, "Linha laranja: Status Pago sem Data pagamento (informe a data)."),
]

AVISOS = [
    "Não apague as colunas cinzas da tabela de Lançamentos (Valor com sinal, Situação). Se apagar sem querer, "
    "use Ctrl+Z.",
    "As abas com fórmulas (Config, Contas_a_Pagar_Receber, Fluxo_de_Caixa, Dashboard e esta) estão protegidas "
    "SEM senha, para evitar acidentes. Para editar: Revisão > Desproteger Planilha.",
    "A aba Lançamentos não é protegida, porque o Excel não deixa a tabela crescer em planilha protegida.",
    "Todos os valores são calculados pelo próprio Excel ao abrir. Se aparecer a barra amarela, clique em "
    "Habilitar Edição.",
    "Em Fluxo_de_Caixa, as linhas em cinza claro \"(linha livre para nova categoria)\" são reservas: ao criar uma "
    "categoria na Config, ela ocupa a próxima linha livre e entra nos totais e no Dashboard.",
    "A situação (Atrasado, Vence em 7 dias) usa a data de hoje do seu computador.",
]


def criar(wb: Workbook, cor: str) -> None:
    ws = wb.create_sheet(ABA_INSTRUCOES)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 100
    ws["B1"] = "Controle Financeiro: como usar"
    E.estilo_titulo(ws["B1"], cor)
    ws.row_dimensions[1].height = 28

    r = 3
    ws[f"B{r}"] = "Em 5 passos"
    ws[f"B{r}"].font = E.fonte(13, True, cor)
    r += 1
    for titulo, texto in PASSOS:
        ws[f"B{r}"] = titulo
        ws[f"B{r}"].font = E.fonte(11, True)
        ws[f"B{r}"].alignment = E.ESQUERDA_QUEBRA
        ws[f"C{r}"] = texto
        ws[f"C{r}"].font = E.fonte(11)
        ws[f"C{r}"].alignment = E.ESQUERDA_QUEBRA
        ws.row_dimensions[r].height = 32
        r += 1

    r += 1
    ws[f"B{r}"] = "Legenda de cores"
    ws[f"B{r}"].font = E.fonte(13, True, cor)
    r += 1
    for cor_f, texto in LEGENDA:
        ws[f"B{r}"].fill = E.preenchimento(cor_f)
        ws[f"B{r}"].border = E.BORDA_FINA
        ws[f"C{r}"] = texto
        ws[f"C{r}"].font = E.fonte(11)
        r += 1

    r += 1
    ws[f"B{r}"] = "Avisos importantes"
    ws[f"B{r}"].font = E.fonte(13, True, cor)
    r += 1
    for texto in AVISOS:
        ws.merge_cells(f"B{r}:C{r}")
        ws[f"B{r}"] = "• " + texto
        ws[f"B{r}"].font = E.fonte(11)
        ws[f"B{r}"].alignment = E.ESQUERDA_QUEBRA
        ws.row_dimensions[r].height = 32
        r += 1
