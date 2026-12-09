"""Aba Contas_a_Pagar_Receber: pendentes ordenados por vencimento, sem funções novas do Excel 365.

A ordenação usa a coluna auxiliar "Chave de ordem" da tbLanc (vencimento + fração da linha) com
SMALL + MATCH + INDEX, que funcionam em qualquer versão do Excel.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill

from gerador_planilha import estilos as E
from gerador_planilha.modelo import ABA_CONTAS, CONTAS_LISTA, NOME_TABELA

T = NOME_TABELA
LINHA_CAB = 7
LINHA_INI = 8
CHAVE = f"{T}[Chave de ordem]"

# coluna -> (título, campo da tbLanc ou None, largura)
COLUNAS = [
    ("A", "Nº", None, 6),
    ("B", "Vencimento", "Vencimento", 14),
    ("C", "Descrição", "Descrição", 54),
    ("D", "Tipo", "Tipo", 13),
    ("E", "Categoria", "Categoria", 20),
    ("F", "Conta", "Conta", 16),
    ("G", "Valor", "Valor", 17),
    ("H", "Dias p/ vencer", None, 17),
    ("I", "Situação", "Situação", 18),
]

FORM_A_PAGAR = f'SUMIFS({T}[Valor],{T}[Tipo],"Despesa",{T}[Status],"Pendente")'
FORM_A_RECEBER = f'SUMIFS({T}[Valor],{T}[Tipo],"Receita",{T}[Status],"Pendente")'
FORM_ATRASO_PAGAR = f'SUMIFS({T}[Valor],{T}[Tipo],"Despesa",{T}[Status],"Pendente",{T}[Vencimento],"<"&TODAY())'
FORM_ATRASO_RECEBER = f'SUMIFS({T}[Valor],{T}[Tipo],"Receita",{T}[Status],"Pendente",{T}[Vencimento],"<"&TODAY())'


def criar(wb: Workbook, cor: str) -> None:
    ws = wb.create_sheet(ABA_CONTAS)
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Contas a Pagar e a Receber"
    E.estilo_titulo(ws["A1"], cor)
    ws["A2"] = (f"Mostra os lançamentos com Status = Pendente, do vencimento mais próximo para o mais distante "
                f"(até {CONTAS_LISTA} linhas). Para dar baixa, mude o Status na aba Lançamentos.")
    ws["A2"].font = E.fonte(10, cor=E.CINZA_MEDIO, italico=True)

    totais = [("B", "C", "A pagar", FORM_A_PAGAR), ("D", "E", "A receber", FORM_A_RECEBER),
              ("F", "G", "Atrasado a pagar", FORM_ATRASO_PAGAR), ("H", "I", "Atrasado a receber", FORM_ATRASO_RECEBER)]
    for c1, c2, rotulo, formula in totais:
        ws.merge_cells(f"{c1}4:{c2}4")
        ws.merge_cells(f"{c1}5:{c2}5")
        ws[f"{c1}4"] = rotulo
        ws[f"{c1}5"] = "=" + formula
        for c in (c1, c2):
            ws[f"{c}4"].fill = E.preenchimento(E.CINZA_CLARO)
            ws[f"{c}5"].fill = E.preenchimento(E.CINZA_CLARO)
        ws[f"{c1}4"].font = E.fonte(10, True, E.CINZA_MEDIO)
        ws[f"{c1}4"].alignment = E.CENTRO
        ws[f"{c1}5"].font = E.fonte(15, True, cor)
        ws[f"{c1}5"].alignment = E.CENTRO
        ws[f"{c1}5"].number_format = E.FMT_MOEDA
    ws.row_dimensions[5].height = 26

    for col, titulo, _, largura in COLUNAS:
        c = ws[f"{col}{LINHA_CAB}"]
        c.value = titulo
        E.estilo_cabecalho(c, cor)
        ws.column_dimensions[col].width = largura
    ws["J7"] = "Linha"
    E.estilo_cabecalho(ws["J7"], cor)
    ws.column_dimensions["J"].hidden = True
    ws.row_dimensions[LINHA_CAB].height = 24

    fim = LINHA_INI + CONTAS_LISTA - 1
    for r in range(LINHA_INI, fim + 1):
        ws[f"A{r}"] = f'=IF(ROWS(A${LINHA_INI}:A{r})<=COUNT({CHAVE}),ROWS(A${LINHA_INI}:A{r}),"")'
        ws[f"J{r}"] = f'=IF($A{r}="","",MATCH(SMALL({CHAVE},$A{r}),{CHAVE},0))'
        for col, _, campo, _ in COLUNAS:
            if campo:
                ws[f"{col}{r}"] = f'=IF($A{r}="","",INDEX({T}[{campo}],$J{r}))'
        ws[f"H{r}"] = f'=IF($A{r}="","",B{r}-TODAY())'
        ws[f"B{r}"].number_format = E.FMT_DATA
        ws[f"G{r}"].number_format = E.FMT_MOEDA
        ws[f"H{r}"].number_format = "0"
        for col, *_ in COLUNAS:
            c = ws[f"{col}{r}"]
            c.font = E.fonte(11)
            c.border = E.BORDA_BAIXO
        for col in ("A", "B", "D", "H", "I"):
            ws[f"{col}{r}"].alignment = E.CENTRO

    area = f"A{LINHA_INI}:I{fim}"
    for texto, cor_f in (("Atrasado", E.VERMELHO_CLARO), ("Vence em 7 dias", E.AMARELO_CLARO)):
        ws.conditional_formatting.add(
            area, FormulaRule(formula=[f'$I{LINHA_INI}="{texto}"'],
                              fill=PatternFill(start_color=cor_f, end_color=cor_f, fill_type="solid")))
    ws.freeze_panes = f"A{LINHA_INI}"
