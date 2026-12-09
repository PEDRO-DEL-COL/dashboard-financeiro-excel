"""Aba Lançamentos: tabela tbLanc, validações, listas dependentes, fórmulas e formatação condicional."""
from __future__ import annotations

from datetime import date
from typing import Iterable, Mapping

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo

from gerador_planilha import estilos as E
from gerador_planilha.modelo import (
    ABA_LANC, COLUNAS, LANC_LINHA_CAB, LANC_LINHA_FIM_VALID, LANC_LINHA_INI, NOME_TABELA, Layout, letra,
)


def esta_linha(coluna: str) -> str:
    """Referência estruturada à célula da mesma linha: tbLanc[[#This Row],[Coluna]]."""
    return f"{NOME_TABELA}[[#This Row],[{coluna}]]"


def _r(c: str) -> str:
    return esta_linha(c)


# Fórmulas das colunas calculadas (sem o "=" inicial, como o Excel grava na tabela)
FORMULA_VALOR_SINAL = (
    f'IF({_r("Tipo")}="Receita",{_r("Valor")},IF({_r("Tipo")}="Despesa",-{_r("Valor")},0))'
)
FORMULA_SITUACAO = (
    f'IF({_r("Valor")}="","",'
    f'IF(AND({_r("Status")}="Pago",{_r("Data pagamento")}=""),"Informar data pgto",'
    f'IF({_r("Status")}<>"Pendente","OK",'
    f'IF({_r("Vencimento")}="","OK",'
    f'IF({_r("Vencimento")}<TODAY(),"Atrasado",'
    f'IF({_r("Vencimento")}-TODAY()<=7,"Vence em 7 dias","OK"))))))'
)
FORMULA_CHAVE = (
    f'IF(AND({_r("Status")}="Pendente",{_r("Vencimento")}<>""),{_r("Vencimento")}+ROW()/100000,"")'
)
FORMULAS = {
    "Valor com sinal": FORMULA_VALOR_SINAL,
    "Situação": FORMULA_SITUACAO,
    "Chave de ordem": FORMULA_CHAVE,
}

ENTRADAS = ["Data competência", "Vencimento", "Descrição", "Tipo", "Categoria", "Conta",
            "Valor", "Status", "Data pagamento"]


def criar(wb: Workbook, lay: Layout, lancamentos: Iterable[Mapping]) -> int:
    """Cria a aba. Retorna o número de linhas de dados na tabela (1 vazia se não houver lançamentos)."""
    cfg = lay.cfg
    cor = cfg.cor_principal
    ws = wb.create_sheet(ABA_LANC)
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Lançamentos"
    E.estilo_titulo(ws["A1"], cor)
    ws["A2"] = ("Digite o novo lançamento na primeira linha vazia logo abaixo da tabela (ela cresce sozinha). "
                "Colunas cinzas são fórmulas: não apague.")
    ws["A2"].font = E.fonte(10, cor=E.CINZA_MEDIO, italico=True)

    for i, nome in enumerate(COLUNAS, start=1):
        c = ws.cell(row=LANC_LINHA_CAB, column=i, value=nome)
        E.estilo_cabecalho(c, cor)
    ws.row_dimensions[LANC_LINHA_CAB].height = 30

    dados = list(lancamentos)
    n = max(1, len(dados))
    ultima = LANC_LINHA_CAB + n
    for k in range(n):
        linha = LANC_LINHA_INI + k
        reg = dados[k] if k < len(dados) else {}
        for i, nome in enumerate(ENTRADAS, start=1):
            c = ws.cell(row=linha, column=i, value=reg.get(nome))
            c.font = E.fonte(11)
            c.border = E.BORDA_BAIXO
        for nome, f in FORMULAS.items():
            col = COLUNAS.index(nome) + 1
            c = ws.cell(row=linha, column=col, value="=" + f)
            c.font = E.fonte(11, cor=E.CINZA_ESCURO)
            c.fill = E.preenchimento(E.CINZA_CLARO)
            c.border = E.BORDA_BAIXO
        for nome in ("Data competência", "Vencimento", "Data pagamento"):
            ws.cell(row=linha, column=COLUNAS.index(nome) + 1).number_format = E.FMT_DATA
        for nome in ("Valor", "Valor com sinal"):
            ws.cell(row=linha, column=COLUNAS.index(nome) + 1).number_format = E.FMT_MOEDA
        for nome in ("Tipo", "Status", "Situação", "Data competência", "Vencimento", "Data pagamento"):
            ws.cell(row=linha, column=COLUNAS.index(nome) + 1).alignment = E.CENTRO
        ws.cell(row=linha, column=COLUNAS.index("Descrição") + 1).alignment = E.Alignment(indent=1, vertical="center")
        for nome in ("Valor", "Valor com sinal"):
            ws.cell(row=linha, column=COLUNAS.index(nome) + 1).alignment = E.Alignment(horizontal="right", indent=1, vertical="center")
        ws.cell(row=linha, column=COLUNAS.index("Chave de ordem") + 1).number_format = "0.00000"

    # --- Tabela do Excel ---
    ref = f"A{LANC_LINHA_CAB}:{letra(len(COLUNAS))}{ultima}"
    tabela = Table(displayName=NOME_TABELA, ref=ref)
    tabela.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False,
                                           showColumnStripes=False, showFirstColumn=False, showLastColumn=False)
    from openpyxl.worksheet.filters import AutoFilter
    tabela.autoFilter = AutoFilter(ref=ref)
    for i, nome in enumerate(COLUNAS, start=1):
        col = TableColumn(id=i, name=nome)
        if nome in FORMULAS:
            col.calculatedColumnFormula = TableFormula(attr_text=FORMULAS[nome])
        tabela.tableColumns.append(col)
    ws.add_table(tabela)

    # --- Validações de dados (até a linha 2004, para valer em linhas novas) ---
    ini, fim = LANC_LINHA_INI, LANC_LINHA_FIM_VALID

    def faixa(coluna: str) -> str:
        c = letra(COLUNAS.index(coluna) + 1)
        return f"{c}{ini}:{c}{fim}"

    def add(dv: DataValidation, coluna: str) -> None:
        ws.add_data_validation(dv)
        dv.add(faixa(coluna))

    for col in ("Data competência", "Vencimento", "Data pagamento"):
        add(DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True,
                           showErrorMessage=True, errorTitle="Data inválida",
                           error="Informe uma data válida (ex.: 15/11/2026)."), col)
    add(DataValidation(type="list", formula1="ListaTipos", allow_blank=True, showErrorMessage=True,
                       errorTitle="Tipo inválido", error="Escolha Receita ou Despesa na lista."), "Tipo")
    letra_tipo = letra(COLUNAS.index("Tipo") + 1)
    add(DataValidation(type="list", formula1=f'INDIRECT("Categorias_"&${letra_tipo}{ini})', allow_blank=True,
                       showErrorMessage=True, errorTitle="Categoria inválida",
                       error="Escolha primeiro o Tipo e depois uma categoria da lista."), "Categoria")
    add(DataValidation(type="list", formula1="ListaContas", allow_blank=True, showErrorMessage=True,
                       errorTitle="Conta inválida", error="Escolha uma conta da lista."), "Conta")
    add(DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True,
                       showErrorMessage=True, errorTitle="Valor inválido",
                       error="Informe um valor maior que zero (o sinal é automático pelo Tipo)."), "Valor")
    add(DataValidation(type="list", formula1="ListaStatus", allow_blank=True, showErrorMessage=True,
                       errorTitle="Status inválido", error="Escolha Pago ou Pendente."), "Status")

    # --- Formatação condicional ---
    area = f"A{ini}:{letra(len(COLUNAS) - 1)}{fim}"
    k = letra(COLUNAS.index("Situação") + 1)
    for texto, cor_f in (("Atrasado", E.VERMELHO_CLARO), ("Vence em 7 dias", E.AMARELO_CLARO),
                         ("Informar data pgto", E.LARANJA_CLARO)):
        ws.conditional_formatting.add(
            area, FormulaRule(formula=[f'${k}{ini}="{texto}"'], stopIfTrue=False,
                              fill=PatternFill(start_color=cor_f, end_color=cor_f, fill_type="solid")))

    # --- Aparência ---
    larguras = [23, 17, 52, 13, 22, 18, 16, 14, 21, 22, 20, 14]
    for i, w in enumerate(larguras, start=1):
        ws.column_dimensions[letra(i)].width = w
    ws.column_dimensions[letra(len(COLUNAS))].hidden = True   # chave de ordem (apoio)
    ws.freeze_panes = f"A{LANC_LINHA_INI}"
    return n
