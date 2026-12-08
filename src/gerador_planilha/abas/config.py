"""Aba Config: dados da empresa, listas e intervalos nomeados."""
from __future__ import annotations

from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Protection
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from gerador_planilha import estilos as E
from gerador_planilha.modelo import ABA_CONFIG, MESES, Layout


DESBLOQUEADA = Protection(locked=False)


def _nome(wb: Workbook, nome: str, ref: str) -> None:
    wb.defined_names[nome] = DefinedName(nome, attr_text=ref)


def criar(wb: Workbook, lay: Layout, mes_ref: date, saldo_inicial: float) -> None:
    cfg = lay.cfg
    ws = wb.create_sheet(ABA_CONFIG)
    ws.sheet_view.showGridLines = False
    cor = cfg.cor_principal

    ws["A1"] = "Configurações"
    E.estilo_titulo(ws["A1"], cor)
    ws["A2"] = "Preencha as células amarelas. As listas abaixo alimentam os menus suspensos da planilha."
    ws["A2"].font = E.fonte(10, cor=E.CINZA_MEDIO, italico=True)

    rotulos = [
        (3, "Nome da empresa", cfg.empresa, None),
        (4, "Mês/ano de referência", mes_ref, E.FMT_MES_ANO),
        (5, "Saldo inicial (R$)", saldo_inicial, E.FMT_MOEDA),
    ]
    for linha, rotulo, valor, fmt in rotulos:
        ws.cell(row=linha, column=1, value=rotulo).font = E.fonte(11, True)
        c = ws.cell(row=linha, column=2, value=valor)
        E.estilo_entrada(c)
        c.font = E.fonte(11)
        c.alignment = E.ESQUERDA
        if fmt:
            c.number_format = fmt
    ws["A6"] = "Ano do fluxo de caixa"
    ws["A6"].font = E.fonte(11, True)
    ws["B6"] = "=YEAR(B4)"
    ws["B6"].font = E.fonte(11)
    ws["B6"].alignment = E.ESQUERDA
    ws["B6"].number_format = "0"
    ws["C4"] = "Use qualquer dia do mês; define o ano exibido no Fluxo de Caixa e no Dashboard."
    ws["C5"] = "Saldo em conta no início do ano de referência (1º de janeiro)."
    ws["C6"] = "Calculado automaticamente."
    for ref in ("C4", "C5", "C6"):
        ws[ref].font = E.fonte(10, cor=E.CINZA_MEDIO, italico=True)

    cab = lay.cfg_linha_listas - 1
    listas = [
        (lay.col_tipos, "Tipos", ["Receita", "Despesa"], 2, False),
        (lay.col_cat_rec, "Categorias de receita", cfg.categorias_receita, lay.cap_rec, True),
        (lay.col_cat_desp, "Categorias de despesa", cfg.categorias_despesa, lay.cap_desp, True),
        (lay.col_contas, "Contas / formas", cfg.contas, lay.cap_contas, True),
        (lay.col_status, "Status", ["Pago", "Pendente"], 2, False),
        (lay.col_meses, "Meses", MESES, 12, False),
    ]
    for col, titulo, itens, capacidade, editavel in listas:
        c = ws[f"{col}{cab}"]
        c.value = titulo
        E.estilo_cabecalho(c, cor)
        for i in range(capacidade):
            cel = ws[f"{col}{lay.cfg_linha_listas + i}"]
            cel.value = itens[i] if i < len(itens) else None
            cel.font = E.fonte(11)
            cel.border = E.BORDA_FINA
            if editavel:
                cel.fill = E.preenchimento(E.ENTRADA)
                cel.protection = DESBLOQUEADA
        ws.column_dimensions[col].width = 26
    # colunas separadoras estreitas
    for col in ("B", "D", "F", "H", "J"):
        ws.column_dimensions[col].width = 14 if col == "B" else 3
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 22
    # B3:B5 desbloqueadas
    for linha in (3, 4, 5):
        ws.cell(row=linha, column=2).protection = DESBLOQUEADA

    nota = lay.cfg_linha_listas + max(lay.cap_rec, lay.cap_desp, lay.cap_contas) + 1
    ws.cell(row=nota, column=1,
            value="Para criar categorias ou contas novas, escreva nas células amarelas livres "
                  "(sem deixar linhas em branco no meio da lista).").font = E.fonte(10, cor=E.CINZA_MEDIO, italico=True)

    # --- intervalos nomeados ---
    _nome(wb, "Empresa", f"{ABA_CONFIG}!$B$3")
    _nome(wb, "MesRef", f"{ABA_CONFIG}!$B$4")
    _nome(wb, "SaldoInicial", f"{ABA_CONFIG}!$B$5")
    _nome(wb, "AnoRef", f"{ABA_CONFIG}!$B$6")
    _nome(wb, "ListaTipos", lay.cfg_faixa(lay.col_tipos, 2))
    _nome(wb, "ListaStatus", lay.cfg_faixa(lay.col_status, 2))
    _nome(wb, "ListaMeses", lay.cfg_faixa(lay.col_meses, 12))
    # listas que crescem conforme o usuário preenche (OFFSET + CONTARA em inglês: COUNTA)
    for nome, col, cap in (
        ("Categorias_Receita", lay.col_cat_rec, lay.cap_rec),
        ("Categorias_Despesa", lay.col_cat_desp, lay.cap_desp),
        ("ListaContas", lay.col_contas, lay.cap_contas),
    ):
        ini = lay.cfg_linha_listas
        _nome(wb, nome,
              f"OFFSET({ABA_CONFIG}!${col}${ini},0,0,MAX(1,COUNTA({ABA_CONFIG}!${col}${ini}:${col}${ini + cap - 1})),1)")
    _nome(wb, "MesNum", f"IFERROR(MATCH(Dashboard!$C$3,ListaMeses,0),MONTH(MesRef))")

    # validação das células de entrada
    dv_data = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=False,
                             showErrorMessage=True, errorTitle="Data inválida",
                             error="Informe uma data válida (ex.: 01/11/2026).")
    ws.add_data_validation(dv_data)
    dv_data.add("B4")
    dv_valor = DataValidation(type="decimal", operator="between", formula1="-1000000000", formula2="1000000000",
                              showErrorMessage=True, errorTitle="Valor inválido", error="Informe um número.")
    ws.add_data_validation(dv_valor)
    dv_valor.add("B5")
