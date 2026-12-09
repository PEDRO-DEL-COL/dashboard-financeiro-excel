"""Aba Fluxo_de_Caixa: realizado (pago, por data de pagamento) e previsto (inclui pendentes por vencimento)."""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Font
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat

from gerador_planilha import estilos as E
from gerador_planilha.modelo import ABA_CONFIG, ABA_FLUXO, MESES_ABREV, NOME_TABELA, Layout, letra

T = NOME_TABELA


def _proximo_mes(col: str) -> str:
    return f"DATE(YEAR({col}$3),MONTH({col}$3)+1,1)"


def soma_pago(col: str, tipo: str, categoria_ref: str | None = None) -> str:
    """SUMIFS do realizado do mês da coluna `col` (data de pagamento dentro do mês)."""
    cat = f',{T}[Categoria],{categoria_ref}' if categoria_ref else ""
    return (f'SUMIFS({T}[Valor],{T}[Tipo],"{tipo}"{cat},{T}[Status],"Pago",'
            f'{T}[Data pagamento],">="&{col}$3,{T}[Data pagamento],"<"&{_proximo_mes(col)})')


def soma_pendente(col: str, tipo: str) -> str:
    """SUMIFS dos pendentes com vencimento dentro do mês da coluna `col`."""
    return (f'SUMIFS({T}[Valor],{T}[Tipo],"{tipo}",{T}[Status],"Pendente",'
            f'{T}[Vencimento],">="&{col}$3,{T}[Vencimento],"<"&{_proximo_mes(col)})')


def criar(wb: Workbook, lay: Layout) -> None:
    cfg = lay.cfg
    cor = cfg.cor_principal
    ws = wb.create_sheet(ABA_FLUXO)
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Fluxo de Caixa"
    E.estilo_titulo(ws["A1"], cor)
    ws["A2"] = ('="Ano de referência: "&AnoRef&"  |  Realizado = pago, por data de pagamento. '
                'Previsto = realizado + pendentes pelo vencimento."')
    ws["A2"].font = E.fonte(10, cor=E.CINZA_MEDIO, italico=True)

    c0, c1, ct = lay.f_col_ini, lay.f_col_fim, lay.f_col_total
    cols = [letra(c) for c in range(c0, c1 + 1)]
    L = lay.f_linha_inicio
    ws.cell(row=L, column=1, value="Início do mês").font = E.fonte(9, cor=E.CINZA_MEDIO, italico=True)
    for i, col in enumerate(cols):
        c = ws[f"{col}{L}"]
        c.value = "=DATE(AnoRef,1,1)" if i == 0 else f"=DATE(YEAR({cols[i - 1]}3),MONTH({cols[i - 1]}3)+1,1)"
        c.number_format = E.FMT_DIA_MES
        c.font = E.fonte(9, cor=E.CINZA_MEDIO, italico=True)
        c.alignment = E.CENTRO

    cab = lay.f_linha_cab
    ws.cell(row=cab, column=1, value="Categoria")
    for i, nome in enumerate(MESES_ABREV):
        ws.cell(row=cab, column=c0 + i, value=nome)
    ws.cell(row=cab, column=ct, value="Total")
    for c in range(1, ct + 1):
        E.estilo_cabecalho(ws.cell(row=cab, column=c), cor)

    def faixa(r: int, texto: str) -> None:
        ws.cell(row=r, column=1, value=texto)
        for c in range(1, ct + 1):
            cel = ws.cell(row=r, column=c)
            cel.fill = E.preenchimento(E.CINZA_CLARO)
            cel.font = E.fonte(11, True, cor)

    def linha_valores(r: int, rotulo, formula, negrito=False, soma_total="soma") -> None:
        ws.cell(row=r, column=1, value=rotulo).font = E.fonte(11, negrito)
        for col in cols:
            cel = ws[f"{col}{r}"]
            cel.value = formula(col)
            cel.number_format = E.FMT_MOEDA
            cel.font = E.fonte(11, negrito)
        tot = ws.cell(row=r, column=ct)
        if soma_total == "soma":
            tot.value = f"=SUM({cols[0]}{r}:{cols[-1]}{r})"
        elif soma_total == "ultimo":
            tot.value = f"={cols[-1]}{r}"
        tot.number_format = E.FMT_MOEDA
        tot.font = E.fonte(11, True)
        if negrito:
            for c in range(1, ct + 1):
                ws.cell(row=r, column=c).border = E.BORDA_TOPO

    def bloco(tipo: str, cab_r: int, ini: int, outras: int, total: int, cap: int, col_cfg: str, titulo: str) -> None:
        faixa(cab_r, titulo)
        for k in range(cap):
            r = ini + k
            cel_cfg = f"{ABA_CONFIG}!${col_cfg}${lay.cfg_linha_listas + k}"
            ws.cell(row=r, column=1, value=f'=IF({cel_cfg}="","",{cel_cfg})').font = E.fonte(11)
            ws.cell(row=r, column=1).alignment = E.ESQUERDA
            ws.cell(row=r, column=1).alignment = E.Alignment(indent=1)
            linha_valores(r, ws.cell(row=r, column=1).value,
                          lambda col, r=r: f'=IF($A{r}="","",{soma_pago(col, tipo, f"$A{r}")})')
            ws.cell(row=r, column=ct).value = f'=IF($A{r}="","",SUM({cols[0]}{r}:{cols[-1]}{r}))'
        # linhas livres (categoria ainda não cadastrada na Config): texto discreto, só por formatação condicional
        livre = DifferentialStyle(font=Font(color="BFBFBF", italic=True, size=9),
                                  numFmt=NumberFormat(numFmtId=170, formatCode=';;;"(linha livre para nova categoria)"'))
        ws.conditional_formatting.add(f"A{ini}:A{outras - 1}", Rule(type="expression", dxf=livre,
                                                                    formula=[f'$A{ini}=""']))
        linha_valores(outras, "Outras (categoria fora da lista)",
                      lambda col: f"={col}{total}-SUM({col}{ini}:{col}{outras - 1})")
        ws.cell(row=outras, column=1).font = E.fonte(10, cor=E.CINZA_MEDIO, italico=True)
        ws.cell(row=outras, column=1).alignment = E.Alignment(indent=1)
        linha_valores(total, f"Total de {'receitas' if tipo == 'Receita' else 'despesas'}",
                      lambda col: f"={soma_pago(col, tipo)}", negrito=True)

    faixa(5, "REALIZADO (pago, por data de pagamento)")
    bloco("Receita", lay.f_rec_cab, lay.f_rec_ini, lay.f_rec_outras, lay.f_rec_total, lay.cap_rec,
          lay.col_cat_rec, "Receitas")
    bloco("Despesa", lay.f_desp_cab, lay.f_desp_ini, lay.f_desp_outras, lay.f_desp_total, lay.cap_desp,
          lay.col_cat_desp, "Despesas")

    linha_valores(lay.f_resultado, "Resultado do mês",
                  lambda col: f"={col}{lay.f_rec_total}-{col}{lay.f_desp_total}", negrito=True)
    linha_valores(lay.f_saldo, "Saldo acumulado",
                  lambda col: (f"=SaldoInicial+{col}{lay.f_resultado}" if col == cols[0]
                               else f"={cols[cols.index(col) - 1]}{lay.f_saldo}+{col}{lay.f_resultado}"),
                  negrito=True, soma_total="ultimo")

    faixa(lay.f_prev_cab, "PREVISTO (realizado + pendentes pelo vencimento)")
    linha_valores(lay.f_prev_rec, "Receitas previstas",
                  lambda col: f"={col}{lay.f_rec_total}+{soma_pendente(col, 'Receita')}")
    linha_valores(lay.f_prev_desp, "Despesas previstas",
                  lambda col: f"={col}{lay.f_desp_total}+{soma_pendente(col, 'Despesa')}")
    linha_valores(lay.f_prev_resultado, "Resultado previsto",
                  lambda col: f"={col}{lay.f_prev_rec}-{col}{lay.f_prev_desp}", negrito=True)
    linha_valores(lay.f_prev_saldo, "Saldo acumulado previsto",
                  lambda col: (f"=SaldoInicial+{col}{lay.f_prev_resultado}" if col == cols[0]
                               else f"={cols[cols.index(col) - 1]}{lay.f_prev_saldo}+{col}{lay.f_prev_resultado}"),
                  negrito=True, soma_total="ultimo")

    ws.column_dimensions["A"].width = 34
    for col in cols:
        ws.column_dimensions[col].width = 12.5
    ws.column_dimensions[letra(ct)].width = 15
    ws.freeze_panes = ws[f"B{cab + 1}"]
