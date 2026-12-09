"""Aba Dashboard: seletor de mês, 6 cards e 3 gráficos."""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout as LayoutGrafico, ManualLayout
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
from openpyxl.styles import Protection
from openpyxl.worksheet.datavalidation import DataValidation

from gerador_planilha import estilos as E
from gerador_planilha.modelo import ABA_DASH, ABA_FLUXO, MESES, NOME_TABELA, Layout

T = NOME_TABELA
CARDS_COL = [("B", "C"), ("D", "E"), ("F", "G"), ("H", "I"), ("J", "K"), ("L", "M")]
LINHA_APOIO = 41
COR_APOIO = "FFFFFF"   # dados de apoio do gráfico: fonte da cor do fundo (ficam invisíveis, as fórmulas seguem)
FMT_ROTULO = '"R$" #,##0;;;'     # zero/vazio não aparece no rótulo das barras


def _idx(lay: Layout, linha: int) -> str:
    """Valor do mês selecionado de uma linha do Fluxo: INDEX(B:M, MesNum)."""
    return f"INDEX({ABA_FLUXO}!$B${linha}:$M${linha},MesNum)"


def cards(lay: Layout) -> list[tuple[str, str, str]]:
    """(rótulo, fórmula do valor, fórmula/texto do detalhe)."""
    hoje = "TODAY()"
    a_pagar = (f'SUMIFS({T}[Valor],{T}[Tipo],"Despesa",{T}[Status],"Pendente",'
               f'{T}[Vencimento],">="&{hoje},{T}[Vencimento],"<="&{hoje}+7)')
    n_pagar = (f'COUNTIFS({T}[Tipo],"Despesa",{T}[Status],"Pendente",'
               f'{T}[Vencimento],">="&{hoje},{T}[Vencimento],"<="&{hoje}+7)')
    atraso = f'SUMIFS({T}[Valor],{T}[Tipo],"Despesa",{T}[Status],"Pendente",{T}[Vencimento],"<"&{hoje})'
    n_atraso = f'COUNTIFS({T}[Tipo],"Despesa",{T}[Status],"Pendente",{T}[Vencimento],"<"&{hoje})'
    saldo = (f'SaldoInicial+SUMIFS({T}[Valor com sinal],{T}[Status],"Pago",'
             f'{T}[Data pagamento],">="&DATE(AnoRef,1,1),{T}[Data pagamento],"<="&{hoje})')
    return [
        ("Receitas do mês", _idx(lay, lay.f_rec_total), '"Recebido no mês selecionado"'),
        ("Despesas do mês", _idx(lay, lay.f_desp_total), '"Pago no mês selecionado"'),
        ("Resultado", _idx(lay, lay.f_resultado), '"Receitas menos despesas do mês"'),
        ("Saldo atual", saldo, '"Saldo inicial + pagos até hoje"'),
        ("A pagar (7 dias)", a_pagar, f'{n_pagar}&" conta(s) a vencer"'),
        ("Em atraso", atraso, f'{n_atraso}&" conta(s) vencida(s)"'),
    ]


def _texto(tamanho: int, cor: str) -> RichText:
    """Propriedades de texto (tamanho em centésimos de ponto) para eixos, legendas e rótulos."""
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=tamanho, solidFill=cor)),
                                 endParaRPr=CharacterProperties(sz=tamanho))])


def criar(wb: Workbook, lay: Layout, mes_inicial: str) -> None:
    cor = lay.cfg.cor_principal
    ws = wb.create_sheet(ABA_DASH)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for col in "BCDEFGHIJKLM":
        ws.column_dimensions[col].width = 12.5

    ws.merge_cells("B1:M1")
    ws["B1"] = '=Empresa&" - Dashboard financeiro"'
    E.estilo_titulo(ws["B1"], cor)
    ws.row_dimensions[1].height = 28

    ws["B3"] = "Mês:"
    ws["B3"].font = E.fonte(12, True)
    ws["B3"].alignment = E.DIREITA
    ws.merge_cells("C3:D3")
    ws["C3"] = mes_inicial
    for c in ("C3", "D3"):
        ws[c].fill = E.preenchimento(E.ENTRADA)
        ws[c].border = E.BORDA_FINA
        ws[c].protection = Protection(locked=False)
    ws["C3"].font = E.fonte(12, True, cor)
    ws["C3"].alignment = E.CENTRO
    ws["F3"] = '="Escolha o mês na célula amarela  |  Ano de referência: "&AnoRef'
    ws["F3"].font = E.fonte(10, cor=E.CINZA_MEDIO, italico=True)
    dv = DataValidation(type="list", formula1="ListaMeses", allow_blank=False, showErrorMessage=True,
                        errorTitle="Mês inválido", error="Escolha um mês da lista.",
                        showInputMessage=True, promptTitle="Mês", prompt="Escolha o mês para atualizar os cards.")
    ws.add_data_validation(dv)
    dv.add("C3")

    for (c1, c2), (rotulo, formula, detalhe) in zip(CARDS_COL, cards(lay)):
        for r in (5, 6, 7):
            ws.merge_cells(f"{c1}{r}:{c2}{r}")
            for c in (c1, c2):
                ws[f"{c}{r}"].fill = E.preenchimento(E.CINZA_CLARO)
        ws[f"{c1}5"] = rotulo
        ws[f"{c1}5"].font = E.fonte(10, True, E.CINZA_MEDIO)
        ws[f"{c1}6"] = "=" + formula
        ws[f"{c1}6"].font = E.fonte(15, True, cor)
        ws[f"{c1}6"].number_format = E.FMT_MOEDA
        ws[f"{c1}7"] = "=" + detalhe
        ws[f"{c1}7"].font = E.fonte(9, cor=E.CINZA_MEDIO)
        for r in (5, 6, 7):
            ws[f"{c1}{r}"].alignment = E.CENTRO
        for c in (c1, c2):
            ws[f"{c}5"].border = E.Border(top=E.Side(style="medium", color=cor))
    ws.row_dimensions[6].height = 30

    # ---- dados de apoio do gráfico de categorias (mês selecionado) ----
    # Colunas B:D = valor de cada categoria do Fluxo no mês (D = chave de ordenação sem empates).
    # Colunas F:G = ranking (top 8 + "Demais") que alimenta o gráfico: só categorias com valor no mês.
    ws[f"B{LINHA_APOIO - 1}"] = "Apoio do gráfico de categorias (não edite)"
    ws[f"B{LINHA_APOIO - 1}"].font = E.fonte(8, False, "BFBFBF")
    ini = LINHA_APOIO
    linhas = list(range(lay.f_desp_ini, lay.f_desp_outras + 1))
    for k, r_fluxo in enumerate(linhas):
        r = ini + k
        ws[f"B{r}"] = f'=IF({ABA_FLUXO}!$A${r_fluxo}="","",{ABA_FLUXO}!$A${r_fluxo})'
        ws[f"C{r}"] = f'=IF(B{r}="",0,{_idx(lay, r_fluxo)})'
        ws[f"C{r}"].number_format = E.FMT_MOEDA
        ws[f"D{r}"] = f'=IF(C{r}>0,C{r}-ROW()/1000000,"")'
        ws[f"D{r}"].number_format = "0.000000"
        for c in ("B", "C", "D"):
            ws[f"{c}{r}"].font = E.fonte(9, cor=COR_APOIO)
    fim_l = ini + len(linhas) - 1
    faixa_b, faixa_c, faixa_d = (f"$B${ini}:$B${fim_l}", f"$C${ini}:$C${fim_l}", f"$D${ini}:$D${fim_l}")
    ws[f"F{ini - 1}"] = "Categoria"
    ws[f"G{ini - 1}"] = "Valor"
    for c in ("F", "G"):
        ws[f"{c}{ini - 1}"].font = E.fonte(9, True, COR_APOIO)
    n_top = 8
    for k in range(1, n_top + 2):
        r = ini + k - 1
        n_ok = f"MIN(COUNT({faixa_d}),{n_top})"
        resto = f"ROUND({_idx(lay, lay.f_desp_total)}-SUM($G${ini}:$G${r - 1}),2)" if k > 1 else             f"ROUND({_idx(lay, lay.f_desp_total)},2)"
        if k <= n_top:
            ws[f"F{r}"] = (f'=IF({k}<={n_ok},INDEX({faixa_b},MATCH(LARGE({faixa_d},{k}),{faixa_d},0)),'
                           f'IF(AND({k}={n_ok}+1,{resto}>0),"Demais",""))')
            ws[f"G{r}"] = (f'=IF({k}<={n_ok},INDEX({faixa_c},MATCH(LARGE({faixa_d},{k}),{faixa_d},0)),'
                           f'IF(F{r}="Demais",{resto},""))')
        else:   # 9ª linha: só "Demais" (quando há mais de 8 categorias com valor)
            ws[f"F{r}"] = f'=IF(AND({n_ok}={n_top},{resto}>0),"Demais","")'
            ws[f"G{r}"] = f'=IF(F{r}="Demais",{resto},"")'
        ws[f"G{r}"].number_format = FMT_ROTULO
        for c in ("F", "G"):
            ws[f"{c}{r}"].font = E.fonte(9, cor=COR_APOIO)
    fim = ini + n_top

    # ---- gráficos ----
    cats_meses = Reference(wb[ABA_FLUXO], min_col=2, max_col=13, min_row=lay.f_linha_cab)

    def serie(linha: int, titulo: str, cor_s: str, linha_serie: bool = False, tracejada: bool = False) -> Series:
        s = Series(Reference(wb[ABA_FLUXO], min_col=2, max_col=13, min_row=linha), title=titulo)
        if linha_serie:
            s.graphicalProperties.line.solidFill = cor_s
            s.graphicalProperties.line.width = 28000
            s.smooth = False
            if tracejada:
                s.graphicalProperties.line.dashStyle = "dash"
        else:
            s.graphicalProperties.solidFill = cor_s
            s.graphicalProperties.line.solidFill = cor_s
        return s

    g1 = BarChart()
    g1.type = "col"
    g1.title = "Receitas x despesas por mês"
    g1.series.append(serie(lay.f_rec_total, "Receitas", cor))
    g1.series.append(serie(lay.f_desp_total, "Despesas", "A6A6A6"))
    g1.set_categories(cats_meses)
    g1.y_axis.number_format = "#,##0"
    g1.legend.position = "b"

    g2 = BarChart()
    g2.type = "bar"
    g2.title = "Despesas por categoria (mês selecionado)"
    s2 = Series(Reference(ws, min_col=7, min_row=ini, max_row=fim), title="Despesas")
    s2.graphicalProperties.solidFill = cor
    s2.graphicalProperties.line.solidFill = cor
    g2.series.append(s2)
    g2.set_categories(Reference(ws, min_col=6, min_row=ini, max_row=fim))
    g2.x_axis.scaling.orientation = "maxMin"     # maior categoria no topo
    g2.y_axis.delete = True                      # valores aparecem nos rótulos das barras
    g2.legend = None
    g2.gapWidth = 60
    s2.dLbls = DataLabelList()
    s2.dLbls.showVal = True
    for atr in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(s2.dLbls, atr, False)
    s2.dLbls.numFmt = FMT_ROTULO
    s2.dLbls.position = "outEnd"
    s2.dLbls.txPr = _texto(900, E.CINZA_ESCURO)

    g3 = LineChart()
    g3.title = "Saldo acumulado (realizado e previsto)"
    g3.series.append(serie(lay.f_saldo, "Realizado", cor, linha_serie=True))
    g3.series.append(serie(lay.f_prev_saldo, "Previsto", "7F7F7F", linha_serie=True, tracejada=True))
    g3.set_categories(cats_meses)
    g3.y_axis.number_format = "#,##0"
    g3.legend.position = "b"

    for g in (g1, g2, g3):
        g.x_axis.delete = False
        g.y_axis.delete = g is g2
        g.height = 7.6
        g.title.overlay = False
        g.title.tx.rich.p[0].pPr = ParagraphProperties(defRPr=CharacterProperties(sz=1200, b=True, solidFill=E.CINZA_ESCURO))
        for run in g.title.tx.rich.p[0].r:
            run.rPr = CharacterProperties(sz=1200, b=True, solidFill=E.CINZA_ESCURO)
        if g.legend is not None:
            g.legend.position = "t"
            g.legend.overlay = False
            g.legend.txPr = _texto(900, E.CINZA_MEDIO)
        # grade horizontal fina e clara; sem grade vertical; eixos discretos
        g.x_axis.majorGridlines = None
        g.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E7E6E6", w=6350))             if g.y_axis.majorGridlines is not None else None
        if g is g2:
            g.y_axis.majorGridlines = None
        g.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill="BFBFBF", w=9525))
        g.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
        g.x_axis.txPr = _texto(900, E.CINZA_MEDIO)
        g.y_axis.txPr = _texto(900, E.CINZA_MEDIO)
        g.x_axis.majorTickMark = "none"
        g.y_axis.majorTickMark = "none"
        g.plot_area.layout = LayoutGrafico(manualLayout=ManualLayout(
            layoutTarget="inner", xMode="edge", yMode="edge",
            x=0.20 if g is g2 else 0.10, y=0.24, w=0.58 if g is g2 else 0.86, h=0.58 if g is not g2 else 0.68))
    g1.width = g2.width = 14.4
    g3.width = 28.9
    ws.add_chart(g1, "B9")
    ws.add_chart(g2, "H9")
    ws.add_chart(g3, "B25")
