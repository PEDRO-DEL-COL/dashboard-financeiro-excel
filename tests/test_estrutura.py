"""Testes estruturais da planilha gerada (sem Excel/LibreOffice não há como recalcular valores)."""
from __future__ import annotations

import pytest
from openpyxl import load_workbook

from gerador_planilha.modelo import COLUNAS, Layout


@pytest.fixture(scope="module", params=["DEMO", "MODELO"])
def wb(request, saida):
    return load_workbook(saida / f"Controle_Financeiro_{request.param}.xlsx")


@pytest.fixture(scope="module")
def lay(cfg):
    return Layout(cfg)


def test_abas_e_ordem(wb):
    assert wb.sheetnames == ["Instruções", "Config", "Lançamentos", "Contas_a_Pagar_Receber",
                             "Fluxo_de_Caixa", "Dashboard"]


def test_apenas_uma_aba_selecionada(wb):
    assert sum(1 for ws in wb.worksheets if ws.sheet_view.tabSelected) == 1


def test_intervalos_nomeados(wb):
    esperados = {"Empresa", "MesRef", "SaldoInicial", "AnoRef", "ListaTipos", "ListaStatus", "ListaMeses",
                 "Categorias_Receita", "Categorias_Despesa", "ListaContas", "MesNum"}
    assert esperados <= set(wb.defined_names)


def test_listas_da_config(wb):
    ws = wb["Config"]
    assert [ws[f"C{r}"].value for r in (9, 10, 11)] == ["Mensalidades", "Aulas avulsas", "Venda de produtos"]
    assert ws["E9"].value == "Aluguel" and ws["E17"].value == "Outros"
    assert [ws[f"G{r}"].value for r in (9, 10, 11)] == ["Conta corrente", "Caixa", "Cartão"]
    assert ws["B6"].value == "=YEAR(B4)"


def test_tabela_tblanc(wb):
    ws = wb["Lançamentos"]
    t = ws.tables["tbLanc"]
    assert [c.name for c in t.tableColumns] == COLUNAS
    assert [ws.cell(row=4, column=i).value for i in range(1, 13)] == COLUNAS


def test_colunas_calculadas(wb):
    ws = wb["Lançamentos"]
    t = ws.tables["tbLanc"]
    calc = {c.name: c.calculatedColumnFormula.attr_text for c in t.tableColumns if c.calculatedColumnFormula}
    assert set(calc) == {"Valor com sinal", "Situação", "Chave de ordem"}
    assert ws["J5"].value == "=" + calc["Valor com sinal"]
    assert ws["K5"].value == "=" + calc["Situação"]
    assert "TODAY()" in calc["Situação"] and '"Atrasado"' in calc["Situação"] and '"Vence em 7 dias"' in calc["Situação"]


def test_validacoes(wb):
    ws = wb["Lançamentos"]
    dv = {str(d.sqref): d for d in ws.data_validations.dataValidation}
    assert dv["D5:D2004"].formula1 == "ListaTipos"
    assert dv["E5:E2004"].formula1 == 'INDIRECT("Categorias_"&$D5)'
    assert dv["F5:F2004"].formula1 == "ListaContas"
    assert dv["H5:H2004"].formula1 == "ListaStatus"
    assert dv["G5:G2004"].type == "decimal" and dv["G5:G2004"].operator == "greaterThan"
    for faixa in ("A5:A2004", "B5:B2004", "I5:I2004"):
        assert dv[faixa].type == "date"
    # seletor de mês do Dashboard
    d = wb["Dashboard"].data_validations.dataValidation
    assert d[0].formula1 == "ListaMeses" and str(d[0].sqref) == "C3"


def test_formatacao_condicional(wb):
    ws = wb["Lançamentos"]
    formulas = [r.formula[0] for rng in ws.conditional_formatting for r in rng.rules]
    assert '$K5="Atrasado"' in formulas and '$K5="Vence em 7 dias"' in formulas
    assert any("A5:K2004" in str(rng.sqref) for rng in ws.conditional_formatting)


def test_formulas_chave_do_fluxo(wb, lay):
    ws = wb["Fluxo_de_Caixa"]
    assert ws["B3"].value == "=DATE(AnoRef,1,1)"
    assert [ws.cell(row=4, column=c).value for c in (2, 7, 13, 14)] == ["Jan", "Jun", "Dez", "Total"]
    f = ws.cell(row=lay.f_rec_total, column=2).value
    assert f.startswith("=SUMIFS(tbLanc[Valor],tbLanc[Tipo],\"Receita\"")
    assert 'tbLanc[Status],"Pago"' in f and "tbLanc[Data pagamento]" in f
    cat = ws.cell(row=lay.f_desp_ini, column=2).value
    assert "tbLanc[Categoria],$A" in cat
    assert ws.cell(row=lay.f_saldo, column=2).value == f"=SaldoInicial+B{lay.f_resultado}"
    assert ws.cell(row=lay.f_saldo, column=3).value == f"=B{lay.f_saldo}+C{lay.f_resultado}"
    assert ws.cell(row=lay.f_resultado, column=2).value == f"=B{lay.f_rec_total}-B{lay.f_desp_total}"
    prev = ws.cell(row=lay.f_prev_rec, column=2).value
    assert 'tbLanc[Status],"Pendente"' in prev and "tbLanc[Vencimento]" in prev


def test_dashboard_cards_e_graficos(wb, lay):
    ws = wb["Dashboard"]
    rotulos = [ws[f"{c}5"].value for c in "BDFHJL"]
    assert rotulos == ["Receitas do mês", "Despesas do mês", "Resultado", "Saldo atual",
                       "A pagar (7 dias)", "Em atraso"]
    assert ws["B6"].value == f"=INDEX(Fluxo_de_Caixa!$B${lay.f_rec_total}:$M${lay.f_rec_total},MesNum)"
    assert "TODAY()" in ws["J6"].value and "TODAY()" in ws["L6"].value
    assert len(ws._charts) == 3
    assert wb.defined_names["MesNum"].attr_text.startswith("IFERROR(MATCH(Dashboard!$C$3,ListaMeses")


def test_contas_a_pagar(wb):
    ws = wb["Contas_a_Pagar_Receber"]
    assert "SMALL(tbLanc[Chave de ordem]" in ws["J8"].value
    assert ws["C8"].value == '=IF($A8="","",INDEX(tbLanc[Descrição],$J8))'
    assert 'tbLanc[Status],"Pendente"' in ws["B5"].value


def test_protecao(wb):
    for nome in ("Instruções", "Config", "Contas_a_Pagar_Receber", "Fluxo_de_Caixa", "Dashboard"):
        assert wb[nome].protection.sheet, nome
    assert not wb["Lançamentos"].protection.sheet       # a tabela precisa crescer
    assert wb["Dashboard"]["C3"].protection.locked is False
    assert all(wb["Config"][f"B{r}"].protection.locked is False for r in (3, 4, 5))


def test_modelo_sem_dados(saida):
    ws = load_workbook(saida / "Controle_Financeiro_MODELO.xlsx")["Lançamentos"]
    assert ws.tables["tbLanc"].ref == "A4:L5"
    for col in range(1, 10):
        assert ws.cell(row=5, column=col).value is None
    assert ws["A6"].value is None


def test_demo_com_dados(saida):
    ws = load_workbook(saida / "Controle_Financeiro_DEMO.xlsx")["Lançamentos"]
    ref = ws.tables["tbLanc"].ref
    ultima = int(ref.split(":")[1][1:])
    assert 110 <= ultima - 4 <= 135


def test_arquivos_deterministicos(cfg, tmp_path, saida):
    from datetime import date
    from gerador_planilha.main import gerar_tudo
    gerar_tudo(cfg, tmp_path, date(2026, 12, 8))
    for nome in ("Controle_Financeiro_DEMO.xlsx", "Controle_Financeiro_MODELO.xlsx"):
        assert (tmp_path / nome).read_bytes() == (saida / nome).read_bytes()
