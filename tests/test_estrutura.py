"""Testes estruturais da planilha gerada (sem Excel/LibreOffice não há como recalcular)."""
from __future__ import annotations

from datetime import date

import pytest
from openpyxl import load_workbook

from gerador_planilha.main import montar, salvar
from gerador_planilha.modelo import COLUNAS, carregar_config

LANC = [
    {"Data competência": date(2026, 11, 1), "Vencimento": date(2026, 11, 5), "Descrição": "Mensalidade",
     "Tipo": "Receita", "Categoria": "Mensalidades", "Conta": "Conta corrente", "Valor": 100.0,
     "Status": "Pago", "Data pagamento": date(2026, 11, 5)},
]


@pytest.fixture(scope="module")
def cfg():
    return carregar_config()


@pytest.fixture(scope="module")
def wb(cfg, tmp_path_factory):
    caminho = tmp_path_factory.mktemp("x") / "t.xlsx"
    salvar(montar(cfg, LANC, date(2026, 11, 1), 1000.0), caminho)
    return load_workbook(caminho)


def test_intervalos_nomeados(wb):
    esperados = {"Empresa", "MesRef", "SaldoInicial", "AnoRef", "ListaTipos", "ListaStatus", "ListaMeses",
                 "Categorias_Receita", "Categorias_Despesa", "ListaContas", "MesNum"}
    assert esperados <= set(wb.defined_names)


def test_listas_da_config(wb, cfg):
    ws = wb["Config"]
    assert ws["C9"].value == "Mensalidades"
    assert ws["E9"].value == "Aluguel"
    assert ws["G9"].value == "Conta corrente"
    assert ws["B6"].value == "=YEAR(B4)"


def test_tabela_tblanc(wb):
    ws = wb["Lançamentos"]
    assert "tbLanc" in ws.tables
    t = ws.tables["tbLanc"]
    assert [c.name for c in t.tableColumns] == COLUNAS
    assert t.ref == "A4:L5"


def test_colunas_calculadas(wb):
    ws = wb["Lançamentos"]
    t = ws.tables["tbLanc"]
    calc = {c.name: c.calculatedColumnFormula.attr_text for c in t.tableColumns if c.calculatedColumnFormula}
    assert set(calc) == {"Valor com sinal", "Situação", "Chave de ordem"}
    assert ws["J5"].value == "=" + calc["Valor com sinal"]
    assert "TODAY()" in ws["K5"].value and '"Atrasado"' in ws["K5"].value


def test_validacoes(wb):
    ws = wb["Lançamentos"]
    por_faixa = {str(dv.sqref): dv for dv in ws.data_validations.dataValidation}
    assert por_faixa["D5:D2004"].formula1 == "ListaTipos"
    assert por_faixa["E5:E2004"].formula1 == 'INDIRECT("Categorias_"&$D5)'
    assert por_faixa["F5:F2004"].formula1 == "ListaContas"
    assert por_faixa["H5:H2004"].formula1 == "ListaStatus"
    assert por_faixa["G5:G2004"].type == "decimal" and por_faixa["G5:G2004"].formula1 == "0"
    for faixa in ("A5:A2004", "B5:B2004", "I5:I2004"):
        assert por_faixa[faixa].type == "date"


def test_formatacao_condicional(wb):
    ws = wb["Lançamentos"]
    formulas = [r.formula[0] for rng in ws.conditional_formatting for r in rng.rules]
    assert '$K5="Atrasado"' in formulas and '$K5="Vence em 7 dias"' in formulas
