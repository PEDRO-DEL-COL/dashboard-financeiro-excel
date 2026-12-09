"""Análise estática de TODAS as fórmulas: sintaxe básica, funções, nomes, colunas e abas existentes."""
from __future__ import annotations

import re

import pytest
from openpyxl import load_workbook

from gerador_planilha.modelo import COLUNAS

FUNCOES_PERMITIDAS = {
    "SUMIFS", "COUNTIFS", "COUNTA", "COUNT", "SUM", "IF", "IFERROR", "AND", "OR", "INDEX", "MATCH", "SMALL",
    "ROWS", "ROW", "TODAY", "DATE", "YEAR", "MONTH", "MAX", "MIN", "LARGE", "ROUND", "OFFSET", "INDIRECT",
}
PROIBIDAS = ["SOMASES", "SOMA(", "HOJE(", "SE(", "PROCV", "CONT.SES", "_xlfn", "_xlws", "FILTER(", "XLOOKUP("]


def _sem_strings(f: str) -> str:
    return re.sub(r'"(?:[^"]|"")*"', '""', f)


def _formulas(wb):
    for ws in wb.worksheets:
        for linha in ws.iter_rows():
            for c in linha:
                if isinstance(c.value, str) and c.value.startswith("="):
                    yield f"{ws.title}!{c.coordinate}", c.value[1:]
        for t in ws.tables.values():
            for col in t.tableColumns:
                if col.calculatedColumnFormula:
                    yield f"{ws.title}:{t.name}[{col.name}]", col.calculatedColumnFormula.attr_text
        for dv in ws.data_validations.dataValidation:
            if dv.type == "list":
                yield f"{ws.title}:DV {dv.sqref}", dv.formula1
    for nome, dn in wb.defined_names.items():
        yield f"nome {nome}", dn.attr_text


@pytest.fixture(scope="module", params=["DEMO", "MODELO"])
def wb(request, saida):
    return load_workbook(saida / f"Controle_Financeiro_{request.param}.xlsx")


def test_nenhuma_funcao_em_portugues_ou_nova(wb):
    for onde, f in _formulas(wb):
        limpa = _sem_strings(f).upper()
        for p in PROIBIDAS:
            assert p not in limpa, (onde, p)
        assert ";" not in _sem_strings(f), onde      # separador de argumentos é vírgula no arquivo


def test_funcoes_conhecidas_e_parenteses(wb):
    vistas = set()
    for onde, f in _formulas(wb):
        limpa = _sem_strings(f)
        assert limpa.count("(") == limpa.count(")"), (onde, f)
        assert limpa.count("[") == limpa.count("]"), (onde, f)
        for fn in re.findall(r"([A-Za-z][A-Za-z0-9\.]*)\(", limpa):
            assert fn.upper() in FUNCOES_PERMITIDAS, (onde, fn)
            vistas.add(fn.upper())
    assert {"SUMIFS", "INDEX", "MATCH", "SMALL", "COUNTIFS", "TODAY"} <= vistas


def test_referencias_estruturadas_e_nomes(wb):
    nomes = {n.upper() for n in wb.defined_names}
    abas = set(wb.sheetnames)
    for onde, f in _formulas(wb):
        limpa = _sem_strings(f)
        # colunas citadas em tbLanc[...] e [[#This Row],[...]]
        for col in re.findall(r"tbLanc\[(?!\[)([^\]]+)\]", limpa):
            assert col in COLUNAS, (onde, col)
        for col in re.findall(r"\[#This Row\],\[([^\]]+)\]", limpa):
            assert col in COLUNAS, (onde, col)
        # abas citadas
        for aba in re.findall(r"([A-Za-zÀ-ú_]+)!", limpa):
            assert aba in abas, (onde, aba)
        # identificadores soltos devem ser nomes definidos
        resto = re.sub(r"tbLanc\[[^\]]*(\][^\]]*)*\]", "", limpa) if False else limpa
        resto = re.sub(r"tbLanc(\[\[[^\]]*\],\[[^\]]*\]\]|\[[^\]]*\])", "", resto)
        resto = re.sub(r"[A-Za-zÀ-ú_]+!", "", resto)
        resto = re.sub(r"\$?[A-Z]{1,3}\$?\d+", "", resto)
        resto = re.sub(r"[A-Za-z][A-Za-z0-9\.]*\(", "(", resto)
        for ident in re.findall(r"[A-Za-zÀ-ú_][A-Za-zÀ-ú_0-9]*", resto):
            assert ident.upper() in nomes or ident.upper() in {"TRUE", "FALSE"}, (onde, ident, f)


def test_celulas_referenciadas_dentro_da_planilha(wb):
    """Fórmulas do Fluxo/Dashboard apontam para linhas que existem no Fluxo."""
    fluxo = wb["Fluxo_de_Caixa"]
    for ws in (wb["Dashboard"],):
        for linha in ws.iter_rows():
            for c in linha:
                if isinstance(c.value, str) and "Fluxo_de_Caixa!" in c.value:
                    for r in re.findall(r"Fluxo_de_Caixa!\$[A-Z]+\$(\d+)", c.value):
                        assert 1 <= int(r) <= fluxo.max_row, (c.coordinate, r)
