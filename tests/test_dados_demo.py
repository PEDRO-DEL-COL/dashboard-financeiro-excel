from __future__ import annotations

import json
from datetime import date, timedelta

from gerador_planilha import dados_demo
from gerador_planilha.modelo import carregar_config

HOJE = date(2026, 12, 8)


def test_volume_e_determinismo():
    a = dados_demo.gerar(HOJE)
    assert a == dados_demo.gerar(HOJE)
    assert 110 <= len(a) <= 135
    assert {m.month for m in (r["Data competência"] for r in a)} == {7, 8, 9, 10, 11, 12}


def test_categorias_e_regras():
    cfg = carregar_config()
    for r in dados_demo.gerar(HOJE):
        cats = cfg.categorias_receita if r["Tipo"] == "Receita" else cfg.categorias_despesa
        assert r["Categoria"] in cats and r["Conta"] in cfg.contas
        assert r["Valor"] > 0
        if r["Status"] == "Pago":
            assert r["Data pagamento"] is not None and r["Data pagamento"] <= HOJE
        else:
            assert r["Data pagamento"] is None


def test_tem_atrasados_e_a_vencer():
    pend = [r for r in dados_demo.gerar(HOJE) if r["Status"] == "Pendente"]
    assert any(r["Vencimento"] < HOJE for r in pend)
    assert any(HOJE <= r["Vencimento"] <= HOJE + timedelta(days=7) for r in pend)
    assert any(r["Tipo"] == "Receita" for r in pend) and any(r["Tipo"] == "Despesa" for r in pend)


def test_gabarito_coerente():
    lancs = dados_demo.gerar(HOJE)
    g = dados_demo.gabarito(lancs, 15000.0, 2026, HOJE)
    for m, v in g["meses"].items():
        assert abs(sum(v["despesas_por_categoria"].values()) - v["despesas"]) < 0.01
        assert abs(v["resultado"] - (v["receitas"] - v["despesas"])) < 0.01
    assert abs(g["meses"][12]["saldo_acumulado"] - g["saldo_atual"]) < 0.01
    pagos = sum(r["Valor"] for r in lancs if r["Tipo"] == "Receita" and r["Status"] == "Pago")
    assert abs(sum(v["receitas"] for v in g["meses"].values()) - pagos) < 0.01


def test_gabarito_gerado_no_arquivo(saida):
    g = json.loads((saida / "Controle_Financeiro_DEMO.gabarito.json").read_text(encoding="utf-8"))
    assert g["hoje"] == "2026-12-08" and set(g["meses"]) == {str(i) for i in range(1, 13)}


def test_meses_curtos():
    assert dados_demo.meses_demo(date(2026, 3, 10)) == [1, 2, 3]
    assert len(dados_demo.gerar(date(2026, 3, 10))) > 40
