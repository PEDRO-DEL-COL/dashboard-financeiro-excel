"""Monta a planilha e expõe a CLI: python -m gerador_planilha."""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Iterable, Mapping

from openpyxl import Workbook

from gerador_planilha import dados_demo
from gerador_planilha.abas import config as aba_config
from gerador_planilha.abas import contas as aba_contas
from gerador_planilha.abas import dashboard as aba_dash
from gerador_planilha.abas import fluxo as aba_fluxo
from gerador_planilha.abas import instrucoes as aba_instr
from gerador_planilha.abas import lancamentos as aba_lanc
from gerador_planilha.modelo import ABA_DASH, ABA_INSTRUCOES, MESES, RAIZ, Configuracao, Layout, carregar_config

DATA_FIXA = datetime(2026, 1, 1)


ABAS_PROTEGIDAS = ["Instruções", "Config", "Contas_a_Pagar_Receber", "Fluxo_de_Caixa", "Dashboard"]
ORDEM = ["Instruções", "Config", "Lançamentos", "Contas_a_Pagar_Receber", "Fluxo_de_Caixa", "Dashboard"]


def montar(cfg: Configuracao, lancamentos: Iterable[Mapping] = (), mes_ref: date | None = None,
           saldo_inicial: float = 0.0, aba_ativa: str = ABA_INSTRUCOES) -> Workbook:
    """Cria o Workbook completo (sem salvar)."""
    lay = Layout(cfg)
    mes_ref = mes_ref or date(date.today().year, date.today().month, 1)
    wb = Workbook()
    wb.remove(wb.active)
    aba_config.criar(wb, lay, mes_ref, saldo_inicial)
    aba_lanc.criar(wb, lay, lancamentos)
    aba_contas.criar(wb, cfg.cor_principal)
    aba_fluxo.criar(wb, lay)
    aba_dash.criar(wb, lay, MESES[mes_ref.month - 1])
    aba_instr.criar(wb, cfg.cor_principal)
    wb._sheets.sort(key=lambda w: ORDEM.index(w.title))
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == aba_ativa
        if ws.title in ABAS_PROTEGIDAS:
            ws.protection.sheet = True          # sem senha (documentado no README)
            ws.protection.formatColumns = False  # permite ajustar a largura das colunas
            ws.protection.formatRows = False
    wb.active = wb.worksheets.index(wb[aba_ativa])
    wb.calculation.fullCalcOnLoad = True   # o Excel calcula tudo ao abrir
    wb.properties.creator = cfg.empresa
    wb.properties.lastModifiedBy = cfg.empresa
    wb.properties.title = f"Controle financeiro - {cfg.empresa}"
    wb.properties.created = DATA_FIXA
    wb.properties.modified = DATA_FIXA
    return wb


def salvar(wb: Workbook, caminho: Path) -> Path:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho)
    _fixar_zip(caminho)
    return caminho


def _fixar_zip(caminho: Path) -> None:
    """Regrava o .xlsx com data fixa nas entradas do zip (arquivo idêntico a cada geração)."""
    with zipfile.ZipFile(caminho) as z:
        itens = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(caminho, "w", zipfile.ZIP_DEFLATED) as z:
        for nome, dados in itens:
            if nome == "docProps/core.xml":
                dados = re.sub(rb"(<dcterms:modified[^>]*>)[^<]*", rb"\g<1>2026-01-01T00:00:00Z", dados)
            info = zipfile.ZipInfo(nome, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, dados)


def gerar_tudo(cfg: Configuracao, saida: Path, hoje: date) -> list[Path]:
    """Gera DEMO (com dados), MODELO (vazia) e o gabarito da DEMO em `saida`."""
    lancs = dados_demo.gerar(hoje)
    mes = dados_demo.mes_padrao(hoje)
    demo = montar(cfg, lancs, mes, cfg.saldo_inicial, aba_ativa=ABA_DASH)
    modelo = montar(cfg, [], date(hoje.year, hoje.month, 1), 0.0)
    arquivos = [salvar(demo, saida / "Controle_Financeiro_DEMO.xlsx"),
                salvar(modelo, saida / "Controle_Financeiro_MODELO.xlsx")]
    gab = dados_demo.gabarito(lancs, cfg.saldo_inicial, hoje.year, hoje)
    caminho = saida / "Controle_Financeiro_DEMO.gabarito.json"
    caminho.write_text(json.dumps(gab, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return arquivos + [caminho]


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="gerador_planilha",
                                 description="Gera a planilha de controle financeiro (DEMO e MODELO).")
    ap.add_argument("--config", "-c", default=None, help="YAML do negócio (padrão: config/studio.yaml)")
    ap.add_argument("--saida", "-s", default=str(RAIZ / "exemplos"), help="Pasta de saída (padrão: exemplos/)")
    ap.add_argument("--hoje", default=None,
                    help="Data de referência da DEMO (AAAA-MM-DD). Padrão: hoje. Fixe para gerar sempre igual.")
    args = ap.parse_args(argv)
    cfg = carregar_config(args.config)
    hoje = date.fromisoformat(args.hoje) if args.hoje else date.today()
    for arquivo in gerar_tudo(cfg, Path(args.saida), hoje):
        print(f"Gerado: {arquivo}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
