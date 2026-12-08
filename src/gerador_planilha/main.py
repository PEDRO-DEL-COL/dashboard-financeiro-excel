"""Monta a planilha e expõe a CLI: python -m gerador_planilha."""
from __future__ import annotations

import argparse
import re
import sys
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Iterable, Mapping

from openpyxl import Workbook

from gerador_planilha.abas import config as aba_config
from gerador_planilha.abas import lancamentos as aba_lanc
from gerador_planilha.modelo import RAIZ, Configuracao, Layout, carregar_config

DATA_FIXA = datetime(2026, 1, 1)


def montar(cfg: Configuracao, lancamentos: Iterable[Mapping] = (), mes_ref: date | None = None,
           saldo_inicial: float = 0.0) -> Workbook:
    """Cria o Workbook completo (sem salvar)."""
    lay = Layout(cfg)
    mes_ref = mes_ref or date(date.today().year, date.today().month, 1)
    wb = Workbook()
    wb.remove(wb.active)
    aba_config.criar(wb, lay, mes_ref, saldo_inicial)
    aba_lanc.criar(wb, lay, lancamentos)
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


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="gerador_planilha",
                                 description="Gera a planilha de controle financeiro (DEMO e MODELO).")
    ap.add_argument("--config", "-c", default=None, help="YAML do negócio (padrão: config/studio.yaml)")
    ap.add_argument("--saida", "-s", default=str(RAIZ / "exemplos"), help="Pasta de saída (padrão: exemplos/)")
    args = ap.parse_args(argv)
    cfg = carregar_config(args.config)
    wb = montar(cfg)
    destino = salvar(wb, Path(args.saida) / "Controle_Financeiro_MODELO.xlsx")
    print(f"Gerado: {destino}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
