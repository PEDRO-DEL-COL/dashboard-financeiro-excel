from __future__ import annotations

from datetime import date

import pytest

from gerador_planilha.main import gerar_tudo
from gerador_planilha.modelo import carregar_config

HOJE = date(2026, 12, 8)


@pytest.fixture(scope="session")
def cfg():
    return carregar_config()


@pytest.fixture(scope="session")
def saida(cfg, tmp_path_factory):
    pasta = tmp_path_factory.mktemp("saida")
    gerar_tudo(cfg, pasta, HOJE)
    return pasta
