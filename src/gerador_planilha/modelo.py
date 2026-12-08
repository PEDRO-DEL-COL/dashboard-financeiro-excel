"""Configuração do negócio (YAML) e posições fixas das abas (Layout).

O Layout concentra os números de linha/coluna para que as abas
(Fluxo, Dashboard, Contas) apontem para os mesmos lugares.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import yaml
from openpyxl.utils import get_column_letter

RAIZ = Path(__file__).resolve().parents[2]
CONFIG_PADRAO = RAIZ / "config" / "studio.yaml"

NOME_TABELA = "tbLanc"
ABA_INSTRUCOES = "Instruções"
ABA_CONFIG = "Config"
ABA_LANC = "Lançamentos"
ABA_CONTAS = "Contas_a_Pagar_Receber"
ABA_FLUXO = "Fluxo_de_Caixa"
ABA_DASH = "Dashboard"

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
         "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
MESES_ABREV = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]

# Colunas da tabela tbLanc (ordem = colunas A..L)
COLUNAS = [
    "Data competência", "Vencimento", "Descrição", "Tipo", "Categoria", "Conta",
    "Valor", "Status", "Data pagamento", "Valor com sinal", "Situação", "Chave de ordem",
]
LANC_LINHA_CAB = 4        # linha do cabeçalho da tabela
LANC_LINHA_INI = 5        # primeira linha de dados
LANC_LINHA_FIM_VALID = 2004   # validações e formatação condicional vão até aqui

CATEGORIAS_FOLGA = 3      # linhas livres para o usuário criar categorias novas
CONTAS_LISTA = 100        # linhas da lista de pendentes


@dataclass
class Configuracao:
    empresa: str = "Studio Bem Estar"
    cor_principal: str = "1F6F6B"
    saldo_inicial: float = 15000.0
    categorias_receita: list[str] = field(default_factory=list)
    categorias_despesa: list[str] = field(default_factory=list)
    contas: list[str] = field(default_factory=list)


def carregar_config(caminho: Path | str | None = None) -> Configuracao:
    caminho = Path(caminho) if caminho else CONFIG_PADRAO
    with open(caminho, encoding="utf-8") as f:
        d = yaml.safe_load(f) or {}
    cfg = Configuracao(
        empresa=str(d.get("empresa", "Minha Empresa")),
        cor_principal=str(d.get("cor_principal", "1F6F6B")).lstrip("#").upper(),
        saldo_inicial=float(d.get("saldo_inicial", 0)),
        categorias_receita=[str(x) for x in d.get("categorias_receita", [])],
        categorias_despesa=[str(x) for x in d.get("categorias_despesa", [])],
        contas=[str(x) for x in d.get("contas", [])],
    )
    if not cfg.categorias_receita or not cfg.categorias_despesa or not cfg.contas:
        raise ValueError("O YAML precisa de categorias_receita, categorias_despesa e contas.")
    return cfg


@dataclass
class Layout:
    """Posições na aba Config e Fluxo_de_Caixa, derivadas da configuração."""

    cfg: Configuracao

    # ---- Config ----
    cfg_linha_listas = 9                       # primeira linha das listas
    col_tipos = "A"
    col_cat_rec = "C"
    col_cat_desp = "E"
    col_contas = "G"
    col_status = "I"
    col_meses = "K"

    @property
    def cap_rec(self) -> int:
        return len(self.cfg.categorias_receita) + CATEGORIAS_FOLGA

    @property
    def cap_desp(self) -> int:
        return len(self.cfg.categorias_despesa) + CATEGORIAS_FOLGA

    @property
    def cap_contas(self) -> int:
        return len(self.cfg.contas) + CATEGORIAS_FOLGA

    def cfg_faixa(self, coluna: str, quantidade: int) -> str:
        ini = self.cfg_linha_listas
        return f"{ABA_CONFIG}!${coluna}${ini}:${coluna}${ini + quantidade - 1}"

    # ---- Fluxo_de_Caixa ----
    f_linha_inicio = 3          # datas do primeiro dia de cada mês (B3:M3)
    f_linha_cab = 4             # Jan..Dez
    f_col_ini = 2               # B
    f_col_fim = 13              # M
    f_col_total = 14            # N

    @property
    def f_rec_cab(self) -> int:
        return 6

    @property
    def f_rec_ini(self) -> int:
        return 7

    @property
    def f_rec_outras(self) -> int:
        return self.f_rec_ini + self.cap_rec

    @property
    def f_rec_total(self) -> int:
        return self.f_rec_outras + 1

    @property
    def f_desp_cab(self) -> int:
        return self.f_rec_total + 1

    @property
    def f_desp_ini(self) -> int:
        return self.f_desp_cab + 1

    @property
    def f_desp_outras(self) -> int:
        return self.f_desp_ini + self.cap_desp

    @property
    def f_desp_total(self) -> int:
        return self.f_desp_outras + 1

    @property
    def f_resultado(self) -> int:
        return self.f_desp_total + 1

    @property
    def f_saldo(self) -> int:
        return self.f_resultado + 1

    @property
    def f_prev_cab(self) -> int:
        return self.f_saldo + 2

    @property
    def f_prev_rec(self) -> int:
        return self.f_prev_cab + 1

    @property
    def f_prev_desp(self) -> int:
        return self.f_prev_rec + 1

    @property
    def f_prev_resultado(self) -> int:
        return self.f_prev_desp + 1

    @property
    def f_prev_saldo(self) -> int:
        return self.f_prev_resultado + 1


def letra(coluna: int) -> str:
    return get_column_letter(coluna)
