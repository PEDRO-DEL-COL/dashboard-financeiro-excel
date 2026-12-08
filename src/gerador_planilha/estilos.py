"""Cores, fontes e formatos numéricos da planilha (1 cor principal + cinzas)."""
from __future__ import annotations

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

COR_PRINCIPAL = "1F6F6B"
CINZA_ESCURO = "404040"
CINZA_MEDIO = "7F7F7F"
CINZA_CLARO = "F2F2F2"
CINZA_BORDA = "D9D9D9"
BRANCO = "FFFFFF"
ENTRADA = "FFFBE6"        # fundo das células de entrada (amarelo bem claro)
VERMELHO_CLARO = "F8CBAD"
AMARELO_CLARO = "FFE699"
LARANJA_CLARO = "FCE4D6"

# Formatos (o Excel em PT-BR troca separadores e a ordem sozinho ao exibir)
FMT_MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
FMT_MOEDA_GRANDE = '"R$" #,##0;[Red]-"R$" #,##0'
FMT_DATA = "dd/mm/yyyy"
FMT_MES_ANO = "mmm/yyyy"
FMT_DIA_MES = "dd/mm"

FONTE = "Calibri"


def fonte(tamanho: int = 11, negrito: bool = False, cor: str = CINZA_ESCURO, italico: bool = False) -> Font:
    return Font(name=FONTE, size=tamanho, bold=negrito, color=cor, italic=italico)


def preenchimento(cor: str) -> PatternFill:
    return PatternFill(start_color=cor, end_color=cor, fill_type="solid")


FINA = Side(style="thin", color=CINZA_BORDA)
BORDA_FINA = Border(left=FINA, right=FINA, top=FINA, bottom=FINA)
BORDA_BAIXO = Border(bottom=Side(style="thin", color=CINZA_BORDA))
BORDA_TOPO = Border(top=Side(style="thin", color=CINZA_MEDIO))

CENTRO = Alignment(horizontal="center", vertical="center", wrap_text=True)
ESQUERDA = Alignment(horizontal="left", vertical="center", wrap_text=False)
ESQUERDA_QUEBRA = Alignment(horizontal="left", vertical="top", wrap_text=True)
DIREITA = Alignment(horizontal="right", vertical="center")


def estilo_titulo(celula, cor: str = COR_PRINCIPAL) -> None:
    celula.font = fonte(16, True, cor)
    celula.alignment = ESQUERDA


def estilo_cabecalho(celula, cor: str = COR_PRINCIPAL) -> None:
    celula.font = fonte(11, True, BRANCO)
    celula.fill = preenchimento(cor)
    celula.alignment = CENTRO


def estilo_entrada(celula) -> None:
    """Célula que o usuário preenche (desbloqueada na proteção)."""
    celula.fill = preenchimento(ENTRADA)
    celula.border = BORDA_FINA
