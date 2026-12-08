"""Atalho: gera as planilhas DEMO e MODELO (com os lançamentos fictícios) em exemplos/.

Uso:  python scripts/gerar_dados.py [--hoje AAAA-MM-DD]
Equivale a: python -m gerador_planilha
"""
import sys

from gerador_planilha.main import main

if __name__ == "__main__":
    sys.exit(main())
