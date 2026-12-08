# Contexto
Projeto de portfólio público. A especificação completa está em docs/SPEC.md: siga-a.
Plano por etapas na seção 9 da SPEC. O produto é a planilha .xlsx (funciona só com Excel);
o Python existe apenas para gerá-la de forma reproduzível.

# Regras
- Windows + PowerShell. Python 3.11+, ambiente em .venv.
- Só dados fictícios (gerados por src/gerador_planilha/dados_demo.py, Faker pt_BR, seed 42).
- Fórmulas no openpyxl sempre em inglês (SUMIFS, IF, TODAY...). Prefira SUMIFS/INDEX/MATCH; evite funções novas (_xlfn.).
- O openpyxl não calcula: sem LibreOffice/Excel os testes são estruturais (fórmulas, nomes, validações, proteção).
- Antes de considerar uma etapa pronta: rode `pytest` e `python -m gerador_planilha`.
- Mantenha o README atualizado quando mudar comandos ou estrutura.
- Commits pequenos, mensagens em português no padrão "tipo: descrição".
