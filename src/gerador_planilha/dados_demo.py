"""Lançamentos fictícios do Studio Bem Estar (~120 linhas, 6 meses). Determinístico (Faker pt_BR, seed 42)."""
from __future__ import annotations

import calendar
import random
from datetime import date, timedelta

from faker import Faker

SEED = 42

# (descrição, nº de alunos, mensalidade)
PLANOS = [("Plano 2x por semana", 22, 230.00), ("Plano 3x por semana", 12, 310.00), ("Plano livre", 8, 370.00)]


def meses_demo(hoje: date) -> list[int]:
    """Os 6 meses que terminam no mês de `hoje` (limitados ao mesmo ano)."""
    return list(range(max(1, hoje.month - 5), hoje.month + 1))


def mes_padrao(hoje: date) -> date:
    """Mês exibido ao abrir o Dashboard: o mês anterior (completo), ou o atual em janeiro."""
    return date(hoje.year, hoje.month - 1 if hoje.month > 1 else 1, 1)


def _dia(ano: int, mes: int, dia: int) -> date:
    return date(ano, mes, min(dia, calendar.monthrange(ano, mes)[1]))


def gerar(hoje: date, seed: int = SEED) -> list[dict]:
    """Devolve a lista de lançamentos (chaves = colunas de tbLanc, só as de entrada)."""
    rnd = random.Random(seed)
    fake = Faker("pt_BR")
    Faker.seed(seed)
    ano = hoje.year
    lancs: list[dict] = []

    def add(competencia: date, venc: date, desc: str, tipo: str, cat: str, conta: str, valor: float,
            forcar_pendente: bool = False, offset_pg: tuple[int, int] = (0, 2)) -> None:
        valor = round(valor, 2)
        if forcar_pendente or venc > hoje:
            status, pg = "Pendente", None
        else:
            status = "Pago"
            pg = min(hoje, venc + timedelta(days=rnd.randint(*offset_pg)))
        lancs.append({
            "Data competência": competencia, "Vencimento": venc, "Descrição": desc, "Tipo": tipo,
            "Categoria": cat, "Conta": conta, "Valor": valor, "Status": status, "Data pagamento": pg,
        })

    meses = meses_demo(hoje)
    anterior = hoje.month - 1
    for m in meses:
        c = date(ano, m, 1)
        # --- Receitas ---
        for nome, alunos, preco in PLANOS:
            n = alunos + rnd.choice([-1, 0, 0, 1])
            add(c, _dia(ano, m, 5), f"Mensalidades - {nome} ({n} alunos)", "Receita", "Mensalidades",
                rnd.choice(["Conta corrente", "Cartão"]), n * preco)
        for semana, dia in ((1, 7), (2, 14), (3, 21), (4, 28)):
            add(c, _dia(ano, m, dia), f"Aulas avulsas - semana {semana}", "Receita", "Aulas avulsas",
                "Caixa", rnd.randint(180, 380))
        for dia in (12, 26):
            add(c, _dia(ano, m, dia), "Venda de produtos (faixas, meias e acessórios)", "Receita",
                "Venda de produtos", "Caixa", rnd.randint(220, 450))
        add(c, _dia(ano, m, 28), "Taxa da maquininha de cartão", "Despesa", "Outros", "Conta corrente",
            rnd.uniform(140, 260), offset_pg=(0, 0))
        # --- Despesas fixas ---
        add(c, _dia(ano, m, 5), "Aluguel do estúdio", "Despesa", "Aluguel", "Conta corrente", 3800,
            offset_pg=(-1, 0))
        add(c, _dia(ano, m, 5), "Salários - instrutoras", "Despesa", "Salários", "Conta corrente", 4500,
            offset_pg=(-1, 0))
        add(c, _dia(ano, m, 5), "Salários - recepção", "Despesa", "Salários", "Conta corrente", 1800,
            offset_pg=(-1, 0))
        add(c, _dia(ano, m, 15), "Conta de energia", "Despesa", "Energia", "Conta corrente",
            rnd.uniform(680, 920), offset_pg=(-2, 0))
        add(c, _dia(ano, m, 18), "Conta de água", "Despesa", "Água", "Conta corrente",
            rnd.uniform(170, 260), offset_pg=(-2, 0))
        add(c, _dia(ano, m, 10), "Internet e telefone", "Despesa", "Internet", "Cartão", 199.90,
            offset_pg=(-1, 0))
        add(c, _dia(ano, m, 12), "Anúncios em redes sociais", "Despesa", "Marketing", "Cartão",
            rnd.randint(500, 1100), offset_pg=(-2, 0))
        add(c, _dia(ano, m, 20), "Impostos (guia do Simples Nacional)", "Despesa", "Impostos",
            "Conta corrente", rnd.uniform(650, 900), offset_pg=(-2, 0))
        # --- Despesas variáveis (nem todo mês) ---
        if m % 2 == 0 or m == anterior:
            add(c, _dia(ano, m, 22), f"Manutenção de aparelhos - {fake.company()}", "Despesa", "Manutenção",
                "Conta corrente", rnd.randint(250, 640),
                forcar_pendente=(m == anterior and anterior >= meses[0] and hoje.month > meses[0]))
        if m % 3 == 0:
            add(c, _dia(ano, m, 8), f"Material de limpeza - {fake.company()}", "Despesa", "Outros", "Caixa",
                rnd.randint(90, 220), offset_pg=(0, 0))
        if m % 2 == 1:
            add(c, _dia(ano, m, 27), "Lanche e café para alunos", "Despesa", "Outros", "Cartão",
                rnd.randint(80, 190), offset_pg=(0, 0))

    # --- Mensalidades individuais em atraso (pendentes de meses anteriores) ---
    for deslocamento, valor in ((2, 230.00), (1, 310.00)):
        m = hoje.month - deslocamento
        if m >= meses[0]:
            nome = fake.name()
            add(date(ano, m, 1), _dia(ano, m, 10), f"Mensalidade em atraso - {nome}", "Receita",
                "Mensalidades", "Conta corrente", valor, forcar_pendente=True)

    # --- Itens que vencem nos próximos dias (relativos a `hoje`, para o amarelo aparecer) ---
    add(hoje, hoje + timedelta(days=3), f"Colchonetes novos - {fake.company()}", "Despesa", "Outros",
        "Cartão", 480.00, forcar_pendente=True)
    add(hoje, hoje + timedelta(days=5), f"Venda de produtos - pedido de {fake.company()}", "Receita",
        "Venda de produtos", "Conta corrente", 620.00, forcar_pendente=True)
    add(hoje, hoje + timedelta(days=6), "Impulsionamento de posts (campanha de matrículas)", "Despesa",
        "Marketing", "Cartão", 350.00, forcar_pendente=True)

    lancs.sort(key=lambda r: (r["Data competência"], r["Vencimento"], r["Descrição"]))
    return lancs


def gabarito(lancs: list[dict], saldo_inicial: float, ano: int, hoje: date) -> dict:
    """Valores esperados da planilha, calculados em Python (para conferir no Excel e nos testes)."""
    meses = {}
    saldo = saldo_inicial
    saldo_prev = saldo_inicial
    for m in range(1, 13):
        def soma(tipo, status, campo, cat=None):
            return round(sum(
                r["Valor"] for r in lancs
                if r["Tipo"] == tipo and r["Status"] == status and r[campo] is not None
                and r[campo].year == ano and r[campo].month == m and (cat is None or r["Categoria"] == cat)), 2)
        rec = soma("Receita", "Pago", "Data pagamento")
        desp = soma("Despesa", "Pago", "Data pagamento")
        saldo = round(saldo + rec - desp, 2)
        rec_prev = round(rec + soma("Receita", "Pendente", "Vencimento"), 2)
        desp_prev = round(desp + soma("Despesa", "Pendente", "Vencimento"), 2)
        saldo_prev = round(saldo_prev + rec_prev - desp_prev, 2)
        cats = {}
        for r in lancs:
            if r["Tipo"] == "Despesa":
                cats.setdefault(r["Categoria"], soma("Despesa", "Pago", "Data pagamento", r["Categoria"]))
        meses[m] = {"receitas": rec, "despesas": desp, "resultado": round(rec - desp, 2), "saldo_acumulado": saldo,
                    "receitas_previstas": rec_prev, "despesas_previstas": desp_prev, "saldo_previsto": saldo_prev,
                    "despesas_por_categoria": cats}
    pend = [r for r in lancs if r["Status"] == "Pendente"]
    saldo_atual = round(saldo_inicial + sum(
        (r["Valor"] if r["Tipo"] == "Receita" else -r["Valor"]) for r in lancs
        if r["Status"] == "Pago" and r["Data pagamento"] is not None and r["Data pagamento"] <= hoje), 2)
    return {
        "hoje": hoje.isoformat(),
        "meses": meses,
        "saldo_atual": saldo_atual,
        "a_pagar_7_dias": round(sum(r["Valor"] for r in pend if r["Tipo"] == "Despesa"
                                    and hoje <= r["Vencimento"] <= hoje + timedelta(days=7)), 2),
        "em_atraso": round(sum(r["Valor"] for r in pend if r["Tipo"] == "Despesa" and r["Vencimento"] < hoje), 2),
        "total_a_pagar": round(sum(r["Valor"] for r in pend if r["Tipo"] == "Despesa"), 2),
        "total_a_receber": round(sum(r["Valor"] for r in pend if r["Tipo"] == "Receita"), 2),
    }
