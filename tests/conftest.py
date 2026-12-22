import datetime as dt
import sys
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from salobo import controle_ri  # noqa: E402
from salobo.acoes import Controle  # noqa: E402

D = dt.datetime
T1, T2 = "T-202611130001", "T-202611140002"
HOJE = dt.date(2026, 12, 22)


def fazer_master(p):
    wb = openpyxl.Workbook()
    wb.active.title = "PARAM"
    s = wb["PARAM"]
    s["B7"], s["B8"], s["B9"], s["B10"], s["H7"], s["H8"] = 100, 24, D(2026, 11, 11), 5, "Combustível", "Pedágio"
    for a in ("CADASTRO", "CONVOCACAO", "PROGRAMACAO", "RELATORIOS", "DESPESAS", "BM_CONTROLE"):
        wb.create_sheet(a)

    def poe(a, r, **k):
        for c, v in k.items():
            wb[a][f"{c}{r}"] = v
    poe("CADASTRO", 7, B="Ana Maria Souza", G="ACME", H="Itu / SP", M="PF-9006", N="BOMBAS", O="ACME")
    poe("CADASTRO", 8, B="Bruno Costa Lima", G="ZETA", H="Lins / SP", M="PF-9001", N="CORREIAS", O="ZETA")
    poe("CONVOCACAO", 7, A=T1, C=D(2026, 11, 12), G="ACME", H="PF-9006", M="Ana Maria Souza", P="Em execução")
    poe("CONVOCACAO", 8, A=T2, C=D(2026, 11, 13), G="ZETA", H="PF-9001", M="Bruno Costa Lima", P="Em execução")
    A, B = "Ana Maria Souza", "Bruno Costa Lima"
    L = [(D(2026, 11, 13), T1, "PF-9006", A, "Executado", "RD-" + T1 + "-001"), (D(2026, 12, 1), T1, "PF-9006", A, "Executado", None),
         (D(2026, 12, 2), T1, "PF-9006", A, "Executado", None), (D(2026, 12, 14), T2, "PF-9001", B, "Agendado", None),
         (D(2026, 12, 29), T2, "PF-9001", B, "Agendado", None), (D(2027, 2, 5), T2, "PF-9001", B, "Agendado", None),
         (D(2026, 12, 15), T2, "PF-9001", B, "Cancelado", None)]
    for i in range(7, 40):
        wb["RELATORIOS"][f"L{i}"] = f'=IF(A{i}="","",PARAM!$B$8)'
        wb["DESPESAS"][f"I{i}"] = f'=IF(C{i}="","",1)'
        wb["PROGRAMACAO"][f"J{i}"] = f'=IF(H{i}="Executado",PARAM!$B$7,0)'
    for i, (d, t, p_, n, st, r) in enumerate(L, 7):
        poe("PROGRAMACAO", i, B=d, C=t, E=p_, F=n, G="Diária + Deslocamento", H=st, M=r)
    poe("RELATORIOS", 7, A="RD-" + T1 + "-001", B=1, C=T1, E=A, F="13/11", G=D(2026, 11, 13), I="SIM", J=D(2026, 11, 20), N="Comentado")
    poe("DESPESAS", 7, B="T-EXEMPLO", C=D(2026, 1, 1), G=100, H="SIM")
    for i in range(7, 20):
        poe("CADASTRO", i, A=i - 6)
    for n in range(1, 5):
        poe("BM_CONTROLE", 6 + n, A=n)
    wb.save(p)


@pytest.fixture
def ctl(tmp_path):
    fazer_master(tmp_path / "m.xlsx")
    controle_ri.criar(tmp_path / "ri.xlsx", [("9006", "RI-9928SA-Q-00002", "Bombas", "CPF"), ("9006", "RI-9928SA-Q-00006", "Bombas", "CPF"),
                                             ("9001", "RI-9900SA-Q-00012", "Correias", "Geral")], "T", "S")
    return Controle(tmp_path, {"master": "m.xlsx", "controle_ri": "ri.xlsx", "areas": "nao.xlsx",
                               "cobranca": {"titulo": "Jan", "bms": [1, 2, 3], "corte": dt.date(2027, 1, 31)}}, HOJE)


def pdf(caminho, *linhas):
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(caminho))
    for i, l in enumerate(linhas):
        c.drawString(40, 800 - 18 * i, l)
    c.save()
