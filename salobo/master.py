"""Leitura da planilha MASTER. Os cálculos são refeitos em regras.py, não lidos do cache do Excel."""
import warnings

import openpyxl

from . import ErroControle
from .util import data, txt

ABAS = ("PARAM", "CADASTRO", "CONVOCACAO", "PROGRAMACAO", "RELATORIOS", "DESPESAS", "BM_CONTROLE")


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def carregar(caminho):
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(caminho, data_only=True)
    except FileNotFoundError:
        raise ErroControle(f"Planilha MASTER não encontrada: {caminho}")
    except PermissionError:
        raise ErroControle("A MASTER está bloqueada. Feche a planilha no Excel e tente de novo.")
    falta = [a for a in ABAS if a not in wb.sheetnames]
    if falta:
        raise ErroControle("A MASTER não tem as abas: " + ", ".join(falta))

    def linhas(aba, n):
        for r in wb[aba].iter_rows(min_row=7, max_col=n):
            yield r[0].row, [c.value for c in r]

    p = wb["PARAM"]
    m = {"param": {"diaria": _num(p["B7"].value), "prazo_h": _num(p["B8"].value) or 24,
                   "inicio_bm": data(p["B9"].value), "prazo_postar": int(_num(p["B10"].value) or 5)}}
    if not m["param"]["diaria"] or not m["param"]["inicio_bm"]:
        raise ErroControle("Preencha o valor da diária e o início do BM 01 na aba PARAM da MASTER.")
    m["tipos_despesa"] = [txt(p.cell(r, 8).value) for r in range(7, 21) if txt(p.cell(r, 8).value)]

    m["inspetores"], m["fornecedores"], m["pacotes"] = [], {}, {}
    for _, r in linhas("CADASTRO", 16):
        if txt(r[1]):
            m["inspetores"].append(txt(r[1]))
        if txt(r[6]):
            m["fornecedores"][txt(r[6])] = {"cidade": txt(r[7])}
        if txt(r[12]):
            m["pacotes"][txt(r[12])] = {"desc": txt(r[13]), "forn": txt(r[14])}

    m["convocacoes"] = {}
    for i, r in linhas("CONVOCACAO", 20):
        if txt(r[0]):
            m["convocacoes"][txt(r[0])] = {"linha": i, "sol": txt(r[1]), "recebido": data(r[2]), "visita": data(r[5]),
                                           "forn": txt(r[6]), "pacote": txt(r[7]), "inspetor": txt(r[12]),
                                           "status": txt(r[15])}
    m["diarias"] = []
    for i, r in linhas("PROGRAMACAO", 20):
        d = data(r[1])
        if d:
            t = txt(r[2])
            m["diarias"].append({"id": i - 6, "linha": i, "data": d, "ticket": t,
                                 "forn": m["convocacoes"].get(t, {}).get("forn", ""), "pacote": txt(r[4]),
                                 "inspetor": txt(r[5]), "tipo": txt(r[6]), "status": txt(r[7]),
                                 "previsto": _num(r[10]), "relatorio": txt(r[12]), "obs": txt(r[19])})
    m["relatorios"] = {}
    for i, r in linhas("RELATORIOS", 17):
        if txt(r[0]):
            m["relatorios"][txt(r[0])] = {"linha": i, "num": txt(r[0]), "rev": int(_num(r[1]) or 0), "ticket": txt(r[2]),
                                          "inspetor": txt(r[4]), "fim": data(r[6]), "recebido_em": data(r[7]),
                                          "recebido": txt(r[8]).upper() == "SIM", "envio": data(r[9]),
                                          "status": txt(r[13]), "pasta": txt(r[15]), "obs": txt(r[16])}
    m["despesas"] = []
    for i, r in linhas("DESPESAS", 11):
        if data(r[2]) and txt(r[1]) != "T-EXEMPLO":
            m["despesas"].append({"linha": i, "ticket": txt(r[1]), "data": data(r[2]), "inspetor": txt(r[3]),
                                  "tipo": txt(r[4]), "desc": txt(r[5]), "valor": _num(r[6]) or 0.0,
                                  "comprovante": txt(r[7]).upper() == "SIM"})
    m["livre"] = {a: next((i for i, r in linhas(a, 4) if not txt(r[c]) and not txt(r[2])), None)
                  for a, c in (("RELATORIOS", 0), ("DESPESAS", 1), ("PROGRAMACAO", 1))}
    m["livre"]["CADASTRO"] = next((i for i, r in linhas("CADASTRO", 2) if not txt(r[1])), None)
    m["bms"] = {int(r[0]): {"linha": i, "postado": data(r[11]), "protocolo": txt(r[12]), "aprovado": data(r[14]),
                            "nf": txt(r[17]), "pago": data(r[19])}
                for i, r in linhas("BM_CONTROLE", 23) if _num(r[0])}
    wb.close()
    return m


def carregar_areas(caminho):
    """{'0000': 'DESCRIÇÃO', ...}; vazio se o catálogo não estiver na pasta."""
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    except (FileNotFoundError, OSError):
        return {}
    out = {}
    if "Base_TD" in wb.sheetnames:
        for r in wb["Base_TD"].iter_rows(min_row=2, max_col=6, values_only=True):
            if r[0]:
                out[txt(r[0]).zfill(4)] = txt(r[5])
                out.setdefault(txt(r[1]).zfill(4), txt(r[2]).split("-", 1)[-1].strip())
    wb.close()
    return out
