"""Gera os painéis HTML a partir do estado analisado."""
import datetime as dt
import json
from pathlib import Path

from .util import curto, norm

AQUI = Path(__file__).parent


def _json(o):
    def f(x):
        if isinstance(x, (dt.date, dt.datetime)):
            return x.strftime("%Y-%m-%d")
        raise TypeError(type(x))
    return json.dumps(o, default=f, ensure_ascii=False).replace("</", "<\\/").replace("\u2028", " ").replace("\u2029", " ")


def coordenacao(A, entrada, token=""):
    h = (AQUI / "painel.html").read_text(encoding="utf8")
    return h.replace("/*DADOS*/null", _json({"A": A, "entrada": entrada, "token": token,
                                            "gerado": dt.datetime.now().strftime("%d/%m/%Y %H:%M")}), 1)


def _cidade(s):
    return norm(s).replace(" / ", "/")


def equipe(modelo, A, m):
    """Atualiza os dados do painel de atendimento já usado pela equipe (sem valores), preservando o visual."""
    h = Path(modelo).read_text(encoding="utf8")
    i = h.index("const DATA=") + len("const DATA=")
    D, n = json.JSONDecoder().raw_decode(h[i:])
    S = {"Executado": "Executado", "Cancelado": "Cancelado", "Remarcado": "Remarcado"}
    hoje, nome = A["hoje"], lambda x: norm(curto(x)).title()
    D["asof"], D["inicio_contrato"] = hoje, m["param"]["inicio_bm"]
    D["bm"]["referencia"] = {"numero": 1, "inicio": m["param"]["inicio_bm"]}
    num = lambda r: r["ri"] if r["ri"] and not r["adequar"] else r["rd"]
    rel = {k: r for r in A["relatorios"] for k in r["ids"]}
    D["visitas"] = [{"d": x["data"], "f": x["forn"], "p": x["pacote"], "i": nome(x["inspetor"]),
                     "s": S.get(x["status"]) or ("Em confirmação" if x["data"] < hoje else "Programado"),
                     "c": _cidade(m["fornecedores"].get(x["forn"], {}).get("cidade", "")),
                     "r": num(rel[x["id"]]) if x["id"] in rel and rel[x["id"]]["recebido"] else ""} for x in A["linhas"]]
    D["relatorios"] = []
    for r in A["relatorios"]:
        if r["status"] != "Executado":
            continue
        rev = r["rev"] or 0
        com = r["comentado"] or (r["recebido"] and rev > 0)
        sit = ("Em elaboração" if not r["recebido"] else "Aprovado" if r["situacao_cliente"] == "Aprovado" else
               f"Reemitido (REV {rev}) após comentário" if com and rev else "Comentado pela Vale" if com else f"Emitido (REV {rev})")
        D["relatorios"].append({"n": num(r) if r["recebido"] else "", "f": r["forn"], "i": nome(r["inspetor"]), "datas": r["datas"],
                                "rev": rev if r["recebido"] else None, "com": com, "sit": sit, "env": r["envio"] or "", "apr": "", "rec": r["recebido_em"] or ""})
    D["solicitacoes"] = [{"n": c["sol"], "rec": c["recebido"] or "", "d": c["visita"] or "", "f": c["forn"], "p": c["pacote"], "s": c["status"]}
                         for c in m["convocacoes"].values()]
    if D.get("interno") is not None:
        ex = [r for r in A["relatorios"] if r["status"] == "Executado"]
        dias = lambda r: (hoje - r["datas"][-1]).days
        T = A["textos"]
        D["interno"] = {
            "pendentes": [{"d": r["datas"][-1], "f": r["forn"], "i": nome(r["inspetor"]), "dias": dias(r), "atraso": dias(r) - 1} for r in ex if not r["recebido"]],
            "prazos": [{"n": num(r), "f": r["forn"], "i": nome(r["inspetor"]), "v": r["datas"][-1], "e": r["envio"], "dias": r["dias_envio"]} for r in ex if r["envio"]],
            "lacunas": [{"cat": "Agenda" if p["cod"] in ("STATUS", "SEM_INSPETOR", "SEM_TICKET") else "Pastas/relatórios",
                         "t": f"{p['forn']} {p['data']:%d/%m}: {T[p['cod']]['t']}"} for p in A["pendencias"]
                        if p["cod"] in ("STATUS", "SEM_INSPETOR", "SEM_TICKET", "TICKET_DIF", "ADEQUAR")]}
    faltam = {v["c"] for v in D["visitas"] if v["c"]} - set(D["cidades"])
    return h[:i] + _json(D) + h[i + n:], sorted(faltam)
