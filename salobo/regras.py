"""Regras puras: relatórios de visita, bloqueios, saldo de RI, BM e cobrança. Não grava nada."""
import datetime as dt

from . import controle_ri as C
from .util import RE_RI, RE_TICKET, curto, norm, pacotes, periodo

# código: (texto, ação, bloqueia o BM?)
PENDENCIAS = {
    "STATUS": ("Data passou e a diária segue 'Agendado'", "Confirmar se foi executada, remarcada ou cancelada", True),
    "SEM_RELATORIO": ("Executada sem relatório recebido", "Cobrar o relatório do inspetor", True),
    "SEM_ENVIO": ("Recebido, sem envio ao cliente registrado", "Enviar ou registrar data e comprovante", True),
    "SEM_INSPETOR": ("Executada sem inspetor", "Informar o inspetor na MASTER", True),
    "SEM_TICKET": ("Executada sem ticket válido", "Emitir ou cadastrar o ticket na MASTER", True),
    "SEM_COMPROVANTE": ("Despesa sem comprovante", "Pedir o comprovante ao inspetor", True),
    "SEM_RI": ("Relatório sem número RI Vale", "Entregar um número RI ao inspetor", False),
    "ADEQUAR": ("Número RI entregue, falta receber o PDF adequado", "Cobrar a versão com o número RI", False),
    "REENVIAR": ("Versão nova recebida, falta enviar ao cliente", "Enviar a versão nova e guardar o comprovante", False),
    "TICKET_DIF": ("Número do relatório cita outro ticket", "Corrigir na adequação para RI", False),
    "FORA_PRAZO": ("Entregue ao cliente fora do prazo", "Só indicador: não se corrige depois", False),
    "SEM_DESPESA": ("Visita com deslocamento sem despesa lançada", "Confirmar se há reembolso a cobrar", False),
}


def bm_de(d, inicio):
    return (d.year - inicio.year) * 12 + d.month - inicio.month + (0 if d.day >= inicio.day else -1) + 1


def periodo_bm(n, inicio):
    def soma(k):
        m = inicio.month - 1 + k
        return dt.date(inicio.year + m // 12, m % 12 + 1, inicio.day)
    return soma(n - 1), soma(n) - dt.timedelta(days=1)


def _unidades(diarias):
    """Agrupa diárias em relatórios de visita: mesmo nº de relatório ou dias seguidos do mesmo ticket/inspetor/pacote."""
    grupos, abertos = {}, {}
    for d in sorted((x for x in diarias if x["status"] in ("Executado", "Agendado")), key=lambda x: (x["data"], x["id"])):
        if d["relatorio"]:
            grupos.setdefault(("N", d["relatorio"]), []).append(d)
            continue
        k = (d["ticket"], norm(d["inspetor"]), d["pacote"])
        a = abertos.get(k)
        if a and (d["data"] - a[-1]["data"]).days <= 1 and a[-1]["status"] == d["status"]:
            a.append(d)
        else:
            abertos[k] = [d]
            grupos[("D", d["id"])] = abertos[k]
    return list(grupos.values())


def _ri_da_unidade(ds, num, ris):
    for r in ris:
        if r["ri"] == num or (num and norm(r["ref"]) == norm(num)):
            return r
    return None


def analisar(m, ris, areas, cfg, hoje):
    P = m["param"]
    ini, diaria = P["inicio_bm"], P["diaria"]
    desp = {}
    for x in m["despesas"]:
        desp.setdefault((x["ticket"], x["data"]), []).append(x)

    relatorios = []
    for ds in _unidades(m["diarias"]):
        num, d0 = ds[0]["relatorio"], ds[0]
        ri, reg = _ri_da_unidade(ds, num, ris), m["relatorios"].get(num)
        oficial = bool(RE_RI.fullmatch(num))
        receb = bool(reg and reg["recebido"])
        envio = reg["envio"] if reg else None
        fim = ds[-1]["data"]
        exe = all(d["status"] == "Executado" for d in ds)
        adequar = bool(ri and num and not oficial)
        if ri and ri["status"] != C.LIVRE:
            etapa = ri["status"]
        elif envio:
            etapa = C.ENVIADO
        elif receb:
            etapa = C.RECEBIDO
        elif ri or oficial:
            etapa = C.NUMERO
        else:
            etapa = "Sem número"
        relatorios.append({
            "chave": f"R{d0['id']}", "ids": [d["id"] for d in ds], "ticket": d0["ticket"], "forn": d0["forn"],
            "pacote": d0["pacote"], "inspetor": d0["inspetor"], "datas": [d["data"] for d in ds], "periodo": periodo([d["data"] for d in ds]),
            "status": "Executado" if exe else "Vencido" if fim < hoje else "Agendado", "num": num,
            "ri": ri["ri"] if ri else num if oficial else "", "rd": "" if oficial else num, "etapa": etapa,
            "adequar": adequar, "rev": reg["rev"] if reg else None, "recebido": receb,
            "recebido_em": (reg or {}).get("recebido_em"), "envio": envio, "dias_envio": (envio - fim).days if envio else None,
            "fora": bool(envio and (envio - fim).days * 24 > P["prazo_h"]), "comentado": bool(reg and reg["status"] == "Comentado"),
            "situacao_cliente": reg["status"] if reg else "", "equip": m["pacotes"].get(d0["pacote"], {}).get("desc", ""),
            "area": ri["area"] if ri else "", "arquivo": reg["pasta"] if reg else ""})
    por_id = {i: r for r in relatorios for i in r["ids"]}

    linhas, pend = [], []
    for d in m["diarias"]:
        r, exe, venc = por_id.get(d["id"]), d["status"] == "Executado", d["status"] == "Agendado" and d["data"] < hoje
        ds = desp.get((d["ticket"], d["data"]), [])
        ds = [x for x in ds if not x["inspetor"] or not d["inspetor"] or norm(x["inspetor"]) == norm(d["inspetor"])]
        cod = []
        if venc:
            cod.append("STATUS")
        if exe:
            if not d["inspetor"]:
                cod.append("SEM_INSPETOR")
            if not d["ticket"].startswith("T-") or d["ticket"] not in m["convocacoes"]:
                cod.append("SEM_TICKET")
            if not r["recebido"]:
                cod.append("SEM_RELATORIO")
            elif not r["envio"]:
                cod.append("SEM_ENVIO")
            elif r["fora"]:
                cod.append("FORA_PRAZO")
            if any(not x["comprovante"] for x in ds):
                cod.append("SEM_COMPROVANTE")
            if not r["ri"]:
                cod.append("SEM_RI")
            elif r["adequar"]:
                cod.append("ADEQUAR")
            elif r["envio"] and r["etapa"] == C.RECEBIDO:
                cod.append("REENVIAR")
            t = RE_TICKET.search(r["rd"].replace("RD-INF-", "").replace("RD-", "") if r["rd"] else "")
            if t and t.group(1) not in d["ticket"]:
                cod.append("TICKET_DIF")
            if not ds and "REMOTO" not in norm(d["tipo"]):
                cod.append("SEM_DESPESA")
        n = bm_de(d["data"], ini)
        real = sum(x["valor"] for x in ds)
        ativo = d["status"] in ("Executado", "Agendado")
        mo = diaria if exe else 0.0
        bloq = [c for c in cod if PENDENCIAS[c][2]]
        etapas = [("Convocação", d["ticket"].startswith("T-") and d["ticket"] in m["convocacoes"]),
                  ("Custo previsto", d["previsto"] is not None), ("Execução", exe), ("Número RI", bool(r and r["ri"])),
                  ("Recebido", bool(r and r["recebido"])), ("Enviado", bool(r and r["envio"])),
                  ("Despesa", bool(ds) and all(x["comprovante"] for x in ds)), ("BM", bool(m["bms"].get(n, {}).get("postado")))]
        linhas.append({**{k: d[k] for k in ("id", "data", "ticket", "forn", "pacote", "inspetor", "tipo", "status", "previsto", "obs")},
                       "bm": n, "ri": r["ri"] if r else "", "rd": r["rd"] if r else "", "mo": mo, "despesa": real,
                       "custo_prev": (diaria + (d["previsto"] or 0)) if ativo else 0.0,
                       "liberado": mo if r and r["recebido"] else 0.0, "pend": cod, "bloqueia": bool(bloq),
                       "etapas": [bool(v) for _, v in etapas] if ativo else [],
                       "chave": r["chave"] if r else ""})
        for c in cod:
            pend.append({"cod": c, "id": d["id"], "bm": n, "data": d["data"], "forn": d["forn"], "inspetor": d["inspetor"],
                         "pacote": d["pacote"], "ticket": d["ticket"], "num": (r["ri"] or r["rd"]) if r else "",
                         "valor": diaria if PENDENCIAS[c][2] else 0.0, "bloqueia": PENDENCIAS[c][2]})

    # saldo de números por pacote: cada relatório de visita sem RI consome um número livre
    saldo = {}
    for r in ris:
        s = saldo.setdefault(r["pacote"], {"pacote": r["pacote"], "equip": r["equip"], "total": 0, "livres": 0, "feitos": 0, "futuros": 0})
        s["total"] += 1
        s["livres"] += r["status"] == C.LIVRE
    for r in relatorios:
        if r["ri"]:
            continue
        ps = pacotes(r["pacote"])
        k = next((p for p in sorted(ps) if p in saldo), sorted(ps)[0] if ps else r["pacote"])
        s = saldo.setdefault(k, {"pacote": k, "equip": r["equip"], "total": 0, "livres": 0, "feitos": 0, "futuros": 0})
        s["feitos" if r["status"] != "Agendado" else "futuros"] += 1
    for s in saldo.values():
        s["faltam_agora"] = max(0, s["feitos"] - s["livres"])
        s["faltam"] = max(0, s["feitos"] + s["futuros"] - s["livres"])

    alertas_ri = []
    for r in ris:
        if not r["valido"]:
            alertas_ri.append(f"{r['ri']}: fora do padrão RI-0000SA-Q-00000.")
        elif areas and r["ri"][3:7] not in areas:
            alertas_ri.append(f"{r['ri']}: código de área {r['ri'][3:7]} não está no catálogo de áreas.")
        r["area_oficial"] = areas.get(r["ri"][3:7], "")

    corte = cfg["cobranca"]["corte"]
    bms = {}
    for n in sorted({x["bm"] for x in linhas} | set(cfg["cobranca"]["bms"])):
        a, b = periodo_bm(n, ini)
        L = [x for x in linhas if x["bm"] == n]
        ate = [x for x in L if x["data"] <= corte] if n in cfg["cobranca"]["bms"] else L
        avulsas = sum(e["valor"] for e in m["despesas"] if bm_de(e["data"], ini) == n
                      and (n not in cfg["cobranca"]["bms"] or e["data"] <= corte))
        reg = m["bms"].get(n, {})
        ex = [x for x in ate if x["status"] == "Executado"]
        bms[n] = {"bm": n, "inicio": a, "fim": b, "prazo": b + dt.timedelta(days=P["prazo_postar"]), "fechado": b < hoje,
                  "exec": len(ex), "agend": sum(x["status"] == "Agendado" for x in ate), "mo": diaria * len(ex),
                  "despesas": avulsas, "total": diaria * len(ex) + avulsas, "liberado": sum(x["liberado"] for x in ex),
                  "retido": sum(x["mo"] - x["liberado"] for x in ex), "previsto": sum(x["custo_prev"] for x in ate),
                  "bloqueios": sum(1 for x in ate for c in x["pend"] if PENDENCIAS[c][2]),
                  "indicadores": sum(1 for x in ate for c in x["pend"] if not PENDENCIAS[c][2]),
                  "sem_previsto": sum(1 for x in ate if x["previsto"] is None and x["status"] in ("Executado", "Agendado")),
                  "depois_corte": len(L) - len(ate), "postado": reg.get("postado"), "protocolo": reg.get("protocolo", "")}
        x = bms[n]
        x["situacao"] = ("Postado" if x["postado"] else "Sem atividade" if not ate else
                         f"{x['bloqueios']} bloqueio(s)" if x["bloqueios"] else
                         "Pronto para postar" if x["fechado"] or corte < hoje else "Em andamento, sem bloqueio")
    return {"hoje": hoje, "diaria": diaria, "relatorios": relatorios, "linhas": linhas, "pendencias": pend, "ris": ris,
            "saldo": sorted(saldo.values(), key=lambda s: (-s["faltam_agora"], -s["faltam"], s["pacote"])), "bms": list(bms.values()),
            "alertas_ri": alertas_ri, "inspetores": m["inspetores"], "fornecedores": list(m["fornecedores"]),
            "tickets": {t: {"forn": c["forn"], "inspetor": c["inspetor"]} for t, c in m["convocacoes"].items()},
            "tipos_despesa": m["tipos_despesa"], "despesas": m["despesas"], "cobranca": cfg["cobranca"],
            "nomes": {i: curto(i) for i in m["inspetores"]}, "textos": {k: {"t": v[0], "a": v[1], "b": v[2]} for k, v in PENDENCIAS.items()}}
