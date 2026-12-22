"""Leitura de PDFs. O texto extraído é pista, não prova: tudo passa pela conferência do coordenador."""
import datetime as dt
import email
import email.policy
import email.utils
import re
from pathlib import Path

from .util import RE_RD, RE_RI, RE_TICKET, br, data, norm, pacotes


def texto_pdf(caminho):
    from pypdf import PdfReader
    try:
        return "\n".join((p.extract_text() or "") for p in PdfReader(str(caminho)).pages)
    except Exception:  # PDF corrompido ou protegido: tratado como ilegível
        return ""


MESES = {m: i for i, m in enumerate("JAN FEV MAR ABR MAI JUN JUL AGO SET OUT NOV DEZ".split(), 1)}


def datas(t):
    out = []

    def poe(d, m, a):
        try:
            x = dt.date(a + 2000 if a < 100 else a, m, d)
            if x not in out:
                out.append(x)
        except ValueError:
            pass
    for m in re.finditer(r"(?<!\d)(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*(\d{4}|\d{2})(?!\d)", t):
        poe(int(m[1]), int(m[2]), int(m[3]))
    for m in re.finditer(r"(?<!\d)(\d{1,2})\s*(?:DE\s+|[/\-])([A-Z]{3})[A-Z]*\s*(?:DE\s+|[/\-])(\d{4})", norm(t)):
        if m[2] in MESES:
            poe(int(m[1]), MESES[m[2]], int(m[3]))
    return out


def _pessoa(t, nomes):
    """Nome completo; na falta, primeiro + último nome juntos. Mais de um candidato = nenhum."""
    n = norm(t)
    ach = [x for x in nomes if norm(x) in n]
    if not ach:
        for x in nomes:
            p = norm(x).split()
            if len(p) > 1 and re.search(rf"\b{re.escape(p[0])}\b(?:\s+\w+\.?){{0,3}}\s+{re.escape(p[-1])}\b", n):
                ach.append(x)
    return ach[0] if len(ach) == 1 else ""


def ler_relatorio(caminho, A):
    """Lê o PDF e confere com o controle. Devolve campos + achados [(BLOQUEIA|CONFERIR|OK, texto)]."""
    caminho = Path(caminho)
    t = texto_pdf(caminho)
    nome = caminho.stem
    r = {"arquivo": caminho.name, "tipo": "relatorio", "legivel": len(t.strip()) > 80}
    ach = []
    # quebras do PDF podem partir o número: "RI-0000SA-Q- 00000"
    junto = re.sub(r"\s*-\s*", "-", t)

    def nums(s):
        return list(dict.fromkeys(x.upper() for x in RE_RI.findall(s) + RE_RD.findall(s)))
    no_nome, no_pdf = nums(nome), nums(junto)
    ris = [x for x in no_pdf if RE_RI.fullmatch(x)]
    conhecidos = {x["ri"]: x for x in A["ris"]}
    r["num"] = (next((x for x in no_nome if x in no_pdf), "") or (ris[0] if len(ris) == 1 else "")
                or (no_pdf[0] if len(no_pdf) == 1 else "") or (no_nome[0] if no_nome and not r["legivel"] else ""))
    if not r["legivel"]:
        ach.append(("BLOQUEIA", "PDF sem texto (digitalizado, protegido ou danificado). Peça o PDF original ou confira tudo na página."))
    if not r["num"]:
        ach.append(("BLOQUEIA", "Número do relatório não identificado" + (f"; candidatos: {', '.join(no_pdf)}" if no_pdf else "") + "."))
    elif no_nome and r["num"] not in no_nome or (no_nome and no_pdf and no_nome[0] not in no_pdf):
        ach.append(("BLOQUEIA", f"Número no nome do arquivo ({no_nome[0]}) diferente do conteúdo ({', '.join(no_pdf) or 'nenhum'})."))
    outros = [x for x in ris if x != r["num"]]
    if outros:
        ach.append(("CONFERIR", "O PDF cita outro(s) RI: " + ", ".join(outros) + ". Confira cabeçalho de todas as páginas."))
    if RE_RI.fullmatch(r["num"] or ""):
        x = conhecidos.get(r["num"])
        if not x:
            ach.append(("BLOQUEIA", f"{r['num']} não está no controle de numeração da Vale."))
        elif x["status"] == "Disponível":
            ach.append(("BLOQUEIA", f"{r['num']} ainda não foi entregue a nenhum inspetor. Entregue o número no painel antes de receber."))
    elif r["num"]:
        ach.append(("CONFERIR", "Numeração RD antiga: todos os relatórios devem ser RI. Entregue um número e peça a versão adequada."))

    alvo = next((x for x in A["relatorios"] if r["num"] and r["num"] in (x["ri"], x["num"])), None)
    r["chave"] = alvo["chave"] if alvo else ""
    r["inspetor"] = _pessoa(t, A["inspetores"])
    forn = [f for f in A["fornecedores"] if re.search(rf"\b{re.escape(norm(f))}\b", norm(t))]
    r["forn"] = max(forn, key=len) if forn else ""
    r["tickets"] = list(dict.fromkeys("T-" + x for x in RE_TICKET.findall(junto)))
    r["pacotes"] = sorted({p for x in re.findall(r"\bPF[- ]?\d{3,4}\b", norm(junto)) for p in pacotes(x)})
    ds = datas(t)
    r["datas"] = sorted(ds)
    m = re.search(r"\bREV(?:ISAO|\.)?\s*[:\-]?\s*(\d{1,2})\b", norm(t))
    r["rev"] = int(m[1]) if m else None
    if r["rev"] is None and r["legivel"]:
        ach.append(("CONFERIR", "Revisão não localizada no texto."))
    if alvo and r["legivel"]:
        if not r["inspetor"]:
            ach.append(("CONFERIR", f"Inspetor não identificado; o número foi entregue a {alvo['inspetor'] or 'ninguém'}."))
        elif norm(r["inspetor"]) != norm(alvo["inspetor"]):
            ach.append(("BLOQUEIA", f"Inspetor no PDF ({r['inspetor']}) diferente de quem recebeu o número ({alvo['inspetor']})."))
        if r["pacotes"] and not (set(r["pacotes"]) & pacotes(alvo["pacote"])):
            ach.append(("BLOQUEIA", f"Pacote no PDF ({', '.join(r['pacotes'])}) diferente do controle ({alvo['pacote']})."))
        elif not r["pacotes"]:
            ach.append(("CONFERIR", f"Pacote não citado no PDF; no controle é {alvo['pacote']}."))
        if r["tickets"] and alvo["ticket"] not in r["tickets"]:
            ach.append(("CONFERIR", f"Ticket no PDF ({', '.join(r['tickets'])}) diferente do controle ({alvo['ticket']})."))
        falta = [d for d in alvo["datas"] if d not in ds]
        if falta:
            ach.append(("CONFERIR", "Data(s) da visita não encontradas no texto: " + ", ".join(br(d) for d in falta) + "."))
        if r["forn"] and norm(alvo["forn"]) not in norm(r["forn"]) and norm(r["forn"]) not in norm(alvo["forn"]):
            ach.append(("CONFERIR", f"Fornecedor no PDF ({r['forn']}) diferente do controle ({alvo['forn']})."))
        x = conhecidos.get(r["num"])
        if x and x.get("area_oficial"):
            chave = [w for w in re.findall(r"[A-Z]{4,}", norm(x["area_oficial"]))]
            if chave and not any(w in norm(t) for w in chave):
                ach.append(("CONFERIR", f"Subárea oficial '{x['area_oficial']}' não aparece no PDF."))
    elif r["num"] and not any(n == "BLOQUEIA" for n, _ in ach):
        ach.append(("BLOQUEIA", f"{r['num']} não está ligado a nenhuma diária da MASTER."))
    if not ach:
        ach.append(("OK", "Número, inspetor, pacote, ticket e datas batem com o controle."))
    r["achados"] = [{"n": n, "t": x} for n, x in ach]
    r["bloqueia"] = any(n == "BLOQUEIA" for n, _ in ach)
    return r


TIPOS = [("PEDAGIO", "Pedágio"), ("UBER", "Uber / Transporte"), ("TAXI", "Uber / Transporte"), ("99", "Uber / Transporte"),
         ("COMBUST", "Combustível"), ("GASOLINA", "Combustível"), ("ETANOL", "Combustível"), ("LOCACAO", "Locação de veículo"),
         ("LOCALIZA", "Locação de veículo"), ("RESTAURANTE", "Alimentação"), ("REFEICAO", "Alimentação"), ("ALMOCO", "Alimentação"),
         ("HOTEL", "Hospedagem"), ("HOSPEDAGEM", "Hospedagem"), ("PASSAGEM", "Passagem aérea")]


def _tipo(t):
    n = norm(t)
    return next((v for k, v in TIPOS if re.search(rf"\b{k}", n)), "")


def _valor(s):
    return float(s.replace(".", "").replace(",", "."))


def ler_despesa(caminho, A):
    caminho = Path(caminho)
    t = texto_pdf(caminho) if caminho.suffix.lower() == ".pdf" else ""
    r = {"arquivo": caminho.name, "tipo": "despesa", "legivel": len(t.strip()) > 30, "valor": None, "data": None,
         "inspetor": _pessoa(t, A["inspetores"]) or _pessoa(caminho.stem, A["inspetores"]),
         "categoria": _tipo(t) or _tipo(caminho.stem), "confianca": "baixa"}
    ach = []
    nums = r"(\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2})"
    tot = {_valor(x) for x in re.findall(r"(?:VALOR\s+PAGO|TOTAL\s+PAGO|VALOR\s+TOTAL|(?<!SUB)(?<!SUB )(?<!SUB-)TOTAL)[^\d\n]{0,25}" + nums, norm_linhas(t))}
    if len(tot) == 1:
        r["valor"], r["confianca"] = tot.pop(), "média"
    elif tot:
        ach.append("Mais de um total no comprovante: " + ", ".join(f"{x:.2f}".replace(".", ",") for x in sorted(tot)) + ".")
    ds = datas(t)
    if len(ds) == 1:
        r["data"] = ds[0]
    elif ds:
        ach.append("Mais de uma data no comprovante: " + ", ".join(br(d) for d in ds) + ".")
    if not r["legivel"]:
        ach.append("Imagem ou PDF sem texto: digite data e valor olhando o comprovante.")
    if r["valor"] is None or r["data"] is None:
        r["confianca"] = "baixa"
    r["achados"] = [{"n": "CONFERIR", "t": x} for x in ach]
    r["bloqueia"] = False
    return r


def norm_linhas(t):
    return "\n".join(norm(x) for x in t.splitlines())


def ler_email(caminho):
    """Data e assunto do .eml; .msg só pode ser guardado como prova."""
    r = {"arquivo": Path(caminho).name, "tipo": "email", "data": None, "assunto": "", "achados": [], "bloqueia": False}
    if Path(caminho).suffix.lower() == ".eml":
        with open(caminho, "rb") as f:
            m = email.message_from_binary_file(f, policy=email.policy.default)
        r["assunto"] = str(m["subject"] or "")
        try:
            r["data"] = email.utils.parsedate_to_datetime(str(m["date"])).date()
        except (TypeError, ValueError):
            pass
        r["nums"] = list(dict.fromkeys(x.upper() for x in RE_RI.findall(r["assunto"]) + RE_RD.findall(r["assunto"])))
    return r


def ler_entrada(pasta, A):
    out = []
    for f in sorted(Path(pasta).iterdir()):
        if not f.is_file() or f.name.startswith(("~$", ".")):
            continue
        ext = f.suffix.lower()
        if ext in (".eml", ".msg"):
            out.append(ler_email(f))
        elif ext == ".xlsx":
            out.append({"arquivo": f.name, "tipo": "planilha", "achados": [], "bloqueia": False})
        elif ext in (".jpg", ".jpeg", ".png"):
            out.append(ler_despesa(f, A))
        elif ext == ".pdf":
            t = norm(f.stem + " " + texto_pdf(f))
            rel = RE_RI.search(t) or RE_RD.search(re.sub(r"\s*-\s*", "-", t)) or "RELATORIO DE INSPECAO" in t or "DILIGENCIAMENTO" in t
            out.append(ler_relatorio(f, A) if rel else ler_despesa(f, A))
        else:
            out.append({"arquivo": f.name, "tipo": "ignorado", "bloqueia": False,
                        "achados": [{"n": "CONFERIR", "t": "Formato não usado. O padrão é PDF."}]})
    return out
