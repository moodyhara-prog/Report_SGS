"""Grava células de digitação em um .xlsx sem reescrever o resto do arquivo.

openpyxl descarta validações estendidas e parte dos gráficos ao salvar; aqui só o
XML das células pedidas muda. Célula com fórmula é sempre recusada.
"""
import datetime as dt
import re
import zipfile
from xml.sax.saxutils import escape, unescape

from . import ErroControle


def _col(ref):
    n = 0
    for c in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + ord(c) - 64
    return n


def _celula(ref, estilo, v):
    s = f' s="{estilo}"' if estilo else ""
    if v is None or v == "":
        return f'<c r="{ref}"{s}/>'
    if isinstance(v, (dt.date, dt.datetime)):
        d = v if isinstance(v, dt.datetime) else dt.datetime(v.year, v.month, v.day)
        v = (d - dt.datetime(1899, 12, 30)).total_seconds() / 86400
        v = int(v) if v == int(v) else v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f'<c r="{ref}"{s}><v>{v!r}</v></c>'
    v = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(v))
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(v)}</t></is></c>'


RE_CEL = re.compile(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)


def _na_linha(corpo, ref, v):
    pos = None
    for m in RE_CEL.finditer(corpo):
        if m.group(1) == ref:
            if "<f" in (m.group(3) or ""):
                raise ErroControle(f"A célula {ref} da MASTER tem fórmula e não pode ser sobrescrita.")
            est = re.search(r'\bs="(\d+)"', m.group(2))
            return corpo[:m.start()] + _celula(ref, est and est.group(1), v) + corpo[m.end():]
        if pos is None and _col(m.group(1)) > _col(ref):
            pos = m.start()
    pos = len(corpo) if pos is None else pos
    return corpo[:pos] + _celula(ref, None, v) + corpo[pos:]


def _na_aba(xml, ref, v):
    n = re.search(r"\d+", ref).group()
    m = re.search(rf'<row r="{n}"([^>]*?)(/>|>(.*?)</row>)', xml, re.S)
    if not m:
        raise ErroControle(f"A linha {n} não existe na planilha; amplie a tabela no Excel.")
    corpo = _na_linha(m.group(3) or "", ref, v)
    return xml[:m.start()] + f'<row r="{n}"{m.group(1)}>{corpo}</row>' + xml[m.end():]


def gravar(origem, destino, celulas):
    """celulas: {(aba, 'M9'): valor}. Aceita texto, número, data ou None."""
    with zipfile.ZipFile(origem) as z:
        wb = z.read("xl/workbook.xml").decode("utf8")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf8")
        alvo = {}
        for r in re.findall(r"<Relationship\b[^>]*>", rels):
            a = dict(re.findall(r'(\w+)="([^"]*)"', r))
            alvo[a["Id"]] = a["Target"].lstrip("/") if a["Target"].startswith("/") else "xl/" + a["Target"]
        abas = {}
        for s in re.findall(r"<sheet\b[^>]*>", wb):
            a = dict(re.findall(r'([\w:]+)="([^"]*)"', s))
            abas[unescape(a["name"], {"&quot;": '"', "&apos;": "'"})] = alvo[a["r:id"]]
        novo = {}
        for (aba, ref), v in celulas.items():
            if aba not in abas:
                raise ErroControle(f"A aba {aba} não existe na MASTER.")
            p = abas[aba]
            xml = novo.get(p) or z.read(p).decode("utf8")
            novo[p] = _na_aba(xml, ref, v)
        # Excel recalcula tudo ao abrir
        if "<calcPr" in wb:
            wb = re.sub(r'\sfullCalcOnLoad="\d"', "", wb)
            wb = wb.replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1)
        else:
            wb = wb.replace("</sheets>", '</sheets><calcPr fullCalcOnLoad="1"/>', 1) if "<definedNames" not in wb \
                else wb.replace("</definedNames>", '</definedNames><calcPr fullCalcOnLoad="1"/>', 1)
        novo["xl/workbook.xml"] = wb
        with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as out:
            for i in z.infolist():
                out.writestr(i, novo[i.filename].encode("utf8") if i.filename in novo else z.read(i.filename),
                             compress_type=zipfile.ZIP_DEFLATED)
