import datetime as dt
import re
import unicodedata

RE_RI = re.compile(r"\bRI-\d{4}SA-[A-Z]-\d{5}\b", re.I)
RE_RD = re.compile(r"\bR[DI]-(?:INF-)?(?:T-?)?\d{12}-\d{3}\b", re.I)
RE_TICKET = re.compile(r"(?<![A-Z\d])T-?(\d{12})(?!\d)", re.I)


def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def txt(v):
    return "" if v is None else str(v).strip()


def data(v):
    """Aceita datetime, date, 'aaaa-mm-dd' ou 'dd/mm/aaaa'. Devolve date ou None."""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 36526 <= v < 73051:  # data do Excel sem formatação (2000 a 2099)
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    s = txt(v)
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s[:10], f).date()
        except ValueError:
            pass
    return None


def br(d):
    return d.strftime("%d/%m/%Y") if d else ""


def periodo(datas):
    """[13/11, 16/11] -> '13/11, 16/11/2026'"""
    ds = sorted(datas)
    return ", ".join(d.strftime("%d/%m") for d in ds[:-1]) + (", " if len(ds) > 1 else "") + br(ds[-1]) if ds else ""


def ler_periodo(s):
    """Inverso de periodo(): o ano vale para as datas anteriores sem ano."""
    out, ano = [], None
    for dia, mes, a in reversed(re.findall(r"(\d{1,2})/(\d{1,2})(?:/(\d{4}))?", txt(s))):
        ano = int(a) if a else ano
        if ano:
            try:
                out.append(dt.date(ano, int(mes), int(dia)))
            except ValueError:
                pass
    return sorted(out)


def pacotes(s):
    """'PF-9001/9002' -> {'9001','9002'}; '0802' -> {'0802'}; pedido de compra -> vazio."""
    s = txt(s).upper()
    if not re.match(r"^(PF[- ]?)?\d{3,4}(\s*/\s*(PF[- ]?)?\d{3,4})*$", s):
        return set()
    return {x.zfill(4) for x in re.findall(r"\d{3,4}", s)}


def curto(nome):
    p = txt(nome).split()
    return f"{p[0]} {p[-1]}" if len(p) > 1 else txt(nome)


def reais(v):
    return "R$ " + f"{v:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
