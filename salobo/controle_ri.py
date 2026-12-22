"""Planilha de controle de numeração RI (mesmo layout enviado ao coordenador, com colunas extras no fim)."""
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import ErroControle
from .util import RE_RI, data, ler_periodo, norm, periodo, txt

COLUNAS = [("pacote", "Pacote", 10), ("ri", "Número RI Vale", 22), ("equip", "Equipamento / objeto", 28),
           ("area", "Área / projeto", 34), ("tipo", "Tipo de atividade", 22), ("status", "Status", 18),
           ("emissao", "Data emissão", 14), ("resp", "Responsável", 30), ("forn", "Fornecedor", 18),
           ("ref", "Referência interna / RDI", 28), ("rev", "Revisão", 9), ("envio", "Data envio ao cliente", 14),
           ("ticket", "Ticket SGS", 18), ("datas", "Datas do trabalho", 24), ("num_em", "Número enviado em", 14),
           ("receb", "Relatório recebido em", 14), ("arquivo", "Arquivo", 40), ("prova", "Comprovante do envio", 40)]
DATAS = {"emissao", "envio", "num_em", "receb"}
LIVRE, NUMERO, RECEBIDO, ENVIADO = "Disponível", "Número enviado", "Recebido", "Enviado ao cliente"


def _cabecalho(ws):
    for r in ws.iter_rows(min_row=1, max_row=20):
        nomes = {norm(c.value): c.column for c in r if c.value}
        chave = next((n for n in nomes if n.startswith("NUMERO RI")), None)
        if chave:
            mapa = {}
            for campo, titulo, _ in COLUNAS:
                t = norm(titulo)
                col = nomes.get(t) or next((c for n, c in nomes.items()
                                            if campo in ("ri", "envio") and n.startswith(t[:10])), None)
                if col:
                    mapa[campo] = col
            return r[0].row, mapa
    return None, None


def _aba(wb):
    for ws in wb.worksheets:
        lin, mapa = _cabecalho(ws)
        if lin:
            return ws, lin, mapa
    raise ErroControle("Não encontrei a coluna 'Número RI Vale' na planilha de numeração.")


def carregar(caminho):
    try:
        wb = openpyxl.load_workbook(caminho, data_only=True)
    except FileNotFoundError:
        raise ErroControle(f"Controle de RI não encontrado: {caminho}")
    except PermissionError:
        raise ErroControle("O controle de RI está bloqueado. Feche a planilha no Excel e tente de novo.")
    ws, lin, mapa = _aba(wb)
    out, vistos = [], set()
    for r in range(lin + 1, ws.max_row + 1):
        g = {k: ws.cell(r, c).value for k, c in mapa.items()}
        num = txt(g.get("ri")).upper()
        if not num:
            continue
        if num in vistos:
            raise ErroControle(f"O número {num} aparece duas vezes no controle de RI.")
        vistos.add(num)
        x = {k: (data(g.get(k)) if k in DATAS else txt(g.get(k))) for k, _, _ in COLUNAS}
        x["pacote"] = x["pacote"].zfill(4) if x["pacote"].isdigit() else x["pacote"]
        x.update(ri=num, linha=r, datas=ler_periodo(g.get("datas")), status=x["status"] or LIVRE,
                 valido=bool(RE_RI.fullmatch(num)))
        out.append(x)
    wb.close()
    return out


def salvar(origem, destino, mudancas, novos=()):
    """mudancas: {ri: {campo: valor}}; novos: lista de dicts para acrescentar."""
    wb = openpyxl.load_workbook(origem)
    ws, lin, mapa = _aba(wb)
    base = ws.cell(lin, mapa["ri"])
    for campo, titulo, larg in COLUNAS:
        if campo not in mapa:
            c = ws.max_column + 1
            mapa[campo] = c
            h = ws.cell(lin, c, titulo)
            h.font, h.fill, h.alignment = base.font.copy(), base.fill.copy(), base.alignment.copy()
            ws.column_dimensions[get_column_letter(c)].width = larg

    def por(r, campo, v):
        c = ws.cell(r, mapa[campo])
        c.value = periodo(v) if campo == "datas" and v else (v or None) if campo != "rev" else v
        if campo in DATAS:
            c.number_format = "dd/mm/yyyy"

    onde = {txt(ws.cell(r, mapa["ri"]).value).upper(): r for r in range(lin + 1, ws.max_row + 1)}
    for ri, campos in mudancas.items():
        for k, v in campos.items():
            por(onde[ri], k, v)
    ult = max([r for k, r in onde.items() if k] or [lin])
    for x in novos:
        ult += 1
        for k, v in x.items():
            if k in mapa:
                por(ult, k, v)
    if ws.auto_filter.ref:
        ws.auto_filter.ref = f"A{lin}:{get_column_letter(ws.max_column)}{max(ult, lin + 1)}"
    wb.save(destino)
    wb.close()


def criar(caminho, linhas, titulo, subtitulo):
    """linhas: [(pacote, ri, equipamento, área)]"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Controle de RIs"
    n = len(COLUNAS)
    for r, (t, cor, fonte) in enumerate([(titulo, "12304A", Font(bold=True, size=14, color="FFFFFF")),
                                         (subtitulo, "E6EFF8", Font(size=9, color="12304A"))], 1):
        ws.cell(r, 1, t).font = fonte
        for c in range(1, n + 1):
            ws.cell(r, c).fill = PatternFill("solid", fgColor=cor)
    for c, (_, t, larg) in enumerate(COLUNAS, 1):
        h = ws.cell(4, c, t)
        h.font, h.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1A6A8A")
        h.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(c)].width = larg
    ws.row_dimensions[4].height = 32
    for i, (p, ri, eq, ar) in enumerate(linhas, 5):
        for c, v in ((1, p), (2, ri), (3, eq), (4, ar), (6, LIVRE)):
            ws.cell(i, c, v)
        ws.cell(i, 1).number_format = "@"
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:{get_column_letter(n)}{4 + max(1, len(linhas))}"
    wb.save(caminho)
