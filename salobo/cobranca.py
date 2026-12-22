"""Planilha de cobrança consolidada (vários BMs), com fórmulas vivas."""
import datetime as dt

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .regras import PENDENCIAS, bm_de
from .util import br

AZ, CL = PatternFill("solid", fgColor="12304A"), PatternFill("solid", fgColor="1A6A8A")
RS, DT = '"R$" #,##0.00', "dd/mm/yyyy"


def _aba(wb, nome, titulo, cab, linhas, larg, fmt=()):
    ws = wb.create_sheet(nome)
    ws["A1"] = titulo
    for c in range(1, len(cab) + 1):
        ws.cell(1, c).fill = AZ
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF")
    for c, t in enumerate(cab, 1):
        h = ws.cell(3, c, t)
        h.font, h.fill, h.alignment = Font(bold=True, color="FFFFFF"), CL, Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = larg[c - 1]
    for i, l in enumerate(linhas, 4):
        for c, v in enumerate(l, 1):
            ws.cell(i, c, v)
            if fmt and fmt[c - 1]:
                ws.cell(i, c).number_format = fmt[c - 1]
    ws.freeze_panes = "A4"
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    return ws


def gerar(A, pasta, inicio_bm):
    cb = A["cobranca"]
    ns, corte = cb["bms"], cb["corte"]
    L = [x for x in A["linhas"] if x["bm"] in ns and x["data"] <= corte and x["status"] == "Executado"]
    D = [x for x in A["despesas"] if bm_de(x["data"], inicio_bm) in ns and x["data"] <= corte]
    P = [x for x in A["pendencias"] if x["bm"] in ns and x["data"] <= corte]
    bms = {b["bm"]: b for b in A["bms"]}
    bloq = sum(x["bloqueia"] for x in P)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fd, fe = max(4, 3 + len(L)), max(4, 3 + len(D))
    res = []
    for i, n in enumerate(ns, 4):
        b = bms[n]
        res.append([f"BM {n:02d}", b["inicio"], min(b["fim"], corte), f'=COUNTIF(Diarias!$A$4:$A${fd},A{i})',
                    f'=SUMIF(Diarias!$A$4:$A${fd},A{i},Diarias!$J$4:$J${fd})', f'=SUMIF(Despesas!$A$4:$A${fe},A{i},Despesas!$G$4:$G${fe})',
                    f"=E{i}+F{i}", f'=SUMIFS(Diarias!$J$4:$J${fd},Diarias!$A$4:$A${fd},A{i},Diarias!$H$4:$H${fd},"SIM")', f"=E{i}-H{i}",
                    b["bloqueios"], "Período parcial até a data de corte" if b["fim"] > corte else ""])
    ws = _aba(wb, "Resumo", cb["titulo"] + (f" · RASCUNHO: {bloq} bloqueio(s)" if bloq else ""),
              ["BM", "Início", "Fim", "Diárias", "Mão de obra", "Despesas", "Total", "Com relatório recebido", "Retido (sem relatório)", "Bloqueios", "Observação"],
              res, [12, 13, 13, 10, 16, 16, 16, 18, 18, 11, 36], ["", DT, DT, "0", RS, RS, RS, RS, RS, "0", ""])
    t = 4 + len(ns)
    ws.cell(t, 1, "TOTAL")
    for c in range(4, 11):
        k = get_column_letter(c)
        ws.cell(t, c, f"=SUM({k}4:{k}{t - 1})").number_format = "0" if c in (4, 10) else RS
    for c in range(1, 12):
        ws.cell(t, c).font = Font(bold=True)
    r = t + 3
    for c, h in enumerate(["Inspetor", "", "", "Diárias", "Mão de obra", "Despesas", "Total"], 1):
        ws.cell(r, c, h).font, ws.cell(r, c).fill = Font(bold=True, color="FFFFFF"), CL
    for i, nome in enumerate(sorted({x["inspetor"] for x in L} | {x["inspetor"] for x in D}), r + 1):
        ws.cell(i, 1, nome or "(sem inspetor)")
        k = f"$A{i}" if nome else '""'
        ws.cell(i, 4, f"=COUNTIF(Diarias!$D$4:$D${fd},{k})")
        ws.cell(i, 5, f"=SUMIF(Diarias!$D$4:$D${fd},{k},Diarias!$J$4:$J${fd})").number_format = RS
        ws.cell(i, 6, f"=SUMIF(Despesas!$D$4:$D${fe},{k},Despesas!$G$4:$G${fe})").number_format = RS
        ws.cell(i, 7, f"=E{i}+F{i}").number_format = RS
    _aba(wb, "Diarias", "Diárias executadas", ["BM", "Data", "Ticket", "Inspetor", "Fornecedor", "Pacote", "Relatório", "Recebido", "Tipo", "Mão de obra"],
         [[f"BM {x['bm']:02d}", x["data"], x["ticket"], x["inspetor"], x["forn"], x["pacote"], x["ri"] or x["rd"], "SIM" if x["liberado"] else "NÃO",
           x["tipo"], x["mo"]] for x in sorted(L, key=lambda x: x["data"])], [10, 13, 18, 32, 16, 22, 30, 11, 24, 15], ["", DT] + [""] * 7 + [RS])
    _aba(wb, "Despesas", "Despesas reembolsáveis", ["BM", "Data", "Ticket", "Inspetor", "Tipo", "Descrição", "Valor", "Comprovante"],
         [[f"BM {bm_de(x['data'], inicio_bm):02d}", x["data"], x["ticket"], x["inspetor"], x["tipo"], x["desc"], x["valor"], "SIM" if x["comprovante"] else "NÃO"]
          for x in sorted(D, key=lambda x: x["data"])], [10, 13, 18, 32, 20, 40, 15, 13], ["", DT, "", "", "", "", RS, ""])
    _aba(wb, "Pendencias", "Uso interno: remover antes de enviar ao cliente", ["BM", "Data", "Fornecedor", "Inspetor", "Relatório", "Pendência", "Ação", "Bloqueia"],
         [[f"BM {x['bm']:02d}", x["data"], x["forn"], x["inspetor"], x["num"], PENDENCIAS[x["cod"]][0], PENDENCIAS[x["cod"]][1], "SIM" if x["bloqueia"] else "não"]
          for x in sorted(P, key=lambda x: (not x["bloqueia"], x["data"]))], [10, 13, 16, 32, 30, 42, 46, 10], ["", DT] + [""] * 6)
    nome = f"COBRANCA BM {'-'.join(f'{n:02d}' for n in ns)} - {A['hoje']:%d.%m.%Y} {dt.datetime.now():%H%M%S}{' RASCUNHO' if bloq else ''}.xlsx"
    pasta.mkdir(parents=True, exist_ok=True)
    wb.save(pasta / nome)
    return pasta / nome
