import datetime as dt
import json
import re
import threading
import urllib.error
import urllib.request

import openpyxl
import pytest
from conftest import HOJE, T1, T2, pdf

from salobo import ErroControle, cobranca, controle_ri as C, leitura, servidor, xlsx_patch
from salobo.regras import bm_de, periodo_bm
from salobo.util import ler_periodo, pacotes, periodo

R1, R2, R3 = "RI-9928SA-Q-00002", "RI-9928SA-Q-00006", "RI-9900SA-Q-00012"
d = dt.date


def faz(ctl, acao, **k):
    p = ctl.planejar(acao, k)
    ctl.aplicar(p)
    return p


def rel(ctl, data):
    return next(r for r in ctl.estado()["relatorios"] if data in r["datas"])


def ri(ctl, n):
    return next(x for x in ctl.estado()["ris"] if x["ri"] == n)


def corpo(num, insp="Ana Maria Souza", tk=T1, datas="01/12/2026 e 02/12/2026", pf="PF-9006"):
    return (f"RELATORIO DE INSPECAO {num} REV. 0", f"Inspetor SGS: {insp}", f"Ticket {tk} Pacote {pf} Fornecedor ACME", f"Visita: {datas}", "Texto " * 12)


def test_datas_e_bm():
    i = d(2026, 11, 11)
    assert [bm_de(x, i) for x in (d(2026, 12, 10), d(2026, 12, 11), d(2027, 1, 10), d(2027, 1, 11))] == [1, 2, 2, 3]
    assert periodo_bm(3, i) == (d(2027, 1, 11), d(2027, 2, 10))
    ds = [d(2026, 12, 30), d(2026, 12, 31)]
    assert ler_periodo(periodo(ds)) == ds
    assert pacotes("PF-9001/9002") == {"9001", "9002"} and pacotes("0802") == {"0802"} and not pacotes("PC 9999999999 SEQ 1")


def test_patch_recusa_formula_e_preserva_resto(ctl, tmp_path):
    with pytest.raises(ErroControle, match="fórmula"):
        xlsx_patch.gravar(ctl.f_master, tmp_path / "x.xlsx", {("PROGRAMACAO", "J7"): 1})
    xlsx_patch.gravar(ctl.f_master, tmp_path / "y.xlsx", {("PROGRAMACAO", "M8"): "A & <B>", ("PROGRAMACAO", "K8"): 10.5, ("RELATORIOS", "J7"): d(2026, 12, 1)})
    w = openpyxl.load_workbook(tmp_path / "y.xlsx")
    assert w["PROGRAMACAO"]["M8"].value == "A & <B>" and w["PROGRAMACAO"]["K8"].value == 10.5
    assert w["PROGRAMACAO"]["J7"].value.startswith("=IF")


def test_analise(ctl):
    A = ctl.estado()
    assert [r["periodo"] for r in A["relatorios"]] == ["13/11/2026", "01/12, 02/12/2026", "14/12/2026", "29/12/2026", "05/02/2027"]
    b1, b2, b3 = A["bms"][:3]
    assert (b1["exec"], b1["total"], b1["liberado"], b1["retido"]) == (3, 300, 100, 200)
    assert b1["bloqueios"] == 2  # atraso de 24 h do primeiro relatório não bloqueia
    assert b2["bloqueios"] == 1 and b3["depois_corte"] == 1
    assert "FORA_PRAZO" in A["linhas"][0]["pend"] and not A["linhas"][0]["bloqueia"]


def test_fluxo_completo(ctl):
    p = faz(ctl, "entregar", ri=R1, ids=[2, 3])
    assert R1 in p.mensagem and ri(ctl, R1)["status"] == C.NUMERO
    with pytest.raises(ErroControle, match="já foi entregue"):
        ctl.planejar("entregar", {"ri": R1, "ids": [1]})
    with pytest.raises(ErroControle, match="já tem o número"):
        ctl.planejar("entregar", {"ri": R2, "ids": [2, 3]})
    pdf(ctl.entrada / f"{R1}.pdf", *corpo(R1))
    lido = leitura.ler_entrada(ctl.entrada, ctl.estado())[0]
    assert lido["num"] == R1 and not lido["bloqueia"], lido["achados"]
    k = dict(arquivo=f"{R1}.pdf", num=R1, rev=0, data="2026-12-03")
    with pytest.raises(ErroControle, match="conferiu"):
        ctl.planejar("receber", k)
    faz(ctl, "receber", conferido=True, **k)
    r = rel(ctl, d(2026, 12, 2))
    assert r["etapa"] == C.RECEBIDO and (ctl.base / r["arquivo"]).is_file() and not list(ctl.entrada.iterdir())
    with pytest.raises(ErroControle, match="prova"):
        ctl.planejar("enviar", {"chave": r["chave"], "data": "2026-12-03"})
    with pytest.raises(ErroControle, match="anterior ao recebimento"):
        ctl.planejar("enviar", {"chave": r["chave"], "data": "2026-12-02", "prova": "E-mail x"})
    faz(ctl, "enviar", chave=r["chave"], data="2026-12-03", prova="E-mail 'RI bombas' para o cliente")
    x = ri(ctl, R1)
    assert x["status"] == C.ENVIADO and x["envio"] == d(2026, 12, 3) and x["datas"] == [d(2026, 12, 1), d(2026, 12, 2)]
    assert ctl.A["bms"][0]["bloqueios"] == 0
    p = faz(ctl, "postar", bms=[1], data="2026-12-20", protocolo="P1")
    assert ctl.estado()["bms"][0]["postado"] == d(2026, 12, 20)


def test_adequacao_rd_para_ri(ctl):
    faz(ctl, "entregar", ri=R1, ids=[1])
    r = rel(ctl, d(2026, 11, 13))
    assert r["adequar"] and r["num"].startswith("RD") and r["recebido"]
    pdf(ctl.entrada / "a.pdf", *corpo(R1, datas="13/11/2026"))
    faz(ctl, "receber", arquivo="a.pdf", num=R1, rev=0, data="2026-12-22", conferido=True)
    r = rel(ctl, d(2026, 11, 13))
    assert (r["num"], r["ri"], r["adequar"], r["etapa"]) == (R1, R1, False, C.RECEBIDO)
    assert "REENVIAR" in ctl.A["linhas"][0]["pend"] and not ctl.A["linhas"][0]["bloqueia"]
    w = openpyxl.load_workbook(ctl.f_master)["RELATORIOS"]
    assert w["A7"].value == R1 and "Nº anterior: RD-" in w["Q7"].value and w["A8"].value is None
    faz(ctl, "enviar", chave=r["chave"], data="2026-12-22", prova="E-mail para o cliente")
    assert ri(ctl, R1)["envio"] == HOJE and rel(ctl, d(2026, 11, 13))["envio"] == d(2026, 11, 20)


def test_desfazer_entrega(ctl):
    faz(ctl, "entregar", ri=R1, ids=[2, 3])
    faz(ctl, "liberar", ri=R1)
    assert ri(ctl, R1)["status"] == C.LIVRE and not ri(ctl, R1)["datas"] and not rel(ctl, d(2026, 12, 1))["ri"]


def test_entrega_exige_mesma_visita_e_pacote(ctl):
    with pytest.raises(ErroControle, match="diferentes"):
        ctl.planejar("entregar", {"ri": R1, "ids": [2, 4]})
    with pytest.raises(ErroControle, match="é do pacote"):
        ctl.planejar("entregar", {"ri": R3, "ids": [2, 3]})


def test_divergencias_no_pdf(ctl):
    faz(ctl, "entregar", ri=R1, ids=[2, 3])
    pdf(ctl.entrada / f"{R1}.pdf", *corpo(R1, insp="Bruno Costa Lima", pf="PF-9001"))
    a = leitura.ler_entrada(ctl.entrada, ctl.estado())[0]
    assert a["bloqueia"] and "Inspetor no PDF" in str(a["achados"]) and "Pacote no PDF" in str(a["achados"])
    pdf(ctl.entrada / f"{R1}.pdf")
    a = leitura.ler_relatorio(ctl.entrada / f"{R1}.pdf", ctl.A)
    assert a["bloqueia"] and not a["legivel"] and a["inspetor"] == ""
    pdf(ctl.entrada / f"{R1}.pdf", *corpo(R2))
    assert "diferente do conteúdo" in str(leitura.ler_relatorio(ctl.entrada / f"{R1}.pdf", ctl.A)["achados"])


def test_receber_marca_executada_e_barra_futuro(ctl):
    faz(ctl, "entregar", ri=R3, ids=[4])
    pdf(ctl.entrada / "z.pdf", *corpo(R3, "Bruno Costa Lima", T2, "14/12/2026", "PF-9001"))
    faz(ctl, "receber", arquivo="z.pdf", num=R3, rev=0, data="2026-12-15", conferido=True)
    assert rel(ctl, d(2026, 12, 14))["status"] == "Executado" and ctl.A["bms"][1]["exec"] == 1
    with pytest.raises(ErroControle, match="ainda não chegou"):
        ctl.planejar("diaria", {"id": 5, "status": "Executado"})


def test_diaria_e_despesa(ctl):
    faz(ctl, "diaria", id=4, status="Executado", previsto="1.350,50")
    assert ctl.estado()["linhas"][3]["custo_prev"] == 1450.5
    pdf(ctl.entrada / "posto.pdf", "POSTO X COMBUSTIVEL", "SUBTOTAL 300,00", "TOTAL R$ 1.234,56", "Data 14/12/2026 10:22", "x" * 30)
    e = leitura.ler_entrada(ctl.entrada, ctl.A)[0]
    assert (e["tipo"], e["valor"], e["data"], e["categoria"]) == ("despesa", 1234.56, d(2026, 12, 14), "Combustível")
    k = dict(arquivo="posto.pdf", id=4, data="2026-12-14", valor="1.234,56", categoria="Combustível", desc="Posto X")
    faz(ctl, "despesa", **k)
    b = ctl.estado()["bms"][1]
    assert b["despesas"] == 1234.56 and b["total"] == 1334.56
    pdf(ctl.entrada / "posto.pdf", "x")
    with pytest.raises(ErroControle, match="repetida"):
        ctl.planejar("despesa", k)


def test_excel_aberto_e_falha_no_meio_nao_gravam(ctl, monkeypatch):
    antes = ctl.f_master.read_bytes(), ctl.f_ri.read_bytes()
    trava = ctl.base / "~$m.xlsx"
    trava.write_text("")
    with pytest.raises(ErroControle, match="aberta no Excel"):
        faz(ctl, "entregar", ri=R1, ids=[2, 3])
    trava.unlink()
    import salobo.acoes as ac
    real, n = ac.os.replace, []

    def falha(a, b):
        n.append(1)
        if len(n) == 2:
            raise PermissionError
        return real(a, b)
    monkeypatch.setattr(ac.os, "replace", falha)
    with pytest.raises(ErroControle, match="Nada foi gravado"):
        faz(ctl, "entregar", ri=R1, ids=[2, 3])
    assert (ctl.f_master.read_bytes(), ctl.f_ri.read_bytes()) == antes and not list(ctl.base.glob(".tmp*"))


@pytest.mark.parametrize("n", ["../m.xlsx", "..\\m.xlsx", "", ".x"])
def test_nome_de_arquivo_com_caminho(ctl, n):
    with pytest.raises(ErroControle):
        ctl.arquivo_entrada(n)


def test_importar_numeros(ctl):
    C.criar(ctl.entrada / "novos.xlsx", [("9001", R3, "x", "y"), ("9001", "RI-9900SA-Q-00099", "Correias", "Geral")], "", "")
    faz(ctl, "importar_ri", arquivo="novos.xlsx")
    assert len(ctl.estado()["ris"]) == 4 and ri(ctl, "RI-9900SA-Q-00099")["pacote"] == "9001"


def test_cobranca(ctl):
    f = cobranca.gerar(ctl.estado(), ctl.base / "COBRANCA", ctl.m["param"]["inicio_bm"])
    w = openpyxl.load_workbook(f)
    assert "RASCUNHO" in f.name and w.sheetnames == ["Resumo", "Diarias", "Despesas", "Pendencias"] and w["Diarias"].max_row == 6


def test_servidor(ctl):
    s = servidor.criar(ctl)
    threading.Thread(target=s.serve_forever, daemon=True).start()
    u = f"http://127.0.0.1:{s.server_port}"

    def pede(c, dados=None, **h):
        r = urllib.request.Request(u + c, json.dumps(dados).encode() if dados is not None else None, h)
        try:
            with urllib.request.urlopen(r) as x:
                return x.status, x.read().decode()
        except urllib.error.HTTPError as e:
            return e.code, e.read().decode()
    try:
        st, h = pede("/")
        tk = re.search(r'"token": "([^"]+)"', h)[1]
        corpo_ = {"acao": "entregar", "dados": {"ri": R1, "ids": [2, 3]}}
        assert st == 200 and tk not in (ctl.base / "PAINEL_COORDENACAO.html").read_text(encoding="utf8")
        assert pede("/api/executar", corpo_)[0] == 403
        assert pede("/", Host="mau.example")[0] == 403
        assert pede("/m.xlsx")[0] == 404 and pede("/ENTRADA/..%2Fm.xlsx")[0] == 404
        H = {"X-Token": tk}
        assert pede("/api/previa", corpo_, **H)[0] == 200 and ri(ctl, R1)["status"] == C.LIVRE
        assert pede("/api/executar", corpo_, **H)[0] == 200 and ri(ctl, R1)["status"] == C.NUMERO
        assert pede("/api/executar", corpo_, **H)[0] == 400
    finally:
        s.shutdown()


def test_lote_de_status(ctl):
    faz(ctl, "lote", itens=[{"id": 4, "status": "Executado"}])
    assert ctl.estado()["bms"][1]["exec"] == 1 and "STATUS" not in ctl.A["linhas"][3]["pend"]
    with pytest.raises(ErroControle):
        ctl.planejar("lote", {"itens": []})


def test_trocar_inspetor_data_e_incluir_diaria(ctl):
    ctl.estado()
    k = next(x for x in ctl.m["diarias"] if not x["relatorio"] and x["status"] == "Agendado")
    n = len(ctl.m["diarias"])
    faz(ctl, "diaria", id=k["id"], inspetor="Fulano Novo Teste", data="2026-12-28")
    ctl.estado()
    z = next(x for x in ctl.m["diarias"] if x["id"] == k["id"])
    assert z["inspetor"] == "Fulano Novo Teste" and z["data"] == dt.date(2026, 12, 28)
    assert ctl.m["inspetores"].count("Fulano Novo Teste") == 1
    with pytest.raises(ErroControle, match="parece ser"):
        ctl.planejar("nova", {"id": k["id"], "inspetor": "Fulano Teste", "data": "2026-12-30"})
    faz(ctl, "nova", id=k["id"], inspetor="Fulano Novo Teste", data="2026-12-30")
    ctl.estado()
    assert len(ctl.m["diarias"]) == n + 1 and ctl.m["diarias"][-1]["ticket"] == k["ticket"]
    with pytest.raises(ErroControle, match="já está"):
        ctl.planejar("nova", {"id": k["id"], "inspetor": "Fulano Novo Teste", "data": "2026-12-30"})
    r = next(x for x in ctl.m["diarias"] if x["relatorio"])
    with pytest.raises(ErroControle, match="ligada ao relatório"):
        ctl.planejar("diaria", {"id": r["id"], "inspetor": "Fulano Novo Teste"})


def test_caminho_longo(ctl, monkeypatch):
    from salobo import acoes
    r = next(x for x in ctl.estado()["relatorios"] if x["pacote"] == "PF-9006" and not x["ri"])
    faz(ctl, "entregar", ri="RI-9928SA-Q-00002", ids=r["ids"], data="2026-12-01", forcar=True)
    pdf(ctl.entrada / "RI-9928SA-Q-00002.pdf", "RI-9928SA-Q-00002")
    d = dict(arquivo="RI-9928SA-Q-00002.pdf", num="RI-9928SA-Q-00002", rev="0", data="2026-12-22", conferido=True, forcar=True)
    cheio = ctl.planejar("receber", d).mover[0][1]
    monkeypatch.setattr(acoes, "LIMITE", len(str(cheio.absolute())) - 1)
    menor = ctl.planejar("receber", d).mover[0][1]
    assert menor.parent == cheio.parent and len(menor.name) < len(cheio.name)
    monkeypatch.setattr(acoes, "LIMITE", 40)
    with pytest.raises(ErroControle, match="Windows"):
        ctl.planejar("receber", d)
