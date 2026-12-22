"""Ações do coordenador. planejar() só descreve; aplicar() faz backup, grava e desfaz tudo se algo falhar."""
import datetime as dt
import os
import re
import shutil
from pathlib import Path

from . import ErroControle, controle_ri as C, leitura, regras, xlsx_patch
from .util import RE_RI, br, curto, data, norm, pacotes, periodo, reais, txt


class Plano:
    def __init__(self):
        self.textos, self.avisos, self.master, self.ri, self.novos_ri, self.mover = [], [], {}, {}, [], []
        self.mensagem = ""


LIMITE = 259  # tamanho máximo de caminho no Windows


def _longo(p):
    return len(str(Path(p).absolute())) > LIMITE


def _limpo(s):
    return re.sub(r"[^A-Z0-9.\- ]", " ", norm(s)).strip()


def _data(v, campo, hoje, futuro=False):
    d = data(v)
    if not d:
        raise ErroControle(f"Informe a data: {campo}.")
    if d > hoje and not futuro:
        raise ErroControle(f"{campo} não pode ser no futuro ({br(d)}).")
    return d


def _semana(d):
    """Semana de domingo a sábado, numerada pela segunda-feira (ISO)."""
    return (d + dt.timedelta(days=1)).isocalendar()[1] if d.weekday() == 6 else d.isocalendar()[1]


class Controle:
    def __init__(self, base, cfg, hoje=None):
        self.base, self.cfg, self._hoje = Path(base), cfg, hoje
        self.entrada = self.base / "ENTRADA"
        for p in ("ENTRADA", "RELATORIOS", "DESPESAS", "BACKUPS", "COBRANCA"):
            (self.base / p).mkdir(parents=True, exist_ok=True)
        self.f_master, self.f_ri, self.f_areas = (self._cam(cfg[k]) for k in ("master", "controle_ri", "areas"))

    def _cam(self, p):
        return Path(p) if Path(p).is_absolute() else self.base / p

    @property
    def hoje(self):
        return self._hoje or dt.date.today()

    def estado(self):
        from . import master
        self.m = master.carregar(self.f_master)
        self.ris = C.carregar(self.f_ri)
        self.A = regras.analisar(self.m, self.ris, master.carregar_areas(self.f_areas), self.cfg, self.hoje)
        return self.A

    def arquivo_entrada(self, nome):
        n = txt(nome)
        p = self.entrada / n
        if not n or Path(n).name != n or "\\" in n or n.startswith(".") or not p.is_file():
            raise ErroControle(f"Arquivo não encontrado na pasta ENTRADA: {n or '(vazio)'}")
        return p

    # ---------- planejamento
    def planejar(self, nome, d):
        f = {"entregar": self._entregar, "liberar": self._liberar, "receber": self._receber, "enviar": self._enviar,
             "diaria": self._diaria, "nova": self._nova, "lote": self._lote, "despesa": self._despesa, "importar_ri": self._importar, "postar": self._postar}.get(nome)
        if not f:
            raise ErroControle("Ação desconhecida.")
        self.estado()
        p = Plano()
        f(p, d)
        for _, x in p.mover:
            if _longo(x):
                raise ErroControle(f"O caminho do arquivo passa de {LIMITE} caracteres e o Windows não aceita. "
                                   "Mova a pasta do sistema para um local de nome mais curto.")
        return p

    def _rel(self, chave):
        r = next((x for x in self.A["relatorios"] if x["chave"] == chave), None)
        if not r:
            raise ErroControle("Relatório de visita não encontrado; atualize o painel.")
        return r

    def _ri(self, num):
        x = next((x for x in self.ris if x["ri"] == txt(num).upper()), None)
        if not x:
            raise ErroControle(f"{num} não está no controle de numeração da Vale.")
        return x

    def _entregar(self, p, d):
        x = self._ri(d.get("ri"))
        if x["status"] != C.LIVRE:
            raise ErroControle(f"{x['ri']} já foi entregue a {x['resp'] or 'alguém'} ({x['status']}).")
        ids = {int(i) for i in d.get("ids") or []}
        ds = sorted((z for z in self.m["diarias"] if z["id"] in ids), key=lambda z: z["data"])
        if not ds or len(ds) != len(ids):
            raise ErroControle("Marque ao menos uma diária para este número.")
        if len({(z["ticket"], norm(z["inspetor"]), z["pacote"]) for z in ds}) > 1:
            raise ErroControle("As diárias marcadas são de tickets, inspetores ou pacotes diferentes. Um RI vale para um relatório de visita.")
        z = ds[0]
        if not z["inspetor"]:
            raise ErroControle("A diária não tem inspetor. Informe na MASTER antes de entregar o número.")
        if any(q["status"] not in ("Executado", "Agendado") for q in ds):
            raise ErroControle("Há diária cancelada ou remarcada na seleção.")
        rels = {r["chave"]: r for r in self.A["relatorios"] if ids & set(r["ids"])}
        for r in rels.values():
            if r["ri"]:
                raise ErroControle(f"A visita de {r['periodo']} já tem o número {r['ri']}.")
        rds = {q["relatorio"] for q in ds if q["relatorio"]}
        if len(rds) > 1 or (rds and any(not q["relatorio"] for q in ds)):
            raise ErroControle("As diárias marcadas pertencem a relatórios diferentes. Entregue um número para cada relatório.")
        rd = rds.pop() if rds else ""
        if rd and set(next(r["ids"] for r in rels.values())) != ids:
            raise ErroControle(f"O relatório {rd} cobre outras diárias também. Marque todas elas.")
        if x["pacote"] not in pacotes(z["pacote"]):
            if not d.get("forcar"):
                raise ErroControle(f"{x['ri']} é do pacote {x['pacote']}, e a visita é do {z['pacote'] or 'pacote não informado'}.")
            p.avisos.append(f"Pacote diferente: número do {x['pacote']} usado na visita do {z['pacote']}.")
        q = _data(d.get("data") or self.hoje, "Data de entrega do número", self.hoje)
        dts = [k["data"] for k in ds]
        p.ri[x["ri"]] = {"status": C.NUMERO, "resp": z["inspetor"], "forn": z["forn"], "ticket": z["ticket"], "datas": dts,
                         "tipo": z["tipo"], "num_em": q, "ref": rd}
        p.textos.append(f"{x['ri']} → {z['inspetor']}, {z['forn']} {z['pacote']}, visita de {periodo(dts)}.")
        if rd:
            p.textos.append(f"Adequação: {rd} continua na MASTER até chegar o PDF com o número RI.")
        else:
            for k in ds:
                p.master[("PROGRAMACAO", f"M{k['linha']}")] = x["ri"]
            p.textos.append(f"MASTER · PROGRAMACAO: número gravado em {len(ds)} diária(s).")
        area = x["area_oficial"] or x["area"]
        p.mensagem = (f"Prezado(a) {self.A['nomes'].get(z['inspetor'], z['inspetor'])},\n\n"
                      f"Segue o número do relatório da visita de {periodo(dts)} ao fornecedor {z['forn']}:\n\n"
                      f"Número: {x['ri']}\nPacote: {z['pacote']} - {x['equip']}\nÁrea: {x['ri'][3:7]} - {area}\nTicket SGS: {z['ticket']}\n\n"
                      + (f"Este número substitui o {rd}. Atualize o número em todas as páginas e no nome do arquivo e reenvie o PDF.\n\n" if rd else
                         "Use este número em todas as páginas e no nome do arquivo. O PDF deve ser enviado no mesmo dia do término da visita, "
                         f"pois o prazo de entrega à Vale é de {int(self.m['param']['prazo_h'])} h.\n\n")
                      + "Em caso de dúvida, fale comigo antes de emitir.\n")

    def _liberar(self, p, d):
        x = self._ri(d.get("ri"))
        if x["status"] != C.NUMERO:
            raise ErroControle(f"Só dá para desfazer um número ainda sem relatório recebido. {x['ri']} está como {x['status']}.")
        p.ri[x["ri"]] = {"status": C.LIVRE, **{k: None for k in ("resp", "forn", "ticket", "datas", "tipo", "num_em", "ref")}}
        for k in self.m["diarias"]:
            if k["relatorio"] == x["ri"]:
                p.master[("PROGRAMACAO", f"M{k['linha']}")] = None
        p.textos.append(f"{x['ri']} volta a Disponível (estava com {x['resp']}).")

    def _receber(self, p, d):
        f = self.arquivo_entrada(d.get("arquivo"))
        if f.suffix.lower() != ".pdf":
            raise ErroControle("O relatório precisa ser PDF.")
        if not d.get("conferido"):
            raise ErroControle("Abra o PDF e marque que conferiu as páginas. A leitura automática é pista, não prova.")
        num = txt(d.get("num")).upper()
        r = next((x for x in self.A["relatorios"] if num and num in (x["ri"], x["num"])), None)
        if not r:
            raise ErroControle(f"{num or 'O número'} não está ligado a nenhuma visita. Entregue o número ao inspetor primeiro.")
        oficial = bool(RE_RI.fullmatch(num))
        lido = leitura.ler_relatorio(f, self.A)
        graves = [a["t"] for a in lido["achados"] if a["n"] == "BLOQUEIA"]
        if graves and not d.get("forcar"):
            raise ErroControle("A leitura achou divergência que bloqueia: " + " ".join(graves))
        p.avisos += [a["t"] for a in lido["achados"] if a["n"] != "OK"]
        q = _data(d.get("data") or self.hoje, "Data de recebimento", self.hoje)
        fim = r["datas"][-1]
        if fim > self.hoje:
            raise ErroControle(f"A visita termina em {br(fim)}; o relatório não pode ser recebido antes.")
        if q < fim:
            raise ErroControle("O recebimento não pode ser anterior ao fim da visita.")
        try:
            rev = int(d.get("rev") or 0)
        except ValueError:
            raise ErroControle("Revisão precisa ser um número.")
        reg = self.m["relatorios"].get(r["num"])
        if reg and reg["num"] == num and rev < reg["rev"]:
            raise ErroControle(f"Já existe a revisão {reg['rev']} deste relatório; informe uma revisão igual ou maior.")
        lin = reg["linha"] if reg else self.m["livre"]["RELATORIOS"]
        if not lin:
            raise ErroControle("A aba RELATORIOS da MASTER está cheia.")
        ds = [k for k in self.m["diarias"] if k["id"] in r["ids"]]
        for k in ds:
            if k["status"] == "Agendado":
                p.master[("PROGRAMACAO", f"H{k['linha']}")] = "Executado"
                p.textos.append(f"Diária de {br(k['data'])} passa de Agendado para Executado.")
            if k["relatorio"] != num:
                p.master[("PROGRAMACAO", f"M{k['linha']}")] = num
        S = lambda c, v: p.master.__setitem__(("RELATORIOS", f"{c}{lin}"), v)
        nome = f"{num} REV{rev:02d} - {_limpo(r['forn'])} - {_limpo(r['inspetor'])} - {self._periodo_arq(r['datas'])}.pdf"
        destino = self.base / "RELATORIOS" / _limpo(r["inspetor"]) / f"Semana {_semana(fim):02d}" / _limpo(r["forn"]) / nome
        if _longo(destino):
            destino = destino.with_name(nome.replace(_limpo(r["inspetor"]), _limpo(curto(r["inspetor"]))))
        if destino.exists():
            raise ErroControle(f"Já existe {nome} na pasta. Se for versão nova, aumente a revisão.")
        rel = destino.relative_to(self.base).as_posix()
        S("A", num), S("B", rev), S("I", "SIM"), S("P", rel)
        if not reg:
            S("C", r["ticket"]), S("E", r["inspetor"]), S("F", r["periodo"]), S("G", fim), S("H", q), S("N", "Emitido")
        elif not reg["recebido_em"]:
            S("H", q)
        if reg and reg["num"] != num:
            S("Q", (reg["obs"] + " | " if reg["obs"] else "") + f"Nº anterior: {reg['num']}")
            p.textos.append(f"Adequação concluída: {reg['num']} passa a {num} na MASTER.")
        p.mover.append((f, destino))
        p.textos.insert(0, f"{num} Rev. {rev} recebido em {br(q)} ({r['inspetor']}, visita de {r['periodo']}).")
        p.textos.append(f"Arquivo vai para {rel}")
        if oficial:
            p.ri[num] = {"status": C.RECEBIDO, "receb": q, "rev": rev, "arquivo": rel, "emissao": q, "envio": None, "prova": None}
            if r["envio"]:
                p.avisos.append(f"O envio de {br(r['envio'])} é da versão anterior. Envie esta versão ao cliente e guarde o comprovante.")
        else:
            p.avisos.append("Recebido com numeração RD. Todos devem ser RI: entregue um número e peça a adequação.")

    @staticmethod
    def _periodo_arq(ds):
        a, b = ds[0], ds[-1]
        if a == b:
            return b.strftime("%d.%m.%Y")
        lig = "E" if len(ds) == 2 else "A"
        return f"{a.strftime('%d.%m')} {lig} {b.strftime('%d.%m.%Y')}"

    def _enviar(self, p, d):
        r = self._rel(d.get("chave"))
        if not r["recebido"]:
            raise ErroControle("Relatório ainda não recebido; não dá para registrar o envio ao cliente.")
        reg = self.m["relatorios"][r["num"]]
        q = _data(d.get("data"), "Data de envio ao cliente", self.hoje)
        if q < r["datas"][-1]:
            raise ErroControle("O envio não pode ser anterior ao fim da visita.")
        rec = self._ri(r["ri"])["receb"] if r["ri"] and not r["adequar"] else r["recebido_em"]
        if rec and q < rec:
            raise ErroControle(f"O envio ({br(q)}) não pode ser anterior ao recebimento pela SGS ({br(rec)}).")
        prova = txt(d.get("prova"))
        if d.get("arquivo"):
            f = self.arquivo_entrada(d["arquivo"])
            nome = f"{_limpo(r['num'])} - ENVIO {q.strftime('%d.%m.%Y')}{f.suffix.lower()}"
            destino = self.base / "RELATORIOS" / "_COMPROVANTES DE ENVIO" / nome
            if destino.exists():
                raise ErroControle(f"Já existe {nome}.")
            p.mover.append((f, destino))
            prova = destino.relative_to(self.base).as_posix()
        if len(prova) < 5:
            raise ErroControle("Informe a prova do envio: escolha o e-mail na ENTRADA ou descreva assunto e destinatário.")
        if r["envio"] and r["envio"] != q:
            p.avisos.append(f"Já havia envio em {br(r['envio'])}. A MASTER mantém a primeira data para o indicador de prazo.")
        elif not r["envio"]:
            p.master[("RELATORIOS", f"J{reg['linha']}")] = q
        if prova not in reg["obs"]:
            p.master[("RELATORIOS", f"Q{reg['linha']}")] = (reg["obs"] + " | " if reg["obs"] else "") + f"Envio {br(q)}: {prova}"
        if r["ri"] and not r["adequar"]:
            p.ri[r["ri"]] = {"status": C.ENVIADO, "envio": q, "prova": prova}
        p.textos.append(f"{r['num']} enviado ao cliente em {br(q)}. Prova: {prova}")

    def _diaria(self, p, d):
        k = next((x for x in self.m["diarias"] if x["id"] == int(d.get("id") or 0)), None)
        if not k:
            raise ErroControle("Diária não encontrada.")
        s = txt(d.get("status"))
        if s and s != k["status"]:
            if s not in ("Agendado", "Executado", "Cancelado", "Remarcado"):
                raise ErroControle("Status inválido.")
            if s == "Executado" and k["data"] > self.hoje:
                raise ErroControle("A data da diária ainda não chegou.")
            if s in ("Cancelado", "Remarcado") and k["relatorio"]:
                raise ErroControle(f"A diária está ligada ao relatório {k['relatorio']}. Desfaça a entrega do número antes.")
            p.master[("PROGRAMACAO", f"H{k['linha']}")] = s
            p.textos.append(f"{k['forn']} {br(k['data'])}: {k['status']} → {s}.")
            if s == "Remarcado" and not txt(d.get("data")):
                p.avisos.append("Use Incluir diária para lançar a nova data.")
        n = self._inspetor(p, d.get("inspetor")) if txt(d.get("inspetor")) else k["inspetor"]
        q = _data(d.get("data") or k["data"], "Data da visita", self.hoje, futuro=True)
        if n != k["inspetor"] or q != k["data"]:
            if k["relatorio"]:
                raise ErroControle(f"A diária está ligada ao relatório {k['relatorio']}. Desfaça a entrega do número antes de trocar inspetor ou data.")
            if (s or k["status"]) == "Executado" and q > self.hoje:
                raise ErroControle("A data da diária ainda não chegou.")
            self._agenda(p, n, q, k["id"])
            if n != k["inspetor"]:
                p.master[("PROGRAMACAO", f"F{k['linha']}")] = n
                p.textos.append(f"{k['forn']} {br(q)}: inspetor {k['inspetor'] or '(sem inspetor)'} → {n}.")
                cv = self.m["convocacoes"].get(k["ticket"])
                if cv and (not cv["inspetor"] or sum(x["ticket"] == k["ticket"] for x in self.m["diarias"]) == 1):
                    p.master[("CONVOCACAO", f"M{cv['linha']}")] = n
            if q != k["data"]:
                p.master[("PROGRAMACAO", f"B{k['linha']}")] = q
                p.textos.append(f"{k['forn']}: data {br(k['data'])} → {br(q)}.")
        if txt(d.get("previsto")) != "":
            v = self._valor(d["previsto"], zero=True)
            if v != k["previsto"]:
                p.master[("PROGRAMACAO", f"K{k['linha']}")] = v
                p.textos.append(f"{k['forn']} {br(k['data'])}: despesa prevista {reais(v)}.")
        if not p.textos:
            raise ErroControle("Nada para alterar.")

    def _inspetor(self, p, v):
        """Devolve o nome como está no CADASTRO; nome novo entra lá para as listas e o BM o reconhecerem."""
        n = " ".join(txt(v).split())
        for x in self.m["inspetores"]:
            if norm(x) == norm(n):
                return x
        t = set(norm(n).split())
        if len(t) < 2:
            raise ErroControle("Informe nome e sobrenome do inspetor.")
        perto = next((x for x in self.m["inspetores"] if t <= set(norm(x).split())), None)
        if perto:
            raise ErroControle(f"{n} parece ser {perto}. Escolha o nome da lista.")
        i = self.m["livre"]["CADASTRO"]
        if not i or i > 56:
            raise ErroControle("A aba CADASTRO da MASTER está cheia.")
        p.master[("CADASTRO", f"B{i}")] = n
        p.master[("CADASTRO", f"D{i}")] = "Validar cadastro"
        p.textos.append(f"Novo inspetor no CADASTRO: {n} (Validar cadastro).")
        return n

    def _agenda(self, p, n, q, menos=None):
        for x in self.m["diarias"]:
            if x["id"] != menos and x["data"] == q and x["inspetor"] == n and x["status"] in ("Agendado", "Executado"):
                p.avisos.append(f"{n} já tem visita em {br(q)}: {x['forn']}.")

    def _nova(self, p, d):
        k = next((x for x in self.m["diarias"] if x["id"] == int(d.get("id") or 0)), None)
        if not k:
            raise ErroControle("Escolha a convocação.")
        n = self._inspetor(p, d.get("inspetor"))
        q = _data(d.get("data"), "Data da visita", self.hoje, futuro=True)
        if any(x["ticket"] == k["ticket"] and x["data"] == q and x["inspetor"] == n
               and x["status"] in ("Agendado", "Executado") for x in self.m["diarias"]):
            raise ErroControle("Esta diária já está na MASTER.")
        i = self.m["livre"]["PROGRAMACAO"]
        if not i or i > 306:
            raise ErroControle("A aba PROGRAMACAO da MASTER está cheia.")
        self._agenda(p, n, q)
        for c, v in zip("BCEFGH", (q, k["ticket"], k["pacote"], n, k["tipo"], "Agendado")):
            p.master[("PROGRAMACAO", f"{c}{i}")] = v
        p.textos.append(f"Nova diária: {br(q)} · {k['forn']} {k['pacote']} · {n} · {k['ticket']} · Agendado.")

    def _lote(self, p, d):
        if not d.get("itens"):
            raise ErroControle("Escolha o status de ao menos uma diária.")
        for i in d["itens"]:
            self._diaria(p, {"id": i.get("id"), "status": i.get("status")})
        p.avisos = list(dict.fromkeys(p.avisos))

    @staticmethod
    def _valor(v, zero=False):
        s = txt(v).replace("R$", "").replace(" ", "")
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
            s = s.replace(".", "")
        try:
            n = round(float(s), 2)
        except ValueError:
            raise ErroControle("Valor inválido. Use o formato 123,45.")
        if not (0 <= n < 1e6) or (n == 0 and not zero):
            raise ErroControle("Valor fora do esperado.")
        return n

    def _despesa(self, p, d):
        f = self.arquivo_entrada(d.get("arquivo"))
        k = next((x for x in self.m["diarias"] if x["id"] == int(d.get("id") or 0)), None)
        if not k:
            raise ErroControle("Escolha a visita a que a despesa pertence.")
        q = _data(d.get("data"), "Data da despesa", self.hoje)
        v = self._valor(d.get("valor"))
        tipo, desc = txt(d.get("categoria")), txt(d.get("desc"))
        if not tipo or not desc:
            raise ErroControle("Informe tipo e descrição da despesa.")
        if q != k["data"]:
            p.avisos.append(f"Data do comprovante ({br(q)}) diferente da visita ({br(k['data'])}). Ela entra no BM pela data do comprovante.")
        ini = self.m["param"]["inicio_bm"]
        if regras.bm_de(q, ini) != regras.bm_de(k["data"], ini):
            p.avisos.append("O comprovante cai em um BM diferente do da visita.")
        if any(x["data"] == q and x["valor"] == v and norm(x["inspetor"]) == norm(k["inspetor"]) for x in self.m["despesas"]):
            if not d.get("forcar"):
                raise ErroControle("Já existe despesa do mesmo inspetor, data e valor. Confirme se não é repetida.")
            p.avisos.append("Mesma data e valor de outra despesa já lançada.")
        lin = self.m["livre"]["DESPESAS"]
        if not lin:
            raise ErroControle("A aba DESPESAS da MASTER está cheia.")
        for c, x in zip("BCDEFGH", (k["ticket"], q, k["inspetor"], tipo, desc, v, "SIM")):
            p.master[("DESPESAS", f"{c}{lin}")] = x
        vs = f"{v:.2f}".replace(".", ",")
        destino = self.base / "DESPESAS" / _limpo(k["inspetor"]) / f"{_limpo(desc)} - {q.strftime('%d.%m.%Y')} - {vs}{f.suffix.lower()}"
        if destino.exists():
            raise ErroControle(f"Já existe {destino.name}.")
        p.mover.append((f, destino))
        p.textos.append(f"Despesa {reais(v)} · {tipo} · {desc} · {br(q)} · {k['inspetor']} · BM {regras.bm_de(q, ini):02d}")

    def _importar(self, p, d):
        f = self.arquivo_entrada(d.get("arquivo"))
        tem = {x["ri"] for x in self.ris}
        for x in C.carregar(f):
            if x["ri"] in tem:
                continue
            if not x["valido"]:
                p.avisos.append(f"{x['ri']} ignorado: fora do padrão RI.")
                continue
            p.novos_ri.append({k: x[k] for k in ("pacote", "ri", "equip", "area")} | {"status": C.LIVRE})
        if not p.novos_ri:
            raise ErroControle("A planilha não tem número RI novo.")
        p.textos.append(f"{len(p.novos_ri)} número(s) novo(s): " + ", ".join(x["ri"] for x in p.novos_ri))
        p.mover.append((f, self.base / "BACKUPS" / f"{dt.datetime.now():%Y%m%d-%H%M%S} importada {f.name}"))

    def _postar(self, p, d):
        q, prot = _data(d.get("data"), "Data de postagem", self.hoje), txt(d.get("protocolo"))
        if not prot:
            raise ErroControle("Informe o protocolo ou folha de medição.")
        for n in [int(x) for x in d.get("bms") or []]:
            b = next((x for x in self.A["bms"] if x["bm"] == n), None)
            if not b or n not in self.m["bms"]:
                raise ErroControle(f"BM {n:02d} não está na aba BM_CONTROLE.")
            if b["postado"]:
                raise ErroControle(f"BM {n:02d} já foi postado em {br(b['postado'])}.")
            if b["bloqueios"]:
                raise ErroControle(f"BM {n:02d} tem {b['bloqueios']} bloqueio(s). Resolva antes de postar.")
            if not b["exec"]:
                raise ErroControle(f"BM {n:02d} não tem diária executada.")
            for c, v in (("L", q), ("M", prot), ("N", round(b["total"], 2))):
                p.master[("BM_CONTROLE", f"{c}{self.m['bms'][n]['linha']}")] = v
            p.textos.append(f"BM {n:02d} postado em {br(q)}: {reais(b['total'])} (protocolo {prot}).")
        if not p.textos:
            raise ErroControle("Escolha ao menos um BM.")

    # ---------- gravação
    def aplicar(self, p):
        marca = f"{dt.datetime.now():%Y%m%d-%H%M%S-%f}"
        alvos = [(self.f_master, bool(p.master)), (self.f_ri, bool(p.ri or p.novos_ri))]
        alvos = [a for a, usa in alvos if usa]
        for a in alvos:
            if (a.parent / ("~$" + a.name)).exists() or (a.parent / ("~$" + a.name[2:])).exists():
                raise ErroControle(f"{a.name} está aberta no Excel. Feche e tente de novo. Nada foi gravado.")
        backups, temps, movidos = [], [], []
        try:
            for a in alvos:
                b = self.base / "BACKUPS" / f"{marca} {a.name}"
                shutil.copy2(a, b)
                t = a.with_name(f".tmp-{marca}-{a.name}")
                temps.append(t)
                if a == self.f_master:
                    xlsx_patch.gravar(a, t, p.master)
                else:
                    C.salvar(a, t, p.ri, p.novos_ri)
                backups.append((a, b, t))
            for o, d in p.mover:
                d.parent.mkdir(parents=True, exist_ok=True)
                if d.exists():
                    raise ErroControle(f"Já existe {d.name}.")
                shutil.move(str(o), str(d))
                movidos.append((o, d))
                if not d.is_file():
                    raise ErroControle(f"O arquivo não chegou ao destino: {d.name}")
            for a, b, t in backups:
                os.replace(t, a)
        except Exception as e:
            for a, b, _ in backups:
                try:
                    if a.read_bytes() != b.read_bytes():
                        shutil.copy2(b, a)
                except OSError:
                    pass
            for o, d in reversed(movidos):
                if d.exists() and not o.exists():
                    shutil.move(str(d), str(o))
            if isinstance(e, PermissionError):
                raise ErroControle("Arquivo em uso. Feche o Excel e o leitor de PDF e tente de novo. Nada foi gravado.")
            raise
        finally:
            for t in temps:
                try:
                    t.unlink()
                except OSError:
                    pass
        with open(self.base / "BACKUPS" / "historico.txt", "a", encoding="utf8") as f:
            f.write(f"{marca}\t" + " | ".join(p.textos + [f"AVISO: {a}" for a in p.avisos]) + "\n")
