"""Servidor só desta máquina (127.0.0.1). É ele que permite ao painel gravar nas planilhas."""
import json
import mimetypes
import secrets
import threading
import traceback
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import unquote, urlparse

from . import ErroControle, cobranca, leitura, paineis

TOKEN = secrets.token_urlsafe(24)
TRAVA = threading.Lock()


def montar(ctl, token=""):
    """Relê as planilhas e a pasta ENTRADA e regrava os HTML da pasta."""
    A = ctl.estado()
    ent = leitura.ler_entrada(ctl.entrada, A)
    (ctl.base / "PAINEL_COORDENACAO.html").write_text(paineis.coordenacao(A, ent), encoding="utf8")
    mod = ctl.base / "modelo" / "PAINEL_EQUIPE_modelo.html"
    if mod.is_file():
        h, faltam = paineis.equipe(mod, A, ctl.m)
        (ctl.base / "PAINEL_EQUIPE.html").write_text(h, encoding="utf8")
        A["cidades_sem_mapa"] = faltam
    return paineis.coordenacao(A, ent, token)


def criar(ctl, porta=0):
    class H(BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def _envia(self, cod, corpo, tipo="application/json; charset=utf-8"):
            b = corpo if isinstance(corpo, bytes) else corpo.encode("utf8")
            self.send_response(cod)
            self.send_header("Content-Type", tipo)
            self.send_header("Content-Length", str(len(b)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            self.wfile.write(b)

        def _local(self):
            ok = self.headers.get("Host") in {f"127.0.0.1:{srv.server_port}", f"localhost:{srv.server_port}"}
            if not ok:
                self._envia(403, "{}")
            return ok

        def do_GET(self):
            if not self._local():
                return
            u = unquote(urlparse(self.path).path)
            try:
                if u == "/":
                    with TRAVA:
                        return self._envia(200, montar(ctl, TOKEN), "text/html; charset=utf-8")
                p = (ctl.base / u.lstrip("/")).resolve()
                raizes = [(ctl.base / x).resolve() for x in ("ENTRADA", "RELATORIOS", "DESPESAS", "COBRANCA")]
                eq = (ctl.base / "PAINEL_EQUIPE.html").resolve()
                if p.is_file() and (p == eq or any(r in p.parents for r in raizes)):
                    return self._envia(200, p.read_bytes(), mimetypes.guess_type(p.name)[0] or "application/octet-stream")
                self._envia(404, "Arquivo não encontrado", "text/plain; charset=utf-8")
            except ErroControle as e:
                self._envia(500, f"<meta charset=utf-8><h2>Não foi possível abrir o painel</h2><p>{e}</p><p>Corrija e recarregue a página.</p>",
                            "text/html; charset=utf-8")
            except Exception:
                traceback.print_exc()
                self._envia(500, "Erro inesperado. Veja a janela preta do sistema.", "text/plain; charset=utf-8")

        def do_POST(self):
            if not self._local():
                return
            if not secrets.compare_digest(self.headers.get("X-Token", ""), TOKEN):
                return self._envia(403, json.dumps({"erro": "Sessão antiga. Recarregue a página."}))
            try:
                d = json.loads(self.rfile.read(min(int(self.headers.get("Content-Length") or 0), 10 ** 6)) or b"{}")
                with TRAVA:
                    if self.path == "/api/cobranca":
                        f = cobranca.gerar(ctl.estado(), ctl.base / "COBRANCA", ctl.m["param"]["inicio_bm"])
                        return self._envia(200, json.dumps({"ok": True, "arquivo": f.relative_to(ctl.base).as_posix()}))
                    p = ctl.planejar(d.get("acao"), d.get("dados") or {})
                    if self.path == "/api/executar":
                        ctl.aplicar(p)
                    elif self.path != "/api/previa":
                        return self._envia(404, "{}")
                self._envia(200, json.dumps({"ok": True, "textos": p.textos, "avisos": p.avisos, "mensagem": p.mensagem}))
            except ErroControle as e:
                self._envia(400, json.dumps({"erro": str(e)}))
            except Exception:
                traceback.print_exc()
                self._envia(500, json.dumps({"erro": "Erro inesperado. Nada foi gravado. Veja a janela preta do sistema."}))

    srv = ThreadingHTTPServer(("127.0.0.1", porta), H)
    return srv


def rodar(ctl, porta=8765):
    try:
        srv = criar(ctl, porta)
    except OSError:
        srv = criar(ctl, 0)
    url = f"http://127.0.0.1:{srv.server_port}/"
    print(f"\n  Painel aberto em {url}\n  Deixe esta janela aberta enquanto usa. Para encerrar, feche a janela.\n")
    webbrowser.open(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
