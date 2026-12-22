"""Uso: python iniciar.py [--so-atualizar]"""
import json
import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent


def configurar():
    from salobo import ErroControle
    from salobo.util import data
    f = BASE / "config.json"
    if not f.is_file():
        raise ErroControle("Falta o arquivo config.json na pasta do sistema.")
    try:
        c = json.loads(f.read_text(encoding="utf-8-sig"))
    except ValueError as e:
        raise ErroControle(f"config.json com erro de digitação: {e}")
    c["cobranca"]["corte"] = data(c["cobranca"]["corte"])
    c["cobranca"]["bms"] = [int(x) for x in c["cobranca"]["bms"]]
    if not c["cobranca"]["corte"]:
        raise ErroControle("Data de corte inválida no config.json (use aaaa-mm-dd).")
    return c


if __name__ == "__main__":
    try:
        from salobo import ErroControle, servidor
        from salobo.acoes import Controle
    except ImportError as e:
        sys.exit(f"Falta instalar uma biblioteca do Python: {e.name}. Rode: python -m pip install --user openpyxl pypdf")
    try:
        ctl = Controle(BASE, configurar())
        if "--so-atualizar" in sys.argv:
            servidor.montar(ctl)
            print("Painéis atualizados.")
        else:
            servidor.rodar(ctl)
    except ErroControle as e:
        sys.exit(f"\n  {e}\n")
