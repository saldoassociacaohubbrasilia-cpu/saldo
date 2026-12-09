"""Embute dados_dashboard.json no index.html (const DADOS = {...}).

Rode depois de cada nova extração:
    python montar_dashboard.py
Substitui só o trecho entre // <DADOS> e // </DADOS>; o resto do HTML fica igual.
"""
import json
import re
from pathlib import Path

PASTA = Path(__file__).resolve().parent
dados = json.loads((PASTA / "dados_dashboard.json").read_text(encoding="utf-8"))
html_path = PASTA / "index.html"
html = html_path.read_text(encoding="utf-8")

bloco = "// <DADOS>\nconst DADOS = " + json.dumps(dados, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/") + ";\n// </DADOS>"
novo, n = re.subn(r"// <DADOS>.*?// </DADOS>", lambda _: bloco, html, flags=re.S)
if n != 1:
    raise SystemExit("Marcadores // <DADOS> ... // </DADOS> não encontrados no index.html")
html_path.write_text(novo, encoding="utf-8")
print(f"OK: dados de {dados['meta']['data_referencia']} embutidos em {html_path.name}")
