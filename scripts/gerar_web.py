"""Gera a versão web do Verificador: um único arquivo HTML que roda o app inteiro no navegador.

O Python roda dentro do navegador (Pyodide, via stlite: o Streamlit em WebAssembly). Não há servidor nem
instalação: o arquivo do aluno é lido e verificado no próprio navegador e não sai do computador. Só na primeira
abertura o navegador baixa o Python e as bibliotecas (uns 40 MB, guardados no cache depois).

Uso (na raiz do repositório):
    python scripts/gerar_web.py                    -> dist/verificador_web_vX.Y.Z.html
    python scripts/gerar_web.py --local URL_STLITE URL_PYODIDE   (testes sem internet: stlite e Pyodide locais)

O pdfplumber vai junto no arquivo (só o código Python dele): a dependência nativa (PDFium) não existe no
navegador e só é usada para desenhar a imagem das páginas; sem ela, o PDF aparece como texto nas posições.
"""
import argparse
import base64
import fnmatch
import io
import json
import zipfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
APP = RAIZ / "verificador-interno"
STLITE = "1.13.0"
CDN_STLITE = f"https://cdn.jsdelivr.net/npm/@stlite/browser@{STLITE}/build"
# Bibliotecas puras: vão DENTRO do arquivo (versões fixas, as testadas no navegador). Antes eram baixadas do
# PyPI na abertura do site, uma consulta por biblioteca e mais as dependências (requests, cryptography...):
# segundos a mais em toda abertura. As nativas (lxml, Pillow) vêm já compiladas do próprio Pyodide.
EMBUTIR = ["python-docx==1.2.0", "pypdf==7.2.0", "pdfminer.six==20260107"]
NATIVOS = ["lxml", "pillow", "charset-normalizer"]
# fora do arquivo: tabelas de caracteres chinês/japonês/coreano do pdfminer (8 MB; sem elas o leitor só não
# decodifica fontes CJK sem tabela própria) e arquivos de tipos
DEIXAR = ["pdfminer/cmap/*", "*.pyi", "*/py.typed.bak"]
RODAS = RAIZ / "build" / "rodas"
INCLUIR = ["app.py", "VERSION", "verificador/*.py", "componentes/**/*", "assets/**/*", ".streamlit/config.toml"]
IGNORAR = ["__pycache__", "*.pyc", "config.json", "rede.json", "publico.json", "perfis", "*.log"]


def _arquivos():
    vistos = set()
    for padrao in INCLUIR:
        for f in sorted(APP.glob(padrao)):
            rel = f.relative_to(APP)
            if f.is_file() and not any(fnmatch.fnmatch(p, i) for p in rel.parts for i in IGNORAR) and rel not in vistos:
                vistos.add(rel)
                yield f, rel.as_posix()


def _zip():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for f, nome in _arquivos():
            if nome == "app.py":  # no navegador, a tela só se atualiza quando o script cede a vez (await)
                z.writestr(nome, f.read_text(encoding="utf-8").replace("pass  # @web: ", ""))
            else:
                z.write(f, nome)
        for nome, dados in _embutidas():
            z.writestr(nome, dados)
        import pdfplumber  # código Python do pdfplumber (licença MIT), sem a parte nativa
        pasta = Path(pdfplumber.__file__).parent
        for f in sorted(pasta.rglob("*")):
            if f.is_file() and f.suffix in (".py", ".typed", ".json"):
                z.write(f, "pdfplumber/" + f.relative_to(pasta).as_posix())
    return buf.getvalue()


def _embutidas():
    """Conteúdo das rodas (.whl) das bibliotecas puras, baixadas uma vez para build/rodas."""
    import subprocess
    import sys
    RODAS.mkdir(parents=True, exist_ok=True)
    def roda(r):
        nome, versao = r.split("==")
        prefixo = f"{nome.replace('-', '_').replace('.', '_').lower()}-{versao}-"
        return next((f for f in RODAS.glob("*.whl") if f.name.lower().startswith(prefixo)), None)

    faltam = [r for r in EMBUTIR if roda(r) is None]
    if faltam:
        subprocess.run([sys.executable, "-m", "pip", "download", "--no-deps", "--only-binary=:all:",
                        "--dest", str(RODAS), *faltam], check=True)
    for r in EMBUTIR:
        with zipfile.ZipFile(roda(r)) as w:
            for item in w.namelist():
                if item.endswith("/") or "/RECORD" in item or any(fnmatch.fnmatch(item, d) for d in DEIXAR):
                    continue
                dados = w.read(item)
                if item == "pdfminer/pdfdocument.py":   # a criptografia só é carregada se o PDF for protegido
                    dados = _criptografia_opcional(dados.decode("utf-8")).encode("utf-8")
                yield item, dados


def _criptografia_opcional(fonte):
    a = ("from cryptography.hazmat.backends import default_backend\n"
         "from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes\n")
    assert a in fonte, "pdfminer mudou: revise _criptografia_opcional"
    b = ("try:\n" + "".join("    " + x + "\n" for x in a.splitlines())
         + "except ImportError:  # versão web: carregada só quando aparece um PDF protegido\n"
         + "    default_backend = Cipher = algorithms = modes = None\n")
    return fonte.replace(a, b, 1)


HTML = """<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Verificador ABNT · versão web {versao}</title>
<link rel="stylesheet" href="{stlite}/stlite.css">
<style>
  html, body {{ margin: 0; height: 100%; font-family: "Source Sans 3", "Segoe UI", system-ui, sans-serif; }}
  #carregando {{ position: fixed; inset: 0; display: flex; align-items: center; justify-content: center;
                 background: #f6f8fb; color: #1f2937; z-index: 5; }}
  #carregando .caixa {{ max-width: 520px; padding: 28px 32px; background: #fff; border: 1px solid #e3e7ed;
                        border-radius: 14px; box-shadow: 0 6px 24px rgba(15, 40, 80, .08); }}
  #carregando h1 {{ font-size: 22px; margin: 0 0 8px; color: #1f4e79; }}
  #carregando p {{ margin: 6px 0; line-height: 1.5; }}
  #carregando .barra {{ height: 6px; background: #e8eef5; border-radius: 3px; overflow: hidden; margin: 16px 0 8px; }}
  #carregando .barra i {{ display: block; height: 100%; width: 35%; background: #2e6da4; border-radius: 3px;
                          animation: vai 1.4s ease-in-out infinite; }}
  #carregando small {{ color: #6b7280; }}
  @keyframes vai {{ 0% {{ margin-left: -35%; }} 100% {{ margin-left: 100%; }} }}
  @media (prefers-reduced-motion: reduce) {{ #carregando .barra i {{ animation: none; width: 100%; }} }}
</style>
</head>
<body>
<div id="carregando"><div class="caixa">
  <h1>📘 Verificador ABNT · versão {versao}</h1>
  <p>Preparando o verificador dentro do navegador.</p>
  <p>Na <b>primeira vez</b> o navegador baixa o Python e as bibliotecas (cerca de 1 minuto). Depois fica mais rápido.</p>
  <div class="barra"><i></i></div>
  <small>Nada é instalado no computador, e o trabalho enviado não sai do navegador. Precisa de internet só para
  carregar.</small>
</div></div>
<div id="root"></div>
<script type="module">
import {{ mount }} from "{stlite}/stlite.js";
const b64 = "{zip}";
const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
const opcoes = {{
  entrypoint: "app.py",
  archives: [{{ buffer: bytes.buffer, format: "zip" }}],
  requirements: [],
  prebuiltPackageNames: {nativos},
  env: {{ VERIFICADOR_WEB: "1" }},
  streamlitConfig: {{ "client.toolbarMode": "minimal", "logger.level": "warning" }},{pyodide}
}};
const app = mount(opcoes, document.getElementById("root"));
const some = () => document.getElementById("carregando")?.remove();
new MutationObserver((_, obs) => {{
  if (document.querySelector('[data-testid="stApp"] [data-testid="stMarkdownContainer"]')) {{ some(); obs.disconnect(); }}
}}).observe(document.body, {{ childList: true, subtree: true }});
window.verificador = app;
</script>
</body>
</html>
"""


def gerar(destino=None, stlite=CDN_STLITE, pyodide=None):
    versao = (APP / "VERSION").read_text(encoding="utf-8-sig").strip()
    dados = _zip()
    html = HTML.format(versao=versao, stlite=stlite.rstrip("/"), zip=base64.b64encode(dados).decode(),
                       nativos=json.dumps(NATIVOS),
                       pyodide=f'\n  pyodideUrl: "{pyodide}",' if pyodide else "")
    destino = Path(destino or RAIZ / "dist" / f"verificador_web_v{versao}.html")
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(html, encoding="utf-8")
    return destino, len(dados)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--saida")
    ap.add_argument("--local", nargs=2, metavar=("URL_STLITE", "URL_PYODIDE"),
                    help="usar stlite e Pyodide de um servidor local (testes)")
    a = ap.parse_args()
    if a.local:
        d, n = gerar(a.saida, a.local[0], a.local[1])
    else:
        d, n = gerar(a.saida)
    print(f"{d}  ({n / 1024:.0f} KB de código do app)")
