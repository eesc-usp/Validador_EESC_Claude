"""Trabalhos em PDF: a estrutura remontada pelo layout deve dar a mesma verificação do .docx de origem.

Os PDFs de teste são sintéticos: 'exemplo_tcc_com_erros.pdf' foi exportado pelo LibreOffice a partir de
exemplos/exemplo_tcc_com_erros.docx, e 'exemplo_latex.pdf' foi compilado do 'exemplo_latex.tex' (pdflatex).
"""
import io
from pathlib import Path

import pytest
from conftest import EXEMPLOS

from verificador import OK, analisar, anotacao, pdf
from verificador.visualizacao import renderizar, serializar

DADOS = Path(__file__).resolve().parent / "dados"
PDF_WORD = DADOS / "exemplo_tcc_com_erros.pdf"
PDF_TEX = DADOS / "exemplo_latex.pdf"
SO_NO_PDF = ("Arquivo em PDF", "Número da página segue", "Número de página em fonte menor")


def _status(achados):
    return {(a.categoria, a.item): a.status for a in achados}


def test_pdf_tem_a_mesma_verificacao_do_docx():
    docx, _ = analisar(str(EXEMPLOS / "exemplo_tcc_com_erros.docx"))
    doc_pdf, refs = analisar(str(PDF_WORD))
    a, b = _status(docx), _status(doc_pdf)
    comuns = [k for k in a if k in b]
    iguais = [k for k in comuns if a[k] == b[k]]
    diferentes = {k[1]: (a[k], b[k]) for k in comuns if a[k] != b[k]}
    assert len(refs) == 6
    assert len(iguais) >= 0.97 * len(comuns), diferentes
    assert not [k for k in a if k not in b], "itens do .docx que o PDF não verificou"
    assert all(k[1].startswith(SO_NO_PDF) for k in b if k not in a)


def test_estrutura_remontada():
    lt = pdf.ler(PDF_WORD.read_bytes())
    pars = [b for b in lt.blocos if isinstance(b, pdf.Paragrafo) and b.linhas]
    titulos = {b.texto: b.nivel for b in pars if b.nivel}
    assert titulos.get("1 INTRODUÇÃO") == 1 and titulos.get("2.1 Materiais") == 2
    assert any(type(b).__name__ == "Tabela" for b in lt.blocos)
    assert sum(type(b).__name__ == "Figura" for b in lt.blocos) == 2
    # parágrafo de 3 linhas, com citação que atravessa a quebra de linha, fica inteiro
    par = next(b for b in pars if b.texto.startswith("A normalização de trabalhos acadêmicos"))
    assert len(par.linhas) == 3 and "Ramos e Pestana (2014)" in par.texto
    assert par.props["linha"] == 1.5
    # citação longa: recuo de 4 cm, fonte 10, espaço simples
    longa = next(b for b in pars if b.texto.startswith("A análise e a síntese"))
    assert round(longa.props["esq"] / pdf.CM, 1) == 4.0 and longa.linhas[0].size == 10 and longa.props["linha"] == 1.0
    # cada caractere sabe onde está na página
    assert len(par.mapa) == len(par.texto) and all(c is not None for c in par.mapa)


def test_pdf_do_latex():
    lt = pdf.ler(PDF_TEX.read_bytes())
    assert lt.tex
    corpo = next(b for b in lt.blocos if isinstance(b, pdf.Paragrafo) and b.texto.startswith("Este trabalho avalia"))
    assert corpo.props["linha"] == 1.5                  # \onehalfspacing do LaTeX = 1,5 do Word
    assert corpo.linhas[0].fonte == "Times New Roman"
    assert any(ln.tipo == "nota" for p in lt.paginas for ln in p.linhas)   # nota de rodapé separada do texto
    sumario = [b.texto for b in lt.blocos if isinstance(b, pdf.Paragrafo) and "\t" in b.texto]
    assert "1.1 Objetivos\t4" in sumario                # pontilhado do sumário vira tabulação
    achados, _ = analisar(str(PDF_TEX))
    st = {a.item: a for a in achados}
    assert st["Paginação"].status == "OK"
    assert st["Margens (cm)"].status == "OK"
    assert st["Entrelinhas 1,5 no texto"].status == "OK"
    assert st["Referências alinhadas à esquerda"].status != "OK"   # no exemplo, as referências estão justificadas


def test_marcacoes_no_pdf_e_no_visualizador():
    dados = PDF_WORD.read_bytes()
    achados, _ = analisar(io.BytesIO(dados))
    html, d = renderizar(io.BytesIO(dados))
    assert html.count("class='folha pdf'") == len(d.pdf.paginas)
    serial = serializar(d, achados)
    com_local = [a for a in serial if a["locais"]]
    assert com_local
    # o trecho marcado está no texto do bloco (o visualizador e o PDF com notas procuram o mesmo texto)
    for a in com_local:
        for loc in a["locais"]:
            if loc.get("m"):
                assert loc["m"] in d.blocos[loc["b"]].texto
    saida, n = anotacao.gerar(dados, achados)
    from pypdf import PdfReader
    r = PdfReader(io.BytesIO(saida))
    anots = [a.get_object() for p in r.pages for a in (p.get("/Annots") or [])]
    assert n > 0 and len(anots) >= n
    assert any(a["/Subtype"] == "/Highlight" for a in anots)
    assert len(r.pages) == len(PdfReader(io.BytesIO(dados)).pages)      # nenhuma página a mais ou a menos


def test_pdf_digitalizado():
    pytest.importorskip("PIL")
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (595, 842), (255, 255, 255)).save(buf, "PDF")
    achados, refs = analisar(io.BytesIO(buf.getvalue()))
    assert [a.item for a in achados] == ["PDF sem texto (digitalizado)"] and refs == []


def _pdf_com_desenho_pesado():
    """2 páginas de texto; na 1ª, um gráfico vetorial (Form XObject) com ~1 MB de traços e nenhum texto."""
    tracos = "\n".join(f"{(i * 37) % 400}.5 {(i * 91) % 300}.5 m {(i * 37) % 400 + 3}.5 {(i * 91) % 300 + 2}.5 l S"
                       for i in range(40000)).encode()
    texto = b"BT /F1 12 Tf 85 780 Td (Este trabalho analisa o desempenho de pavimentos em rodovias.) Tj ET"
    c1 = texto + b"\nq 1 0 0 1 100 300 cm /Fm1 Do Q\nBT /F1 12 Tf 85 250 Td (Figura 1 - Mapa da regiao) Tj ET"
    fonte = b"<< /Font << /F1 5 0 R >>"
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources " + fonte
            + b" /XObject << /Fm1 6 0 R >> >> /Contents 7 0 R >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources " + fonte + b" >> /Contents 8 0 R >>",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman >>"]
    for corpo, extra in ((tracos, b"/Type /XObject /Subtype /Form /BBox [0 0 400 300] "), (c1, b""), (texto, b"")):
        objs.append(b"<< " + extra + b"/Length %d >>\nstream\n" % len(corpo) + corpo + b"\nendstream")
    out, offs = bytearray(b"%PDF-1.4\n"), []
    for i, o in enumerate(objs, 1):
        offs.append(len(out))
        out += b"%d 0 obj\n" % i + o + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1) + b"".join(b"%010d 00000 n \n" % o for o in offs)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, xref)
    return bytes(out)


def test_desenho_vetorial_pesado_vira_figura():
    """v3.6.3: o desenho pesado não é lido traço a traço; vira uma figura do mesmo tamanho, e tudo segue
    funcionando (análise, visualizador e PDF com notas)."""
    import time

    import pdfplumber

    from verificador.documento import Documento
    dados = _pdf_com_desenho_pesado()
    with pdfplumber.open(io.BytesIO(dados)) as p:     # sem o remendo seriam 0 imagens e 40000 traços
        pg = p.pages[0]
        assert len(pg.images) == 1 and not pg.lines and not pg.curves
    t = time.time()
    achados, _ = analisar(io.BytesIO(dados))
    assert time.time() - t < 20 and achados
    assert not [a for a in achados if a.categoria == "Sistema"]
    figuras = Documento(io.BytesIO(dados)).pdf.paginas[0].figuras
    assert len(figuras) == 1
    x0, y0, x1, y1 = figuras[0].bbox
    assert (round(x1 - x0), round(y1 - y0)) == (400, 300)
    assert renderizar(dados) and anotacao.gerar(dados, achados)


def test_pdf_protegido_com_criptografia_carregada_depois(monkeypatch):
    """Versão web: a criptografia só é baixada quando aparece um PDF protegido, depois de o pypdf já estar
    carregado sem ela. O PDF com marcações precisa sair mesmo assim (antes: 'cryptography>=3.1 is required')."""
    pytest.importorskip("cryptography")
    import sys

    from pypdf import PdfReader, PdfWriter
    from pypdf._crypt_providers import _fallback
    r, w = PdfReader(str(PDF_WORD)), PdfWriter()
    for p in r.pages:
        w.add_page(p)
    w.encrypt(user_password="", owner_password="x", algorithm="AES-256")
    buf = io.BytesIO()
    w.write(buf)
    dados = buf.getvalue()
    # o pypdf como fica no navegador antes da criptografia chegar
    for mod in [m for n, m in sys.modules.items()
                if n.startswith("pypdf") and not n.startswith("pypdf._crypt_providers._")]:
        for nome in _fallback.__all__ if hasattr(_fallback, "__all__") else dir(_fallback):
            if nome in vars(mod) and not nome.startswith("_") and hasattr(_fallback, nome):
                monkeypatch.setattr(mod, nome, getattr(_fallback, nome))
    with pytest.raises(Exception, match="cryptography"):
        anotacao.gerar(dados, analisar(io.BytesIO(dados))[0])
    pdf.preparar_criptografia()
    achados, _ = analisar(io.BytesIO(dados))
    saida, n = anotacao.gerar(dados, achados)
    assert n > 0 and len(PdfReader(io.BytesIO(saida)).pages) == len(r.pages)


PDF_BOOKTABS = DADOS / "exemplo_latex_booktabs.pdf"


def test_latex_booktabs_sem_marcacoes_falsas():
    """v3.6.6 (TCC real em abnTeX2): tabela booktabs de página inteira com texto nas células, capítulo com o número
    numa linha e o nome na seguinte, parágrafos curtos justificados, '(Figura 1)' e '(FMEA - Failure ...)'.
    Antes: margens, fonte, entrelinhas, citação longa, tabela sem título, parênteses, sigla e numeração falsos."""
    achados, _ = analisar(str(PDF_BOOKTABS))
    st = {a.item: a.status for a in achados}
    for item in ("Margens (cm)", "Fonte do texto (tamanho 12)", "Entrelinhas 1,5 no texto", "Sequência da numeração",
                 "Alinhamento igual nos parágrafos do texto", "Sigla por extenso na primeira menção",
                 "Número da página segue a contagem das folhas"):
        assert st.get(item, OK) == OK, (item, [a.detalhe for a in achados if a.item == item])
    for item in ("Parênteses abertos e fechados", "Citações com mais de 3 linhas", "Tabela/quadro com título",
                 "Cabeçalho repetido em tabela longa", "Recuo de primeira linha igual nos parágrafos"):
        assert st.get(item, OK) == OK, item
    from verificador.documento import Documento
    d = Documento(str(PDF_BOOKTABS))
    titulos = [b.texto for b in d.blocos if b.texto.startswith(("2 ", "3 "))]
    assert "2 Resultados e Discussão" in titulos and "3 Conclusão" in titulos
    assert any(type(b).__name__ == "Tabela" and len(b.linhas_tab) >= 10 for b in d.pdf.blocos)


PDF_USPSC = DADOS / "exemplo_latex_uspsc.pdf"


def test_modelo_uspsc_sem_marcacoes_falsas():
    """v3.7.0 (TCC real de 145 páginas no modelo USPSC/abnTeX2): referência do trabalho com o título em negrito numa
    linha inteira, listas de siglas e de símbolos recuadas, título de apêndice centralizado em duas linhas, folha
    "APÊNDICES" sem número, fonte dentro do título da figura, parágrafo interrompido por figura e por tabela,
    referências alinhadas à esquerda em frente e verso, entidade autora, aspas retas do LaTeX e waypoints."""
    from verificador import AJUSTAR, VERIFICAR
    achados, _ = analisar(str(PDF_USPSC))
    st = {a.item: a for a in achados}
    for item in ("Margens (cm)", "Paginação", "Resumo: referência do trabalho antes do texto",
                 "Resumo: parágrafo único, 150 a 500 palavras", "Abstract: parágrafo único, 150 a 500 palavras",
                 "Resumo: referência do trabalho acima do texto", "Abstract: referência do trabalho acima do texto",
                 "Títulos sem indicativo centralizados", "Toda referência foi citada no texto",
                 "Referências alinhadas à esquerda", "Referência inteira num só parágrafo", "Ordem alfabética",
                 "Toda imagem com título (legenda)", "Parênteses abertos e fechados", "Aspas abertas e fechadas",
                 "Tabela/quadro com título", "Ilustrações: fonte indicada abaixo",
                 "Alinhamento igual nos parágrafos do texto"):
        assert item in st and st[item].status == OK, (item, st.get(item) and st[item].detalhe)
    for item in ("Destaque uniforme em toda a lista", "Títulos centralizados com recuo ou espaços",
                 "Apêndice: título formatado", "Lista de siglas: siglas do texto que faltam na lista"):
        assert item not in st, (item, st[item].detalhe)
    # a fonte escrita dentro do título da figura existe: só "Conferir" (pôr em linha própria)
    assert st["Fonte em linha própria abaixo da ilustração"].status == VERIFICAR
    # o que está errado de verdade continua apontado
    assert st["Ilustrações: título acima da imagem"].status == AJUSTAR
    assert st["Título em destaque"].status == VERIFICAR            # referência sem negrito
    siglas = {t.split(":")[0] for t in st["Sigla por extenso na primeira menção"].trechos}
    assert "TSFC" in siglas and not siglas & {"ABUSE", "MATLAB", "PAJEM"}, siglas
    # parágrafos que continuam depois da figura (na página seguinte) e depois da tabela com fonte
    from verificador.documento import Documento
    d = Documento(str(PDF_USPSC))
    textos = [b.texto for b in d.paragrafos()]
    assert any("motivados pela transição de modo de navegação" in t for t in textos)
    assert any("(essa relação é um pouco mais complexa" in t for t in textos)
    assert any(t.startswith("Figura 1 –") and t.endswith("(Silva, 2020)") for t in textos)


def test_pdf_ja_marcado_nao_soma_notas():
    """v3.7.0: conferir de novo um PDF que já passou pelo verificador troca as notas antigas pelas novas (antes, as
    novas se somavam às antigas, inclusive às que estavam erradas)."""
    from pypdf import PdfReader
    dados = PDF_USPSC.read_bytes()

    def nossas(b):
        return sum(1 for p in PdfReader(io.BytesIO(b)).pages for a in (p.get("/Annots") or [])
                   if str(a.get_object().get("/T", "")) == pdf.AUTOR_NOTAS)
    uma, n1 = anotacao.gerar(dados, analisar(io.BytesIO(dados))[0])
    duas, n2 = anotacao.gerar(uma, analisar(io.BytesIO(uma))[0])
    assert n1 == n2 and nossas(uma) > 0 and nossas(duas) == nossas(uma)


def test_aspas_e_siglas_entre_aspas():
    from verificador.tipografia import _aspas_ok, identificadores_entre_aspas
    assert _aspas_ok('o waypoint "UTGIB” e "PAJEM”') and _aspas_ok("“certo”") and _aspas_ok('"reta"')
    assert _aspas_ok("”LaTeX”") and not _aspas_ok("“aberta sem fechar") and not _aspas_ok("fechada” só")
    assert identificadores_entre_aspas(['até "ABUSE” e “SBBR”, depois “Texto”']) == {"ABUSE", "SBBR"}


def test_desmarcar_no_pdf():
    """v3.6.8: no PDF, desmarcar um trecho tira uma nota; o ponto inteiro tira todas as dele."""
    dados = PDF_WORD.read_bytes()
    ach, _ = analisar(io.BytesIO(dados))
    from verificador.documento import Documento
    ser = serializar(Documento(io.BytesIO(dados)), ach)
    alvo = next(s for s in ser if s["status"] != OK and len(s["locais"]) > 1)
    _, n0 = anotacao.gerar(dados, ach, so_contar=True)
    _, n1 = anotacao.gerar(dados, ach, so_contar=True, desmarcados=[alvo["locais"][0]["k"]])
    saida, n2 = anotacao.gerar(dados, ach, desmarcados=[alvo["chave"]])
    assert n1 == n0 - 1 and n2 == n0 - len(alvo["locais"])
    from pypdf import PdfReader
    notas = sum(1 for p in PdfReader(io.BytesIO(saida)).pages for a in (p.get("/Annots") or [])
                if a.get_object().get("/Subtype") not in ("/Link", "/Popup"))   # destaques, notas e quadros
    assert notas == n2
