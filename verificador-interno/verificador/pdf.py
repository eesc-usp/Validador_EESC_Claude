"""Trabalhos em PDF: a estrutura é remontada a partir do layout das páginas.

O PDF não tem parágrafos, estilos nem seções: só caracteres desenhados em posições. Como fazem os extratores
de estrutura de documentos científicos (GROBID, CERMINE), a leitura usa o que a página mostra — posição,
fonte, tamanho e peso de cada caractere — para:

1. juntar caracteres em linhas (pela linha de base, aceitando sobrescritos e versaletes);
2. separar cabeçalho, rodapé, número de página e notas de rodapé (pelo fio separador);
3. reconhecer tabelas com fios e regiões de figura (imagens e desenhos), com o texto que está dentro delas;
4. juntar linhas em parágrafos (espaço entre linhas, recuo, linha que termina antes da margem, mudança de
   fonte, início de alínea, legenda ou título) e medir alinhamento, recuos e entrelinhas;
5. reconhecer títulos de seção (numeração, negrito ou caixa alta, tamanho).

O resultado é um .docx interno com essas medidas, sobre o qual rodam as mesmas verificações dos arquivos do
Word. Cada caractere do .docx interno guarda de onde veio na página: as marcações voltam ao PDF no lugar
exato, tanto no visualizador quanto no PDF com notas que o aluno recebe.
"""
import base64
import hashlib
import html
import io
import logging
import re
import statistics
import threading
import unicodedata
from collections import Counter, OrderedDict
from dataclasses import dataclass, field
from functools import lru_cache

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt

from .cache import qn

# A leitura de PDF (pdfminer) registra cada objeto lido em nível DEBUG. Onde o registro global está em DEBUG
# (a versão web, no navegador), isso vira centenas de milhares de mensagens: a leitura fica ~100 vezes mais
# lenta e a aba pode travar por falta de memória.
for _nome in ("pdfminer", "pdfplumber", "pypdf", "PIL"):
    logging.getLogger(_nome).setLevel(logging.WARNING)


def _acelerar_pdfminer():
    """Duas economias na leitura (pdfminer), que é a parte mais lenta da análise:
    - as chamadas log.debug(...) do pdfminer (uma por objeto lido, milhões num PDF com gráficos) viram nada;
    - um desenho vetorial pesado guardado como bloco reutilizável (XObject de formulário: gráfico ou mapa
      exportado em PDF e inserido no trabalho, com centenas de milhares de traços e quase nenhum texto) não é
      lido traço a traço: vira uma imagem do mesmo tamanho. Para a verificação é uma figura de qualquer jeito, e
      a leitura dessa página cai de dezenas de segundos para quase nada."""
    import pdfminer
    from pdfminer import pdfinterp
    from pdfminer.pdftypes import list_value, stream_value
    from pdfminer.psparser import literal_name
    nada = (lambda *a, **k: None)
    for nome in ("psparser", "pdfinterp", "pdfparser", "pdfdocument", "pdfpage", "pdftypes", "cmapdb",
                 "pdffont", "converter", "layout", "utils"):
        mod = getattr(pdfminer, nome, None)
        if mod is None:
            try:
                mod = __import__(f"pdfminer.{nome}", fromlist=["log"])
            except ImportError:
                continue
        if isinstance(getattr(mod, "log", None), logging.Logger):
            mod.log.debug = nada
    if getattr(pdfinterp.PDFPageInterpreter, "_verificador", False):
        return
    original = pdfinterp.PDFPageInterpreter.do_Do

    def pesado(xobj):
        r = getattr(xobj, "_pesado", None)
        if r is None:
            try:
                d = xobj.get_data()
            except Exception:
                d = b""
            r = len(d) > 300_000 and len(RE_TEXTO_PDF.findall(d)) < len(d) / 5000
            xobj._pesado = r
        return r

    def do_Do(self, xobjid_arg):
        try:
            xobjid = literal_name(xobjid_arg)
            xobj = stream_value(self.xobjmap[xobjid])
            pular = xobj.get("Subtype") is pdfinterp.LITERAL_FORM and "BBox" in xobj and pesado(xobj)
            if pular:
                bbox = list_value(xobj["BBox"])
                matriz = list_value(xobj.get("Matrix", pdfinterp.MATRIX_IDENTITY))
        except Exception:
            pular = False
        if not pular:
            return original(self, xobjid_arg)
        self.device.begin_figure(xobjid, bbox, matriz)
        self.device.render_image(xobjid, xobj)
        self.device.end_figure(xobjid)

    pdfinterp.PDFPageInterpreter.do_Do = do_Do
    pdfinterp.PDFPageInterpreter._verificador = True


RE_TEXTO_PDF = re.compile(rb"T[jJ]\b")


def precisa_criptografia(dados):
    """PDF protegido (com senha de permissões, em AES) e a biblioteca de criptografia ainda não carregada.
    Na versão web ela só é baixada quando aparece um PDF assim (poupa ~4 MB na abertura do site)."""
    if b"/Encrypt" not in dados:
        return False
    try:
        import cryptography  # noqa: F401
    except ImportError:
        return True
    return False


def preparar_criptografia():
    """Depois de instalada a biblioteca (versão web), entrega-a ao leitor de PDF já carregado."""
    try:
        from cryptography.hazmat.backends import default_backend
        from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
        from pdfminer import pdfdocument
    except ImportError:
        return
    pdfdocument.default_backend, pdfdocument.Cipher = default_backend, Cipher
    pdfdocument.algorithms, pdfdocument.modes = algorithms, modes
    _criptografia_no_pypdf()


def _criptografia_no_pypdf():
    """O pypdf (que monta o PDF com marcações) escolhe a criptografia quando é carregado: sem ela, fica com a
    versão que recusa AES ("cryptography>=3.1 is required"). Troca as funções pelas da biblioteca recém-instalada
    em todos os módulos do pypdf que já as importaram."""
    import sys
    try:
        from pypdf import _crypt_providers as cp
        from pypdf._crypt_providers import _cryptography as nova
    except ImportError:
        return
    trocas = {}
    for nome in cp.__all__:
        velho, novo = getattr(cp, nome, None), getattr(nova, nome, None)
        if novo is not None and velho is not novo:
            trocas[id(velho)] = (nome, novo)
    if not trocas:
        return
    for mod in list(sys.modules.values()):
        if getattr(mod, "__name__", "").startswith("pypdf"):
            for nome_mod, valor in list(vars(mod).items()):
                t = trocas.get(id(valor))
                if t and t[0] == nome_mod:
                    setattr(mod, nome_mod, t[1])


_acelerar_pdfminer()

CM = 72 / 2.54  # pontos por centímetro
ACENTOS = {"´": "́", "`": "̀", "^": "̂", "ˆ": "̂", "~": "̃", "˜": "̃",
           "¨": "̈", "¸": "̧", "˚": "̊", "ˇ": "̌"}
TROCAS = {" ": " ", " ": " ", " ": " ", "­": "-", "‐": "-", "‑": "-",
          "−": "-", "": "•", "": "▪", "": "•", "●": "•"}
RE_NUM_PAG = re.compile(r"^\s*(?:p[áa]g(?:ina)?\.?\s*)?(\d{1,3}|[ivxlcdm]{1,7}|[IVXLCDM]{1,7})"
                        r"(?:\s*(?:de|/)\s*\d{1,4})?\s*$")
RE_INICIO_PAR = re.compile(r"^(?:[a-z]\)\s|\(?[a-z]\)\s|[•▪●◦]\s|\d{1,2}[.)]\s|"
                           r"(?:Figura|Tabela|Quadro|Gr[áa]fico|Fonte|Nota|Fotografia|Mapa|Esquema)\s*\d*\s*[:.\-–—]?\s)")
RE_TITULO_NUM = re.compile(r"^(\d{1,2}(?:\.\d{1,2}){0,4})\.?\s+\S")
RE_LEGENDA = re.compile(r"^(Figura|Tabela|Quadro|Gr[áa]fico|Fonte|Nota|Fotografia|Mapa|Esquema|"
                        r"C[óo]digo|Listagem|Algoritmo|Programa)\b", re.I)
# título ("Figura 3 – ...") ou fonte/nota ("Fonte: ...") de ilustração ou tabela, não uma frase que começa com
# "figura" ("A figura 5 mostra...")
RE_LEGENDA_NUM = re.compile(r"^(?:(?:Figura|Tabela|Quadro|Gr[áa]fico|Fotografia|Mapa|Esquema|C[óo]digo|Listagem|"
                            r"Algoritmo|Programa)\s+\d+(?:\.\d+)?\s*[-–—:.]|(?:Fontes?|Notas?)\s*:)")
MONO = "Monoespaçada (código)"
SEM_NUMERO = {"ERRATA", "AGRADECIMENTOS", "AGRADECIMENTO", "RESUMO", "ABSTRACT", "RESUMEN", "SUMARIO",
              "REFERENCIAS", "REFERENCIAS BIBLIOGRAFICAS", "BIBLIOGRAFIA", "GLOSSARIO", "INDICE",
              "LISTA DE ILUSTRACOES", "LISTA DE FIGURAS", "LISTA DE TABELAS", "LISTA DE QUADROS",
              "LISTA DE GRAFICOS", "LISTA DE ABREVIATURAS E SIGLAS", "LISTA DE ABREVIATURAS", "LISTA DE SIGLAS",
              "LISTA DE SIMBOLOS", "DEDICATORIA", "EPIGRAFE", "APENDICES", "ANEXOS"}


def eh_pdf(dados):
    return isinstance(dados, (bytes, bytearray)) and bytes(dados[:1024]).lstrip().startswith(b"%PDF")


def _borda_esquerda(valores, minimo):
    """Margem esquerda de uma página: o início de linha MAIS À ESQUERDA que se repete em ao menos 'minimo'
    linhas (bins de 1 pt, juntando vizinhos). Não é o mais frequente: numa página com lista ou citação, as linhas
    recuadas podem ser maioria, mas começam depois da margem."""
    c = Counter(round(v) for v in valores)
    for x in sorted(c):
        if c[x] + c[x + 1] + c[x + 2] >= minimo:
            if sum(1 for v in valores if v < x - 0.5) >= 2:
                return None     # linhas mais à esquerda (recuo de 1ª linha em parágrafos curtos): não dá certeza
            perto = [v for v in valores if x - 0.5 <= v <= x + 2.5]
            return float(statistics.median(perto))
    return None


def _chave(s):
    s = unicodedata.normalize("NFD", s)
    return re.sub(r"\s+", " ", "".join(c for c in s if not unicodedata.combining(c)).upper()).strip()


# ====================================================================== caracteres e fontes
@lru_cache(maxsize=512)
def _familia(nome):
    """Nome da fonte no PDF -> (família, negrito, itálico, símbolo)."""
    n = re.sub(r"^[A-Z]{6}\+", "", nome or "")
    b = n.lower().replace(" ", "")
    neg = bool(re.search(r"bold|black|heavy|semibold|demi|medi\b|-medi|cmbx|cmb\d|sfbx|ptmb|phvb|,b\b|-bd\b", b))
    ita = bool(re.search(r"italic|oblique|cmti|cmsl|sfti|sfsl|ptmri|-it\b|,i\b|ital", b))
    simb = bool(re.search(r"symbol|cmsy|cmmi|cmex|msam|msbm|wingding|dingbat|mtsy|stix.*math|cambria.?math|"
                          r"lmmath|euler|rsfs", b))
    if re.search(r"times|tnr|liberationserif|nimbusrom|termes|tinos|^ptm|utm|stixgeneral|stixtwo", b):
        fam = "Times New Roman"
    elif re.search(r"arial|liberationsans|helvetica|nimbussans|heros|arimo|^phv|uhv", b):
        fam = "Arial"
    elif re.search(r"calibri|carlito", b):
        fam = "Calibri"
    elif re.search(r"cambria|caladea", b):
        fam = "Cambria"
    elif re.search(r"mono|courier|consol|inconsolata|menlo|^cmtt|nimbusmon|sourcecode|firacode|jetbrains", b):
        fam = MONO
    elif re.search(r"^cm[a-z]*\d|^lmroman|^lmsans|^sf[a-z]{2}\d|^cmu|latinmodern", b):
        fam = "Latin Modern (LaTeX)"
    else:
        base = re.split(r"[-,]", n)[0]
        base = re.sub(r"(PS)?MT$|PS$", "", base)
        fam = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base).strip() or "?"
    return fam, neg, ita, simb


@dataclass(eq=False)
class Car:
    c: str
    x0: float
    x1: float
    top: float
    bottom: float
    size: float
    fonte: str
    negrito: bool
    italico: bool
    simbolo: bool
    pag: int
    sup: bool = False
    el: int | None = None       # elemento da estrutura do PDF marcado (parágrafo, título...) a que pertence
    art: bool = False           # marcado como "Artifact" (cabeçalho, rodapé, número de página)


def _caracteres(page, pag, estrutura=None):
    out = []
    est = (estrutura or {}).get(pag)
    for ch in page.chars:
        if not ch.get("upright", True):
            continue
        c = ch.get("text") or ""
        if not c or c == "\x00":
            continue
        c = TROCAS.get(c, c)
        if "ﬀ" <= c <= "ﬆ":
            c = unicodedata.normalize("NFKC", c)
        fam, neg, ita, simb = _familia(ch.get("fontname"))
        tam = round(float(ch.get("size") or 0) * 2) / 2
        car = Car(c, ch["x0"], ch["x1"], ch["top"], ch["bottom"], tam, fam, neg, ita, simb, pag)
        if estrutura is not None:
            car.art = ch.get("tag") == "Artifact"
            mc = ch.get("mcid")
            if est and mc is not None:
                car.el = est.get(mc)
        out.append(car)
    return out


# PDF marcado (Word: "Salvar como PDF" com marcas de acessibilidade): cada parágrafo, título, item de lista,
# célula e legenda é um elemento da árvore de estrutura, ligado aos caracteres pelo MCID.
BLOCO_TAGS = {"P", "H", "H1", "H2", "H3", "H4", "H5", "H6", "LI", "LBody", "Lbl", "Caption", "TOCI", "Note",
              "BlockQuote", "Quote", "Title", "TD", "TH", "Footnote", "Endnote", "Index", "Bibliography"}
TITULO_TAG = re.compile(r"^H([1-6])?$")


def _estrutura(pdf):
    """{página: {mcid: id do elemento}} e {id: tipo}. Vazio se o PDF não é marcado ou a árvore não abre."""
    try:
        arvore = pdf.structure_tree
    except Exception:
        return None, {}
    if not arvore:
        return None, {}
    mapa, tipos = {}, {}
    prox = [0]

    def marcar(no, el, pag):
        pag = no.get("page_number", pag)
        for mc in no.get("mcids") or []:
            if pag is not None:
                mapa.setdefault(pag - 1, {}).setdefault(mc, el)
        for f in no.get("children") or []:
            visitar(f, el, pag)

    def visitar(no, el, pag):
        tipo = no.get("type") or ""
        if tipo in BLOCO_TAGS and not (tipo in ("TD", "TH", "LI") and _tem_bloco(no)):
            prox[0] += 1
            el = prox[0]
            tipos[el] = tipo
        marcar(no, el, pag)

    for no in arvore:
        visitar(no, None, None)
    if len(tipos) < 3:
        return None, {}
    return mapa, tipos


def _tem_bloco(no):
    return any((f.get("type") or "") in BLOCO_TAGS - {"Lbl"} or _tem_bloco(f) for f in no.get("children") or [])


# ====================================================================== linhas
@dataclass(eq=False)
class Linha:
    pag: int
    itens: list               # [(caractere, Car)] — espaços inseridos levam um Car no vão
    x0: float = 0
    x1: float = 0
    top: float = 0
    bottom: float = 0
    base: float = 0
    size: float = 0
    fonte: str = ""
    negrito: bool = False
    italico: bool = False
    tipo: str = "corpo"       # corpo | cab | rod | num | nota
    texto: str = ""
    misto: bool = False
    el: int | None = None     # elemento marcado (PDF com estrutura) que domina a linha
    art: bool = False         # todos os caracteres são "Artifact"

    def medir(self):
        cars = [c for _, c in self.itens if _.strip()]
        if not cars:
            return self
        els = Counter(c.el for c in cars if c.el is not None)
        self.el = els.most_common(1)[0][0] if els else None
        self.art = all(c.art for c in cars)
        self.x0, self.x1 = min(c.x0 for c in cars), max(c.x1 for c in cars)
        normais = [c for c in cars if not c.simbolo]
        peso = Counter()
        for c in normais or cars:
            peso[c.size] += 1
        self.size = peso.most_common(1)[0][0]
        prin = [c for c in cars if abs(c.size - self.size) < 0.6] or cars
        self.top = min(c.top for c in prin)
        self.bottom = max(c.bottom for c in prin)
        self.base = statistics.median(c.bottom for c in prin)
        for c in cars:
            if c.size < 0.8 * self.size and c.bottom < self.base - 0.15 * self.size:
                c.sup = True
        fontes = Counter(c.fonte for c in normais) if normais else Counter(c.fonte for c in cars)
        self.fonte = fontes.most_common(1)[0][0]
        letras = [c for c in normais if c.c.isalpha()] or normais or cars
        nb = sum(c.negrito for c in letras)
        self.negrito = nb >= 0.7 * len(letras)
        self.misto = 3 <= nb <= len(letras) - 3   # trecho em negrito no meio de texto normal ("1. Termo: texto")
        self.italico = sum(c.italico for c in letras) >= 0.7 * len(letras)
        self.texto = "".join(s for s, _ in self.itens).strip()
        return self

    @property
    def caixa_alta(self):
        letras = [c for c in self.texto if c.isalpha()]
        return len(letras) >= 3 and all(c.isupper() for c in letras)

    def vao_medio(self):
        vaos = [(c.x1 - c.x0) / (self.size or 12) for s, c in self.itens if s == " "]
        return statistics.median(vaos) if vaos else None

    def esticada(self, normal=0.27):
        """Espaços entre palavras maiores que o normal (linha justificada)."""
        v = self.vao_medio()
        return v is not None and v > normal * 1.1

    def largura_primeira_palavra(self):
        fim = self.x0
        for s, c in self.itens:
            if s.isspace() and fim > self.x0:
                break
            fim = c.x1
        return fim - self.x0


def _juntar_acentos(cars):
    """Acentos desenhados à parte (comum em PDFs do LaTeX) viram o caractere acentuado."""
    usados = set()
    for k, c in enumerate(cars):
        comb = ACENTOS.get(c.c) or (c.c if len(c.c) == 1 and unicodedata.combining(c.c) else None)
        if not comb:
            continue
        meio = (c.x0 + c.x1) / 2
        for j in (k + 1, k - 1, k + 2, k - 2):
            if 0 <= j < len(cars) and j not in usados and cars[j].c.isalpha() and \
                    cars[j].x0 - 0.5 <= meio <= cars[j].x1 + 0.5:
                cars[j].c = unicodedata.normalize("NFC", cars[j].c + comb)
                usados.add(k)
                break
    return [c for k, c in enumerate(cars) if k not in usados]


def _legendas_giradas(page, pag):
    """Página com tabela ou figura girada 90° (página "deitada"): o texto girado não vira linha e a página inteira
    fica como figura. A legenda ("Tabela 4 – ...") está numa das colunas desse texto; lida de cima para baixo
    (ou de baixo para cima, conforme o sentido do giro), volta como uma linha comum da página, para entrar na
    lista de tabelas, na numeração e no título da ilustração."""
    girados = [ch for ch in page.chars if not ch.get("upright", True) and (ch.get("text") or "").strip()]
    if len(girados) < 40 or len(girados) < 0.5 * len(page.chars):
        return []
    colunas = {}
    for ch in girados:
        k = round(ch["x0"] / 2)
        colunas.setdefault(next((c for c in (k, k - 1, k + 1) if c in colunas), k), []).append(ch)
    out = []
    for chs in colunas.values():
        desce = (chs[0].get("matrix") or (0, -1))[1] < 0     # (0, -1, 1, 0): lê-se de cima para baixo
        chs = sorted(chs, key=lambda c: c["top"], reverse=not desce)
        itens, ant = [], None
        for ch in chs:
            fam, neg, ita, simb = _familia(ch.get("fontname"))
            tam = round(float(ch.get("size") or 0) * 2) / 2
            c = Car(TROCAS.get(ch["text"], ch["text"]), ch["x0"], ch["x1"], ch["top"], ch["bottom"], tam, fam, neg,
                    ita, simb, pag)
            if ant is not None:
                vao = (c.top - ant.bottom) if desce else (ant.top - c.bottom)
                if vao > 0.15 * max(tam, 1):
                    itens.append((" ", Car(" ", min(ant.x0, c.x0), max(ant.x1, c.x1), min(ant.bottom, c.top),
                                           max(ant.bottom, c.top), tam, fam, neg, ita, False, pag)))
            itens.append((c.c, c))
            ant = c
        texto = "".join(x for x, _ in itens).strip()
        if RE_LEGENDA.match(texto) and re.match(r"^\w+\s+\d", texto) and len(texto) < 250:
            ln = Linha(pag, itens).medir()
            ln.girada = True
            out.append(ln)
    return sorted(out, key=lambda ln: -ln.x0)[:3]


def _espaco(antes, depois, s):
    return Car(s, antes.x1, max(antes.x1, depois.x0), min(antes.top, depois.top), max(antes.bottom, depois.bottom),
               antes.size, antes.fonte, antes.negrito, antes.italico, False, antes.pag)


def _montar_linha(cars, pag):
    cars = _juntar_acentos(sorted(cars, key=lambda c: (c.x0, c.top)))
    itens, ant, espaco = [], None, 0
    for c in cars:
        if not c.c.strip():
            espaco += ant is not None
            continue
        if ant is not None:
            gap = c.x0 - ant.x1
            if c.c == ant.c and abs(c.x0 - ant.x0) < 0.3 * max(0.5, ant.x1 - ant.x0) and abs(c.top - ant.top) < 1:
                ant.negrito = True        # negrito "falso": o mesmo caractere desenhado duas vezes
                continue
            tam = max(c.size, ant.size)
            if gap > 2.2 * tam:
                itens.append(("\t", _espaco(ant, c, "\t")))
            elif espaco >= 2 and gap > 0.4 * tam:   # dois espaços digitados (o PDF guarda os caracteres)
                vao = _espaco(ant, c, " ")
                itens += [(" ", vao), (" ", vao)]
            elif espaco or gap > 0.15 * tam:
                itens.append((" ", _espaco(ant, c, " ")))
        for s in c.c:
            itens.append((s, c))
        ant, espaco = c, 0
    # sumário e listas: pontilhado até o número da página vira tabulação (como no Word)
    texto = "".join(s for s, _ in itens)
    m = re.search(r"\s*(?:\.\s*){4,}(?=[\divxlcIVXLC]{1,5}\s*$)|\s*…{2,}\s*(?=[\divxlcIVXLC]{1,5}\s*$)", texto)
    if not m:
        # resto de pontilhado do LaTeX (pontos espaçados; às vezes só "." ou ". . .") antes do número da página
        m2 = re.search(r"(?<=[^\s.])\s+(?:\.\s+){1,3}(?=[\divxlcIVXLC]{1,5}\s*$)", texto)
        if m2 and itens[m2.end() - 1][1].x1 - itens[m2.start()][1].x0 > 0.8 * (itens[m2.start()][1].size or 12):
            m = m2
    if m and m.start() > 0:
        a, z = itens[m.start()][1], itens[m.end() - 1][1]
        vao = Car("\t", a.x0, z.x1, a.top, a.bottom, a.size, a.fonte, a.negrito, a.italico, False, a.pag)
        itens = itens[:m.start()] + [("\t", vao)] + itens[m.end():]
    # sumário e listas sem pontilhado: o número no fim, depois de um vão bem maior que os outros
    seps = [k for k, (s, _) in enumerate(itens) if s in " \t"]
    if seps:
        k = seps[-1]
        resto = "".join(s for s, _ in itens[k + 1:])
        outros = [itens[j][1].x1 - itens[j][1].x0 for j in seps[:-1]]
        vao = itens[k][1].x1 - itens[k][1].x0
        tam = itens[k][1].size or 12
        if re.fullmatch(r"[\divxlcIVXLC]{1,5}", resto) and vao > 1.2 * tam and \
                (not outros or vao > 2.5 * statistics.median(outros)):
            itens[k] = ("\t", itens[k][1])
    return Linha(pag, itens).medir()


def _linhas(cars, pag):
    cars = sorted((c for c in cars if c.c.strip() or c.c == " "), key=lambda c: (c.bottom, c.x0))
    grupos = []
    for c in cars:
        alvo = None
        for g in reversed(grupos[-6:]):
            if abs(c.bottom - g["base"]) <= 0.45 * max(g["size"], c.size, 4):
                alvo = g
                break
        if alvo is None:
            grupos.append({"base": c.bottom, "size": c.size if c.c.strip() else 0, "cars": [c]})
        else:
            alvo["cars"].append(c)
            if c.c.strip() and c.size > alvo["size"]:
                alvo["size"], alvo["base"] = c.size, c.bottom
    linhas = [_montar_linha(g["cars"], pag) for g in grupos if any(c.c.strip() for c in g["cars"])]
    return sorted((ln for ln in linhas if ln.texto), key=lambda ln: (ln.top, ln.x0))


# ====================================================================== páginas
@dataclass(eq=False)
class Tabela:
    pag: int
    bbox: tuple
    linhas_tab: list          # [[texto da célula]]
    cars: list                # [[ [Car] por célula ]]
    bordas: dict
    top: float = 0


@dataclass(eq=False)
class Figura:
    pag: int
    bbox: tuple
    top: float = 0


@dataclass(eq=False)
class Pagina:
    n: int
    largura: float
    altura: float
    linhas: list = field(default_factory=list)
    tabelas: list = field(default_factory=list)
    figuras: list = field(default_factory=list)
    separador: float | None = None   # topo do fio das notas de rodapé
    numero: dict | None = None        # {"texto", "x0", "x1", "top", "bottom", "size", "onde"}
    tem_imagem: bool = False


def _dentro(ln, bbox, folga=2):
    x0, top, x1, bottom = bbox
    meio = (ln.top + ln.bottom) / 2
    return top - folga <= meio <= bottom + folga and ln.x0 >= x0 - folga and ln.x1 <= x1 + folga


def _dentro_caixa(b, caixa, folga=2):
    return b[0] >= caixa[0] - folga and b[1] >= caixa[1] - folga and b[2] <= caixa[2] + folga and \
        b[3] <= caixa[3] + folga


def _tabelas(page, n):
    out = []
    if len(page.edges) < 4:   # sem fios, não há tabela com grade (economiza a busca, a parte mais lenta)
        return out
    if len(page.edges) > 20000:  # dezenas de milhares de traços: desenho (mapa, planta), não tabela
        return out
    ys = {round(e["top"]) for e in page.edges if e["orientation"] == "h"}
    xs = {round(e["x0"]) for e in page.edges if e["orientation"] == "v"}
    if len(ys) * len(xs) > 4000:
        # grade densa (papel milimetrado, gráfico, desenho com milhares de traços): não é tabela de dados, e a
        # busca de células ficaria lentíssima (uma tabela de 60 linhas e 15 colunas dá ~1000)
        return out
    try:
        achadas = page.find_tables()
    except Exception:
        return out
    for t in achadas:
        try:
            linhas = t.extract()
        except Exception:
            continue
        if len(linhas) < 2 or max((len(r) for r in linhas), default=0) < 2:
            continue
        n_cel = sum(len(r) for r in linhas)
        cheias = sum(1 for r in linhas for c in r if c and c.strip())
        if n_cel > 1500 or (n_cel > 200 and cheias < 0.1 * n_cel):
            continue   # grade de desenho (papel milimetrado, gráfico), não tabela de dados
        x0, top, x1, bottom = t.bbox
        dentro = [c for c in page.chars if x0 - 2 <= c["x0"] and c["x1"] <= x1 + 2 and
                  top - 2 <= c["top"] and c["bottom"] <= bottom + 2]
        miudos = sum(1 for c in dentro if c.get("size", 12) <= 7.5)
        if dentro and miudos > 0.5 * len(dentro) and cheias < 0.6 * n_cel:
            continue   # moldura e grade de um gráfico (rótulos miúdos, células vazias): é figura, não tabela
        if x1 - x0 < 3 * CM:
            continue
        cars = []
        for row in t.rows:
            linha = []
            for cel in row.cells:
                if cel is None:
                    linha.append([])
                    continue
                cx0, ctop, cx1, cbot = cel
                linha.append([c for c in dentro if cx0 - 1 <= (c["x0"] + c["x1"]) / 2 <= cx1 + 1
                              and ctop - 1 <= (c["top"] + c["bottom"]) / 2 <= cbot + 1])
            cars.append(linha)
        verticais = [e for e in page.edges if e["orientation"] == "v" and x0 - 2 <= e["x0"] <= x1 + 2
                     and e["top"] < bottom and e["bottom"] > top and e["bottom"] - e["top"] > 4]
        horizontais = [e for e in page.edges if e["orientation"] == "h" and top - 2 <= e["top"] <= bottom + 2
                       and e["x1"] - e["x0"] > 4]
        bordas = {
            "left": any(abs(e["x0"] - x0) < 3 for e in verticais),
            "right": any(abs(e["x0"] - x1) < 3 for e in verticais),
            "insideV": any(x0 + 3 < e["x0"] < x1 - 3 for e in verticais),
            "top": any(abs(e["top"] - top) < 3 for e in horizontais),
            "bottom": any(abs(e["top"] - bottom) < 3 for e in horizontais),
            "insideH": sum(1 for e in horizontais if top + 3 < e["top"] < bottom - 3) >= max(1, len(linhas) - 2),
        }
        out.append(Tabela(n, t.bbox, [[(c or "").strip() for c in r] for r in linhas], cars, bordas, top))
    return out


def _vao_maximo(ln):
    """Maior espaço entre palavras da linha (pt). Entre colunas de tabela passa de ~1 eme; no texto corrido não."""
    return max((c.x1 - c.x0 for s_, c in ln.itens if s_ in " \t"), default=0.0)


def _tabelas_abertas(page, n, ja, linhas):
    if sum(1 for e in page.edges if e["orientation"] == "h") < 2:
        return []
    """Tabelas sem traços verticais (padrão IBGE): fios horizontais alinhados com texto em colunas entre eles."""
    fios = sorted((e for e in page.edges if e["orientation"] == "h" and e["x1"] - e["x0"] > 3 * CM),
                  key=lambda e: e["top"])
    grupos = []
    for e in fios:
        if any(t.bbox[1] - 2 <= e["top"] <= t.bbox[3] + 2 for t in ja):
            continue
        g = next((g for g in grupos if abs(g[0]["x0"] - e["x0"]) < 4 and abs(g[0]["x1"] - e["x1"]) < 4
                  and e["top"] - g[-1]["top"] < 26 * CM), None)   # tabela de página inteira: fios bem distantes
        if g is None:
            grupos.append([e])
        elif e["top"] - g[-1]["top"] > 1:
            g.append(e)
    # fios do mesmo alinhamento podem ser de tabelas diferentes: separa onde, entre dois fios, há texto que
    # não é de tabela (legenda, fonte, parágrafo comum)
    divididos = []
    for g in grupos:
        atual = [g[0]]
        for a, b in zip(g, g[1:]):
            entre = [ln for ln in linhas if a["top"] < (ln.top + ln.bottom) / 2 < b["top"]]
            # (linha de dados com colunas pouco espaçadas não tem tabulação, mas tem muitos números)
            perto = b["top"] - a["top"] < 2.5 * CM and len(g) >= 4   # fios a cada linha: é a grade da tabela
            # (parágrafo comum ocupa a largura do fio; a continuação de uma célula longa, só a da coluna — sem
            # isso, uma tabela de texto em estilo booktabs se partia a cada célula de várias linhas)
            fora = any(RE_LEGENDA.match(ln.texto) or (not perto and "\t" not in ln.texto and len(ln.texto) > 45 and
                                                     sum(ch.isdigit() for ch in ln.texto) < 0.15 * len(ln.texto) and
                                                     _vao_maximo(ln) < 0.9 * ln.size and
                                                     ln.x1 - ln.x0 > 0.8 * (b["x1"] - b["x0"]))
                       for ln in entre)
            if fora:
                divididos.append(atual)
                atual = [b]
            else:
                atual.append(b)
        divididos.append(atual)
    out = []
    for g in divididos:
        if len(g) < 2 or g[-1]["top"] - g[0]["top"] < 0.8 * CM:
            continue
        bbox = (g[0]["x0"], g[0]["top"], g[0]["x1"], g[-1]["top"])
        try:
            area = page.crop((bbox[0] - 1, bbox[1] - 1, bbox[2] + 1, bbox[3] + 1))
            linhas = area.extract_table({"vertical_strategy": "text", "horizontal_strategy": "text",
                                         "snap_tolerance": 3, "join_tolerance": 3, "intersection_tolerance": 3})
        except Exception:
            continue
        linhas = [r for r in (linhas or []) if any((c or "").strip() for c in r)]
        if len(linhas) < 2 or max(len(r) for r in linhas) < 2:
            continue
        cars = [[[c for c in area.chars]] + [[] for _ in r[1:]] if k == 0 else [[] for _ in r]
                for k, r in enumerate(linhas)]
        internos = sum(1 for e in g[1:-1])
        bordas = {"top": True, "bottom": True, "left": False, "right": False, "insideV": False,
                  "insideH": internos >= max(1, len(linhas) - 2)}
        out.append(Tabela(n, bbox, [[(c or "").strip() for c in r] for r in linhas], cars, bordas, bbox[1]))
    return out


def _segmentos(ln, com_fim=False):
    """Pedaços da linha separados por tabulação: [(x0, texto)] (ou [(x0, x1, texto)])."""
    out, atual, x0, x1 = [], "", None, None
    for s, c in ln.itens + [("\t", None)]:
        if s == "\t":
            if atual.strip():
                out.append((x0, x1, atual.strip()) if com_fim else (x0, atual.strip()))
            atual, x0 = "", None
            continue
        if x0 is None and s.strip():
            x0 = c.x0
        if s.strip():
            x1 = c.x1
        atual += s
    return out


def _sem_repetidas(tabelas):
    """Tira a tabela que está inteira dentro de outra (ex.: o bloco de linhas sombreadas de uma tabela com fios
    horizontais, achado também como uma "tabela" à parte)."""
    def dentro(a, b):
        return a is not b and a.bbox[0] >= b.bbox[0] - 3 and a.bbox[1] >= b.bbox[1] - 3 and \
            a.bbox[2] <= b.bbox[2] + 3 and a.bbox[3] <= b.bbox[3] + 3
    return [t for i, t in enumerate(tabelas)
            if not any(dentro(t, o) and (not dentro(o, t) or j < i) for j, o in enumerate(tabelas))]


def _parece_grafico(page, t):
    """Moldura e grade de um gráfico achadas como tabela: letras miúdas (rótulos de eixo) e células vazias."""
    x0, top, x1, bottom = t.bbox
    dentro = [c for c in page.chars if x0 - 2 <= c["x0"] and c["x1"] <= x1 + 2 and top - 2 <= c["top"] and
              c["bottom"] <= bottom + 2 and c["text"].strip()]
    cel = [c for r in t.linhas_tab for c in r]
    cheias = sum(1 for c in cel if c and str(c).strip())
    miudos = sum(1 for c in dentro if c.get("size", 12) <= 7.5)
    if not dentro or miudos <= 0.5 * len(dentro) or cheias >= 0.7 * max(1, len(cel)):
        return False
    # (tabela de letra miúda tem muito texto por linha; gráfico tem poucos rótulos espalhados, ou curvas e
    # traços inclinados, que tabela não tem)
    if len(dentro) < 12 * len(t.linhas_tab):
        return True
    inclinados = 0
    for ob in list(page.curves) + list(page.lines):
        if x0 - 2 <= ob["x0"] and ob["x1"] <= x1 + 2 and top - 2 <= ob["top"] and ob["bottom"] <= bottom + 2 and \
                ob["x1"] - ob["x0"] > 1 and ob["bottom"] - ob["top"] > 1:
            inclinados += 1
            if inclinados >= 5:
                return True
    return False


def _tabela_plausivel(linhas_tab):
    """Tabela de dados de verdade: até 30 colunas e 3000 células, e não quase vazia."""
    ncol = max((len(r) for r in linhas_tab), default=0)
    n_cel = sum(len(r) for r in linhas_tab)
    cheias = sum(1 for r in linhas_tab for c in r if c and str(c).strip())
    return ncol <= 30 and n_cel <= 3000 and not (n_cel > 200 and cheias < 0.15 * n_cel)


def _tabelas_de_texto(linhas, n, R):
    """Tabelas sem fio nenhum: 3+ linhas seguidas com colunas alinhadas (como o modo 'text' do pdfplumber)."""
    out, k = [], 0
    while k < len(linhas):
        j = k
        while j < len(linhas) and (j == k or linhas[j].top - linhas[j - 1].bottom < 2.2 * linhas[j].size):
            sg = _segmentos(linhas[j])
            if len(sg) >= 2:
                j += 1
                continue
            # continuação de uma célula: começa na mesma posição de uma coluna (não a primeira) da linha de cima
            if j > k and j + 1 < len(linhas) and len(_segmentos(linhas[j + 1])) >= 2 and \
                    any(abs(sg[0][0] - x) < 3 for x, _ in _segmentos(linhas[j - 1])[1:]):
                j += 1
                continue
            break
        grupo = linhas[k:j]
        if len(grupo) >= 2 and len(_segmentos(grupo[0])) >= 2:
            if len(grupo) == 2 and [round(x) for x, _ in _segmentos(grupo[0])] != \
                    [round(x) for x, _ in _segmentos(grupo[1])]:
                k = max(j, k + 1)
                continue
            segs = [_segmentos(ln) for ln in grupo]
            # sumário e listas: o número da página alinhado na margem direita
            sumario = sum(1 for ln in grupo if abs(ln.x1 - R) < 4 and re.search(r"[\divxlcIVXLC]$", ln.texto))
            # colunas alinhadas pelo início, pelo fim (números) ou pelo centro
            sfim = [_segmentos(ln, True) for ln in grupo]
            marcas = Counter()
            for sg in sfim:
                for a, z, _ in sg[1:]:
                    marcas.update({("i", round(a / 4)), ("f", round(z / 4)), ("c", round((a + z) / 8))})

            def apoio(tipo, v, marcas=marcas):
                return marcas[(tipo, v)] + marcas[(tipo, v - 1)] + marcas[(tipo, v + 1)]
            alinhadas = sum(1 for sg in sfim if all(max(apoio("i", round(a / 4)), apoio("f", round(z / 4)),
                                                        apoio("c", round((a + z) / 8))) >= 2 for a, z, _ in sg[1:]))
            ncols = max(len(sg) for sg in segs)
            iguais_x1 = max(Counter(round(ln.x1 / 2) for ln in grupo).values()) >= 0.8 * len(grupo)
            num_fim = sum(1 for sg in segs if re.fullmatch(r"[\divxlcIVXLC]{1,5}", sg[-1][1])) >= 0.8 * len(grupo)
            if ncols == 2 and iguais_x1 and num_fim:
                sumario = len(grupo)               # sumário ou lista de ilustrações
            # sumário em 3 colunas: indicativo da seção, título, número da página
            if sum(1 for sg in segs if len(sg) >= 2 and re.fullmatch(r"\d{1,2}(\.\d{1,2})*\.?", sg[0][1]) and
                   re.fullmatch(r"[\divxlcIVXLC]{1,5}", sg[-1][1])) >= 0.6 * len(grupo):
                sumario = len(grupo)
            # 2 colunas sem fio nenhum costumam ser listas (siglas, símbolos); só vira tabela com legenda perto
            legenda = any(re.match(r"^(Tabela|Quadro)\s+\d", ln.texto) for ln in linhas
                          if -3 * CM < grupo[0].top - ln.bottom < 2.5 * CM or -3 * CM < ln.top - grupo[-1].bottom < 2.5 * CM)
            if sumario < 0.8 * len(grupo) and alinhadas >= 0.7 * len(grupo) and (ncols >= 3 or legenda):
                cols = sorted({round(x / 4) for sg in segs for x, _ in sg})
                cols_x = []
                for c in cols:
                    if not cols_x or c - cols_x[-1] > 2:
                        cols_x.append(c)
                tab = []
                for sg in segs:
                    if len(sg) == 1 and tab:   # continuação de célula
                        idx = min(range(len(cols_x)), key=lambda i: abs(cols_x[i] - round(sg[0][0] / 4)))
                        tab[-1][idx] = (tab[-1][idx] + " " + sg[0][1]).strip()
                        continue
                    row = [""] * len(cols_x)
                    for x, t in sg:
                        idx = min(range(len(cols_x)), key=lambda i: abs(cols_x[i] - round(x / 4)))
                        row[idx] = (row[idx] + " " + t).strip()
                    tab.append(row)
                bbox = (min(ln.x0 for ln in grupo), grupo[0].top, max(ln.x1 for ln in grupo), grupo[-1].bottom)
                bordas = {x: False for x in ("top", "bottom", "left", "right", "insideH", "insideV")}
                t = Tabela(n, bbox, tab, [[[] for _ in r] for r in tab], bordas, bbox[1])
                if not _tabela_plausivel(tab):
                    k = max(j, k + 1)
                    continue   # rótulos soltos de um gráfico ou mapa, não tabela
                for ln in grupo:
                    ln.tipo = "tabela"
                out.append(t)
        k = max(j, k + 1)
    return out


def _agrupar(caixas, folga=6, celula=24.0):
    """Junta as caixas que se tocam (ou ficam a até 'folga' pt), repetindo até estabilizar. Usa uma grade para
    só comparar vizinhas: uma página com milhares de traços (gráfico, mapa) não trava a leitura."""
    while True:
        n = len(caixas)
        pai = list(range(n))

        def raiz(i, pai=pai):
            while pai[i] != i:
                pai[i] = pai[pai[i]]
                i = pai[i]
            return i

        grade = {}
        for i, (x0, top, x1, bottom, _) in enumerate(caixas):
            cx0, cx1 = int((x0 - folga) // celula), int((x1 + folga) // celula)
            cy0, cy1 = int((top - folga) // celula), int((bottom + folga) // celula)
            vistos = set()
            for gx in range(cx0, cx1 + 1):
                for gy in range(cy0, cy1 + 1):
                    for j in grade.get((gx, gy), ()):
                        if j in vistos:
                            continue
                        vistos.add(j)
                        b = caixas[j]
                        if x0 - folga <= b[2] and b[0] - folga <= x1 and top - folga <= b[3] and b[1] - folga <= bottom:
                            ri, rj = raiz(i), raiz(j)
                            if ri != rj:
                                pai[ri] = rj
                    grade.setdefault((gx, gy), []).append(i)
        grupos = {}
        for i, c in enumerate(caixas):
            g = grupos.setdefault(raiz(i), [c[0], c[1], c[2], c[3], 0])
            g[0], g[1], g[2], g[3] = min(g[0], c[0]), min(g[1], c[1]), max(g[2], c[2]), max(g[3], c[3])
            g[4] += c[4]
        caixas = list(grupos.values())
        if len(caixas) == n:
            return caixas


def _figuras(page, n, tabelas):
    """Regiões de imagem e de desenho (gráficos vetoriais), fora das tabelas."""
    W, H = page.width, page.height
    caixas = []
    for im in page.images:
        if im["x1"] - im["x0"] >= 0.8 * CM and im["bottom"] - im["top"] >= 0.8 * CM:
            caixas.append([im["x0"], im["top"], im["x1"], im["bottom"], 3])
    for ob in list(page.curves) + list(page.rects) + list(page.lines):
        x0, top, x1, bottom = ob["x0"], ob["top"], ob["x1"], ob["bottom"]
        if x1 - x0 > 0.85 * W and bottom - top > 0.5 * H:
            continue  # moldura da página
        if any(t.bbox[0] - 2 <= x0 and x1 <= t.bbox[2] + 2 and t.bbox[1] - 2 <= top and bottom <= t.bbox[3] + 2
               for t in tabelas):
            continue
        caixas.append([x0, top, x1, bottom, 1])
    caixas = _agrupar(caixas)
    return [Figura(n, tuple(c[:4]), c[1]) for c in caixas
            if c[4] >= 3 and c[2] - c[0] >= 1.5 * CM and c[3] - c[1] >= 1.2 * CM]


def _fios_de_nota(page):
    """Fios curtos na metade de baixo da página: candidatos a separador das notas de rodapé (top, x0)."""
    out = []
    for ob in list(page.lines) + list(page.rects):
        alt = ob["bottom"] - ob["top"]
        larg = ob["x1"] - ob["x0"]
        if alt <= 1.6 and 1.2 * CM <= larg <= 9 * CM and ob["top"] > 0.4 * page.height:
            out.append((ob["top"], ob["x0"]))
    return out


def _separador_notas(fios, L):
    cands = [top for top, x0 in fios if L is None or abs(x0 - L) < 1.2 * CM]
    return max(cands) if cands else None


# ====================================================================== leitura
@dataclass(eq=False)
class Paragrafo:
    linhas: list
    nova_pagina: bool = False      # começa numa página nova depois de uma página que não estava cheia
    props: dict = field(default_factory=dict)
    texto: str = ""
    mapa: list = field(default_factory=list)    # Car de cada caractere de .texto
    fatias: list = field(default_factory=list)  # (linha, início, fim) em .texto
    nivel: int | None = None

    @property
    def pag(self):
        return self.linhas[0].pag if self.linhas else getattr(self, "pag_vazia", None)


class LeituraPDF:
    """Leitura completa de um PDF: páginas, blocos remontados (na ordem do .docx interno) e medidas."""

    def __init__(self, dados, _em_partes=False):
        self.dados = bytes(dados)
        if not _em_partes:
            for _ in self._etapas():
                pass

    def _etapas(self):
        """Lê o PDF, devolvendo (etapa, total, descrição) a cada página e a cada fase."""
        import pdfplumber
        self.paginas = []
        self.tex = False
        cars_total = 0
        with pdfplumber.open(io.BytesIO(self.dados)) as pdf:
            meta = pdf.metadata or {}
            prod = f"{meta.get('Producer', '')} {meta.get('Creator', '')}"
            self.produtor = prod.strip()
            self.tex = bool(re.search(r"tex\b|latex|pdftex|luatex|xetex|overleaf", prod, re.I))
            estrutura, self.tipos_el = _estrutura(pdf)
            self.marcado = estrutura is not None
            total = len(pdf.pages) + 3
            for n, page in enumerate(pdf.pages):
                pg = Pagina(n, float(page.width), float(page.height))
                cars = _caracteres(page, n, estrutura)
                cars_total += len(cars)
                pg.tem_imagem = bool(page.images)
                pg.linhas = _linhas(cars, n)
                pg.tabelas = _tabelas(page, n)
                pg.tabelas += _tabelas_abertas(page, n, pg.tabelas, pg.linhas)
                pg.tabelas = _sem_repetidas([t for t in pg.tabelas if _tabela_plausivel(t.linhas_tab) and
                                             not _parece_grafico(page, t)])
                pg.figuras = _figuras(page, n, pg.tabelas)
                pg.linhas += _legendas_giradas(page, n)
                pg._fios = _fios_de_nota(page)
                self.paginas.append(pg)
                page.close()   # libera a memória da página (PDFs grandes no navegador)
                yield n + 1, total, f"página {n + 1} de {len(pdf.pages)}"
        self.sem_texto = cars_total < 50
        self._medir()
        for pg in self.paginas:
            pg.separador = _separador_notas(pg._fios, self.L.get(pg.n))
            del pg._fios
        self._classificar()
        self._medir()
        yield total - 2, total, "separando cabeçalho, notas e tabelas"
        self.blocos = self._paragrafos()
        self._propriedades()
        self._titulos()
        yield total - 1, total, "montando parágrafos e títulos"
        self.docx = self._gerar_docx()
        yield total, total, "pronto"

    # ------------------------------------------------------------------ medidas
    def _medir(self):
        corpo = [ln for pg in self.paginas for ln in pg.linhas if ln.tipo == "corpo"]
        peso = Counter()
        for ln in corpo:
            peso[ln.size] += len(ln.texto)
        self.tam_corpo = peso.most_common(1)[0][0] if peso else 12.0
        # LaTeX reconhecido também pela fonte (o PDF pode ter sido regravado por outro programa)
        fams = Counter(ln.fonte for pg in self.paginas for ln in pg.linhas if ln.tipo == "corpo")
        if fams and fams.most_common(1)[0][0] == "Latin Modern (LaTeX)":
            self.tex = True
        self.L, self.R = {}, {}

        def moda(valores, minimo):
            """Posição mais frequente (bins de 1 pt, juntando vizinhos) se tiver apoio suficiente."""
            c = Counter(round(v) for v in valores)
            if not c:
                return None
            melhor = max(c, key=lambda x: (c[x] + c[x - 1] + c[x + 1], c[x]))
            if c[melhor] + c[melhor - 1] + c[melhor + 1] < minimo:
                return None
            perto = [v for v in valores if abs(v - melhor) <= 1.5]
            return float(statistics.median(perto))

        def borda_direita(valores):
            """Maior x1 que tenha ao menos 2 outras linhas terminando até 4 pt antes (margem direita)."""
            vs = sorted(valores, reverse=True)
            for k, v in enumerate(vs):
                if sum(1 for w in vs[k + 1:k + 12] if v - w <= 4) >= 2:
                    return float(v)
            return None

        cheias = {pg.n: [ln for ln in pg.linhas if ln.tipo == "corpo" and abs(ln.size - self.tam_corpo) < 1.1
                         and ln.x1 - ln.x0 > 0.45 * pg.largura] for pg in self.paginas}
        larg0 = self.paginas[0].largura if self.paginas else 595
        por_par = {k: [ln for n, v in cheias.items() if n % 2 == k for ln in v] for k in (0, 1)}
        todas = por_par[0] + por_par[1]
        gL = moda([ln.x0 for ln in todas], 1) or 3 * CM
        gR = borda_direita([ln.x1 for ln in todas]) or larg0 - 2 * CM
        parL = {k: moda([ln.x0 for ln in por_par[k]], 5) or gL for k in (0, 1)}
        parR = {k: borda_direita([ln.x1 for ln in por_par[k]]) or gR for k in (0, 1)}
        if abs(parL[0] - parL[1]) <= 0.5 * CM:      # margens iguais nas páginas pares e ímpares
            parL = {0: gL, 1: gL}
            parR = {0: gR, 1: gR}
        firmes, fracas = {}, {}
        for pg in self.paginas:
            v = cheias[pg.n]
            k = pg.n % 2
            L = moda([ln.x0 for ln in v], 3)
            R = moda([ln.x1 for ln in v], 3)
            # Página com muitas linhas começando no mesmo ponto: a margem dela é essa, mesmo que difira das outras
            # (trabalho que muda a margem no meio). Antes valia o padrão das páginas pares/ímpares, e um trecho com
            # margem errada contaminava as páginas certas (e, com elas, centralização, recuos e alinhamento).
            firme = _borda_esquerda([ln.x0 for ln in v], 5)
            # lista de siglas ou de símbolos ("ACC<tab>Centro de Controle de Área"): a coluna da sigla pode ser
            # recuada (abnTeX2); a margem da página é a das vizinhas
            linhas_pg = [ln for ln in pg.linhas if ln.tipo == "corpo" and ln.texto.strip()]
            if len(linhas_pg) >= 5 and \
                    sum(1 for ln in linhas_pg if re.match(r"^\S{1,15}\t", ln.texto)) >= 0.6 * len(linhas_pg):
                firme, L = None, None
            if firme is not None:
                self.L[pg.n] = firme
                firmes[pg.n] = firme
            else:
                self.L[pg.n] = L if L is not None and abs(L - parL[k]) < 0.5 * CM else parL[k]
                fracas[pg.n] = L
            if R is not None and any(ln.x1 > R + 1.5 for ln in v):
                R = None                            # linhas passam da "coluna": texto alinhado à esquerda
            self.R[pg.n] = R if R is not None and abs(R - parR[k]) < 0.5 * CM else parR[k]
        # Se as páginas medidas de mesma paridade não concordam entre si (a margem muda no meio do trabalho):
        # - página só de lista ou recuos (todas as linhas mais à direita que as vizinhas dos dois lados): vale a
        #   margem das vizinhas;
        # - página com pouco texto: vale a página medida mais próxima, não o valor mais comum do documento.
        for k in (0, 1):
            ref = {n: x for n, x in firmes.items() if n % 2 == k}
            if len(ref) < 2 or max(ref.values()) - min(ref.values()) <= 0.5 * CM:
                continue
            ordem = sorted(ref)
            for i, n in enumerate(ordem):
                if 0 < i < len(ordem) - 1:
                    lados = max(ref[ordem[i - 1]], ref[ordem[i + 1]])
                    if ref[n] > lados + 0.5 * CM:
                        self.L[n] = lados
            for n, L in fracas.items():
                if n % 2 != k:
                    continue
                viz = ref[min(ref, key=lambda m: (abs(m - n), m))]
                self.L[n] = L if L is not None and abs(L - viz) < 0.5 * CM else viz
        # entrelinhas típica por tamanho de fonte
        dif = {}
        for pg in self.paginas:
            ls = [ln for ln in pg.linhas if ln.tipo == "corpo"]
            for a, b, c in zip(ls, ls[1:], ls[2:]):
                d1, d2 = b.base - a.base, c.base - b.base
                if abs(a.size - b.size) < 0.6 and abs(b.size - c.size) < 0.6 and abs(d1 - d2) < 1 and \
                        0.95 * a.size <= d1 <= 2.7 * a.size and abs(a.x0 - self.L[pg.n]) < 2.5 * CM:
                    dif.setdefault(a.size, Counter())[round(d1 * 2) / 2] += 1
        self.passo = {s: c.most_common(1)[0][0] for s, c in dif.items() if sum(c.values()) >= 2}

    def passo_de(self, tam):
        if tam in self.passo:
            return self.passo[tam]
        perto = [s for s in self.passo if abs(s - tam) <= 1]
        if perto:
            s = min(perto, key=lambda s: abs(s - tam))
            return self.passo[s] * tam / s
        base = self.passo.get(self.tam_corpo)
        return base * tam / self.tam_corpo if base else 1.5 * 1.15 * tam

    # ------------------------------------------------------------------ cabeçalho, rodapé, notas, tabelas
    def _classificar(self):
        n_pag = len(self.paginas)
        repet = Counter()
        for pg in self.paginas:
            for ln in pg.linhas[:2] + pg.linhas[-2:]:
                if ln.top < 0.14 * pg.altura or ln.bottom > 0.88 * pg.altura:
                    repet[(re.sub(r"\d+", "#", _chave(ln.texto)), round(ln.top / 4))] += 1
        for pg in self.paginas:
            ls = pg.linhas
            if not ls:
                continue
            # número de página: primeira ou última linha, isolada, perto da borda
            for ln, onde in ((ls[0], "topo"), (ls[-1], "base")):
                perto = ln.top < 0.16 * pg.altura if onde == "topo" else ln.bottom > 0.84 * pg.altura
                if not perto or RE_LEGENDA.match(ln.texto.strip()):
                    continue
                # número de capítulo numa linha e o nome na seguinte ("4" / "Resultados", em negrito): não é
                # número de página
                if onde == "topo" and ln.negrito and len(ls) > 1 and ls[1].negrito and \
                        0 < ls[1].base - ln.base < 3 * max(ln.size, ls[1].size) and abs(ls[1].x0 - ln.x0) < 0.3 * CM:
                    continue
                m = RE_NUM_PAG.match(ln.texto)
                fim = re.search(r"(?:^|\s)(\d{1,3})\s*$", ln.texto)
                if m or (fim and len(ls) > 1 and repet[(re.sub(r"\d+", "#", _chave(ln.texto)),
                                                        round(ln.top / 4))] >= 3):
                    ln.tipo = "num" if m else ("cab" if onde == "topo" else "rod")
                    pg.numero = {"texto": (m.group(1) if m else fim.group(1)), "x0": ln.x0, "x1": ln.x1,
                                 "top": ln.top, "bottom": ln.bottom, "size": ln.size, "onde": onde}
                    break
            if self.marcado:
                # PDF marcado: cabeçalho, rodapé e número de página vêm como "Artifact"
                for ln in ls:
                    if ln.tipo != "corpo" or not ln.art:
                        continue
                    if ln.top < 0.16 * pg.altura or ln.bottom > 0.84 * pg.altura:
                        m = RE_NUM_PAG.match(ln.texto)
                        if m and pg.numero is None:
                            ln.tipo = "num"
                            pg.numero = {"texto": m.group(1), "x0": ln.x0, "x1": ln.x1, "top": ln.top,
                                         "bottom": ln.bottom, "size": ln.size,
                                         "onde": "topo" if ln.top < 0.5 * pg.altura else "base"}
                        else:
                            ln.tipo = "cab" if ln.top < 0.5 * pg.altura else "rod"
            for ln in ls:
                if ln.tipo != "corpo":
                    continue
                if self.marcado and ln.el is not None and not ln.art:
                    continue   # texto marcado como conteúdo (parágrafo, título...) não é cabeçalho nem rodapé
                if RE_LEGENDA.match(ln.texto.strip()):
                    continue   # "Figura 3 – ..." / "Fonte: ..." no pé de várias páginas é legenda, não rodapé
                if (ln.top < 0.14 * pg.altura or ln.bottom > 0.88 * pg.altura) and n_pag >= 4 and \
                        repet[(re.sub(r"\d+", "#", _chave(ln.texto)), round(ln.top / 4))] >= max(3, n_pag // 4) and \
                        ln in (ls[:2] + ls[-2:]):
                    ln.tipo = "cab" if ln.top < 0.5 * pg.altura else "rod"
            if pg.separador is not None:
                for ln in ls:
                    if ln.tipo == "corpo" and ln.top > pg.separador - 1 and ln.size <= self.tam_corpo - 0.9:
                        ln.tipo = "nota"
            self._codigo(pg, ls)
            for t in pg.tabelas:
                for ln in ls:
                    # (entre os fios da tabela; a linha pode passar um pouco da borda: tabela um pouco mais larga
                    # que os fios, comum no LaTeX)
                    x0_, top_, x1_, bot_ = t.bbox
                    if ln.tipo == "corpo" and (_dentro(ln, t.bbox) or (
                            top_ - 2 <= (ln.top + ln.bottom) / 2 <= bot_ + 2 and ln.x0 >= x0_ - 2 and
                            ln.x1 <= x1_ + 0.5 * CM and not RE_LEGENDA.match(ln.texto.strip()))):
                        ln.tipo = "tabela"
            pg.tabelas += _tabelas_de_texto([ln for ln in ls if ln.tipo == "corpo"], pg.n,
                                            self.R.get(pg.n, pg.largura - 2 * CM))
            # vão largo que sobrou numa linha justificada de poucas palavras: é espaço, não coluna
            for ln in ls:
                if ln.tipo != "corpo" or "\t" not in ln.texto or re.search(r"\t\s*[\divxlcIVXLC]{1,5}$", ln.texto):
                    continue
                vaos = [c.x1 - c.x0 for s_, c in ln.itens if s_ in " \t"]
                cheia = ln.x0 <= self.L.get(pg.n, 0) + 1.5 * CM and ln.x1 >= self.R.get(pg.n, 1e9) - 3
                if cheia and len(vaos) >= 2 and min(vaos) > 0.6 * max(vaos):
                    ln.itens = [(" " if s_ == "\t" else s_, c) for s_, c in ln.itens]
                    ln.medir()
            self._tabelas_ou_figuras(pg, ls)
            larg_texto = (self.R.get(pg.n, pg.largura - 2 * CM) - self.L.get(pg.n, 3 * CM)) if hasattr(self, "L") \
                else pg.largura * 0.7
            boas = []
            for f in pg.figuras:
                dentro = [ln for ln in ls if ln.tipo == "corpo" and _dentro(ln, f.bbox, 1) and
                          not RE_LEGENDA.match(ln.texto.strip())]   # (legenda e fonte ficam fora da figura)
                if any(ln.x1 - ln.x0 > 0.7 * larg_texto and ln.size >= self.tam_corpo - 0.6 for ln in dentro):
                    continue  # caixa de texto ou sombreado, não figura
                # letra miúda dentro do gráfico que outra etapa tomou por tabela, equação ou nota (legenda de
                # séries, eixos): é texto da figura
                dentro += [ln for ln in ls if ln.tipo in ("tabela", "equacao", "nota") and _dentro(ln, f.bbox, 1)
                           and ln.size <= self.tam_corpo - 1.5 and not RE_LEGENDA.match(ln.texto.strip())]
                for ln in dentro:
                    ln.tipo = "figura"
                pg.tabelas[:] = [t for t in pg.tabelas if not _dentro_caixa(t.bbox, f.bbox, 2)
                                 or any(ln.tipo == "tabela" and _dentro_caixa((ln.x0, ln.top, ln.x1, ln.bottom),
                                                                              t.bbox, 1) for ln in ls)]
                # rótulos do gráfico logo fora da caixa (eixos, meses, valores): letra pequena ou só números,
                # sem ser título, fonte ou nota da ilustração
                x0, y0, x1, y1 = f.bbox
                for ln in ls:
                    if ln.tipo != "corpo" or not (x0 - 1.5 * CM <= ln.x0 and ln.x1 <= x1 + 1.5 * CM and
                                                  y0 - 1.0 * CM <= ln.top and ln.bottom <= y1 + 1.0 * CM):
                        continue
                    t = ln.texto.strip()
                    if RE_LEGENDA.match(t) or re.match(r"^(Fonte|Nota|Legenda)\b", t, re.I) or len(t) > 90:
                        continue
                    numerico = re.fullmatch(r"[\d\s.,%\t()R$€-]+", t) is not None
                    subtitulo = re.match(r"^\([a-z]\)\s", t) is not None   # "(a) Carga líquida." de subfigura
                    if numerico or subtitulo or (ln.size <= self.tam_corpo - 1.5 and len(t) <= 60):
                        ln.tipo = "figura"
                boas.append(f)
            # legenda de subfigura numa linha só para várias figuras lado a lado ("(a) Modelo 1.\t(b) Modelo 2.")
            for ln in ls:
                if ln.tipo != "corpo" or not re.match(r"^\([a-z]\)\s", ln.texto.strip()) or len(ln.texto) > 120:
                    continue
                perto = [f.bbox for f in boas if f.bbox[1] - 1.0 * CM <= ln.top and ln.bottom <= f.bbox[3] + 1.0 * CM]
                if perto and min(b[0] for b in perto) - 1.5 * CM <= ln.x0 and \
                        ln.x1 <= max(b[2] for b in perto) + 1.5 * CM:
                    ln.tipo = "figura"
            pg.figuras = boas

    def _codigo(self, pg, ls):
        """Trechos de código-fonte (fonte monoespaçada): não são texto nem tabela. Cada bloco vira uma
        "figura" (ilustração com título "Código N", "Algoritmo N"...)."""
        grupo = []

        def fechar():
            if grupo:
                x0 = min(ln.x0 for ln in grupo)
                x1 = max(ln.x1 for ln in grupo)
                pg.figuras.append(Figura(pg.n, (x0, grupo[0].top, x1, grupo[-1].bottom), grupo[0].top))
                pg.tabelas[:] = [t for t in pg.tabelas
                                 if not (t.bbox[1] >= grupo[0].top - 30 and t.bbox[3] <= grupo[-1].bottom + 30)]
            grupo.clear()
        for ln in ls:
            letras = [c for s_, c in ln.itens if s_.strip() and not s_.isdigit()] or \
                [c for s_, c in ln.itens if s_.strip()]
            parte = sum(c.fonte == MONO for c in letras) / max(1, len(letras))
            # (sem contar o número da linha; palavra de código no meio do texto não conta)
            mono = ln.tipo in ("corpo", "tabela") and letras and parte >= (0.5 if grupo else 0.85)
            if mono or (grupo and ln.tipo == "corpo" and re.fullmatch(r"\d{1,4}", ln.texto.strip())):
                ln.tipo = "codigo"
                grupo.append(ln)
            elif ln.tipo == "corpo":
                fechar()
        fechar()
        # moldura de uma listagem (caixa em volta do código, comum no LaTeX) que foi lida como tabela: se a maior
        # parte das linhas dentro dela é código, não é tabela nem quadro
        def dentro(ln, bb):
            return bb[1] - 2 <= (ln.top + ln.bottom) / 2 <= bb[3] + 2 and ln.x1 > bb[0] and ln.x0 < bb[2]
        for t in list(pg.tabelas):
            ls_t = [ln for ln in ls if dentro(ln, t.bbox) and ln.texto.strip()]
            cod = [ln for ln in ls_t if ln.tipo == "codigo"]
            if ls_t and len(cod) >= 0.5 * len(ls_t):
                pg.tabelas.remove(t)

    def _tabelas_ou_figuras(self, pg, ls):
        """Grade achada como tabela que é, na verdade, gráfico ou equação. Decide pelo título logo acima
        (ABNT: toda tabela e quadro têm título): embaixo de "Figura N" é gráfico; sem título de tabela, com
        símbolos de fórmula ou quase só células vazias, é equação ou desenho."""
        mantidas = []
        for t in pg.tabelas:
            x0, top, x1, bottom = t.bbox
            acima = [ln for ln in ls if RE_LEGENDA.match(ln.texto.strip()) and not ln.texto.startswith("Fonte")
                     and ln.bottom <= top + 6 and top - ln.bottom < 4 * CM]
            palavra = _chave(max(acima, key=lambda ln: ln.bottom).texto.split()[0]) if acima else ""
            cel = [str(c) for r in t.linhas_tab for c in r]
            cheias = sum(1 for c in cel if c.strip()) / max(1, len(cel))
            texto = " ".join(cel)
            formula = "(cid:" in texto or len(re.findall(r"[=+−∑∫√≤≥∆Δαβγηλρσπ]", texto)) >= 3
            de_figura = palavra.startswith(("FIGURA", "GRAFICO", "FOTOGRAFIA", "MAPA", "DESENHO", "ESQUEMA",
                                             "FLUXOGRAMA", "ORGANOGRAMA", "IMAGEM", "PLANTA", "CODIGO",
                                             "LISTAGEM", "ALGORITMO", "PROGRAMA"))
            de_tabela = palavra.startswith(("TABELA", "QUADRO"))
            continuacao = not acima and top < 0.25 * pg.altura and cheias >= 0.5
            # (alguma linha toda preenchida com palavras: cabeçalho ou linha de dados de uma tabela de verdade)
            cabecalho = any(len(r) >= 2 and all(str(c).strip() for c in r) and sum(len(str(c)) for c in r) > 8
                            for r in t.linhas_tab[:3])
            if de_tabela or continuacao or (not de_figura and not formula and (cheias >= 0.5 or cabecalho)):
                mantidas.append(t)
                continue
            for ln in ls:
                if ln.tipo in ("corpo", "tabela") and _dentro(ln, t.bbox) and not RE_LEGENDA.match(ln.texto.strip()):
                    ln.tipo = "equacao" if formula and not de_figura else "figura"
            if de_figura or not formula:
                pg.figuras.append(Figura(pg.n, t.bbox, top))
        pg.tabelas = mantidas

    # ------------------------------------------------------------------ parágrafos
    def _centrada(self, ln):
        L, R = self.L[ln.pag], self.R[ln.pag]
        esq, dir_ = ln.x0 - L, R - ln.x1
        destaque = ln.negrito or ln.caixa_alta or abs(ln.size - self.tam_corpo) > 0.9
        tol = max(0.3 * CM, 0.02 * (R - L)) * (2 if destaque else 1)
        if esq < 0.2 * CM or dir_ < 0.2 * CM or abs(esq - dir_) > tol:
            return False
        # linha comum de texto que, por acaso, ficou com folgas parecidas dos dois lados (recuo de 1ª linha)
        return destaque or (ln.x1 - ln.x0) < 0.75 * (R - L)

    def _cheia_simetrica(self, ln):
        """Linha que ocupa quase toda a largura, com a mesma folga dos dois lados: num título centralizado longo, a
        1ª linha fica assim ("APÊNDICE A – MODELAGEM COMPUTACIONAL DOS PARÂMETROS DO" / "E195-E1")."""
        L, R = self.L[ln.pag], self.R[ln.pag]
        esq, dir_ = ln.x0 - L, R - ln.x1
        return -0.15 * CM < esq < 0.8 * CM and -0.15 * CM < dir_ < 0.8 * CM and abs(esq - dir_) < 0.25 * CM

    def _titulo_centralizado_longo(self, ls):
        """Título em mais de uma linha, centralizado, com as linhas de cima ocupando a largura toda."""
        return len(ls) >= 2 and self._titulo_provavel(ls[0]) and self._centrada(ls[-1]) and \
            all(self._centrada(ln) or self._cheia_simetrica(ln) for ln in ls[:-1])

    def _titulo_provavel(self, ln):
        t = ln.texto
        if "\t" in t or len(t) > 150 or RE_LEGENDA.match(t) or re.search(r"\s[\divxlcIVXLC]{1,4}$", t):
            return False
        k = _chave(re.sub(r"^\W+|\W+$", "", t))
        if k in SEM_NUMERO or re.match(r"^(APENDICE|ANEXO)\s+[A-Z]{1,2}\b", k):
            return ln.negrito or ln.caixa_alta or ln.size >= self.tam_corpo + 1
        m = RE_TITULO_NUM.match(t)
        if not m:
            return False
        nivel = m.group(1).count(".") + 1
        if ln.negrito or ln.caixa_alta or ln.size >= self.tam_corpo + 1:
            return True
        return nivel >= 2 and len(t) <= 100 and not t.rstrip().endswith((".", ";", ","))

    def _quebra(self, p, c, cur, prox=None):
        if self.marcado and p.el is not None and c.el is not None:
            # PDF marcado: o próprio arquivo diz de que parágrafo é cada linha. Na troca de página alguns
            # programas (LibreOffice) abrem um elemento novo para o resto do parágrafo: aí decidem as regras
            if p.el == c.el or c.pag == p.pag:
                return p.el != c.el
        # título de capítulo com o número numa linha e o nome na seguinte ("4" / "Resultados e Discussão", estilo
        # de capítulo do LaTeX): um título só, "4 Resultados e Discussão"
        if len(cur) == 1 and re.fullmatch(r"\d{1,2}", p.texto.strip()) and p.negrito and c.negrito and \
                c.pag == p.pag and 0 < c.base - p.base < 3 * max(p.size, c.size) and abs(c.x0 - p.x0) < 0.3 * CM:
            return False
        if abs(c.size - p.size) > 0.8:
            return True
        if self._refs and c.pag == p.pag:
            # lista de referências separada por linhas em branco: o vão decide (o título em negrito de uma
            # referência não a parte em duas)
            pl = min(self._passo_local(c.pag, c.size) or [self.passo_de(p.size)])
            if self._refs_com_vao(c.pag, pl):
                return c.base - p.base > pl * 1.28 + 1
        # frase que continua: a linha de cima não fecha a frase e a de baixo começa em minúscula, sem recuo
        continua_frase = p.texto.rstrip()[-1:] not in ".:;!?" and re.match(r"[a-zà-ÿ(]", c.texto) and \
            -0.3 * CM < c.x0 - p.x0 < 1.0 * CM and not self._centrada(c)
        if c.negrito != p.negrito and not continua_frase and not (p.misto or c.misto):
            # título em negrito que ocupa linhas inteiras no meio de um parágrafo que começou sem negrito (a
            # referência do trabalho acima do resumo: "RODRIGUES, G. Modelagem de Plano de Voo..." / "...Brasília."
            # / "2026. 143 p. Monografia..."): a linha sem negrito, colada e alinhada, continua o parágrafo
            meio = p.negrito and not c.negrito and cur and (cur[0].misto or not cur[0].negrito) and \
                c.pag == p.pag and 0 < c.base - p.base < 1.6 * p.size and \
                abs((c.x0 - self.L[c.pag]) - (cur[0].x0 - self.L[cur[0].pag])) < 0.3 * CM
            if not meio:
                return True
        if self._titulo_provavel(c):
            return True
        if (re.search(r"\t[\divxlcIVXLC]{1,5}\s*$", p.texto) or
                (re.search(r"\s\d{1,3}\s*$", p.texto) and abs(p.x1 - self.R[p.pag]) < 3)) and \
                re.match(r"^\d{1,2}(\.\d{1,2})*\.?\s", c.texto):
            return True   # sumário: a linha de cima termina no número da página e a de baixo é outra entrada
        if RE_INICIO_PAR.match(c.texto):
            # "Figura 2", "Tabela 1"... no meio de uma frase ("como mostra a\nTabela 1.") não é legenda
            meio_de_frase = RE_LEGENDA.match(c.texto) and p.texto[-1:] not in ".:;!?)" and \
                not re.search(r"\d\s*$", p.texto) and \
                not re.match(r"^\w+\s+\d+(\.\d+)?\s*[–—:-]\s", c.texto) and \
                abs(c.size - p.size) < 0.6 and not self._centrada(c)
            if not meio_de_frase:
                return True
        if re.match(r"^[-–—]\s", c.texto) and p.texto[-1:] in ".:;":
            return True                            # item de lista com travessão
        if self._refs and p.texto[-1:] == "." and re.match(r"^[A-ZÀ-Ý][A-ZÀ-Ý'’\-]+(?:[ ,.;:]|$)", c.texto) and \
                p.x0 - self.L[p.pag] < 0.3 * CM and c.x0 - self.L[c.pag] < 0.3 * CM and \
                (len(cur) == 1 or abs((c.x0 - self.L[c.pag]) - (cur[0].x0 - self.L[cur[0].pag])) < 2):
            # nova referência (SOBRENOME, ... / ENTIDADE). (Posição medida a partir da margem de cada página: na
            # troca de página, frente e verso têm margens esquerdas diferentes.)
            return True
        if re.search(r"\t\s*[\divxlcIVXLC]{1,5}\s*$", p.texto):
            return True                            # entrada de sumário ou de lista: uma por linha
        cp, cc = self._centrada(p), self._centrada(c)
        if cur and RE_LEGENDA.match(cur[0].texto) and not cur[0].texto.startswith(("Fonte", "Nota")) and \
                len(cur) < 4 and not RE_LEGENDA.match(c.texto) and re.match(r"[a-zà-ÿ(]", c.texto) and \
                c.pag == p.pag and c.base - p.base < 1.8 * p.size and abs(c.size - p.size) < 0.6:
            return False   # título de tabela/figura em duas linhas (a 2ª recuada sob o texto do título)
        if cc and not cp and abs(c.x0 - p.x0) < 2 and self.R[p.pag] - p.x1 < 0.3 * CM:
            cc = False   # última linha (curta) de um parágrafo recuado que, por acaso, parece centralizada
        if cc and not cp and len(cur) == 1 and self._titulo_centralizado_longo([p, c]) and c.pag == p.pag and \
                0 < c.base - p.base < 1.8 * p.size and abs(c.size - p.size) < 0.6 and \
                c.negrito == p.negrito and (not p.caixa_alta or not any(ch.islower() for ch in c.texto)):
            return False   # título centralizado em duas linhas, a de cima ocupando a largura toda
        if cp != cc:
            return True
        mesma = c.pag == p.pag
        if mesma:
            gap = c.base - p.base
            vizinhos = []
            if len(cur) >= 2 and cur[-2].pag == cur[-1].pag:
                vizinhos.append(cur[-1].base - cur[-2].base)
            if isinstance(prox, Linha) and prox.pag == c.pag and abs(prox.size - c.size) < 0.6 and \
                    0.9 * c.size < prox.base - c.base < 3 * c.size:
                vizinhos.append(prox.base - c.base)   # a distância até a linha seguinte (o passo deste parágrafo)
            if self._refs:
                vizinhos += self._passo_local(c.pag, c.size)
            passo = min(vizinhos) if vizinhos else self.passo_de(p.size)
            if gap < 0:
                return True
            if gap > passo * 1.28 + 1:
                # frase que claramente continua na linha de baixo (sem pontuação final; minúscula, número...)
                continua = gap <= 2.4 * p.size and p.texto[-1:] not in ".:;!?" and \
                    re.match(r"[a-zà-ÿ0-9(\[]", c.texto)
                if not continua:
                    return True
            elif self._refs and c.pag == p.pag and self._refs_com_vao(c.pag, passo):
                # lista de referências separadas por uma linha em branco: as linhas coladas são da mesma
                # referência, mesmo quando a de cima para antes da margem (o LaTeX quebra antes do endereço)
                return False
        if cp and cc:
            if cur and RE_LEGENDA.match(cur[0].texto) and not RE_LEGENDA.match(c.texto) and len(cur) < 4 and \
                    c.base - p.base < 1.8 * p.size:
                return False   # título de tabela/figura em duas linhas centralizadas: a 2ª continua o título
            return not mesma
        R = self.R[p.pag]
        if R - p.x1 > c.largura_primeira_palavra() + 0.3 * c.size:
            return True                            # a linha anterior terminou antes da margem: fim de parágrafo
        if len(cur) >= 2:
            esq = min(ln.x0 - self.L[ln.pag] for ln in cur[1:])
            if abs((c.x0 - self.L[c.pag]) - esq) > 0.35 * CM:
                return True
        elif (c.x0 - self.L[c.pag]) - (p.x0 - self.L[p.pag]) > 0.35 * CM and \
                not RE_INICIO_PAR.match(p.texto) and not re.match(r"^\S{1,4}\s", p.texto):
            return True                            # (alíneas e listas têm recuo deslocado: 2ª linha mais recuada)
        return False

    def _refs_com_vao(self, pag, passo):
        """Nesta página as referências são separadas por espaço (3+ vãos bem maiores que o passo das linhas)?"""
        memo = self.__dict__.setdefault("_memo_vao", {})
        if pag not in memo:
            grandes, pequenos, n = self._vaos_da_pagina(pag, passo)
            memo[pag] = grandes >= 3 and pequenos >= grandes * 0.5 and n >= 6
            if not memo[pag] and grandes >= 1 and pequenos >= grandes and pag > 0:
                # última página da lista, com poucas referências: vale o que a página anterior mostrou (lá, várias
                # referências separadas por espaço; muitas de uma linha só, então basta haver algumas linhas coladas)
                g0, p0, n0 = self._vaos_da_pagina(pag - 1, passo)
                memo[pag] = g0 >= 3 and p0 >= 2 and n0 >= 6
        return memo[pag]

    def _vaos_da_pagina(self, pag, passo):
        ls = [ln for ln in self.paginas[pag].linhas if ln.tipo == "corpo"]
        entre = [b.base - a.base for a, b in zip(ls, ls[1:])]
        grandes = sum(1 for e in entre if e > passo * 1.28 + 1)
        pequenos = sum(1 for e in entre if e <= passo * 1.15)
        return grandes, pequenos, len(entre)

    def _continua_apos_figura(self, blocos, x):
        """O parágrafo antes da(s) figura(s)/tabela(s) logo anteriores, se a linha x claramente o continua: a
        última linha dele vai até a margem direita, sem pontuação final, e x começa com minúscula, no mesmo
        tamanho e sem recuo. O título e a fonte da ilustração ("Tabela 8 – ...", "Fonte: ...") ficam entre os dois
        e também são pulados."""
        j = len(blocos) - 1
        pulou = False
        while j >= 0:
            b = blocos[j]
            if isinstance(b, (Figura, Tabela)):
                pulou = True
            elif not (isinstance(b, Paragrafo) and b.linhas and len(b.linhas) <= 4 and
                      RE_LEGENDA_NUM.match(b.linhas[0].texto)):
                break
            j -= 1
        if not pulou or j < 0 or not isinstance(blocos[j], Paragrafo) or not blocos[j].linhas:
            return None
        p = blocos[j].linhas[-1]
        if self.marcado and x.el is not None and p.el is not None and p.pag == x.pag:
            return blocos[j] if p.el == x.el else None
        if p.pag not in (x.pag, x.pag - 1) or abs(p.size - x.size) > 0.6 or p.texto[-1:] in ".:;!?)”\"" or \
                self.R[p.pag] - p.x1 > 0.4 * CM or abs((x.x0 - self.L[x.pag]) - (p.x0 - self.L[p.pag])) > 0.3 * CM:
            return None
        if not re.match(r"[a-zà-ÿ]", x.texto) or RE_INICIO_PAR.match(x.texto):
            return None
        return blocos[j]

    def _juntar_tabelas(self, blocos):
        """Tabela no fim de uma página que continua no início da seguinte (mesmas colunas): uma tabela só."""
        out = []
        for b in blocos:
            ant = out[-1] if out else None
            ult = getattr(ant, "partes", [(getattr(ant, "pag", -9), None)])[-1][0] if isinstance(ant, Tabela) else -9
            if isinstance(b, Tabela) and isinstance(ant, Tabela) and b.pag == ult + 1 and \
                    len(b.linhas_tab[0]) == len(ant.linhas_tab[0]):
                repetido = [c.strip() for c in b.linhas_tab[0]] == [c.strip() for c in ant.linhas_tab[0]]
                ant.linhas_tab += b.linhas_tab[1:] if repetido else b.linhas_tab
                ant.cars += b.cars[1:] if repetido else b.cars
                ant.partes = getattr(ant, "partes", [ant.bbox and (ant.pag, ant.bbox)]) + [(b.pag, b.bbox)]
                ant.cabecalho_repetido = repetido
                continue
            out.append(b)
        return out

    def _passo_local(self, pag, tam):
        """Menor distância entre linhas (do mesmo tamanho) que se repete na página."""
        chave = (pag, tam)
        if chave not in self._passos:
            ls = [ln for ln in self.paginas[pag].linhas if ln.tipo == "corpo" and abs(ln.size - tam) < 0.6]
            c = Counter(round((b.base - a.base) * 2) / 2 for a, b in zip(ls, ls[1:]) if b.base - a.base >= 0.95 * tam)
            freq = [d for d, n in c.items() if n >= 2]
            self._passos[chave] = [min(freq)] if freq else []
        return self._passos[chave]

    def _paragrafos(self):
        blocos, cur = [], []
        ultimo, cheia_ant = None, True
        self._refs, self._passos = False, {}

        def fechar():
            nonlocal cur
            if cur:
                blocos.append(Paragrafo(cur, nova_pagina=cur[0]._np))
                blocos[-1].em_refs = self._refs
            cur = []

        for pg in self.paginas:
            itens = sorted([ln for ln in pg.linhas if ln.tipo == "corpo"] + pg.tabelas + pg.figuras,
                           key=lambda x: x.top)
            if not itens:
                fechar()
                vazio = Paragrafo([], nova_pagina=True)
                vazio.pag_vazia = pg.n
                blocos.append(vazio)
                ultimo, cheia_ant = None, False
                continue
            for k, x in enumerate(itens):
                np_ = k == 0 and not cheia_ant
                if isinstance(x, Linha):
                    x._np = np_
                    k_ = _chave(re.sub(r"^\W+|\W+$", "", x.texto))
                    entrada_sumario = "\t" in x.texto or re.search(r"(\.{3,}|…)\s*\d*\s*$|\s\d{1,3}\s*$", x.texto)
                    if re.match(r"^(REFERENCIAS|BIBLIOGRAFIA|OBRAS CITADAS)\b", k_) and len(k_) < 40 and \
                            not entrada_sumario:   # "Referências ....... 75" do sumário não abre a lista
                        fechar()   # (o último parágrafo do texto não é referência)
                        self._refs = True
                    elif self._refs and re.match(r"^(APENDICE|ANEXO|GLOSSARIO|INDICE)\b", k_) and len(k_) < 90 and \
                            (x.caixa_alta or x.negrito or x.size > self.tam_corpo + 0.5 or self._centrada(x)):
                        # (só um título: "Índice Herfindahl-Hirschman. 2026..." no meio de uma referência não fecha a lista)
                        fechar()
                        self._refs = False
                    prox = itens[k + 1] if k + 1 < len(itens) else None
                    if cur and x.pag != cur[-1].pag and RE_LEGENDA_NUM.match(cur[0].texto) and \
                            not (self.marcado and x.el is not None and cur[-1].el == x.el):
                        # título ou fonte de figura no pé da página não continua na página seguinte: a linha de
                        # cima da página nova continua o texto de antes da figura (ou abre um parágrafo)
                        fechar()
                    retomado = None if cur else self._continua_apos_figura(blocos, x)
                    if retomado is not None:
                        # frase interrompida por uma figura ou tabela no meio da página: o parágrafo continua
                        blocos.remove(retomado)
                        cur = list(retomado.linhas) + [x]
                    elif not cur or not isinstance(ultimo, Linha) or \
                            (np_ and not (self.marcado and x.el is not None and ultimo.el == x.el)) or \
                            self._quebra(ultimo, x, cur, prox):
                        legenda = bool(cur) and RE_LEGENDA_NUM.match(cur[0].texto) is not None
                        fechar()
                        # depois da fonte da tabela ("Fonte: elaborado pelo autor."), a frase interrompida pela
                        # tabela continua
                        retomado = self._continua_apos_figura(blocos, x) if legenda else None
                        if retomado is not None:
                            blocos.remove(retomado)
                            cur = list(retomado.linhas) + [x]
                        else:
                            cur = [x]
                    else:
                        cur.append(x)
                else:
                    fechar()
                    x.nova_pagina = np_
                    blocos.append(x)
                ultimo = x
            fim = max(x.bottom if isinstance(x, Linha) else x.bbox[3] for x in itens)
            cheia_ant = fim > pg.altura - 2 * CM - 3 * self.passo_de(self.tam_corpo)
        fechar()
        return self._juntar_tabelas(blocos)

    # ------------------------------------------------------------------ medidas de cada parágrafo
    def _entrelinhas(self, passo, tam, fonte):
        if self.tex:
            r = passo / (1.2 * tam)
            for lo, hi, v in ((0.93, 1.09, 1.0), (1.17, 1.31, 1.5), (1.55, 1.75, 2.0)):
                if lo <= r <= hi:
                    return v
            return round(r, 2)
        fator = 1.22 if "Calibri" in fonte else 1.15
        r = passo / (fator * tam)
        for v in (1.0, 1.15, 1.5, 2.0, 2.5, 3.0):
            if abs(r - v) <= 0.06 * v:
                return v
        return round(r, 2)

    def _justificado(self, ls, em_refs=False):
        """Linhas (menos a última) até a margem direita. Uma ou outra pode ter quebra de linha manual, que no
        Word não é esticada; com duas linhas só, a primeira precisa ter os espaços esticados."""
        corpo = ls[:-1]
        # até a margem (com folga de ~1 mm: a margem direita medida varia um pouco de página para página) ou
        # com os espaços esticados (só o alinhamento justificado estica)
        cheias = [ln for ln in corpo if ln.x1 >= self.R[ln.pag] - 3.5 or
                  (ln.x1 >= self.R[ln.pag] - 0.4 * CM and ln.esticada(self.vao_normal))]
        # três ou mais linhas rentes à margem (menos de 1 pt): à esquerda isso não acontece por acaso
        rentes = [ln for ln in corpo if abs(ln.x1 - self.R[ln.pag]) < 1.0]
        if len(corpo) == 1:   # (o LaTeX justifica sempre, encolhendo ou esticando os espaços)
            return bool(cheias) and (self.tex or cheias[0].esticada(self.vao_normal))
        if self.tex:          # LaTeX: as linhas chegam à margem também encolhendo os espaços (não só esticando)
            return len(cheias) >= max(1, 0.6 * len(corpo))
        return len(cheias) >= max(2, 0.6 * len(corpo)) and \
            (len(rentes) >= 3 or any(ln.esticada(self.vao_normal) for ln in cheias))

    def _propriedades(self):
        # espaço normal entre palavras: o das últimas linhas dos parágrafos (nunca esticadas)
        ultimas = [b.linhas[-1].vao_medio() for b in self.blocos if isinstance(b, Paragrafo) and len(b.linhas) >= 2
                   and b.linhas[-1].x1 < self.R[b.linhas[-1].pag] - 2 * CM]
        ultimas = [v for v in ultimas if v]
        self.vao_normal = statistics.median(ultimas) if len(ultimas) >= 3 else 0.27
        # lista de referências alinhada à esquerda: várias referências com uma linha (que não a última) parando bem
        # antes da margem. Aí as linhas que chegam à margem chegaram por acaso (endereço longo, hifenização), não por
        # justificação; no LaTeX isso é comum, porque ele não quebra a linha na primeira palavra que não cabe.
        refs = [b for b in self.blocos if isinstance(b, Paragrafo) and getattr(b, "em_refs", False) and
                len(b.linhas) >= 2]
        curtas = [b for b in refs if any(self.R[ln.pag] - ln.x1 > 0.8 * CM for ln in b.linhas[:-1])]
        refs_a_esquerda = len(refs) >= 3 and len(curtas) >= max(2, 0.25 * len(refs))
        ant = None
        for b in self.blocos:
            if not isinstance(b, Paragrafo) or not b.linhas:
                ant = b if not isinstance(b, Paragrafo) else None
                continue
            ls = b.linhas
            L0 = self.L[ls[0].pag]
            rel = [ln.x0 - self.L[ln.pag] for ln in ls]
            props = {}
            if all(self._centrada(ln) for ln in ls) or self._titulo_centralizado_longo(ls):
                props["al"] = WD_ALIGN_PARAGRAPH.CENTER
            elif len(ls) >= 2 and getattr(b, "em_refs", False) and refs_a_esquerda:
                props["al"] = WD_ALIGN_PARAGRAPH.LEFT
            elif len(ls) >= 2 and self._justificado(ls, getattr(b, "em_refs", False)):
                props["al"] = WD_ALIGN_PARAGRAPH.JUSTIFY
            elif all(abs(ln.x1 - self.R[ln.pag]) < 2.5 for ln in ls) and rel[0] > 2 * CM:
                props["al"] = WD_ALIGN_PARAGRAPH.RIGHT
            elif len(ls) >= 2:
                props["al"] = WD_ALIGN_PARAGRAPH.LEFT
            if props.get("al") is None and len(ls) == 1 and self._titulo_provavel(ls[0]) and rel[0] < 0.3 * CM:
                props["al"] = WD_ALIGN_PARAGRAPH.LEFT
            if props.get("al") == WD_ALIGN_PARAGRAPH.CENTER:
                props["esq"], props["pri"] = 0.0, 0.0
            elif len(ls) >= 2:
                esq = min(rel[1:])
                props["esq"], props["pri"] = max(0.0, esq), rel[0] - max(0.0, esq)
            else:
                off = rel[0]
                if 0.9 * CM <= off <= 2.6 * CM and not self._titulo_provavel(ls[0]):
                    props["esq"], props["pri"] = 0.0, off
                else:
                    props["esq"], props["pri"] = max(0.0, off), 0.0
                if "\t" in ls[0].texto:
                    props["al"] = WD_ALIGN_PARAGRAPH.LEFT
            difs = [b2.base - a.base for a, b2 in zip(ls, ls[1:]) if a.pag == b2.pag and b2.base > a.base]
            passo = statistics.median(difs) if difs else self.passo_de(ls[0].size)
            props["linha"] = self._entrelinhas(passo, ls[0].size, ls[0].fonte)
            props["linha_medida"] = bool(difs)
            antes = 0.0
            if isinstance(ant, Paragrafo) and ant.linhas and ant.linhas[-1].pag == ls[0].pag:
                antes = max(0.0, ls[0].base - ant.linhas[-1].base - passo)
            elif ant is not None and not isinstance(ant, Paragrafo) and ant.pag == ls[0].pag:
                antes = max(0.0, ls[0].top - ant.bbox[3] - (passo - ls[0].size))
            props["antes"] = round(antes) if antes >= 3 else 0
            props["L0"] = L0
            b.props = props
            ant = b
        # parágrafos de uma linha: entrelinhas do parágrafo medido mais próximo, com a mesma fonte e recuo
        pars = [b for b in self.blocos if isinstance(b, Paragrafo) and b.linhas]
        for k, b in enumerate(pars):
            if b.props.get("linha_medida"):
                continue
            for d in range(1, 7):
                viz = [pars[j] for j in (k - d, k + d) if 0 <= j < len(pars)]
                ok = [v for v in viz if v.props.get("linha_medida") and abs(v.linhas[0].size - b.linhas[0].size) < 0.6
                      and abs(v.props["esq"] - b.props["esq"]) < 0.3 * CM and v.nivel is None]
                if ok:
                    b.props["linha"] = ok[0].props["linha"]
                    b.props["linha_medida"] = "vizinho"
                    break
        tipica = {}
        for b in self.blocos:
            if isinstance(b, Paragrafo) and b.linhas and b.props.get("linha_medida") is True:
                tipica.setdefault(b.linhas[0].size, Counter())[b.props["linha"]] += len(b.linhas)
        for b in self.blocos:
            if isinstance(b, Paragrafo) and b.linhas and not b.props.get("linha_medida"):
                c = tipica.get(b.linhas[0].size) or tipica.get(self.tam_corpo)
                if c:
                    b.props["linha"] = c.most_common(1)[0][0]
        # parágrafos de uma linha sem alinhamento definido: o do parágrafo vizinho parecido
        ultimo = {}
        for b in self.blocos:
            if not isinstance(b, Paragrafo) or not b.linhas:
                continue
            k = (b.linhas[0].size, round(b.props["esq"] / CM, 1))
            if b.props.get("al") is not None and len(b.linhas) >= 2:
                ultimo[k] = b.props["al"]
            elif b.props.get("al") is None:
                b.props["al"] = ultimo.get(k, WD_ALIGN_PARAGRAPH.LEFT)
        # texto com o mapa de cada caractere
        for b in self.blocos:
            if isinstance(b, Paragrafo):
                self._texto(b)

    def _texto(self, b):
        itens = []
        fatias = []
        for k, ln in enumerate(b.linhas):
            ini = len(itens)
            li = list(ln.itens)
            while li and li[0][0].isspace():
                li.pop(0)
            while li and li[-1][0].isspace():
                li.pop()
            if itens:
                ant = itens[-1]
                hifen = ant[0] == "-" and li and li[0][0].islower() and len(itens) >= 2 and itens[-2][0].isalpha() \
                    and (self.tex or b.linhas[k - 1].x1 >= self.R[b.linhas[k - 1].pag] - 3)   # (no sumário e nas
                # listas do LaTeX a linha hifenizada termina antes da coluna do número da página)
                if hifen and self.tex:   # LaTeX hifeniza sozinho: a palavra é juntada
                    itens.pop()
                    fatias[-1] = (fatias[-1][0], fatias[-1][1], len(itens))
                elif hifen:              # no Word, hífen no fim da linha é de palavra composta: fica, sem espaço
                    pass
                else:
                    itens.append((" ", _espaco(ant[1], li[0][1] if li else ant[1], " ")))
                    fatias[-1] = (fatias[-1][0], fatias[-1][1], len(itens))
                ini = len(itens)
            itens += li
            fatias.append((ln, ini, len(itens)))
        b.texto = "".join(s for s, _ in itens)
        b.mapa = [c for _, c in itens]
        b.fatias = fatias

    def _titulos(self):
        for b in self.blocos:
            if not isinstance(b, Paragrafo) or not b.linhas or len(b.linhas) > 3:
                continue
            ln = b.linhas[0]
            tag = self.tipos_el.get(ln.el, "") if self.marcado else ""
            mt = TITULO_TAG.match(tag)
            if mt and len(b.texto) <= 200:
                # PDF marcado com estilo de Título do Word (H1, H2...): o nível vem do próprio arquivo
                m = RE_TITULO_NUM.match(b.texto)
                b.nivel = int(mt.group(1)) if mt.group(1) else ((m.group(1).count(".") + 1) if m else 1)
                continue
            if not self._titulo_provavel(ln):
                continue
            if any(x.negrito != ln.negrito or abs(x.size - ln.size) > 0.6 for x in b.linhas[1:]):
                continue
            m = RE_TITULO_NUM.match(b.texto)
            b.nivel = (m.group(1).count(".") + 1) if m else 1

    # ------------------------------------------------------------------ .docx interno
    def _gerar_docx(self):
        doc = Document()
        st = doc.styles["Normal"]
        st.paragraph_format.space_after = Pt(0)
        st.paragraph_format.space_before = Pt(0)
        st.paragraph_format.line_spacing = 1.0
        st.font.name = "Times New Roman"
        st.font.size = Pt(self.tam_corpo)
        sec = doc.sections[0]
        pg0 = self.paginas[0] if self.paginas else None
        if pg0:
            sec.page_width, sec.page_height = Pt(pg0.largura), Pt(pg0.altura)
            m = self.margens_medidas()
            sec.left_margin, sec.right_margin = Cm(m["esq"]), Cm(m["dir"])
            sec.top_margin, sec.bottom_margin = Cm(m["sup"]), Cm(m["inf"])
        pag_atual = 0
        for b in self.blocos:
            if isinstance(b, Paragrafo):
                p = doc.add_paragraph()
                if not b.linhas:
                    r = p.add_run()
                    r._r.append(OxmlElement("w:lastRenderedPageBreak"))
                    pag_atual += 1
                    continue
                pf = p.paragraph_format
                pf.alignment = b.props["al"]
                if b.props["esq"] > 0.15 * CM:
                    pf.left_indent = Pt(b.props["esq"])
                if abs(b.props["pri"]) > 0.15 * CM:
                    pf.first_line_indent = Pt(b.props["pri"])
                pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                pf.line_spacing = b.props["linha"]
                pf.space_before = Pt(b.props["antes"])
                pf.space_after = Pt(0)
                if b.nova_pagina:
                    pf.page_break_before = True
                if b.nivel:
                    ppr = p._p.get_or_add_pPr()
                    ol = OxmlElement("w:outlineLvl")
                    ol.set(qn("w:val"), str(min(8, b.nivel - 1)))
                    ppr.append(ol)
                pag_atual = self._runs(p, b.texto, b.mapa, pag_atual)
            elif isinstance(b, Tabela):
                pag_atual = self._tabela(doc, b, pag_atual)
            else:
                p = doc.add_paragraph()
                p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if b.pag != pag_atual:
                    r = p.add_run()
                    r._r.append(OxmlElement("w:lastRenderedPageBreak"))
                    pag_atual = b.pag
                x0, top, x1, bottom = b.bbox
                p.add_run().add_picture(io.BytesIO(_PNG), width=Pt(max(1, x1 - x0)), height=Pt(max(1, bottom - top)))
        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()

    def _runs(self, p, texto, mapa, pag_atual):
        k = 0
        while k < len(texto):
            c = mapa[k]
            chave = (c.fonte, c.size, c.negrito, c.italico, c.sup, c.pag)
            j = k + 1
            while j < len(texto):
                d = mapa[j]
                if texto[j] == " " and j + 1 < len(texto) and mapa[j + 1].pag == c.pag:
                    j += 1
                    continue
                if (d.fonte, d.size, d.negrito, d.italico, d.sup, d.pag) != chave:
                    break
                j += 1
            r = p.add_run(texto[k:j])
            if c.pag != pag_atual:
                for _ in range(c.pag - pag_atual):
                    r._r.insert(1 if r._r.rPr is not None else 0, OxmlElement("w:lastRenderedPageBreak"))
                pag_atual = c.pag
            f = r.font
            f.name = c.fonte
            rpr = r._r.get_or_add_rPr()
            fontes = rpr.find(qn("w:rFonts"))
            if fontes is not None:
                for a in ("w:hAnsi", "w:cs", "w:eastAsia"):
                    fontes.set(qn(a), c.fonte)
            f.size = Pt(c.size if not c.sup else c.size)
            f.bold = c.negrito
            f.italic = c.italico
            if c.sup:
                f.superscript = True
            k = j
        return pag_atual

    def _tabela(self, doc, t, pag_atual):
        nlin = len(t.linhas_tab)
        ncol = max(len(r) for r in t.linhas_tab)
        tab = doc.add_table(rows=nlin, cols=ncol)
        celulas = tab._cells   # (tab.cell(i, j) refaz a lista a cada chamada: lento em tabela grande)
        for i, row in enumerate(t.linhas_tab):
            for j in range(ncol):
                cel = celulas[i * ncol + j]
                txt = row[j] if j < len(row) else ""
                cars = t.cars[i][j] if i < len(t.cars) and j < len(t.cars[i]) else []
                p = cel.paragraphs[0]
                r = p.add_run(re.sub(r"\s+", " ", txt))
                if i == 0 and j == 0 and t.pag != pag_atual:
                    r._r.insert(0, OxmlElement("w:lastRenderedPageBreak"))
                    pag_atual = t.pag
                if cars:
                    fam, neg, ita, _ = _familia(Counter(c["fontname"] for c in cars).most_common(1)[0][0])
                    r.font.name = fam
                    r.font.size = Pt(round(statistics.median(c["size"] for c in cars) * 2) / 2)
                    r.font.bold = neg
                    r.font.italic = ita
        tblpr = tab._tbl.tblPr
        bordas = OxmlElement("w:tblBorders")
        for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{lado}")
            e.set(qn("w:val"), "single" if t.bordas.get(lado) else "nil")
            if t.bordas.get(lado):
                e.set(qn("w:sz"), "4")
                e.set(qn("w:color"), "000000")
            bordas.append(e)
        tblpr.append(bordas)
        return pag_atual

    # ------------------------------------------------------------------ medidas para as verificações
    def margens_medidas(self):
        """Margens estimadas (cm) pela posição do texto nas páginas com texto corrido."""
        if not self.paginas:
            return {"esq": 3.0, "dir": 2.0, "sup": 3.0, "inf": 2.0}
        W = self.paginas[0].largura
        esq = Counter(round(self.L[p.n] / CM, 1) for p in self.paginas).most_common(1)[0][0]
        dir_ = Counter(round((p.largura - self.R[p.n]) / CM, 1) for p in self.paginas).most_common(1)[0][0]
        tops, bots = [], []
        for p in self.paginas:
            corpo = [ln for ln in p.linhas if ln.tipo in ("corpo", "nota")]
            if len(corpo) >= 8:
                tops.append(corpo[0].top)
                bots.append(p.altura - corpo[-1].bottom)
        sup = round(min(tops) / CM, 1) if tops else 3.0
        inf = round(min(bots) / CM, 1) if bots else 2.0
        return {"esq": esq, "dir": dir_ if W else 2.0, "sup": sup, "inf": inf}

    @property
    def espelhado(self):
        """Margens espelhadas (frente e verso): páginas pares e ímpares com a margem esquerda trocada."""
        imp = [self.L[p.n] for p in self.paginas if p.n % 2 == 0]
        par = [self.L[p.n] for p in self.paginas if p.n % 2 == 1]
        return bool(imp and par) and abs(statistics.median(imp) - statistics.median(par)) > 0.5 * CM

    def lado_trocado(self, n):
        """True se a página n tem a margem maior à direita (verso, nas margens espelhadas)."""
        if not self.espelhado:
            return False
        outra = [self.L[p.n] for p in self.paginas if p.n % 2 != n % 2]
        return self.L[n] < statistics.median(outra) - 0.5 * CM

    def pagina_do_bloco(self, i):
        b = self.blocos[i] if 0 <= i < len(self.blocos) else None
        if isinstance(b, Paragrafo):
            return b.linhas[0].pag if b.linhas else getattr(b, "pag_vazia", None)
        return getattr(b, "pag", None)


def _png():
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (8, 8), (235, 240, 245)).save(buf, "PNG")
    return buf.getvalue()


_PNG = _png()

# ====================================================================== cache da leitura
_LEITURAS = OrderedDict()
_TRAVA = threading.Lock()


def ja_lido(dados):
    return hashlib.sha1(bytes(dados)).hexdigest() in _LEITURAS


def ler_por_partes(dados):
    """Lê o PDF (e guarda a leitura) devolvendo (etapa, total, descrição) a cada passo: a versão web usa para
    mostrar o progresso, porque no navegador a tela só se atualiza entre um passo e outro."""
    chave = hashlib.sha1(bytes(dados)).hexdigest()
    if chave in _LEITURAS:
        yield 1, 1, "pronto"
        return
    lt = LeituraPDF(dados, _em_partes=True)
    yield from lt._etapas()
    with _TRAVA:
        _LEITURAS[chave] = lt
        while len(_LEITURAS) > 4:
            _LEITURAS.popitem(last=False)


def ler(dados):
    """LeituraPDF dos bytes (guardada: a análise, o visualizador e as notas usam a mesma leitura)."""
    chave = hashlib.sha1(bytes(dados)).hexdigest()
    with _TRAVA:
        if chave in _LEITURAS:
            _LEITURAS.move_to_end(chave)
            return _LEITURAS[chave]
    lt = LeituraPDF(dados)
    with _TRAVA:
        _LEITURAS[chave] = lt
        while len(_LEITURAS) > 4:
            _LEITURAS.popitem(last=False)
    return lt


# ====================================================================== visualizador
def html_paginas(lt, escala=1.2, qualidade=60):
    """Páginas do PDF como imagem, com uma camada de texto transparente por cima (como no pdf.js): as
    marcações, a busca e a seleção funcionam sobre o texto, e o aluno vê a página exatamente como ela é."""
    try:
        import pypdfium2 as pdfium
    except ImportError:   # versão web (Python no navegador): sem o PDFium, mostra o texto nas posições da página
        pdfium = None
    por_pag = {}
    for i, b in enumerate(lt.blocos):
        if isinstance(b, Paragrafo):
            for ln, ini, fim in b.fatias:
                por_pag.setdefault(ln.pag, []).append(
                    f"<p class='lin' data-b='{i}' data-w='{ln.x1 - ln.x0:.1f}' style='left:{ln.x0:.1f}pt;"
                    f"top:{ln.top:.1f}pt;font-size:{ln.size:.1f}pt;height:{ln.bottom - ln.top:.1f}pt'>"
                    f"{html.escape(b.texto[ini:fim])}</p>")
        elif isinstance(b, (Tabela, Figura)):
            x0, top, x1, bottom = b.bbox
            if isinstance(b, Tabela):
                for ln in lt.paginas[b.pag].linhas:
                    if ln.tipo == "tabela" and _dentro(ln, b.bbox):
                        por_pag.setdefault(b.pag, []).append(
                            f"<p class='lin' data-b='{i}' data-w='{ln.x1 - ln.x0:.1f}' style='left:{ln.x0:.1f}pt;"
                            f"top:{ln.top:.1f}pt;font-size:{ln.size:.1f}pt;height:{ln.bottom - ln.top:.1f}pt'>"
                            f"{html.escape(ln.texto)} </p>")
            else:
                por_pag.setdefault(b.pag, []).append(
                    f"<div class='fig-pdf' data-b='{i}' style='left:{x0:.1f}pt;top:{top:.1f}pt;"
                    f"width:{x1 - x0:.1f}pt;height:{bottom - top:.1f}pt'></div>")
    doc = pdfium.PdfDocument(lt.dados) if pdfium else None
    partes = []
    from .perfil import atual
    M = atual()["margens"]
    try:
        for n, pg in enumerate(lt.paginas):
            if doc is not None:
                img = doc[n].render(scale=escala).to_pil().convert("RGB")
                buf = io.BytesIO()
                img.save(buf, "JPEG", quality=qualidade, optimize=True)
                imagem = f"<img class='pg' alt='' src='data:image/jpeg;base64,{base64.b64encode(buf.getvalue()).decode()}'>"
            else:
                imagem = ""
            esq, dir_ = (M["direita"], M["esquerda"]) if lt.lado_trocado(n) else (M["esquerda"], M["direita"])
            partes.append(
                f"<section class='folha pdf{'' if imagem else ' so-texto'}' data-sec='{n + 1}' data-paginacao='word' "
                f"style='width:{pg.largura:.1f}pt;height:{pg.altura:.1f}pt;min-height:{pg.altura:.1f}pt'>"
                f"<div class='rotulo-sec'>Página {n + 1} do PDF · guia das margens {_fmt(esq)}/{_fmt(dir_)}/"
                f"{_fmt(M['superior'])}/{_fmt(M['inferior'])} cm</div>"
                f"{imagem}"
                f"<div class='guia-margens' style='left:{esq}cm;right:{dir_}cm;top:{M['superior']}cm;"
                f"bottom:{M['inferior']}cm'></div>"
                f"<div class='area'>{''.join(por_pag.get(n, []))}</div></section>")
    finally:
        if doc is not None:
            doc.close()
    return "".join(partes)


def _fmt(v):
    return f"{v:g}".replace(".", ",")


# ====================================================================== PDF com notas
CORES = {"Ajustar": (0.98, 0.55, 0.55), "Verificar": (1.0, 0.86, 0.3)}


def _quads(lt, i, m):
    """Retângulos (pág., x0, top, x1, bottom) por linha do trecho 'm' no bloco i (ou do bloco todo)."""
    b = lt.blocos[i] if 0 <= i < len(lt.blocos) else None
    if isinstance(b, Paragrafo) and b.linhas:
        ini, fim = 0, len(b.texto)
        if m:
            pos = b.texto.find(m)
            if pos >= 0:
                ini, fim = pos, pos + len(m)
        out = []
        for ln, a, z in b.fatias[:14] if not m else b.fatias:
            a2, z2 = max(a, ini), min(z, fim)
            cars = [c for c in b.mapa[a2:z2] if c is not None]
            while cars and cars[-1].c.isspace():
                cars.pop()
            if not cars:
                continue
            out.append((ln.pag, min(c.x0 for c in cars), ln.top, max(c.x1 for c in cars), ln.bottom))
        return out, False
    if isinstance(b, (Tabela, Figura)):
        x0, top, x1, bottom = b.bbox
        return [(b.pag, x0, top, x1, bottom)], True
    return [], False


AUTOR_NOTAS = "Biblioteca EESC (verificador)"


def _balao_de(ref, tiradas):
    """Balão (Popup) de uma nota que foi tirada."""
    a = ref.get_object()
    pai = a.get("/Parent")
    return a.get("/Subtype") == "/Popup" and pai is not None and getattr(pai, "idnum", None) in tiradas


def _tirar_notas_antigas(w):
    """PDF que já passou pelo verificador (marcado e devolvido, ou conferido de novo): as notas da verificação
    anterior saem da cópia nova, para não se somarem às novas (e as que estavam erradas não continuarem lá).
    Anotações de outras pessoas e os links do PDF ficam; o conteúdo do trabalho não é tocado."""
    from pypdf.generic import ArrayObject, NameObject
    for page in w.pages:
        if "/Annots" not in page:
            continue
        refs = list(page["/Annots"].get_object())
        tiradas = set()
        for ref in refs:
            a = ref.get_object()
            if str(a.get("/T", "")) == AUTOR_NOTAS:
                tiradas.add(getattr(ref, "idnum", id(a)))

        manter = [ref for ref in refs if getattr(ref, "idnum", id(ref.get_object())) not in tiradas
                  and not _balao_de(ref, tiradas)]
        if len(manter) != len(refs):
            page[NameObject("/Annots")] = ArrayObject(manter)


def anotar(dados, lt, serial, texto_comentario, coletivos, limite_coletivo, max_por_item, so_contar=False):
    """PDF original com destaques e notas (como no Acrobat). Retorna (bytes, número de notas).
    so_contar: só o número de notas (bytes = None), sem copiar o PDF, a parte demorada."""
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import ArrayObject, DictionaryObject, FloatObject, NameObject, NumberObject, TextStringObject

    w = None
    n = 0
    fazer = []   # as notas são montadas depois de contadas (no modo so_contar, nem são montadas)

    def num(v):
        return FloatObject(round(v, 2))

    def caixa(pag):
        mb = w.pages[pag].mediabox
        return float(mb.left), float(mb.top)

    def destaque(*a):
        fazer.append((_destaque, a))

    def nota(*a):
        fazer.append((_nota, a))

    def _destaque(pag, rets, cor, texto, quadrado=False):
        ox, oy = caixa(pag)
        x0 = min(r[0] for r in rets)
        x1 = max(r[2] for r in rets)
        top = min(r[1] for r in rets)
        bot = max(r[3] for r in rets)
        quads = []
        for a, t, z, bo in rets:
            quads += [a, t, z, t, a, bo, z, bo]
        rect = [ox + x0, oy - bot, ox + x1, oy - top]
        anot = DictionaryObject({
            NameObject("/Type"): NameObject("/Annot"),
            NameObject("/Subtype"): NameObject("/Square" if quadrado else "/Highlight"),
            NameObject("/Rect"): ArrayObject([num(v) for v in rect]),
            NameObject("/C"): ArrayObject([num(v) for v in cor]),
            NameObject("/T"): TextStringObject(AUTOR_NOTAS),
            NameObject("/Contents"): TextStringObject(texto),
            NameObject("/F"): NumberObject(4),
            NameObject("/CA"): FloatObject(0.55 if not quadrado else 1),
        })
        if not quadrado:
            pts = []
            for k in range(0, len(quads), 2):
                pts += [num(ox + quads[k]), num(oy - quads[k + 1])]
            anot[NameObject("/QuadPoints")] = ArrayObject(pts)
        else:
            anot[NameObject("/BS")] = DictionaryObject({NameObject("/W"): NumberObject(2)})
        w.add_annotation(pag, anot)

    def _nota(pag, x, top, cor, texto):
        ox, oy = caixa(pag)
        anot = DictionaryObject({
            NameObject("/Type"): NameObject("/Annot"),
            NameObject("/Subtype"): NameObject("/Text"),
            NameObject("/Rect"): ArrayObject([num(ox + x), num(oy - top - 18), num(ox + x + 18), num(oy - top)]),
            NameObject("/C"): ArrayObject([num(v) for v in cor]),
            NameObject("/T"): TextStringObject(AUTOR_NOTAS),
            NameObject("/Contents"): TextStringObject(texto),
            NameObject("/Name"): NameObject("/Comment"),
            NameObject("/F"): NumberObject(4),
        })
        w.add_annotation(pag, anot)

    gerais = []
    for a in serial:
        if a["status"] not in CORES:
            continue
        locais = a["locais"][:max_por_item]
        if not locais:
            gerais.append(a)
            continue
        linhas = texto_comentario(a)
        dica = next((v for k, v in coletivos.items() if a["item"].startswith(k)), None)
        if dica and len(a["locais"]) > limite_coletivo:
            linhas.insert(1, f"Este problema se repete em {len(a['locais'])} trechos do documento; marcado só o primeiro.")
            locais = locais[:1]
        elif len(a["locais"]) > max_por_item:
            linhas.append(f"(Este problema aparece em {len(a['locais'])} lugares; marcados os {max_por_item} primeiros.)")
        cor = CORES[a["status"]]
        for k, loc in enumerate(locais):
            if not isinstance(loc["b"], int):
                continue
            rets, quadrado = _quads(lt, loc["b"], loc.get("m"))
            if not rets:
                continue
            texto = "\n".join(linhas) if k == 0 else \
                f"{linhas[0]} (ocorrência {k + 1} de {len(locais)}; veja a primeira nota deste item)"
            por_pag = {}
            for pag, x0, top, x1, bottom in rets:
                por_pag.setdefault(pag, []).append((x0, top, x1, bottom))
            for pag, rs in por_pag.items():
                destaque(pag, rs, cor, texto, quadrado)
                texto = f"{linhas[0]} (continuação)"
            n += 1
    if gerais:
        corpo = ["PONTOS GERAIS DO DOCUMENTO (não ligados a um trecho específico):"]
        for a in gerais:
            corpo.append("")
            corpo += texto_comentario(a)
        pag0 = next((b.linhas[0].pag for b in lt.blocos if isinstance(b, Paragrafo) and b.linhas), 0)
        nota(pag0, 8, 8, CORES["Verificar"], "\n".join(corpo))
        n += 1
    if so_contar:
        return None, n
    w = PdfWriter(clone_from=PdfReader(io.BytesIO(dados)))
    _tirar_notas_antigas(w)
    for f, a in fazer:
        f(*a)
    buf = io.BytesIO()
    w.write(buf)
    return buf.getvalue(), n
