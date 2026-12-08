"""Citações inseridas por gerenciadores de referências (Zotero, Mendeley, EndNote).

Quem usa um gerenciador no Word deixa no .docx, escondidos em códigos de campo, os dados de cada obra citada.
É o mesmo mecanismo que o Zotero usa para atualizar o documento (integration.js): cada citação é um campo
'ADDIN ZOTERO_ITEM CSL_CITATION {json}' e a lista é 'ADDIN ZOTERO_BIBL {json} CSL_BIBLIOGRAPHY'. O Mendeley
usa 'ADDIN CSL_CITATION {json}' e o EndNote 'ADDIN EN.CITE <EndNote>…'. Lendo esses campos o verificador:

- liga a citação à obra pelos dados, não pelo texto (o vínculo é exato);
- sabe qual estilo e idioma o gerenciador usa (um estilo que não é ABNT explica dezenas de erros de uma vez);
- percebe citação editada à mão: o texto no documento difere do que o gerenciador gerou e será desfeito na
  próxima atualização (o Zotero guarda o texto gerado em 'plainCitation');
- percebe lista digitada à mão quando as citações vêm do gerenciador mas a lista não.

Nada aqui altera o arquivo. Os dados são lidos uma vez por documento.
"""
import html as _html
import json
import re
from dataclasses import dataclass, field

from . import cache as _cache
from .cache import qn

W_P = qn("w:p")
W_TBL = qn("w:tbl")
TAGS = (qn("w:fldChar"), qn("w:instrText"), qn("w:t"), qn("w:tab"), qn("w:fldSimple"))
ABNT = re.compile(r"abnt|associacao-brasileira-de-normas-tecnicas|normas-tecnicas", re.I)


@dataclass
class Obra:
    familia: list            # sobrenomes (ou nome da entidade) dos autores, na ordem
    ano: str = ""
    titulo: str = ""
    doi: str = ""
    isbn: str = ""
    tipo: str = ""


@dataclass
class Campo:
    gerenciador: str         # Zotero | Mendeley | EndNote
    tipo: str                # citacao | lista
    i: int                   # bloco onde o campo começa
    texto: str               # o que aparece no documento
    obras: list = field(default_factory=list)
    gerado: str = ""         # texto que o gerenciador gerou (para perceber edição à mão)
    editado: bool = False
    editadas_lista: int = 0  # referências editadas à mão dentro da lista do gerenciador


@dataclass
class Gerenciadores:
    campos: list = field(default_factory=list)
    estilo: str = ""         # id/URL do estilo CSL configurado no documento
    idioma: str = ""

    @property
    def citacoes(self):
        return [c for c in self.campos if c.tipo == "citacao"]

    @property
    def listas(self):
        return [c for c in self.campos if c.tipo == "lista"]

    @property
    def nomes(self):
        return sorted({c.gerenciador for c in self.campos})

    def campos_no_bloco(self, i):
        return [c for c in self.citacoes if c.i == i]


# ------------------------------------------------------------------ dados das obras
def _ano(item):
    issued = item.get("issued") or {}
    partes = issued.get("date-parts") or [[]]
    if partes and partes[0] and str(partes[0][0]).strip():
        return str(partes[0][0])[:4]
    m = re.search(r"\b(1[5-9]\d{2}|20\d{2})\b", str(issued.get("raw") or issued.get("literal") or ""))
    return m.group(1) if m else ""


def _obra_csl(item):
    autores = item.get("author") or item.get("editor") or []
    fam = [(a.get("family") or a.get("literal") or "").strip() for a in autores if isinstance(a, dict)]
    return Obra([f for f in fam if f], _ano(item), str(item.get("title") or ""), str(item.get("DOI") or ""),
                str(item.get("ISBN") or ""), str(item.get("type") or ""))


def _json(instr):
    a, z = instr.find("{"), instr.rfind("}")
    if a < 0 or z <= a:
        return None
    try:
        return json.loads(instr[a:z + 1])
    except ValueError:
        return None


def _limpo(s):
    return re.sub(r"\s+", " ", s or "").strip()


def _interpretar(instr, texto, i):
    """Código do campo -> Campo (ou None, se não for de gerenciador)."""
    cod = instr.strip()
    if cod.upper().startswith("ADDIN"):
        cod = cod[5:].strip()
    if cod.startswith("ZOTERO_ITEM") or (cod.startswith("CSL_CITATION") or " CSL_CITATION " in cod[:40]):
        dados = _json(cod)
        if dados is None:
            return None
        zot = cod.startswith("ZOTERO")
        obras = [_obra_csl(ci.get("itemData") or {}) for ci in dados.get("citationItems") or []]
        props = dados.get("properties") or {}
        if zot:
            gerado = _limpo(props.get("plainCitation"))
            editado = bool(props.get("dontUpdate")) or (bool(gerado) and gerado != _limpo(texto))
        else:  # Mendeley
            men = dados.get("mendeley") or {}
            gerado = _limpo(men.get("plainTextFormattedCitation") or men.get("formattedCitation"))
            manual = any((ci.get("manualOverride") or {}).get("isManuallyOverridden")
                         for ci in dados.get("citationItems") or [])
            editado = manual or (bool(gerado) and gerado != _limpo(texto))
        return Campo("Zotero" if zot else "Mendeley", "citacao", i, texto, obras, gerado, editado)
    if cod.startswith("ZOTERO_BIBL") or "CSL_BIBLIOGRAPHY" in cod or cod.startswith("Mendeley Bibliography"):
        dados = _json(cod) or {}
        custom = dados.get("custom") or []
        return Campo("Zotero" if cod.startswith("ZOTERO") else "Mendeley", "lista", i, texto,
                     editadas_lista=len(custom) if isinstance(custom, list) else 0)
    if cod.startswith("EN.CITE"):
        obras = []
        for cite in re.findall(r"<Cite>(.*?)</Cite>", cod, re.S):
            autor = re.search(r"<Author>(.*?)</Author>", cite, re.S)
            ano = re.search(r"<Year>(\d{4})", cite)
            titulo = re.search(r"<title>(?:<style[^>]*>)?(.*?)(?:</style>)?</title>", cite, re.S)
            obras.append(Obra([re.sub(r"<[^>]+>", "", autor.group(1)).split(",")[0].strip()] if autor else [],
                              ano.group(1) if ano else "", re.sub(r"<[^>]+>", "", titulo.group(1)) if titulo else ""))
        return Campo("EndNote", "citacao", i, texto, obras)
    if cod.startswith("EN.REFLIST"):
        return Campo("EndNote", "lista", i, texto)
    return None


# ------------------------------------------------------------------ leitura do documento
def _indice_paragrafos(d):
    idx = {}
    for b in d.blocos:
        el = b.obj._p if b.tipo == "p" else b.obj._tbl
        idx[el] = b.i
        if b.tipo == "t":
            for p in el.iter(W_P):
                idx[p] = b.i
    return idx


def _bloco_de(el, idx):
    for anc in el.iterancestors():
        if anc in idx:
            return idx[anc]
    return None


def _preferencias(d):
    """Estilo e idioma gravados no documento (propriedades personalizadas do Zotero ou do Mendeley)."""
    try:
        part = d.doc.part.package
        blob = None
        for p in part.iter_parts():
            if str(p.partname).endswith("/docProps/custom.xml"):
                blob = p.blob
                break
        if blob is None:
            return "", ""
        xml = blob.decode("utf-8", "ignore")
    except Exception:
        return "", ""
    valores = [_html.unescape(v) for v in re.findall(r"<vt:lpwstr>(.*?)</vt:lpwstr>", xml, re.S)]
    junto = "".join(valores)
    estilo = re.search(r"<style[^>]*\bid=\"([^\"]+)\"", junto)
    idioma = re.search(r"<style[^>]*\blocale=\"([^\"]+)\"", junto)
    if estilo:
        return estilo.group(1), idioma.group(1) if idioma else ""
    url = next((v for v in valores if re.match(r"https?://(www\.zotero\.org|csl\.mendeley\.com)/styles/", v.strip())), "")
    return url.strip(), ""


def ler(d):
    """Campos de gerenciadores do documento (guardado durante a análise)."""
    return _cache.memo(("gerenciadores", d), lambda: _ler(d))


def _ler(d):
    out = Gerenciadores()
    if getattr(d, "pdf", None) is not None:
        return out
    body = d.doc.element.body
    if body.find(".//" + qn("w:instrText")) is None and body.find(".//" + qn("w:fldSimple")) is None:
        return out
    idx = _indice_paragrafos(d)
    pilha = []  # campos abertos: {"instr": [...], "texto": [...], "fase": "instr"|"res", "el": el}
    for el in body.iter(*TAGS):
        tag = el.tag
        if tag == TAGS[0]:
            tipo = el.get(qn("w:fldCharType"))
            if tipo == "begin":
                pilha.append({"instr": [], "texto": [], "fase": "instr", "el": el})
            elif tipo == "separate" and pilha:
                pilha[-1]["fase"] = "res"
            elif tipo == "end" and pilha:
                f = pilha.pop()
                texto = "".join(f["texto"])
                if pilha:  # campo dentro de campo: o texto também é do de fora
                    pilha[-1]["texto"].append(texto)
                c = _interpretar("".join(f["instr"]), texto, _bloco_de(f["el"], idx))
                if c is not None and c.i is not None:
                    out.campos.append(c)
        elif tag == TAGS[1]:
            if pilha and pilha[-1]["fase"] == "instr":
                pilha[-1]["instr"].append(el.text or "")
        elif tag == TAGS[4]:
            texto = "".join(t.text or "" for t in el.iter(qn("w:t")))
            c = _interpretar(el.get(qn("w:instr")) or "", texto, _bloco_de(el, idx))
            if c is not None and c.i is not None:
                out.campos.append(c)
        elif pilha and pilha[-1]["fase"] == "res":
            if el.getparent() is not None and el.getparent().getparent() is not None and \
                    el.getparent().getparent().tag == qn("w:fldSimple"):
                continue
            pilha[-1]["texto"].append("\t" if tag == TAGS[3] else (el.text or ""))
    if out.campos:
        out.estilo, out.idioma = _preferencias(d)
    return out


def estilo_legivel(estilo):
    """'http://www.zotero.org/styles/apa' -> 'apa'."""
    return re.sub(r"^.*/styles/", "", estilo or "").strip("/") or estilo


def eh_abnt(estilo):
    return bool(ABNT.search(estilo or ""))

