"""Elementos do trabalho: aparece? está formatado? o conteúdo é verdadeiro?

Não exige que cada elemento esteja na mesma página/posição do template: cada um é procurado no arquivo
inteiro. Para cada elemento o verificador responde três perguntas:

1. **Aparece?** – obrigatório, condicional ou opcional (conforme o tipo de trabalho e a norma escolhida);
2. **Está formatado?** – título sem número, centralizado e em maiúsculas; recuos e alinhamentos próprios;
3. **É verdade?** – o conteúdo confere com o resto do documento:
   autor, título e ano iguais na capa, folha de rosto, ficha e referência do resumo; orientador igual na folha
   de rosto e na ficha; nº de palavras-chave = nº de keywords; toda "Figura 3", "Tabela 2", "seção 2.1",
   "Apêndice A" citada existe; siglas da lista usadas no texto (e vice-versa) e em ordem alfabética;
   páginas do sumário e das listas conferem com a paginação que o Word gravou no arquivo; a epígrafe tem
   a obra nas referências; a errata tem o quadro "Folha / Linha / Onde se lê / Leia-se".
"""
import re
from collections import Counter

from docx.enum.text import WD_ALIGN_PARAGRAPH

from . import docx_util as du
from . import perfil as PF
from .cache import qn
from .documento import chave
from .estrutura import RE_ILU, RE_TAB, _amostra, _candidato_titulo
from .modelo import AJUSTAR, OK, VERIFICAR, Achado

CAT = "Elementos do trabalho"

OBRIG, COND, OPC = "obrigatório", "condicional", "opcional"


# ------------------------------------------------------------------ utilidades
def _pars(d):
    return [b for b in d.blocos if b.tipo == "p" and b.texto]


def _titulo(d, rx, depois_de=None):
    """Primeiro parágrafo curto, em qualquer lugar do arquivo (ou depois do bloco depois_de), cujo texto (sem
    número) é o título rx."""
    r = re.compile(rf"^(\d+(\.\d+)*\.?\s*[-–]?\s*)?({rx})\s*:?$")
    for b in _pars(d):
        if depois_de is not None and b.i <= depois_de:
            continue
        if len(b.texto) <= 90 and "\t" not in b.bruto and r.match(chave(b.texto).strip()):
            return b
    return None


def _ate_proximo_titulo(d, b, limite=80):
    """Parágrafos da seção que começa em b (até o próximo título em maiúsculas ou limite)."""
    out = []
    for x in d.blocos[b.i + 1:b.i + 1 + limite]:
        if x.tipo != "p" or not x.texto:
            continue
        k = chave(x.texto).strip()
        # (o título seguinte está em maiúsculas no próprio texto: chave() deixa tudo em maiúsculas, então ela não
        # serve para ver isso; "AISWEB Aeronautical Information..." de uma lista de siglas não é título)
        if len(k) <= 80 and re.fullmatch(r"[A-Z0-9 \-–:.]{5,}", k) and not any(c.islower() for c in x.texto) and \
                not re.match(r"^[A-Z][A-Z' \-]+,\s", x.texto) and "\t" not in x.bruto and out:
            break
        out.append(x)
    return out


def paginas(d):
    """{índice do bloco: página física} pela paginação que o Word grava ao salvar (lastRenderedPageBreak).

    Devolve {} quando o arquivo não tem essa informação (gerado por outro programa ou nunca salvo no Word).
    """
    lt = getattr(d, "pdf", None)
    if lt is not None:
        # PDF: vale o número impresso na página (o sumário usa esse número, não a contagem das folhas)
        impressos = {pg.n: int(pg.numero["texto"]) for pg in lt.paginas
                     if pg.numero and str(pg.numero.get("texto", "")).isdigit()}
        if len(impressos) >= 3:
            out = {}
            for b in d.blocos:
                n = lt.pagina_do_bloco(b.i)
                if n is None:
                    continue
                if n in impressos:
                    out[b.i] = impressos[n]
                else:   # página sem número: pela vizinha numerada mais próxima
                    viz = min(impressos, key=lambda k: abs(k - n))
                    if abs(viz - n) <= 3:
                        out[b.i] = impressos[viz] + (n - viz)
            return out
    corpo = d.doc.element.body
    if len(corpo.findall(".//" + qn("w:lastRenderedPageBreak"))) < 5:
        return {}
    pag, out = 1, {}
    for b in d.blocos:
        el = b.obj._p if b.tipo == "p" else b.obj._tbl
        antes_do_texto = True
        inicio = pag
        for x in el.iter(qn("w:lastRenderedPageBreak"), qn("w:t")):
            if x.tag == qn("w:t"):
                if (x.text or "").strip():
                    antes_do_texto = False
            else:
                pag += 1
                if antes_do_texto:
                    inicio = pag
        out[b.i] = inicio
    return out


# ------------------------------------------------------------------ dados do trabalho
def ref_do_resumo(d, titulo_rx=r"RESUMO"):
    tb = _titulo(d, titulo_rx)
    if not tb:
        return None
    for x in _ate_proximo_titulo(d, tb, 12):
        m = re.match(r"^([A-ZÀ-Ý][A-ZÀ-Ý' \-]+),\s*(.+?)\.\s+((?:19|20)\d{2})\.\s+(.+)$", x.texto)
        if m:
            sobrenome, resto, ano, tipo = m.groups()
            mi = re.match(r"^((?:[A-ZÀ-Ý]\.\s*)+)\s*(.+)$", resto)
            if mi:
                prenomes, titulo = mi.group(1).strip(), mi.group(2)
            else:
                partes = resto.split(". ", 1)
                prenomes, titulo = (partes[0], partes[1]) if len(partes) == 2 else ("", resto)
            return {"sobrenome": sobrenome.strip(), "prenomes": prenomes, "titulo": titulo.strip(" ."),
                    "ano": ano, "tipo": tipo, "bloco": x}
    return None


def _norm(t):
    return re.sub(r"[^A-Z0-9 ]", " ", chave(t)).split()


# ------------------------------------------------------------------ "é verdade?"
def consistencia(d):
    out = []
    pre = [b for b in _pars(d) if d.regiao(b.i) == "pre"] or _pars(d)[:150]
    ref = ref_do_resumo(d)
    ref_en = ref_do_resumo(d, r"ABSTRACT")
    excl = {x["bloco"].i for x in (ref, ref_en) if x}
    pre_txt = " ".join(" ".join(_norm(b.texto)) for b in pre if b.i not in excl)
    ficha_b = next((b for b in pre if re.search(r"CATALOGACAO|FICHA CATALOGRAFICA|\bCDD\b|\bCDU\b", chave(b.texto))
                    and not re.search(r"DEVE CONTER|PODE SER ELABORADA|DEVE SER ELABORADA", chave(b.texto))), None)
    ficha_txt = ""
    if ficha_b:
        ficha_txt = " ".join(" ".join(_norm(b.texto)) for b in pre if ficha_b.i <= b.i <= ficha_b.i + 25)

    if ref:
        probs = []
        sob = " ".join(_norm(ref["sobrenome"]))
        if sob and sob not in pre_txt:
            probs.append(f"o autor “{ref['sobrenome']}” não aparece na capa/folha de rosto")
        tit = " ".join(_norm(re.split(r"[:.]", ref["titulo"])[0]))[:60]
        if len(tit) > 8 and tit not in pre_txt:
            probs.append(f"o título “{ref['titulo'][:60]}” não aparece igual na capa/folha de rosto")
        anos_pre = set()
        for b in pre:   # linhas que são só o ano, ou "São Carlos, 2025" (capa, folha de rosto)
            for ln in (b.bruto or b.texto).split("\n"):
                m = re.fullmatch(r"\s*(?:S[ãa]o Carlos\s*[,\-–]?\s*)?((?:19|20)\d{2})\.?\s*", ln)
                if m:
                    anos_pre.add(m.group(1))
        anos = anos_pre | {ref["ano"]} | ({ref_en["ano"]} if ref_en else set())
        if len(anos) > 1:
            probs.append("anos diferentes entre capa, folha de rosto e resumo/abstract: " + ", ".join(sorted(anos)))
        if ref_en:
            if " ".join(_norm(ref_en["sobrenome"])) != sob:
                probs.append(f"autor do abstract (“{ref_en['sobrenome']}”) diferente do resumo")
        if ficha_txt:
            if sob and sob not in ficha_txt:
                probs.append("a ficha catalográfica traz outro autor")
            if ref["ano"] not in ficha_txt:
                probs.append("a ficha catalográfica traz outro ano")
        out.append(Achado(CAT, "Autor, título e ano iguais em todo o trabalho", AJUSTAR if probs else OK,
                          "; ".join(probs) if probs else
                          f"{ref['sobrenome']} · {ref['titulo'][:50]} · {ref['ano']}",
                          "Autor, título e ano devem ser idênticos na capa, folha de rosto, ficha catalográfica e "
                          "nas referências do resumo e do abstract." if probs else "", "3.1",
                          blocos=[ref["bloco"].i]))

    # orientador: folha de rosto × ficha
    ori = next((b for b in pre if re.match(r"^(ORIENTADOR|ORIENTADORA|ORIENTADOR\(A\)|ADVISOR|SUPERVISOR)\b",
                                            chave(b.texto))), None)
    if ori and ficha_txt and re.search(r"ORIENTADOR", ficha_txt):
        nome = [t for t in _norm(ori.texto.split(":", 1)[-1]) if len(t) > 3 and t not in
                ("PROF", "PROFA", "DRA", "DOUTOR", "DOUTORA")]
        if nome and nome[-1] not in ficha_txt:
            out.append(Achado(CAT, "Orientador igual na folha de rosto e na ficha", AJUSTAR,
                              f"“{ori.texto[:60]}” não confere com a ficha catalográfica",
                              "Use o mesmo nome do(a) orientador(a) na folha de rosto e na ficha.", "3.1.2.1.2",
                              blocos=[ori.i]))

    # palavras-chave × keywords
    def termos(rx):
        b = next((x for x in _pars(d) if re.match(rx, chave(x.texto))), None)
        if not b:
            return None, None
        corpo = b.texto.split(":", 1)[-1]
        return [t for t in re.split(r"[.;]\s*", corpo) if t.strip()], b
    pc, bpc = termos(r"PALAVRAS[- ]?CHAVES?\s*:")
    kw, bkw = termos(r"KEY[- ]?WORDS?\s*:")
    if pc is not None and kw is not None:
        out.append(Achado(CAT, "Mesmo número de palavras-chave e keywords", OK if len(pc) == len(kw) else VERIFICAR,
                          f"{len(pc)} palavras-chave e {len(kw)} keywords",
                          "As keywords são a tradução das palavras-chave: mesma quantidade e mesma ordem."
                          if len(pc) != len(kw) else "", "3.1.2.1.9", blocos=[bkw.i]))
    return out


def mencoes(d):
    """Toda 'Figura 3', 'Tabela 2', 'seção 2.1', 'Apêndice A' citada no texto existe."""
    existentes = set()
    for b in _pars(d):
        m = RE_ILU.match(b.texto)
        if m:
            existentes.add((m.group(1).capitalize().replace("Grafico", "Gráfico"), m.group(2)))
        m = RE_TAB.match(b.texto)
        if m:
            existentes.add(("Tabela", m.group(1)))
    secoes = set()
    for b in d.paragrafos():
        m = _candidato_titulo(b) if d.regiao(b.i) != "pre" else None
        if m and m != "auto":
            secoes.add(m.group(1))
        mm = re.match(r"^(\d{1,2}(?:\.\d{1,2}){0,5})\.?\s+\S", b.texto)
        if mm and len(b.texto) < 150 and d.regiao(b.i) != "pre":
            secoes.add(mm.group(1))
    autos = [b for b in d.paragrafos() if _candidato_titulo(b) == "auto"]
    anexos = {(m.group(1), m.group(2)) for b in _pars(d)
              for m in [re.match(r"^(APENDICE|ANEXO)\s+([A-Z]{1,2})\b", chave(b.texto))] if m}
    faltam = []
    for b in d.paragrafos("textual") + d.paragrafos("pos"):
        t = b.texto
        if RE_ILU.match(t) or RE_TAB.match(t) or re.match(r"^Fonte\b", t) or len(t) < 15:
            continue
        for m in re.finditer(r"\b(Figuras?|Fig\.|Gr[áa]ficos?|Quadros?|Tabelas?|Fotografias?|Mapas?)\s+"
                             r"(\d+(?:\.\d+)?)(?:\s*(?:,|e|a)\s*(\d+(?:\.\d+)?))?", t):
            tipo = m.group(1).rstrip("s").replace("Fig.", "Figura").capitalize().replace("Grafico", "Gráfico")
            for n in filter(None, (m.group(2), m.group(3))):
                if (tipo, n) not in existentes and existentes:
                    faltam.append((f"{tipo} {n}: “…{t[max(0, m.start() - 30):m.end() + 20]}…”", b.i))
        if secoes and not autos:
            for m in re.finditer(r"\b(?:[Ss]e[çc][ãa]o|[Ss]ubse[çc][ãa]o|[Cc]ap[íi]tulo|[Ii]tem)\s+"
                                 r"(\d{1,2}(?:\.\d{1,2}){0,5})\b(?!\s*%)", t):
                if m.group(1) not in secoes:
                    faltam.append((f"seção {m.group(1)}: “…{t[max(0, m.start() - 30):m.end() + 20]}…”", b.i))
        for m in re.finditer(r"\b(Ap[êe]ndice|Anexo)\s+([A-Z]{1,2})\b", t):
            alvo = "APENDICE" if m.group(1).lower().startswith("ap") else "ANEXO"
            if (alvo, m.group(2)) not in anexos:
                faltam.append((f"{m.group(1)} {m.group(2)}: “…{t[max(0, m.start() - 30):m.end() + 20]}…”", b.i))
    faltam = list(dict.fromkeys(faltam))
    return [Achado(CAT, "Figuras, tabelas, seções e apêndices citados existem", AJUSTAR if faltam else OK,
                   f"{len(faltam)} menção(ões) a algo que não existe no documento" if faltam else "todas existem",
                   "O texto cita um número que não existe (numeração mudou?). Confira a numeração ou use "
                   "referência cruzada do Word (Referências > Referência cruzada), que se atualiza sozinha."
                   if faltam else "", "2.6", _amostra([x for x, _ in faltam]), blocos=[i for _, i in faltam[:300]])]


SIGLAS_COMUNS = {"DE", "DA", "DO", "DOS", "DAS", "E", "EM", "NO", "NA", "AO", "OS", "AS", "UM", "II", "III", "IV", "VI", "VII", "VIII", "IX", "XI", "XII", "XX", "XXI", "OK", "EUA", "USA", "UK",
                 "ABNT", "NBR", "ISO", "DOI", "URL", "PDF", "ISBN", "ISSN", "ET", "AL", "CM", "MM", "KG"}


def _entradas_de_lista(d, tb):
    """(sigla ou símbolo, bloco) de cada linha de uma lista de siglas ou de símbolos, na ordem da lista."""
    entradas, vistos = [], set()
    for x in _ate_proximo_titulo(d, tb, 200):
        t = x.bruto or x.texto
        achadas = []
        m = re.match(r"^\s*([A-Za-zÀ-ÿ0-9&./\-]{2,15})\s*(?:\t+|\s{2,}|\s[-–—:]\s)\s*(\S.*)$", t) or \
            re.match(r"^\s*([A-Z][A-Z0-9&./\-]{1,14})\s+([A-ZÀ-Ý]\S*.*)$", t)   # "AISWEB Aeronautical..." (sem tab)
        if m:
            achadas.append(m.group(1).strip())
        # duas entradas que o PDF juntou num parágrafo ("AGMC<tab>Carta de ... Chart) APP<tab>Controle de ...")
        achadas += [m2.group(1) for m2 in re.finditer(r"\s([A-Za-z][A-Za-z0-9&./\-]{1,14})\t", t)]
        for s in achadas:
            if (s, x.i) not in vistos:
                vistos.add((s, x.i))
                entradas.append((s, x))
    return entradas


def siglas(d):
    tb = _titulo(d, r"LISTA DE (ABREVIATURAS E SIGLAS|ABREVIATURAS|SIGLAS|SIGLAS E ABREVIATURAS)")
    if not tb:
        return []
    entradas = _entradas_de_lista(d, tb)
    simbolos = _titulo(d, r"LISTA DE SIMBOLOS")
    # (sigla que o trabalho pôs na lista de símbolos — "TSFC Consumo específico de combustível" — também está listada)
    na_de_simbolos = {s.upper() for s, _ in _entradas_de_lista(d, simbolos)} if simbolos is not None else set()
    if not entradas:
        return [Achado(CAT, "Lista de siglas: siglas usadas no texto", VERIFICAR, "não foi possível ler as linhas",
                       "Cada linha: SIGLA, tabulação e o significado por extenso.", "3.1.2.1.11", blocos=[tb.i])]
    corpo = " ".join(b.texto for b in d.paragrafos("textual") + d.paragrafos("pos"))
    # para achar siglas soltas: só parágrafos de texto corrido (não títulos, não referências em caixa alta)
    corrido = " ".join(b.texto for b in d.paragrafos("textual") if len(b.texto) > 60 and
                       sum(c.isupper() for c in b.texto) < 0.3 * sum(c.isalpha() for c in b.texto))
    # sigla usada só numa tabela ("ROC/ROD" no cabeçalho) também é usada no trabalho
    tabelas = " ".join(c.text for b in d.blocos if b.tipo == "t" and d.regiao(b.i) != "pre"
                       for row in b.obj.rows for c in row.cells)
    # (sem diferenciar maiúsculas: "MACH" na lista e "Mach 0,8" no texto)
    nao_usadas = [(s, b.i) for s, b in entradas
                  if not re.search(rf"(?<![\wÀ-ÿ]){re.escape(s)}(?![\wÀ-ÿ])", corpo + " " + tabelas, re.I)]
    # ("VOR/DME" na lista vale para VOR e para DME)
    listadas = {p for s, _ in entradas for p in [s.upper(), *s.upper().split("/")] if p} | na_de_simbolos
    usos = Counter(re.findall(r"(?<![\wÀ-ÿ])([A-Z][A-Z0-9]{1,7})(?![\wÀ-ÿ])", corrido))
    from .tipografia import SIGLAS_IGNORAR, identificadores_entre_aspas
    entre_aspas = identificadores_entre_aspas(b.texto for b in d.paragrafos("textual"))
    # (nome ou código entre aspas — "ABUSE”, um waypoint — e código com número — FL350, BR056 — não são siglas)
    fora = sorted(s for s, n in usos.items() if n >= 3 and s not in listadas and s not in SIGLAS_COMUNS and
                  s not in SIGLAS_IGNORAR and s not in entre_aspas and not re.search(r"\d", s) and
                  not re.fullmatch(r"[IVXLC]+", s))
    ordem = [s for s in (s for s, _ in entradas)]
    chaves = [chave(s).upper() for s in ordem]
    fora_ordem = [ordem[i] for i in range(1, len(ordem)) if chaves[i] < chaves[i - 1]]
    out = [Achado(CAT, "Lista de siglas: siglas usadas no texto", VERIFICAR if nao_usadas else OK,
                  f"{len(nao_usadas)} de {len(entradas)} sigla(s) da lista não aparecem no texto" if nao_usadas
                  else f"{len(entradas)} siglas, todas usadas",
                  "Liste só as siglas que aparecem no texto." if nao_usadas else "", "3.1.2.1.11",
                  [s for s, _ in nao_usadas], blocos=[i for _, i in nao_usadas])]
    if fora:
        out.append(Achado(CAT, "Lista de siglas: siglas do texto que faltam na lista", VERIFICAR,
                          f"{len(fora)} sigla(s) usadas 3+ vezes e fora da lista",
                          "Inclua na lista as siglas usadas no texto (e escreva por extenso na 1ª menção).",
                          "3.1.2.1.11", fora[:60], blocos=[tb.i]))
    out.append(Achado(CAT, "Lista de siglas em ordem alfabética", AJUSTAR if fora_ordem else OK,
                      f"{len(fora_ordem)} fora de ordem" if fora_ordem else "em ordem",
                      "Ordene a lista alfabeticamente pela sigla." if fora_ordem else "", "3.1.2.1.11",
                      fora_ordem, blocos=[tb.i]))
    return out


def _mesmo_inicio(a, b):
    a, b = re.sub(r"\W+", " ", a.upper()).strip(), re.sub(r"\W+", " ", b.upper()).strip()
    n = min(len(a), len(b), 15)
    return n >= 3 and a[:n] == b[:n]


def paginas_sumario(d):
    """Os números de página do sumário e das listas conferem com a paginação gravada pelo Word?"""
    pg = paginas(d)
    if not pg:
        return []
    out = []
    for rx_tit, nome, tipo in ((r"SUMARIO", "Sumário", "sec"),
                               (r"LISTA DE (FIGURAS|ILUSTRACOES)", "Lista de figuras", "ilu"),
                               (r"LISTA DE TABELAS", "Lista de tabelas", "tab")):
        tb = _titulo(d, rx_tit)
        if not tb:
            continue
        entradas = []
        for x in _ate_proximo_titulo(d, tb, 300):
            t = x.bruto or x.texto
            m = re.match(r"^(.*?)(?:\.{2,}|…+|\t)+\s*(\d{1,4})\s*$", t.strip())
            if m:
                entradas.append((m.group(1).strip(), int(m.group(2)), x))
        if len(entradas) < 2:
            continue
        alvo = []
        for rot, num_pag, _x in entradas:
            k = chave(rot).strip()
            achado = None
            mnum = re.match(r"^(\d{1,2}(?:\.\d{1,2}){0,6})\.?\s+(.*)$", k)
            fim_lista = max(x.i for _, _, x in entradas)
            for b in _pars(d):
                if b.i <= fim_lista or len(b.texto) > 200 or \
                        re.search(r"(?:\.{2,}|…+|\t)\s*\d{1,4}\s*$", (b.bruto or b.texto).strip()):
                    continue   # (o próprio sumário/lista, inclusive a 2ª página dele, não conta)
                kb = chave(b.texto).strip()
                if tipo == "sec":
                    # o número e o começo do nome ("4 Estudo de caso" não casa com o item "4. Implementação")
                    ok = (mnum and re.match(rf"^{re.escape(mnum.group(1))}\.?\s+(.*)$", kb) and
                          _mesmo_inicio(re.match(rf"^{re.escape(mnum.group(1))}\.?\s+(.*)$", kb).group(1),
                                        mnum.group(2))) or \
                         (not mnum and len(k) > 4 and kb == k)
                else:
                    mm = re.match(r"^(FIGURA|TABELA|QUADRO|GRAFICO)\s+(\d+)", k)
                    ok = mm and re.match(rf"^{mm.group(1)}\s+{mm.group(2)}\b", kb)
                if ok:
                    achado = b
                    break
            if achado is not None and achado.i in pg:
                alvo.append((rot, num_pag, pg[achado.i], achado))
        if len(alvo) < 2:
            continue
        desloc = Counter(p - f for _, p, f, _ in alvo).most_common(1)[0][0]
        errados = [(f"{rot[:60]}: diz p. {p}, está na p. {f + desloc}", b.i) for rot, p, f, b in alvo
                   if abs((p - f) - desloc) > 1]
        out.append(Achado(CAT, f"{nome}: números de página conferem", VERIFICAR if errados else OK,
                          f"{len(errados)} de {len(alvo)} com página diferente" if errados else
                          f"{len(alvo)} conferidos",
                          "O sumário/lista parece desatualizado: clique nele e pressione F9 (Atualizar o índice "
                          "inteiro). Conferência feita pela paginação que o Word gravou ao salvar o arquivo."
                          if errados else "", "3.1.2.1.12", _amostra([x for x, _ in errados]),
                          blocos=[i for _, i in errados[:300]]))
    return out


def epigrafe_e_errata(d):
    out = []
    pre = [b for b in _pars(d) if d.regiao(b.i) == "pre"]
    from .referencias import extrair_referencias
    refs = extrair_referencias(d)
    for b in pre:
        if du.recuo_esquerdo_cm(b.obj) < 4 and du.alinhamento(b.obj) != WD_ALIGN_PARAGRAPH.RIGHT:
            continue
        m = re.search(r"\(([A-ZÀ-Ý][\wÀ-ÿ' \-]+?)(?:\s+et al\.)?,\s*((?:19|20)\d{2})", b.texto)
        if not m or re.search(r"ORIENTADOR|APRESENTAD", chave(b.texto)):
            continue
        sob = _norm(m.group(1))[-1].lower() if _norm(m.group(1)) else ""
        ok = any(sob in r.tokens[:6] and m.group(2) in "".join(r.anos) for r in refs)
        out.append(Achado(CAT, "Epígrafe: obra citada nas referências", OK if ok else VERIFICAR,
                          f"({m.group(1)}, {m.group(2)})" + ("" if ok else " não está nas referências"),
                          "" if ok else "A obra da epígrafe deve constar nas referências.", "3.1.2.1.7",
                          blocos=[b.i]))
        break
    er = _titulo(d, r"ERRATA")
    if er:
        seg = d.blocos[er.i + 1:er.i + 15]
        tem_tab = any(x.tipo == "t" and re.search(r"ONDE SE LE", chave(" ".join(c.text for c in x.obj._cells)))
                      for x in seg)
        tem_txt = any(x.tipo == "p" and re.search(r"ONDE SE LE", chave(x.texto)) for x in seg)
        out.append(Achado(CAT, "Errata com o quadro Folha / Linha / Onde se lê / Leia-se",
                          OK if (tem_tab or tem_txt) else VERIFICAR,
                          "presente" if (tem_tab or tem_txt) else "a errata não traz as correções",
                          "" if (tem_tab or tem_txt) else
                          "Se houver errata: referência do trabalho e um quadro com Folha, Linha, Onde se lê e "
                          "Leia-se. Se não houver erros a corrigir, retire a página.", "3.1.2.1.3",
                          blocos=[er.i]))
    return out


# ------------------------------------------------------------------ catálogo e tabela-resumo
def catalogo():
    """[(nome, regex do título ou None, obrigatoriedade, itens de formatação, itens de conteúdo)]."""
    P = PF.atual()
    EL = P["elementos"]
    o = lambda flag, padrao=OBRIG: padrao if EL.get(flag, True) else OPC
    return [
        ("Capa", "@capa", o("capa"), ["Capa: instituição, local e ano"],
         ["Autor, título e ano iguais em todo o trabalho", "Textos de exemplo do template removidos"]),
        ("Folha de rosto", "@natureza", o("natureza"), ["Folha de rosto: nota de natureza do trabalho"],
         ["Tipo de trabalho confere com a norma escolhida", "Folha de rosto: orientador(a)",
          "Folha de rosto: versão original/corrigida"]),
        ("Ficha catalográfica", "@ficha", o("ficha"), [], ["Orientador igual na folha de rosto e na ficha"]),
        ("Errata", r"ERRATA", OPC, [], ["Errata com o quadro"]),
        ("Folha de aprovação", "@aprovacao", o("folha_aprovacao"), [], []),
        ("Dedicatória", "@dedicatoria", OPC, ["Dedicatória/epígrafe com título"], []),
        ("Agradecimentos", r"AGRADECIMENTOS?", OPC, [], ["Agradecimentos: frases obrigatórias de fomento"]),
        ("Declaração de uso de IA generativa", "@ia", OBRIG if EL.get("declaracao_ia") else OPC, [],
         ["Declaração de uso de IA generativa"]),
        ("Epígrafe", "@epigrafe", OPC, [], ["Epígrafe: obra citada nas referências"]),
        ("Resumo", r"RESUMO", OBRIG, ["Resumo: parágrafo único", "Resumo: formato de 'Palavras-chave'"],
         ["Resumo: referência do trabalho acima do texto", "Mesmo número de palavras-chave e keywords"]),
        ("Abstract", r"ABSTRACT", OBRIG if EL.get("abstract", True) else OPC,
         ["Abstract: parágrafo único", "Abstract: formato de 'Keywords'"],
         ["Abstract: referência do trabalho acima do texto"]),
        ("Lista de ilustrações", r"LISTA DE (FIGURAS|ILUSTRACOES|GRAFICOS|QUADROS)", OPC, [],
         ["Lista de ilustrações confere", "Lista de figuras confere", "Lista de figuras: números de página",
          "Lista de quadros confere", "Lista de gráficos confere"]),
        ("Lista de tabelas", r"LISTA DE TABELAS", OPC, [],
         ["Lista de tabelas confere", "Lista de tabelas: números de página"]),
        ("Lista de abreviaturas e siglas", r"LISTA DE (ABREVIATURAS E SIGLAS|ABREVIATURAS|SIGLAS)", OPC,
         ["Lista de siglas em ordem alfabética"],
         ["Lista de siglas: siglas usadas no texto", "Lista de siglas: siglas do texto que faltam na lista"]),
        ("Lista de símbolos", r"LISTA DE SIMBOLOS", OPC, [], []),
        ("Sumário", r"SUMARIO", OBRIG, [],
         ["Sumário com as mesmas palavras", "Todos os títulos aparecem no sumário",
          "Sumário sem títulos que não existem", "Sumário: números de página"]),
        ("Introdução", "@introducao", OBRIG, ["Títulos das seções", "Seção primária em nova página"], []),
        ("Conclusão / Considerações finais", "@conclusao", OBRIG, [], []),
        ("Referências", "@referencias", OBRIG,
         ["Espaço simples nas referências", "Referências alinhadas", "Título em destaque", "Ordem alfabética"],
         ["Toda citação está nas referências", "Toda referência foi citada", "Referência repetida"]),
        ("Glossário", r"GLOSSARIO", OPC, [], []),
        ("Apêndice", r"APENDICES?(\s+[A-Z]{1,2}\b.*)?", OPC, [], ["Figuras, tabelas, seções e apêndices citados"]),
        ("Anexo", r"ANEXOS?(\s+[A-Z]{1,2}\b.*)?", OPC, [], []),
        ("Índice", r"INDICE", OPC, [], []),
    ]


def _em_pagina_imagem(d, rx):
    """PDF: folha inserida como digitalização com OCR (imagem da página com o texto reconhecido por baixo). O
    texto fica dentro da figura e não vira parágrafo; procura nele, nas páginas pré-textuais. Devolve um bloco
    daquela página (para apontar o lugar)."""
    lt = getattr(d, "pdf", None)
    if lt is None:
        return None
    fim = lt.pagina_do_bloco(d.i_intro) if getattr(d, "i_intro", None) is not None else 15
    for pg in lt.paginas[:fim or 15]:
        texto = " ".join(ln.texto for ln in pg.linhas if ln.tipo == "figura")
        if texto and re.search(rx, chave(texto)):
            return next((b for b in d.blocos if lt.pagina_do_bloco(b.i) == pg.n), None)
    return None


def _localizar(d, rx):
    pars = _pars(d)
    pre = [b for b in pars if d.regiao(b.i) == "pre"] or pars[:150]
    if rx == "@capa":
        return next((b for b in pre if "UNIVERSIDADE DE SAO PAULO" in chave(b.texto)), None)
    if rx == "@natureza":
        from .trabalho import detectar
        return detectar(d)[2]
    if rx == "@ficha":
        rx_f = r"CATALOGACAO NA PUBLICACAO|FICHA CATALOGRAFICA|\bCDD\b|\bCDU\b"
        return next((b for b in pars if re.search(rx_f, chave(b.texto))), None) or _em_pagina_imagem(d, rx_f)
    if rx == "@aprovacao":
        rx_a = r"FOLHA DE (AVALIACAO|APROVACAO)|APROVAD[OA] EM|BANCA EXAMINADORA|COMISSAO JULGADORA"
        return next((b for b in pars if re.search(rx_a, chave(b.texto))), None) or _em_pagina_imagem(d, rx_a)
    if rx == "@ia":
        return next((b for b in pars if re.search(r"USO DE INTELIGENCIA ARTIFICIAL|DECLARACAO DE USO DE IA",
                                                   chave(b.texto))), None)
    if rx == "@dedicatoria":
        return next((b for b in pre if du.recuo_esquerdo_cm(b.obj) >= 4 and
                     re.search(r"\b(DEDICO|DEDICAD[OA]|DEDICATORIA|A MINHA|AOS MEUS|AS MINHAS|AO MEU)\b", chave(b.texto))),
                    None)
    if rx == "@epigrafe":
        return next((b for b in pre if (du.recuo_esquerdo_cm(b.obj) >= 4 or
                                        du.alinhamento(b.obj) == WD_ALIGN_PARAGRAPH.RIGHT) and
                     re.search(r"\([A-ZÀ-Ý][^()]*,\s*(19|20)\d{2}", b.texto) and
                     not re.search(r"APRESENTAD|ORIENTADOR", chave(b.texto))), None)
    if rx == "@introducao":
        return d.blocos[d.i_intro] if d.i_intro is not None else None
    if rx == "@conclusao":
        return next((b for b in pars if d.regiao(b.i) == "textual" and len(b.texto) < 80 and
                     re.match(r"^(\d+\.?\s*[-–]?\s*)?(CONCLUS(AO|OES)|CONSIDERACOES FINAIS)\b", chave(b.texto))), None)
    if rx == "@referencias":
        return d.blocos[d.i_refs] if d.i_refs is not None else None
    if rx.startswith(("APENDICE", "ANEXO", "GLOSSARIO", "INDICE")) and d.i_intro is not None:
        # elemento pós-textual: o título de verdade vem depois da introdução (não a linha do sumário, que às vezes
        # fica sem o número da página: "APÊNDICE A – MODELAGEM COMPUTACIONAL DOS PARÂ-")
        return _titulo(d, rx, depois_de=d.i_intro) or _titulo(d, rx)
    return _titulo(d, rx)


def _formato_titulo(d, b, nome):
    """Título de elemento: sem número, centralizado, em maiúsculas."""
    k = chave(b.texto).strip()
    probs = []
    if nome in ("Capa", "Folha de rosto", "Ficha catalográfica", "Dedicatória", "Epígrafe", "Introdução",
                "Conclusão / Considerações finais", "Folha de aprovação"):
        return probs
    if re.match(r"^\d", k) and nome not in ("Apêndice", "Anexo"):
        probs.append("título numerado")
    if du.alinhamento(b.obj) != WD_ALIGN_PARAGRAPH.CENTER:
        a_mao = du.recuo_esquerdo_cm(b.obj) >= 2.5 or re.match(r"^[ \t\u00a0]{3,}", b.bruto or "")
        probs.append("centralizado com recuo ou espaços" if a_mao else "título não centralizado")
    letras = re.sub(r"[^A-Za-zÀ-ÿ]", "", b.texto)
    # As Diretrizes pedem "o mesmo destaque tipográfico das seções primárias", não maiúsculas: se os títulos dos
    # capítulos estão em maiúsculas e minúsculas ("1 Introdução", comum no LaTeX), "Resumo" segue o mesmo padrão.
    if letras and letras != letras.upper() and _primarias_em_maiusculas(d) is not False:
        probs.append("título fora de maiúsculas")
    return probs


def _primarias_em_maiusculas(d):
    """True/False: os títulos das seções primárias ("1 INTRODUÇÃO" × "1 Introdução") estão em maiúsculas.
    None se não houver títulos primários para comparar."""
    if not hasattr(d, "_prim_maius"):
        from .estrutura import _candidato_titulo
        caixa = []
        for b in d.paragrafos():
            if d.regiao(b.i) == "pre":
                continue
            m = _candidato_titulo(b)
            if m and m != "auto" and "." not in m.group(1):
                letras = re.sub(r"[^A-Za-zÀ-ÿ]", "", m.group(4))
                if letras:
                    caixa.append(letras == letras.upper())
        d._prim_maius = None if len(caixa) < 2 else sum(caixa) > len(caixa) / 2
    return d._prim_maius


def resumo_elementos(d, achados):
    """Linhas da tabela 'Elementos do trabalho' (aparece / formatação / conteúdo)."""
    linhas, extras_ = [], []
    por_item = {}
    for a in achados:
        por_item.setdefault(a.item, []).append(a)

    def busca(prefixos):
        res = []
        for p in prefixos:
            for item, lst in por_item.items():
                if item.startswith(p):
                    res += lst
        return res

    pos_intro = d.i_intro
    for nome, rx, obrig, it_fmt, it_cont in catalogo():
        b = _localizar(d, rx)
        if b is None:
            aparece = "❌ falta" if obrig == OBRIG else "— não tem"
            linhas.append({"Elemento": nome, "Exigência": obrig, "Aparece": aparece, "Formatação": "—",
                           "Conteúdo confere": "—"})
            continue
        onde = ""
        pre_el = nome not in ("Introdução", "Conclusão / Considerações finais", "Referências", "Glossário",
                              "Apêndice", "Anexo", "Índice")
        if pre_el and pos_intro is not None and b.i > pos_intro:
            onde = " (fora da parte pré-textual)"
            extras_.append(Achado(CAT, f"{nome}: posição no trabalho", VERIFICAR,
                                  "aparece depois da introdução",
                                  "Elementos pré-textuais vêm antes da introdução (não precisam estar na mesma "
                                  "página do modelo, mas sim nessa parte do trabalho).", "3.1", blocos=[b.i]))
        fmt = _formato_titulo(d, b, nome)
        ja = {t for a in achados if a.item.startswith(("Títulos sem indicativo", "Títulos centralizados com recuo"))
              and a.status != OK for t in a.trechos}
        novos = [f for f in fmt if not (b.texto in ja and f in ("título numerado", "título não centralizado",
                                                                  "centralizado com recuo ou espaços"))]
        if novos:
            extras_.append(Achado(CAT, f"{nome}: título formatado", AJUSTAR, "; ".join(novos),
                                  "Títulos de elementos sem indicativo numérico: centralizados, em maiúsculas e "
                                  "com o mesmo destaque das seções primárias.", "2.3", [b.texto[:80]], blocos=[b.i]))
        af = [a for a in busca(it_fmt) if a.status != OK]
        ac = [a for a in busca(it_cont) if a.status != OK]
        sinal = lambda lst, extra=(): ("✅ ok" if not lst and not extra else
                                       ("⚠️ " if all(x.status == VERIFICAR for x in lst) and not extra else "❌ ")
                                       + "; ".join([*extra, *(x.item for x in lst)])[:160])
        tem_cont = bool(it_cont)
        linhas.append({"Elemento": nome, "Exigência": obrig, "Aparece": "✅ sim" + onde,
                       "Formatação": sinal(af, fmt) if (it_fmt or fmt or nome not in ("Capa",)) else "—",
                       "Conteúdo confere": sinal(ac) if tem_cont else "—"})
    return linhas, extras_


def verificar(d):
    out = []
    for f in (consistencia, mencoes, siglas, paginas_sumario, epigrafe_e_errata):
        try:
            out += f(d)
        except Exception as e:
            out.append(Achado("Sistema", f"elementos.{f.__name__}", VERIFICAR, f"verificação não concluída: {e}"))
    return out
