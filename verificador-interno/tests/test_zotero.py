"""Métodos aproveitados do Zotero: campos de gerenciadores no .docx, identificadores, duplicatas, sobrenomes
coincidentes e ordenação natural. Os documentos são montados aqui, com códigos de campo iguais aos que o
Zotero e o Mendeley gravam no Word."""
import io
import json
import zipfile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from verificador import analisar
from verificador import identificadores as ID
from verificador.documento import Documento
from verificador.gerenciador import ler
from verificador.referencias import chave_ordem

TEXTO = ("Este parágrafo tem texto suficiente para representar o texto corrido de um trabalho acadêmico "
         "e para que o verificador reconheça a parte textual. ")


def _campo(p, instr, resultado):
    def fld(tipo):
        r = OxmlElement("w:r")
        f = OxmlElement("w:fldChar")
        f.set(qn("w:fldCharType"), tipo)
        r.append(f)
        p._p.append(r)
    fld("begin")
    r = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    r.append(it)
    p._p.append(r)
    fld("separate")
    p.add_run(resultado)
    fld("end")


def _zotero(itens, gerado):
    dados = {"citationID": "x", "properties": {"formattedCitation": gerado, "plainCitation": gerado,
                                               "noteIndex": 0},
             "citationItems": [{"id": k, "itemData": it} for k, it in enumerate(itens)],
             "schema": "https://github.com/citation-style-language/schema/raw/master/csl-citation.json"}
    return " ADDIN ZOTERO_ITEM CSL_CITATION " + json.dumps(dados, ensure_ascii=False) + " "


def _item(familia, ano, titulo, **kw):
    return {"type": kw.pop("type", "book"), "title": titulo, "author": [{"family": familia, "given": "A."}],
            "issued": {"date-parts": [[ano]]}, **kw}


def _trabalho(d, refs, corpo):
    d.add_paragraph("1 INTRODUÇÃO").runs[0].bold = True
    for montar in corpo:
        montar(d.add_paragraph())
    d.add_paragraph(TEXTO * 2)
    d.add_paragraph("REFERÊNCIAS").alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in refs:
        d.add_paragraph(r)


def _salvar(d, prefs=None):
    buf = io.BytesIO()
    d.save(buf)
    if not prefs:
        return buf.getvalue()
    # propriedades personalizadas do documento, como o plugin do Zotero grava (ZOTERO_PREF_1)
    entrada = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    saida = io.BytesIO()
    with zipfile.ZipFile(saida, "w", zipfile.ZIP_DEFLATED) as z:
        for nome in entrada.namelist():
            dados = entrada.read(nome)
            if nome == "[Content_Types].xml":
                dados = dados.replace(b"</Types>", b'<Override PartName="/docProps/custom.xml" ContentType="application/'
                                      b'vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>')
            if nome == "_rels/.rels":
                dados = dados.replace(b"</Relationships>", b'<Relationship Id="rIdCustom" Type="http://schemas.'
                                      b'openxmlformats.org/officeDocument/2006/relationships/custom-properties" '
                                      b'Target="docProps/custom.xml"/></Relationships>')
            z.writestr(nome, dados)
        from xml.sax.saxutils import escape
        z.writestr("docProps/custom.xml", (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.'
            'org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/'
            '2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" '
            f'name="ZOTERO_PREF_1"><vt:lpwstr>{escape(prefs)}</vt:lpwstr></property></Properties>').encode())
    return saida.getvalue()


def _achados(dados):
    a, _ = analisar(io.BytesIO(dados))
    return {x.item: x for x in a}


REFS = ["SILVA, A. Gestão de projetos. São Paulo: Atlas, 2020.",
        "SOUZA, B. Engenharia de produção. Rio de Janeiro: LTC, 2019."]


def test_campos_do_zotero_estilo_idioma_e_citacao_editada():
    d = Document()
    _trabalho(d, REFS, [
        lambda p: (p.add_run(TEXTO), _campo(p, _zotero([_item("Silva", 2020, "Gestão de projetos")], "(SILVA, 2020)"), "(SILVA, 2020)")),
        # editada à mão: o Zotero gerou "(SOUZA, 2019)", o aluno trocou por "(Souza, 2019, p. 3)"
        lambda p: (p.add_run(TEXTO), _campo(p, _zotero([_item("Souza", 2019, "Engenharia de produção")],
                                                       "(SOUZA, 2019)"), "(Souza, 2019, p. 3)")),
        # obra citada pelo Zotero que não está na lista digitada à mão
        lambda p: (p.add_run(TEXTO), _campo(p, _zotero([_item("Costa", 2018, "Logística reversa")], "(COSTA, 2018)"), "(COSTA, 2018)")),
    ])
    prefs = ('<data data-version="3" zotero-version="7.0"><session id="a"/>'
             '<style id="http://www.zotero.org/styles/apa" locale="en-US" hasBibliography="1"/><prefs/></data>')
    dados = _salvar(d, prefs)
    g = ler(Documento(io.BytesIO(dados)))
    assert [c.gerenciador for c in g.citacoes] == ["Zotero"] * 3 and not g.listas
    assert g.estilo == "http://www.zotero.org/styles/apa" and g.idioma == "en-US"
    assert [c.editado for c in g.citacoes] == [False, True, False]
    a = _achados(dados)
    assert a["Estilo do gerenciador de referências"].status == "Ajustar"
    assert "apa" in a["Estilo do gerenciador de referências"].detalhe
    assert a["Idioma do estilo do gerenciador"].status == "Ajustar"
    assert a["Citação do gerenciador editada à mão"].status == "Verificar"
    assert "(SOUZA, 2019)" in str(a["Citação do gerenciador editada à mão"].trechos[0])
    falta = a["Obra citada pelo gerenciador sem referência na lista"]
    assert falta.status == "Ajustar" and "Costa" in str(falta.trechos[0]) and "digitada à mão" in falta.como_corrigir


def test_mendeley_e_vinculo_exato_pelo_campo():
    item = _item("Instituto Brasileiro de Geografia e Estatística", 2021, "Censo", type="report")
    dados_m = {"citationID": "m", "properties": {"noteIndex": 0},
               "citationItems": [{"id": "1", "itemData": item, "isTemporary": False}],
               "mendeley": {"formattedCitation": "(IBGE, 2021)", "plainTextFormattedCitation": "(IBGE, 2021)"}}
    d = Document()
    _trabalho(d, ["INSTITUTO BRASILEIRO DE GEOGRAFIA E ESTATÍSTICA. Censo. Rio de Janeiro: IBGE, 2021."], [
        lambda p: (p.add_run(TEXTO), _campo(p, " ADDIN CSL_CITATION " + json.dumps(dados_m), "(IBGE, 2021)"))])
    a = _achados(_salvar(d))
    assert "Mendeley" in a["Citações inseridas por gerenciador de referências"].detalhe
    # a sigla não bate pelo texto com a entidade por extenso, mas o campo liga a citação à referência
    assert a["Toda citação está nas referências"].status == "OK"
    assert a["Toda referência foi citada no texto"].status == "OK"


def test_identificadores():
    assert ID.isbn("ISBN 978-85-216-1234-6")[0] == "9788521612346"
    assert "seria 6" in ID.isbn("ISBN 978-85-216-1234-0")[2]
    assert ID.isbn("ISBN 0-306-40615-2")[0] == ID.isbn("ISBN 978-0-306-40615-7")[0]   # ISBN-10 = ISBN-13
    assert ID.issn("ISSN 0378-5955")[0] == "0378-5955" and ID.issn("ISSN 0378-5954")[2]
    assert ID.doi("DOI: 10.1590/S0100-404220.")[0] == "10.1590/s0100-404220"
    assert ID.doi("DOI: 1590/abc.")[2]
    d = Document()
    _trabalho(d, ["SILVA, A. Gestão. São Paulo: Atlas, 2020. ISBN 978-85-216-1234-0."],
              [lambda p: p.add_run(TEXTO + "(Silva, 2020).")])
    ident = _achados(_salvar(d))["DOI, ISBN e ISSN válidos"]
    assert ident.status == "Verificar" and "seria 6" in ident.trechos[0]


def test_duplicatas_pela_regra_do_zotero():
    refs = [
        # mesmo ISBN (10 e 13 dígitos) com grafias diferentes: duplicata
        "LIMA, C. Projeto de fábrica. 2. ed. São Paulo: Blucher, 2015. ISBN 0-306-40615-2.",
        "LIMA, Carlos. Projeto da fábrica: teoria. São Paulo: Edgard Blucher, 2015. ISBN 978-0-306-40615-7.",
        # mesmo título, ano vizinho, mesmo autor: duplicata (edição registrada com ano errado)
        "MOURA, D. Manutenção industrial. São Paulo: Érica, 2018.",
        "MOURA, D. Manutenção industrial. São Paulo: Érica, 2019.",
        # mesmo título e autor, mas DOIs diferentes (volumes): não é duplicata
        "NUNES, E. Tópicos de estatística. Revista X, v. 1, p. 1-10, 2020. DOI: 10.1234/a1.",
        "NUNES, E. Tópicos de estatística. Revista X, v. 2, p. 1-10, 2020. DOI: 10.1234/a2.",
    ]
    d = Document()
    _trabalho(d, refs, [lambda p: p.add_run(TEXTO + "(Lima, 2015; Moura, 2018; Moura, 2019; Nunes, 2020).")])
    dup = _achados(_salvar(d))["Referência repetida"]
    texto = " ".join(dup.trechos)
    assert len(dup.trechos) == 2 and "mesmo ISBN" in texto and "mesmo título" in texto and "NUNES" not in texto


def test_sobrenome_igual_no_mesmo_ano_pede_iniciais():
    refs = ["ALMEIDA, C. Redes de computadores. São Paulo: Atlas, 2002.",
            "ALMEIDA, M. Sistemas operacionais. São Paulo: Atlas, 2002."]
    d = Document()
    _trabalho(d, refs, [lambda p: p.add_run(TEXTO + "Como mostram (Almeida, 2002) e (Almeida, M., 2002)."),
                        lambda p: p.add_run(TEXTO + "Segundo Carla Almeida (2002), isso vale.")])
    a = _achados(_salvar(d))["Sobrenomes iguais no mesmo ano com iniciais"]
    assert a.status == "Ajustar" and len(a.trechos) == 1 and "(Almeida, 2002)" in str(a.trechos[0].m)


def test_ordenacao_natural():
    assert chave_ordem("ANEXO 2 do plano diretor. Brasília, 2020.") < chave_ordem("ANEXO 10 do plano diretor. Brasília, 2020.")
    assert chave_ordem("SILVA, A. Obra. 2020.") < chave_ordem("SILVA JUNIOR, B. Obra. 2020.")   # nada antes de algo
    assert chave_ordem("ÁVILA, J. Obra. 2020.") < chave_ordem("AZEVEDO, J. Obra. 2020.")        # sem acento
