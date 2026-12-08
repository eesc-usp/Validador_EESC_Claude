"""Normas personalizadas, conferências de consistência e template EESC."""
import io

import pytest
from conftest import EXEMPLOS, TEMPLATE
from docx import Document

from verificador import AJUSTAR, OK, analisar
from verificador import perfil as PF
from verificador.documento import Documento
from verificador.trabalho import detectar


def itens(achados):
    return {a.item: a for a in achados if a.status != OK}


def test_norma_personalizada_muda_a_verificacao():
    p = {"nome": "Teste", "fonte_texto": 11, "regras": [
        {"nome": "Sem 'presente trabalho'", "tipo": "proibir", "padrao": "presente trabalho", "onde": "documento"},
        {"nome": "Tem AGRADECIMENTOS", "tipo": "exigir", "padrao": "AGRADECIMENTOS", "onde": "documento"}]}
    achados, _ = analisar(EXEMPLOS / "exemplo_tcc_correto.docx", p)
    nomes = set(itens(achados))
    assert "Fonte do texto (tamanho 11)" in nomes
    assert "Tem AGRADECIMENTOS" in nomes


def test_sanear_ignora_valores_invalidos():
    p = PF.sanear({"margens": {"esquerda": "2,5", "direita": 99}, "citacao_autor": "xpto", "lixo": 1})
    assert p["margens"]["esquerda"] == 2.5 and p["margens"]["direita"] == 2.0
    assert p["citacao_autor"] == "mista"


def test_padroes_eesc_sem_diferencas():
    assert PF.eh_padrao(PF.EESC) and PF.eh_padrao(PF.EESC_POS)
    assert PF.EESC["tipo"] == "tcc" and PF.EESC_POS["tipo"] == "pos"


def test_consistencia_ano_titulo_e_mencoes():
    d = Document(EXEMPLOS / "exemplo_correto.docx")
    for r in d.paragraphs[3].runs:
        r.text = r.text.replace("2026", "2025")
    d.paragraphs[2].runs[0].text = "Outro título qualquer"
    for p in d.paragraphs:
        if p.text.startswith("Foram analisados"):
            p.runs[-1].text += " Ver a Figura 9 e a seção 5.2."
    buf = io.BytesIO()
    d.save(buf)
    nomes = itens(analisar(io.BytesIO(buf.getvalue()), PF.EESC_POS)[0])
    assert "Autor, título e ano iguais em todo o trabalho" in nomes
    assert "Figuras, tabelas, seções e apêndices citados existem" in nomes


def test_template_eesc():
    assert detectar(Documento(TEMPLATE))[0] == "pos"
    nomes = itens(analisar(TEMPLATE, PF.EESC_POS)[0])
    assert "Textos de exemplo do template removidos" in nomes


@pytest.mark.parametrize("tipo", ["Monograph (Final Course Project)", "Undergraduate thesis", "Final Paper",
                                  "Course Completion Work", "Trabalho de Conclusão de Curso (Graduação)"])
def test_abstract_referencia_em_ingles_nao_vira_segundo_paragrafo(tipo):
    """A referência do trabalho acima do abstract, com o tipo traduzido, não conta como parágrafo do texto;
    um abstract partido em dois continua sendo apontado."""
    import copy
    import re

    from docx.text.paragraph import Paragraph

    def status(dividir):
        d = Document(str(EXEMPLOS / "exemplo_tcc_correto.docx"))
        ix = next(i for i, p in enumerate(d.paragraphs) if p.text.strip().upper() == "ABSTRACT")
        ref = d.paragraphs[ix + 1]
        texto = ref.text
        for r in ref.runs[1:]:
            r.text = ""
        ref.runs[0].text = re.sub(r"Trabalho de Conclusão de Curso \(Graduação\)", tipo, texto)
        if dividir:
            corpo = d.paragraphs[ix + 2]
            novo = copy.deepcopy(corpo._p)
            corpo._p.addnext(novo)
            t = corpo.runs[0].text
            corpo.runs[0].text = t[:len(t) // 2]
            Paragraph(novo, corpo._parent).runs[0].text = t[len(t) // 2:]
        buf = io.BytesIO()
        d.save(buf)
        return next(a for a in analisar(io.BytesIO(buf.getvalue()))[0]
                    if a.item.startswith("Abstract: parágrafo")).status

    assert status(False) == OK
    assert status(True) == AJUSTAR


@pytest.mark.parametrize("arquivo, original, novo, esperado", [
    ("exemplo_tcc_correto.docx", "Trabalho de Conclusão de Curso (Graduação)", "Monograph (Conclusion Course Paper)",
     OK),
    ("exemplo_tcc_correto.docx", "Trabalho de Conclusão de Curso (Graduação) – Escola de Engenharia de São Carlos",
     "Undergraduate thesis – São Carlos School of Engineering", OK),
    ("exemplo_tcc_correto.docx", "Trabalho de Conclusão de Curso (Graduação)", "Final Paper", OK),
    ("exemplo_correto.docx", "Dissertação (Mestrado em Engenharia) – Escola de Engenharia de São Carlos",
     "Dissertation (Master's degree in Engineering) – School of Engineering of São Carlos", OK),
    ("exemplo_correto.docx", "Dissertação (Mestrado em Engenharia)", "Thesis (Doctorate in Engineering)", AJUSTAR),
    ("exemplo_correto.docx", "Escola de Engenharia de São Carlos, ", "", AJUSTAR),
])
def test_abstract_referencia_com_tipo_e_instituicao_em_ingles(arquivo, original, novo, esperado):
    """v3.6.9: no abstract, o tipo de trabalho e a instituição valem em português (como no template) ou em inglês;
    grau trocado ou instituição ausente continuam apontados."""
    d = Document(str(EXEMPLOS / arquivo))
    ix = next(i for i, p in enumerate(d.paragraphs) if p.text.strip().upper() == "ABSTRACT")
    ref = d.paragraphs[ix + 1]
    assert original in ref.text
    ref.runs[0].text = ref.text.replace(original, novo)
    buf = io.BytesIO()
    d.save(buf)
    achados = analisar(io.BytesIO(buf.getvalue()), PF.EESC_POS if arquivo == "exemplo_correto.docx" else None)[0]
    a = next(a for a in achados if a.item == "Abstract: referência do trabalho acima do texto")
    assert a.status == esperado, a.detalhe


def test_funcoes_de_texto_v366():
    """Casos do TCC em abnTeX2 que geravam marcações falsas."""
    from verificador.referencias import RE_LATIM, _sigla_como_pessoa
    from verificador.tipografia import _parenteses_ok
    assert _parenteses_ok("A aeronave KC-390 (Figura 2) é um exemplo (D = 3) e (Tabelas 1, e 3).")
    assert _parenteses_ok("itens: a) um; b) dois")
    assert not _parenteses_ok("parêntese (sem fechar")
    assert _sigla_como_pessoa("FAA, F. A. A. System Safety Analysis.")
    assert not _sigla_como_pessoa("LIMA, C. Recuperação da informação.")
    assert all(RE_LATIM.fullmatch(t) for t in ("S.l.", "S.l.: s.n.", "et al.", "apud", "In:"))


def test_desmarcar_ponto_e_trecho_docx():
    """v3.6.8: quem confere pode desmarcar um ponto inteiro ou um trecho; o desmarcado sai do arquivo do aluno,
    das contagens e do relatório (o arquivo do aluno continua sem nenhuma palavra alterada)."""
    from verificador import anotacao, relatorio
    from verificador.visualizacao import achados_ativos, serializar
    dados = (EXEMPLOS / "exemplo_tcc_com_erros.docx").read_bytes()
    ach, _ = analisar(io.BytesIO(dados))
    ser = serializar(Documento(io.BytesIO(dados)), ach)
    assert len({s["chave"] for s in ser}) == len(ser)                     # chave única por ponto
    alvo = next(s for s in ser if s["status"] != OK and len(s["locais"]) > 1)
    _, n0 = anotacao.gerar(dados, ach)
    _, n1 = anotacao.gerar(dados, ach, desmarcados=[alvo["locais"][0]["k"]])
    _, n2 = anotacao.gerar(dados, ach, desmarcados=[alvo["chave"]])
    _, n3 = anotacao.gerar(dados, ach, desmarcados=[lc["k"] for lc in alvo["locais"]])
    assert n1 == n0 - 1 and n2 == n0 - len(alvo["locais"]) and n3 == n2   # todos os trechos = o ponto inteiro
    sem = achados_ativos(ach, ser, [alvo["chave"]])
    assert len(sem) == len(ach) - 1 and all(a.item != alvo["item"] for a in sem)
    assert len(achados_ativos(ach, ser, [alvo["locais"][0]["k"]])) == len(ach)   # em parte: o ponto continua
    texto = "\n".join(c.text for t in Document(io.BytesIO(relatorio.gerar(sem, "x.docx"))).tables
                      for r in t.rows for c in r.cells)
    assert alvo["item"] not in texto
    assert alvo["item"] in "\n".join(c.text for t in Document(io.BytesIO(relatorio.gerar(ach, "x.docx"))).tables
                                      for r in t.rows for c in r.cells)
    geral = next((s for s in ser if s["status"] != OK and not s["locais"]), None)
    if geral:                                                              # ponto sem trecho (ex.: margens)
        assert len(achados_ativos(ach, ser, [geral["chave"]])) == len(ach) - 1
