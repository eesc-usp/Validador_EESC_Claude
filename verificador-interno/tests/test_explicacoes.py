"""Explicações em linguagem simples (explicacoes.py): todo ponto que o aluno pode receber tem um título e um "o que
fazer" sem termos da norma, os valores vêm da norma escolhida e os comentários, as notas e o relatório usam essas
explicações."""
import ast
import io
import zipfile
from pathlib import Path

from lxml import etree

from verificador import analisar, anotacao, relatorio
from verificador import perfil as PF
from verificador.explicacoes import detalhe_simples, explicar, referencia, trecho_simples
from verificador.referencias import _entrada_por_titulo

RAIZ = Path(__file__).resolve().parent.parent
# pontos só informativos (nunca pedem correção) ou nomes de partes do verificador usados em avisos de erro interno
SEM_EXPLICACAO = {"Arquivo em PDF", "Tabelas e quadros identificados", "Tipo de trabalho", "tabelas", "referências",
                  "elementos"}
# termos da norma que quem não conhece a ABNT não entende: não podem aparecer no que o aluno lê
JARGAO = ("indicativo", "alínea", "elemento de entrada", "seção primária", "seções primárias", "pré-textua",
          "designativa", "entrelinhas", "chamada", "prenome")


def _nomes_dos_pontos():
    """Nomes fixos (texto literal) de todos os pontos criados no código."""
    nomes = set()
    for arq in (RAIZ / "verificador").glob("*.py"):
        for n in ast.walk(ast.parse(arq.read_text(encoding="utf-8"))):
            if isinstance(n, ast.Call) and getattr(n.func, "id", None) == "Achado" and len(n.args) >= 2 \
                    and isinstance(n.args[1], ast.Constant):
                nomes.add(n.args[1].value)
            # pontos de tabelas: add("chave", "Nome do ponto", ...)
            if isinstance(n, ast.Call) and getattr(n.func, "id", None) == "add" and len(n.args) >= 2 \
                    and all(isinstance(a, ast.Constant) and isinstance(a.value, str) for a in n.args[:2]):
                nomes.add(n.args[1].value)
    return nomes - SEM_EXPLICACAO


def test_todo_ponto_tem_explicacao_simples():
    sem, com_jargao = [], []
    for nome in sorted(_nomes_dos_pontos()):
        titulo, fazer = explicar(nome, "texto original da regra")
        if fazer == "texto original da regra" and titulo == nome:
            sem.append(nome)
            continue
        texto = (titulo + " " + fazer).lower()
        if any(j in texto for j in JARGAO):
            com_jargao.append((nome, [j for j in JARGAO if j in texto]))
    assert not sem, f"pontos sem explicação em explicacoes.py: {sem}"
    assert not com_jargao, f"explicações com termos da norma: {com_jargao}"


def test_nomes_variaveis_tambem_explicados():
    for nome in ("Entrelinhas 1,5 no texto", "Fonte do texto (tamanho 12)", "Título em destaque (negrito)",
                 "Título em destaque", "Lista de figuras confere com as legendas", "Resumo: formato de 'Palavras-chave'",
                 "Abstract: formato de 'Keywords'", "Resumo: parágrafo único, 150 a 500 palavras",
                 "Abstract: referência do trabalho acima do texto", "Resumo: referência antes do texto",
                 "Agradecimentos: posição no trabalho", "Referências: título formatado",
                 "Sumário: números de página conferem", "Introdução", "Referências", "Abstract"):
        titulo, fazer = explicar(nome, "x")
        assert titulo != nome and fazer != "x", nome


def test_valores_vem_da_norma_escolhida():
    # margens e citação longa: os números saem do texto da regra, que já vem com os valores da norma escolhida
    _, fazer = explicar("Margens (cm)", "Layout > Margens: esquerda 2,5 cm, direita 2 cm, superior 3 cm, "
                                        "inferior 2,5 cm. Se usar medianiz, ...")
    assert "2,5 cm à esquerda" in fazer and "2,5 cm embaixo" in fazer and "medianiz" in fazer
    _, fazer = explicar("Citações com mais de 3 linhas", "Mais de 3 linhas: parágrafo próprio, recuo de 3 cm, "
                                                         "fonte até 10, entrelinhas 1, sem aspas.")
    assert "recuo de 3 cm" in fazer and "tamanho 10 ou menor" in fazer and "espaço simples" in fazer
    assert "150 a 300 palavras" in explicar("Resumo: parágrafo único, 150 a 300 palavras")[1]
    assert "espaçamento 2" in explicar("Entrelinhas 2 no texto")[1]
    # regra criada pela Biblioteca e revisão por IA: ficam como foram escritas
    assert explicar("Alíneas", "minha regra", categoria="Regras personalizadas") == ("Alíneas", "minha regra")
    assert explicar("SILVA, J. Título.", "sugestão", origem="ia") == ("SILVA, J. Título.", "sugestão")


def test_detalhe_e_referencia():
    assert detalhe_simples("3 chamada(s) em CAIXA ALTA") == "3 citação(ões) com o sobrenome em MAIÚSCULAS"
    assert trecho_simples("[entrelinhas 1.5] Texto com entrelinhas 2 no meio") == \
        "[espaço entre as linhas 1.5] Texto com entrelinhas 2 no meio"   # o texto do aluno não muda
    assert referencia("2.2", "Margens (cm)", "Margens da página") == \
        "Diretrizes USP (ABNT), seção 2.2 (na norma: “Margens (cm)”)"
    assert referencia("—", "Páginas digitalizadas (imagem, sem texto)", "Páginas que são imagem") == ""


def test_entrada_pelo_titulo_nao_e_erro():
    assert _entrada_por_titulo("ANTEPROJETO de lei") and _entrada_por_titulo("A EDUCAÇÃO no Brasil")
    assert not _entrada_por_titulo("Souza") and not _entrada_por_titulo("dos Santos")
    assert not _entrada_por_titulo("Aviation Safety Network")


def _comentarios(dados):
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(io.BytesIO(dados)) as z:
        raiz = etree.fromstring(z.read("word/comments.xml"))
    return ["\n".join("".join(t.text or "" for t in p.iter(W + "t")) for p in c.iter(W + "p"))
            for c in raiz.iter(W + "comment")]


def test_comentarios_e_relatorio_em_linguagem_simples():
    dados = (RAIZ / "exemplos" / "exemplo_tcc_com_erros.docx").read_bytes()
    achados, _ = analisar(io.BytesIO(dados), PF.EESC)
    anotado, n = anotacao.gerar(dados, achados)
    textos = _comentarios(anotado)
    assert n and textos
    tudo = "\n".join(textos)
    assert "O que fazer:" in tudo and "Como corrigir:" not in tudo
    assert "Listas com a), b), c)" in tudo and "AJUSTAR: Alíneas" not in tudo
    assert "(na norma: “Alíneas”)" in tudo      # o nome técnico fica só como referência, no fim
    rel = relatorio.gerar(achados, "exemplo.docx")
    with zipfile.ZipFile(io.BytesIO(rel)) as z:
        xml = z.read("word/document.xml").decode()
    assert "O que fazer" in xml and "Listas com a), b), c)" in xml and "Como corrigir" not in xml


def test_template_sem_marca_na_entrada_pelo_titulo():
    dados = (RAIZ / "assets" / "modelos" / "TEMPLATE_Dissertacao_Tese_ABNT_EESC.docx").read_bytes()
    achados, _ = analisar(io.BytesIO(dados), PF.EESC_POS)
    entrada = next(a for a in achados if a.item == "Entrada pelo sobrenome em MAIÚSCULAS")
    assert not any("ANTEPROJETO" in str(t) for t in entrada.trechos)
