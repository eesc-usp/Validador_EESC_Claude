"""DOI, ISBN e ISSN: extrair, normalizar e validar (como o Zotero faz com cleanDOI, cleanISBN e toISBN13).

Serve para dois usos: apontar identificador escrito errado na lista de referências e reconhecer a mesma obra
listada duas vezes (mesmo DOI ou mesmo ISBN, com ISBN-10 e ISBN-13 tratados como iguais).
"""
import re

RE_DOI = re.compile(r"(?:\bdoi:?\s*|https?://(?:dx\.)?doi\.org/)(\S+)", re.I)
RE_DOI_SOLTO = re.compile(r"\b10\.\d{4,9}/[^\s\"<>]+")
RE_ISBN = re.compile(r"\bISBN(?:-1[03])?:?\s*([0-9Xx][0-9Xx\-\s]{8,20}[0-9Xx])")
RE_ISSN = re.compile(r"\b[EeLl]?-?ISSN:?\s*(\d{4}\s?-?\s?\d{3}[\dXx])")


def _sem_pontuacao_final(s):
    return re.sub(r"[.,;:)\]]+$", "", s)


def doi(texto):
    """(doi normalizado em minúsculas ou '', trecho como escrito, problema ou '')."""
    m = RE_DOI.search(texto)
    if not m:
        solto = RE_DOI_SOLTO.search(texto)
        if not solto:
            return "", "", ""
        valor = _sem_pontuacao_final(solto.group(0))
        return valor.lower(), valor, ""
    valor = _sem_pontuacao_final(m.group(1))
    escrito = m.group(0).strip()
    duplo = re.search(r"doi\.org/.*doi\.org/", texto[m.start():m.start() + 120], re.I)
    valor = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", valor, flags=re.I)
    if duplo:
        return "", escrito, "endereço 'doi.org' repetido"
    if not re.fullmatch(r"10\.\d{4,9}/\S+", valor):
        return "", escrito, "não começa com '10.' seguido do prefixo e de '/'"
    return valor.lower(), escrito, ""


def _isbn10_ok(d):
    if not re.fullmatch(r"\d{9}[\dX]", d):
        return False
    soma = sum((10 - k) * (10 if c == "X" else int(c)) for k, c in enumerate(d))
    return soma % 11 == 0


def digito_isbn13(d12):
    soma = sum(int(c) * (1 if k % 2 == 0 else 3) for k, c in enumerate(d12))
    return str((10 - soma % 10) % 10)


def _isbn13_ok(d):
    return bool(re.fullmatch(r"97[89]\d{10}", d)) and digito_isbn13(d[:12]) == d[12]


def para_isbn13(d):
    if len(d) == 13:
        return d
    base = "978" + d[:9]
    return base + digito_isbn13(base)


def isbn(texto):
    """(isbn-13 normalizado ou '', como escrito, problema ou '')."""
    m = RE_ISBN.search(texto)
    if not m:
        return "", "", ""
    escrito = m.group(1).strip()
    d = re.sub(r"[\s\-]", "", escrito).upper()
    if len(d) == 10:
        if _isbn10_ok(d):
            return para_isbn13(d), escrito, ""
        return "", escrito, "dígito verificador não confere"
    if len(d) == 13:
        if _isbn13_ok(d):
            return d, escrito, ""
        if re.fullmatch(r"97[89]\d{10}", d):
            return "", escrito, f"dígito verificador não confere (com os outros dígitos certos, o último seria {digito_isbn13(d[:12])})"
        return "", escrito, "ISBN-13 começa com 978 ou 979"
    return "", escrito, f"tem {len(d)} dígitos (o ISBN tem 10 ou 13)"


def issn(texto):
    """(issn normalizado ou '', como escrito, problema ou '')."""
    m = RE_ISSN.search(texto)
    if not m:
        return "", "", ""
    escrito = m.group(1)
    d = re.sub(r"[\s\-]", "", escrito).upper()
    soma = sum((8 - k) * int(c) for k, c in enumerate(d[:7]))
    dv = (11 - soma % 11) % 11
    esperado = "X" if dv == 10 else str(dv)
    if d[7] != esperado:
        return "", escrito, "dígito verificador não confere"
    return d[:4] + "-" + d[4:], escrito, ""
