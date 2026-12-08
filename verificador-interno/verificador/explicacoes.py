"""Explicações em linguagem simples: a "tradução" do que a norma pede.

As regras do verificador têm nomes e textos de correção com termos da norma ("indicativo numérico", "alínea",
"elemento de entrada", "seção primária"...), que quem não conhece a ABNT não entende. Aqui fica, para cada ponto,
um título em palavras do dia a dia e o que fazer, com exemplo e o caminho no Word quando ajuda. É isso que o aluno
lê nos comentários do Word, nas notas do PDF, no visualizador e no relatório.

O nome técnico (o "item") continua valendo por dentro (testes, desmarcar, buscas) e aparece como "na norma: ..."
para quem quiser procurar nas Diretrizes. Para mudar um texto que o aluno lê, edite só este arquivo.

Cada entrada: item -> (título simples, o que fazer). O "o que fazer" pode ser uma função do texto de correção da
própria regra (que às vezes traz um valor da norma escolhida ou uma frase exata do modelo).
"""
import re

N = r"(\d+(?:[.,]\d+)?)"   # um número (12, 1,5, 1.5): sem pegar a vírgula que vem depois dele


def _num(txt, rx, padrao):
    m = re.search(rx.replace("NUM", N), txt or "")
    return m.group(1) if m else padrao


def _espaco(v):
    return "espaço simples" if v in ("1", "1,0", "1.0") else f"espaçamento {v}"


def _margens(o):
    e = _num(o, r"esquerda NUM cm", "3")
    d = _num(o, r"direita NUM cm", "2")
    s = _num(o, r"superior NUM cm", "3")
    i = _num(o, r"inferior NUM cm", "2")
    txt = (f"As margens são: {s} cm em cima, {e} cm à esquerda, {i} cm embaixo e {d} cm à direita. No Word: Layout > "
           "Margens > Margens Personalizadas e, em 'Aplicar em', escolha 'No documento inteiro'. Para imprimir frente "
           f"e verso, use 'Margens espelhadas' ({e} cm do lado de dentro e {d} cm do lado de fora).")
    if "medianiz" in o:
        txt += f" Se houver 'medianiz', ela soma com a margem esquerda: as duas juntas devem dar {e} cm."
    if "PDF" in o or "posição do texto" in o:
        txt = ("Corrija no arquivo original (Word ou LaTeX). " + txt + " No PDF, as margens foram medidas pela "
               "posição do texto: a tabela mostra quais páginas estão diferentes.")
    return txt


def _paginacao(o):
    txt = ("O número da página fica no alto da folha, no canto direito, e aparece a partir da Introdução. As páginas "
           "antes dela (folha de rosto, resumo, sumário...) são contadas, mas não mostram o número. No Word: antes da "
           "Introdução, use Layout > Quebras > Próxima página; no cabeçalho da Introdução, desligue 'Vincular ao "
           "anterior' e insira o número só a partir dali.")
    return ("Corrija no arquivo original. " + txt) if "arquivo original" in o else txt


def _citacao_longa(o):
    recuo = _num(o, r"recuo (?:de )?NUM cm", "4")
    fonte = _num(o, r"fonte até NUM", "11")
    esp = _espaco(_num(o, r"entrelinhas NUM", "1"))
    return (f"Trecho copiado de outro autor com mais de 3 linhas vai num parágrafo separado: recuo de {recuo} cm à "
            f"esquerda, letra tamanho {fonte} ou menor, {esp} entre as linhas e sem aspas. No fim, coloque "
            "(Autor, ano, p. X).")


def _recuados(o):
    recuo = _num(o, r"recuo NUM cm", "4")
    fonte = _num(o, r"fonte até NUM", "11")
    return (f"Confira: este parágrafo tem um recuo grande à esquerda, como uma citação longa. Se for um trecho "
            f"copiado de outro autor, use recuo de {recuo} cm, letra tamanho {fonte} ou menor, espaço simples e, no "
            "fim, (Autor, ano, p. X). Se for texto seu, tire o recuo.")


def _natureza(o):
    m = re.search(r"“([^”]+)”", o or "")
    exemplo = f" Use: “{m.group(1)}”." if m else ""
    return ("Na folha de rosto, abaixo do título, vai uma frase dizendo que tipo de trabalho é, para qual escola e "
            "para qual título, alinhada do meio da página para a direita (recuada)." + exemplo)


def _declaracao_ia(o):
    if "rótulos" in (o or "") or "Opção 1" in (o or ""):
        return ("O modelo traz duas opções: deixe só a que vale para você (usou ou não usou inteligência "
                "artificial), apague os rótulos 'Opção 1' e 'Opção 2' e preencha o que está entre colchetes [ ].")
    return ("Depois dos agradecimentos, o modelo da EESC tem a 'Declaração de uso de inteligência artificial "
            "generativa': diga se usou IA (como o ChatGPT) — quais ferramentas, em que parte do trabalho e para quê "
            "— ou declare que não usou.")


def _fonte_menor(o):
    return (f"A linha 'Fonte: ...', as legendas e as notas de figuras e tabelas usam letra menor que a do texto "
            f"(até tamanho {_num(o, r'até NUM', '11')}).")


def _notas_rodape(o):
    m = re.search(rf"fonte ({N} ou {N})", o or "")
    return f"As notas de rodapé usam letra menor ({m.group(1) if m else '10 ou 11'}) e espaço simples entre as linhas."


def _fonte_linha_propria(o):
    m = re.search(rf"fonte ({N} ou {N})", o or "")
    return ("A origem da figura está escrita junto com o título. Separe: o título fica em cima da imagem; embaixo "
            f"dela, numa linha só para isso, vai 'Fonte: ...', em letra {m.group(1) if m else '10 ou 11'}.")


def _fonte_tabela(o):
    m = re.search(rf"tamanho ({N} ou {N})", o or "")
    return ("Logo embaixo de toda tabela ou quadro, escreva de onde vieram os dados, em letra "
            f"{m.group(1) if m else '10 ou 11'}: 'Fonte: elaborada pelo autor.' ou 'Fonte: IBGE (2020).'")


def _mesma_fonte(o):
    m = re.search(r"\(([^)]+)\)", o or "")
    qual = f" ({m.group(1)})" if m else ""
    return (f"Use um só tipo de letra no texto todo{qual}. Trechos colados de outros lugares costumam vir com outra "
            "letra: selecione o trecho e troque.")


def _estilo_gerenciador(o):
    m = re.search(r"Troque para .*", o or "")
    return ("O programa de referências (Zotero, Mendeley...) escreve as citações e a lista conforme o estilo escolhido "
            "nele. " + (m.group(0) if m else "Troque para o estilo ABNT indicado pela Biblioteca e atualize as citações."))


def _titulo_refs(o):
    m = re.search(r"'([^']+)'", o or "")
    t = m.group(1) if m else "REFERÊNCIAS"
    return f"Use o título {t} (e não 'Referências bibliográficas' nem 'Bibliografia')." if t == "REFERÊNCIAS" else \
        f"Use o título {t}."


SIMPLES = {
    # ---------------------------------------------------------------- formatação da página e do texto
    "Papel A4": ("Tamanho do papel", "Use folha A4 (21 × 29,7 cm) no trabalho todo. No Word: Layout > Tamanho > A4."),
    "Margens (cm)": ("Margens da página", _margens),
    "Mesma família de fonte no texto": ("Mesmo tipo de letra no texto todo", _mesma_fonte),
    "Alinhamento igual nos parágrafos do texto": (
        "Alinhamento dos parágrafos",
        "Confira estes parágrafos: estão alinhados de um jeito diferente do resto do texto. Deixe todos iguais "
        "(normalmente justificado, com as duas margens retas)."),
    "Recuo de primeira linha igual nos parágrafos": (
        "Recuo no começo dos parágrafos",
        "Confira: todo parágrafo começa com o mesmo recuo (o espaço antes da primeira palavra). No Word: Parágrafo > "
        "Recuo > Especial: Primeira linha, com a mesma medida em todo o texto."),
    "Texto na cor preta, sem realce": (
        "Texto em preto, sem marca-texto",
        "Confira: o texto fica todo em preto. Tire cores e marca-texto esquecidos da revisão (cor, só nas figuras)."),
    "Paginação": ("Números das páginas", _paginacao),
    "Número da página segue a contagem das folhas": (
        "Número certo em cada página",
        "Confira: o número de cada página é a contagem das folhas desde a folha de rosto (a capa não conta), "
        "incluindo as páginas antes da Introdução. Veja se não faltam ou sobram páginas e se a numeração não "
        "recomeça no meio do trabalho."),
    "Número de página em fonte menor": (
        "Tamanho do número da página",
        "Confira: o número da página costuma ficar em letra um pouco menor que a do texto (10 ou 11)."),
    "Notas de rodapé em fonte menor e espaço simples": ("Notas de rodapé", _notas_rodape),
    "Citações com mais de 3 linhas": ("Trecho copiado com mais de 3 linhas (citação longa)", _citacao_longa),
    "Parágrafos recuados sem sinal de citação": ("Parágrafo com recuo grande", _recuados),
    "Arquivo convertido de PDF": (
        "Arquivo do Word feito a partir de um PDF",
        "Confira: este .docx parece ter sido convertido de um PDF. Margens, recuos e espaçamentos podem não ser os do "
        "original, e o texto dentro de caixas não é conferido. Se puder, use o .docx original."),
    "PDF sem texto (digitalizado)": (
        "PDF que é só imagem (escaneado)",
        "Este PDF só tem imagens das páginas (foi escaneado ou fotografado): não há texto para conferir. Peça o "
        "arquivo original (.docx) ou o PDF salvo direto pelo Word ou pelo LaTeX (Arquivo > Salvar como > PDF)."),
    "Páginas digitalizadas (imagem, sem texto)": (
        "Páginas que são imagem (escaneadas)",
        "Estas páginas são uma imagem (escaneada ou foto), e o texto delas não pode ser lido pelo verificador: "
        "confira-as à vista. Se o trabalho todo estiver assim, peça o arquivo original (.docx ou o PDF salvo direto "
        "pelo Word ou pelo LaTeX)."),

    # ---------------------------------------------------------------- partes do trabalho
    "Ficha catalográfica": (
        "Ficha catalográfica (feita pela Biblioteca)",
        "Confira: a ficha catalográfica é o quadro com os dados do trabalho que fica no verso da folha de rosto. "
        "Quem faz é a Biblioteca: peça ao Serviço de Biblioteca da EESC e cole no lugar indicado do modelo."),
    "Folha de aprovação": (
        "Folha de aprovação",
        "Confira: o trabalho precisa de uma folha de aprovação, com 'Aprovado em:' e os nomes da banca. Se a "
        "defesa ainda não aconteceu, deixe os campos da banca em branco."),
    "Folha de rosto: orientador(a)": (
        "Nome do orientador na folha de rosto",
        "Confira: na folha de rosto vai o nome do orientador, assim: 'Orientador: Prof. Dr. Nome Sobrenome'."),
    "Folha de rosto: versão original/corrigida": (
        "'Versão original' ou 'Versão corrigida'",
        "Confira: a folha de rosto diz se é a 'Versão original' (a que vai para a defesa) ou a 'Versão corrigida' "
        "(a de depois da defesa, com as correções pedidas pela banca)."),
    "Folha de rosto: nota de natureza do trabalho": ("Frase que diz o que é o trabalho (folha de rosto)", _natureza),
    "Capa: instituição, local e ano": (
        "O que vai na capa",
        "Confira a capa: UNIVERSIDADE DE SÃO PAULO, ESCOLA DE ENGENHARIA DE SÃO CARLOS, o nome do autor, o título, "
        "São Carlos e o ano, como no modelo da EESC."),
    "Palavras-chave": (
        "Palavras-chave",
        "Confira: logo abaixo do resumo vem 'Palavras-chave:' com os termos principais do trabalho."),
    "Keywords": (
        "Keywords (palavras-chave em inglês)",
        "Confira: logo abaixo do abstract vem 'Keywords:' com as palavras-chave traduzidas para o inglês."),
    "Ordem dos elementos": (
        "Ordem das partes do trabalho",
        "Confira a ordem das partes: capa, folha de rosto, ficha catalográfica, folha de aprovação, dedicatória, "
        "agradecimentos, epígrafe, resumo, abstract, listas, sumário, introdução, desenvolvimento, conclusão, "
        "referências, apêndices e anexos (as que não são obrigatórias podem faltar)."),
    "Dedicatória/epígrafe com título": (
        "Título na dedicatória ou na epígrafe",
        "Dedicatória e epígrafe não têm título: apague a palavra 'DEDICATÓRIA' ou 'EPÍGRAFE' do alto da página."),
    "Declaração de uso de IA generativa": ("Declaração sobre uso de inteligência artificial", _declaracao_ia),
    "Agradecimentos: frases obrigatórias de fomento": (
        "Agradecimento obrigatório a quem deu bolsa ou auxílio",
        lambda o: "Se o trabalho teve bolsa ou auxílio, a agência exige uma frase exata nos agradecimentos. " + o),
    "Textos de exemplo do template removidos": (
        "Textos de exemplo do modelo esquecidos",
        "Ainda há textos de exemplo ou instruções do modelo da EESC no trabalho (veja os trechos). Troque pelo seu "
        "texto ou apague antes de entregar."),
    "Autor, título e ano iguais em todo o trabalho": (
        "Mesmo nome, título e ano em todas as partes",
        "O nome do autor, o título e o ano devem ser escritos igual na capa, na folha de rosto, na ficha "
        "catalográfica e na referência que fica acima do resumo e do abstract."),
    "Orientador igual na folha de rosto e na ficha": (
        "Nome do orientador igual na folha de rosto e na ficha",
        "Escreva o nome do orientador do mesmo jeito na folha de rosto e na ficha catalográfica."),
    "Epígrafe: obra citada nas referências": (
        "Obra da epígrafe nas referências",
        "Confira: a epígrafe (a frase de outro autor no começo do trabalho) indica o autor e o ano, e a obra de onde "
        "ela veio entra na lista de referências."),
    "Errata com o quadro Folha / Linha / Onde se lê / Leia-se": (
        "Errata",
        "Confira: a errata (lista de erros achados depois de o trabalho pronto) traz a referência do trabalho e um "
        "quadro com as colunas Folha, Linha, Onde se lê e Leia-se. Se não há erros a corrigir, tire a página."),
    "Mesmo número de palavras-chave e keywords": (
        "Palavras-chave e keywords iguais",
        "Confira: as keywords são as palavras-chave traduzidas para o inglês, na mesma quantidade e na mesma ordem."),
    "Figuras, tabelas, seções e apêndices citados existem": (
        "Menção a algo que não existe no trabalho",
        "O texto fala de um número que não existe no trabalho (ex.: 'Figura 7', mas só há 6 figuras). Corrija o "
        "número. Dica: a referência cruzada do Word (Referências > Referência cruzada) atualiza os números sozinha."),
    "Lista de siglas em ordem alfabética": (
        "Lista de siglas em ordem alfabética",
        "Coloque a lista de siglas em ordem alfabética, pela sigla."),
    "Lista de siglas: siglas do texto que faltam na lista": (
        "Siglas que faltam na lista de siglas",
        "Confira: estas siglas aparecem várias vezes no texto, mas não estão na LISTA DE ABREVIATURAS E SIGLAS. Se "
        "forem siglas mesmo (e não nomes ou códigos), inclua na lista."),
    "Lista de siglas: siglas usadas no texto": (
        "Siglas da lista que o texto não usa",
        "Confira: estas siglas estão na lista, mas não aparecem no texto. A lista tem só as siglas usadas no "
        "trabalho."),
    "Lista de tabelas": (
        "Lista de tabelas",
        "Confira: com 5 ou mais tabelas, é recomendado ter uma LISTA DE TABELAS (número, título e página de cada "
        "tabela) antes do sumário."),
    "Lista de quadros": (
        "Lista de quadros",
        "Confira: com 5 ou mais quadros, é recomendado ter uma LISTA DE QUADROS (número, título e página de cada "
        "quadro) antes do sumário."),
    "Início do texto sem o título INTRODUÇÃO": (
        "Começo do texto sem o título 'INTRODUÇÃO'",
        "Confira: o primeiro capítulo do texto é a Introdução. O título deveria ser '1 INTRODUÇÃO'?"),
    "Tipo de trabalho confere com a norma escolhida": (
        "Tipo de trabalho (TCC ou dissertação/tese)",
        lambda o: "O arquivo parece ser de outro tipo de trabalho. " + o),

    # ---------------------------------------------------------------- títulos e seções
    "Títulos sem indicativo centralizados": (
        "Títulos sem número centralizados",
        "Títulos que não têm número — como RESUMO, SUMÁRIO, LISTA DE FIGURAS, REFERÊNCIAS, APÊNDICE A e ANEXO A — "
        "ficam centralizados e com o mesmo destaque (negrito, maiúsculas) dos títulos dos capítulos."),
    "Títulos centralizados com recuo ou espaços": (
        "Título centralizado com espaços ou recuo",
        "Confira: este título parece centralizado 'na mão', com espaços ou recuo. Apague os espaços e o recuo e use "
        "o botão Centralizar (Ctrl+E)."),
    "Títulos sem indicativo numérico": (
        "Títulos que não levam número",
        "Resumo, sumário, listas, referências, apêndices e anexos não levam número na frente do título. Ex.: "
        "'REFERÊNCIAS', e não '6 REFERÊNCIAS'."),
    "Título de seção alinhado à esquerda": (
        "Títulos com número alinhados à esquerda",
        "Títulos com número (1 INTRODUÇÃO, 2.1 Materiais...) ficam alinhados à esquerda. Só os títulos sem número "
        "são centralizados."),
    "Título de seção sem ponto final": (
        "Título sem ponto no fim",
        "Títulos não terminam com ponto, dois-pontos ou ponto e vírgula. Ex.: '2.1 Materiais', e não "
        "'2.1 Materiais.'."),
    "Indicativo numérico sem ponto, hífen ou dois-pontos": (
        "Número na frente do título",
        "Entre o número e o título vai só um espaço, sem ponto, hífen ou dois-pontos. Ex.: '1 INTRODUÇÃO' e "
        "'2.1 Materiais' (e não '1. INTRODUÇÃO' nem '2.1 - Materiais')."),
    "Um espaço entre o número e o título": (
        "Espaço entre o número e o título",
        "Use um espaço só entre o número e o título (sem Tab e sem vários espaços)."),
    "Numeração progressiva": (
        "Títulos numerados",
        "Confira: os capítulos e os subtítulos levam números em sequência: 1, 1.1, 1.1.1, 2, 2.1..."),
    "Numeração automática do Word": (
        "Números automáticos nos títulos",
        "Confira à vista: os números destes títulos são automáticos do Word. Veja se ficou número, um espaço e o "
        "título, sem ponto ou hífen (ex.: '2.1 Materiais')."),
    "Sequência da numeração": (
        "Sequência dos números dos títulos",
        "A numeração dos títulos pulou ou repetiu um número (ex.: de 2.1 para 2.3). Corrija para seguir em ordem: "
        "2.1, 2.2, 2.3..."),
    "Numeração até a seção quinária": (
        "No máximo 5 níveis de numeração",
        "Use no máximo 5 níveis de numeração (até 1.1.1.1.1). Para dividir mais, use uma lista com a), b), c)."),
    "Seções primárias em nova página": (
        "Cada capítulo começa numa página nova",
        "Cada capítulo (título com um número só, como '2 REVISÃO BIBLIOGRÁFICA') começa no alto de uma página nova. "
        "No Word: antes do título, Inserir > Quebra de Página."),
    "Toda seção com texto": (
        "Texto entre um título e o subtítulo seguinte",
        "Depois de um título, escreva pelo menos um parágrafo antes do próximo subtítulo. Ex.: '1 INTRODUÇÃO' não "
        "pode ir direto para '1.1 Objetivos': coloque antes um texto apresentando o capítulo."),
    "Texto começa em outra linha depois do título": (
        "Texto numa linha separada do título",
        "Confira: o título fica sozinho na linha, e o texto começa na linha de baixo."),
    "Destaque tipográfico uniforme por nível": (
        "Títulos do mesmo nível com a mesma aparência",
        "Confira: títulos do mesmo nível têm a mesma aparência. Ex.: todos os capítulos (1, 2, 3) em MAIÚSCULAS e "
        "negrito; todos os subtítulos (1.1, 2.1) só em negrito. Use o mesmo padrão no sumário."),
    "Títulos identificados por aproximação": (
        "Títulos com nome diferente do esperado",
        "Confira estes títulos: o nome deve ser exatamente o da parte do trabalho (ex.: 'REFERÊNCIAS', "
        "'1 INTRODUÇÃO')."),
    "Sumário sem os elementos pré-textuais": (
        "O sumário começa na Introdução",
        "Resumo, abstract, listas, agradecimentos e as outras páginas que vêm antes da Introdução não entram no "
        "sumário: ele começa na Introdução."),
    "Título da lista de referências": ("Título da lista de referências", _titulo_refs),
    "Sumário com o nome 'SUMÁRIO'": (
        "Título do sumário",
        "A lista de capítulos no começo do trabalho se chama SUMÁRIO (e não 'Índice' nem 'Conteúdo'). Índice é "
        "outra coisa: uma lista de assuntos no fim do trabalho, que é opcional."),

    # ---------------------------------------------------------------- sumário e listas
    "Sumário com as mesmas palavras dos títulos": (
        "Sumário igual aos títulos do texto",
        "Cada linha do sumário tem o mesmo número e as mesmas palavras do título no texto. Atualize o sumário "
        "automático: clique nele, aperte F9 e escolha 'Atualizar o índice inteiro'."),
    "Sumário confere com os títulos": (
        "Sumário",
        "Confira à vista se o sumário bate com os títulos do texto (não foi possível ler as linhas dele). O ideal é "
        "usar o sumário automático do Word (Referências > Sumário) e atualizá-lo antes de entregar."),
    "Sumário sem títulos que não existem no texto": (
        "Sumário com títulos que não existem no texto",
        "O sumário mostra títulos que não estão no texto: deve estar desatualizado. Atualize: clique no sumário, "
        "aperte F9 e escolha 'Atualizar o índice inteiro'."),
    "Todos os títulos aparecem no sumário": (
        "Títulos que faltam no sumário",
        "Alguns títulos do texto não aparecem no sumário. Ele traz todos os títulos (pelo menos até o 3º nível, como "
        "1.1.1). Se o sumário é automático, aplique nesses títulos o estilo de título do Word ('Título 1', "
        "'Título 2'...) e atualize com F9."),
    "Toda ilustração citada no texto": (
        "Figura mencionada no texto",
        "Confira: toda figura é mencionada no texto (ex.: 'conforme a Figura 3') e fica perto do trecho que fala "
        "dela."),

    # ---------------------------------------------------------------- figuras
    "Ilustrações: título acima da imagem": (
        "Título da figura em cima da imagem",
        "O título da figura ('Figura 1 – Título') fica EM CIMA da imagem. Embaixo da imagem vem só de onde ela "
        "veio: 'Fonte: ...'."),
    "Ilustrações: fonte indicada abaixo": (
        "De onde veio a figura (Fonte:)",
        "Embaixo de toda figura, escreva de onde ela veio, começando com 'Fonte:'. Vale mesmo se você fez a figura: "
        "'Fonte: elaborado pelo autor.' Se veio de outro trabalho: 'Fonte: Silva (2020).'"),
    "Fonte em linha própria abaixo da ilustração": ("De onde veio a figura, separado do título", _fonte_linha_propria),
    "Ilustrações: título no formato 'Figura 1 – Título'": (
        "Como escrever o título da figura",
        "Escreva: a palavra (Figura, Gráfico, Quadro...), o número, um travessão (–) e o título. Ex.: 'Figura 1 – "
        "Mapa da região estudada'."),
    "Palavra designativa da legenda no padrão": (
        "A palavra 'Figura' ou 'Tabela' no título",
        "Escreva a palavra inteira, só com a primeira letra maiúscula: 'Figura 1', 'Tabela 2' (e não 'FIGURA 1' nem "
        "'Fig. 1')."),
    "Numeração sequencial de ilustrações": (
        "Numeração das figuras",
        "Numere as figuras em sequência (1, 2, 3...) no trabalho todo ou por capítulo (4.1, 4.2...), sem pular nem "
        "repetir."),
    "Toda imagem com título (legenda)": (
        "Imagem sem título",
        "Confira: toda imagem do texto leva título em cima ('Figura 1 – ...') e a origem embaixo ('Fonte: ...'). Se "
        "for um logotipo ou uma equação, pode ignorar."),
    "Fonte das ilustrações/tabelas em tamanho menor": ("Letra menor em 'Fonte:' e nas notas", _fonte_menor),

    # ---------------------------------------------------------------- tabelas e quadros
    "Tabela/quadro com título": (
        "Tabela ou quadro sem título",
        "Toda tabela e todo quadro têm título em cima: 'Tabela 1 - Título' quando são números e dados, 'Quadro 1 – "
        "Título' quando são textos. Se for só um recurso para arrumar a página, pode ignorar."),
    "Título acima da tabela/quadro": (
        "Título da tabela em cima",
        "O título fica em cima da tabela; embaixo dela vêm 'Fonte: ...' e as notas."),
    "Fonte abaixo da tabela/quadro": ("De onde vieram os dados da tabela (Fonte:)", _fonte_tabela),
    "Formato do título": (
        "Como escrever o título da tabela ou do quadro",
        "Escreva 'Tabela 1 - Título' (com hífen) ou 'Quadro 1 – Título' (com travessão), sem dois-pontos e sem "
        "ponto no fim."),
    "Numeração sequencial de tabelas e quadros": (
        "Numeração das tabelas e dos quadros",
        "Numere as tabelas em sequência (1, 2, 3...) e os quadros numa sequência separada."),
    "Tabelas sem traços verticais": (
        "Linhas verticais na tabela",
        "Tabela (com números) não tem linhas verticais nem bordas nas laterais: só linhas horizontais, em cima e "
        "embaixo do cabeçalho e no fim da tabela."),
    "Quadros com bordas fechadas": (
        "Bordas do quadro",
        "Confira: quadro (com textos) costuma ter todas as bordas, inclusive as das laterais."),
    "Tabela × quadro (tipo coerente com o conteúdo)": (
        "Tabela ou quadro?",
        "Confira o nome: 'Tabela' é para números e dados; 'Quadro' é para textos. Se o conteúdo é texto, chame de "
        "'Quadro' (com bordas fechadas)."),
    "Tabela/quadro mencionado no texto": (
        "Tabela mencionada no texto",
        "Confira: toda tabela ou quadro é mencionada no texto (ex.: 'conforme a Tabela 2') e fica perto desse "
        "trecho."),
    "Cabeçalho repetido em tabela longa": (
        "Tabela que continua na página seguinte",
        "Quando a tabela passa para a página seguinte, repita a linha de cabeçalho no alto da nova página (Word: "
        "Propriedades da Tabela > Linha > 'Repetir como linha de cabeçalho') e escreva 'continua' embaixo da 1ª "
        "parte, 'continuação' nas do meio e 'conclusão' na última."),

    # ---------------------------------------------------------------- texto
    "Sem espaço antes da pontuação": (
        "Espaço antes da pontuação",
        "Tire o espaço antes de vírgula, ponto, dois-pontos, ponto e vírgula e antes de fechar parênteses (e depois "
        "de abrir). Ex.: 'texto, mais texto.' (e não 'texto , mais texto .')."),
    "Sem espaços duplos entre palavras": (
        "Espaços duplos entre as palavras",
        "Há dois ou mais espaços seguidos. Troque por um só. No Word: Ctrl+U (Substituir), procure dois espaços e "
        "troque por um, até não sobrar nenhum."),
    "Parênteses abertos e fechados": (
        "Parêntese sem fechar",
        "Confira se algum parêntese '(' ficou sem o ')', ou se sobrou algum."),
    "Aspas abertas e fechadas": ("Aspas sem fechar", "Confira se alguma aspa ficou aberta sem fechar."),
    "Sigla por extenso na primeira menção": (
        "Sigla sem o nome completo na primeira vez",
        "Confira: na primeira vez que a sigla aparece no texto, escreva o nome completo e a sigla entre parênteses. "
        "Ex.: 'Universidade de São Paulo (USP)'. Depois, pode usar só a sigla."),
    "Alíneas": (
        "Listas com a), b), c)",
        "Em listas com letras: a frase antes da lista termina com dois-pontos (:); cada item começa com letra "
        "minúscula e termina com ponto e vírgula (;); o último item termina com ponto (.)."),

    # ---------------------------------------------------------------- citações (autor e ano no texto)
    "Autor em maiúsculas e minúsculas na chamada": (
        "Nome do autor nas citações: Silva, não SILVA",
        "Ao citar no texto, escreva o sobrenome só com a primeira letra maiúscula: (Silva, 2020), e não "
        "(SILVA, 2020). Siglas de instituições continuam em maiúsculas: (IBGE, 2020)."),
    "Autor em MAIÚSCULAS dentro dos parênteses": (
        "Nome do autor dentro dos parênteses",
        "Nesta norma, dentro dos parênteses o sobrenome vai em letras maiúsculas: (SILVA, 2020)."),
    "Autor fora dos parênteses em maiúsculas e minúsculas": (
        "Nome do autor fora dos parênteses",
        "Quando o nome do autor faz parte da frase, só a primeira letra é maiúscula: 'Segundo Silva (2020)...'."),
    "Autores separados por ';' dentro dos parênteses": (
        "Vários autores na mesma citação",
        "Dentro dos parênteses, os autores da mesma obra são separados por ponto e vírgula: (Silva; Souza, 2020)."),
    "Autores separados por 'e' dentro dos parênteses": (
        "Autores da mesma obra na citação",
        "Nesta norma, os autores da mesma obra, dentro dos parênteses, são ligados por 'e': (Bowersox e Closs, "
        "2001). O ponto e vírgula separa obras diferentes."),
    "4 ou mais autores: mesmo critério": (
        "Obras com 4 ou mais autores",
        "Confira: com 4 ou mais autores, escolha um jeito e use sempre — ou todos os nomes, ou só o primeiro "
        "seguido de 'et al.' — nas citações e nas referências."),
    "Citação direta com página": (
        "Página do trecho copiado",
        "Confira: quando você copia um trecho igual ao original (entre aspas), coloque também a página: "
        "(Silva, 2020, p. 15)."),
    "Citação e referência com grafias diferentes": (
        "Citação e referência escritas de jeitos diferentes",
        "Confira: o sobrenome e o ano na citação são iguais aos da lista de referências. Ex.: (Souza, 2019) no "
        "texto e SOUZA, ... 2019. na lista."),
    "Toda citação está nas referências": (
        "Obra citada que falta na lista de referências",
        "Toda obra citada no texto precisa estar na lista de REFERÊNCIAS. Inclua a obra que falta ou corrija o "
        "nome ou o ano da citação (os dois precisam ser iguais)."),
    "Toda referência foi citada no texto": (
        "Referência que não aparece no texto",
        "Confira: toda obra da lista de referências é citada em algum lugar do texto. Se ela é citada numa tabela "
        "ou numa figura, está certo."),
    "Sobrenomes iguais no mesmo ano com iniciais": (
        "Autores diferentes com o mesmo sobrenome e o mesmo ano",
        "Se dois autores diferentes têm o mesmo sobrenome e o mesmo ano, coloque a inicial do primeiro nome na "
        "citação: (Silva, A., 2020) e (Silva, B., 2020). As letras depois do ano (2020a, 2020b) são só para duas "
        "obras do mesmo autor."),
    "Mesmo autor e ano diferenciados (2020a, 2020b)": (
        "Duas obras do mesmo autor no mesmo ano",
        "Quando o mesmo autor tem duas obras do mesmo ano, coloque uma letra depois do ano, no texto e na lista: "
        "(Silva, 2020a) e (Silva, 2020b)."),
    "Citações encontradas": (
        "Citações no texto",
        "Confira à vista as citações: o verificador não achou citações no formato (Autor, ano)."),
    "Sistema numérico com notas de rodapé": (
        "Citações numeradas junto com notas de rodapé",
        "Quando o trabalho tem notas de rodapé, as citações ficam no formato (Autor, ano), e não numeradas [1]."),
    "Citações inseridas por gerenciador de referências": (
        "Citações feitas pelo Zotero, Mendeley ou EndNote", lambda o: o),
    "Citação do gerenciador editada à mão": (
        "Citação do Zotero/Mendeley mudada à mão",
        "Confira: esta citação foi inserida pelo Zotero/Mendeley e depois mudada à mão. Quando o programa atualizar "
        "o documento, a mudança some. Corrija os dados da obra no próprio programa (ou use os campos dele para "
        "página, prefixo e sufixo)."),
    "Obra citada pelo gerenciador sem referência na lista": (
        "Obra citada pelo Zotero/Mendeley que falta na lista",
        lambda o: "Estas obras foram citadas pelo Zotero/Mendeley, mas não estão na lista de referências. " + o),
    "Estilo do gerenciador de referências": ("Estilo do Zotero/Mendeley", _estilo_gerenciador),
    "Idioma do estilo do gerenciador": (
        "Idioma do Zotero/Mendeley",
        "Com o idioma em outra língua, palavras como 'In:', 'p.', 'et al.', 'Acesso em' e os meses saem fora do "
        "português. Nas preferências do documento no Zotero/Mendeley, escolha Português (Brasil)."),
    "Referência editada à mão na lista do gerenciador": (
        "Referência do Zotero/Mendeley mudada à mão",
        "Confira: estas referências foram mudadas à mão dentro da lista feita pelo programa e não acompanham as "
        "mudanças feitas nele. Prefira corrigir os dados da obra no próprio Zotero/Mendeley."),

    # ---------------------------------------------------------------- lista de referências
    "Lista de referências": (
        "Lista de referências",
        "Não encontramos a lista de REFERÊNCIAS. No fim do trabalho, crie a parte REFERÊNCIAS com todas as obras "
        "citadas."),
    "Entrada pelo sobrenome em MAIÚSCULAS": (
        "Sobrenome do autor em maiúsculas na referência",
        "Cada referência começa pelo SOBRENOME do autor em letras maiúsculas, seguido das iniciais: SILVA, J. A. "
        "Quando o autor é uma instituição, o nome inteiro vai em maiúsculas: UNIVERSIDADE DE SÃO PAULO. Obra sem "
        "autor começa pelo título, com só a primeira palavra em maiúsculas: ANTEPROJETO de lei."),
    "Destaque uniforme em toda a lista": (
        "Mesmo destaque em todas as referências",
        "Use o mesmo destaque em toda a lista: se escolheu negrito, todos os títulos em negrito (sem misturar com "
        "itálico ou sublinhado)."),
    "Ordem alfabética": (
        "Referências em ordem alfabética",
        "Coloque as referências em ordem alfabética pela primeira palavra de cada uma (o sobrenome do autor, o nome "
        "da instituição ou o título). Várias obras do mesmo autor: da mais antiga para a mais recente."),
    "Referências alinhadas à esquerda": (
        "Referências alinhadas à esquerda",
        "Confira: as referências ficam alinhadas só à esquerda (não justificadas). No Word: selecione a lista e use "
        "'Alinhar à esquerda' (Ctrl+L)."),
    "Espaço simples nas referências": (
        "Espaço simples nas referências",
        "Cada referência usa espaço simples entre as linhas, e uma linha em branco separa uma referência da outra."),
    "Referência inteira num só parágrafo": (
        "Referência partida em dois parágrafos",
        "Confira: cada referência é um parágrafo só (sem apertar Enter no meio). A linha em branco serve só para "
        "separar uma referência da outra."),
    "Referência termina com ponto": ("Ponto final na referência", "Termine cada referência com ponto (.)."),
    "Referência repetida": ("Referência repetida", "A mesma obra aparece duas vezes na lista. Deixe só uma."),
    "'Acesso em: dia mês. ano.'": (
        "Data de acesso do material da internet",
        "Material tirado da internet leva, depois do link, a data em que você acessou, com o mês abreviado: "
        "'Disponível em: https://... Acesso em: 5 abr. 2019.'"),
    "'Disponível em:' com dois-pontos": (
        "'Disponível em:' antes do link",
        "Antes do link, escreva 'Disponível em:' (com dois-pontos). Ex.: 'Disponível em: https://...'."),
    "DOI antes de 'Disponível em'": (
        "Ordem do DOI e do link",
        "Quando a obra tem DOI, ele vem antes do link: '... DOI: 10.xxxx/xxxx. Disponível em: https://... Acesso "
        "em: ...'."),
    "DOI, ISBN e ISSN válidos": (
        "Número DOI, ISBN ou ISSN com erro",
        "Confira o número (DOI, ISBN ou ISSN) na própria obra: parece que há um dígito trocado ou faltando."),
    "'In:' em capítulos e eventos": (
        "'In:' em capítulo de livro e em trabalho de evento",
        "Para capítulo de livro ou trabalho de evento, escreva 'In:' (I maiúsculo, n minúsculo e dois-pontos) antes "
        "dos dados do livro ou do evento. Ex.: SILVA, J. Título do capítulo. In: SOUZA, M. (org.). Título do "
        "livro..."),
    "Edição no formato '2. ed.'": (
        "Como escrever a edição",
        "Escreva a edição assim: '2. ed.' (obra em português) ou '3rd ed.' (em inglês). A 1ª edição não se indica."),
    "Meses abreviados (NBR 6023)": (
        "Meses abreviados nas referências",
        "Nas referências, os meses vão abreviados: jan. fev. mar. abr. maio jun. jul. ago. set. out. nov. dez. "
        "('maio' fica inteiro, sem ponto)."),
    "Páginas com 'p.'": (
        "Como escrever as páginas",
        "Escreva as páginas com 'p.' e um espaço: 'p. 12-34' (e não 'pp.' nem 'p.12')."),
    "Ano da obra não posterior ao atual": (
        "Ano da obra no futuro",
        "Confira o ano: ele está depois do ano atual, pode ser erro de digitação."),
    "Prenomes padronizados": (
        "Nomes dos autores do mesmo jeito em toda a lista",
        "Escreva o primeiro nome dos autores sempre do mesmo jeito: ou abreviado em toda a lista (SILVA, J. A.), ou "
        "por extenso em toda a lista (SILVA, João Alberto)."),
}


def _nome_parte(nome):
    return {"Introdução": "1 INTRODUÇÃO"}.get(nome, nome.upper())


def _resumo_ref(nome, o):
    txt = (f"Logo abaixo do título {nome.upper()}, antes do texto, vem a referência do próprio trabalho: SOBRENOME, "
           "Iniciais. Título. Ano. Tipo de trabalho – Escola de Engenharia de São Carlos, Universidade "
           "de São Paulo, São Carlos, ano. O tipo de trabalho é, por exemplo, 'Trabalho de Conclusão de Curso "
           "(Graduação)', 'Dissertação (Mestrado)' ou 'Tese (Doutorado)'.")
    if nome == "Abstract":
        txt += " No abstract, o título vai em inglês; o tipo de trabalho e a instituição podem ficar em português ou em inglês."
    return txt


# itens com nome variável: (padrão do nome, função(m, texto da regra) -> (título, o que fazer))
PADROES = [
    (r"^Entrelinhas (.+) no texto$", lambda m, o: (
        "Espaço entre as linhas do texto",
        f"O texto usa espaçamento {m.group(1)} entre as linhas. Espaço simples só em citações longas, notas de "
        f"rodapé, referências, legendas e na ficha catalográfica. No Word: selecione o texto > Página Inicial > "
        f"Espaçamento de linha > {m.group(1)}.")),
    (r"^Fonte do texto \(tamanho (.+)\)$", lambda m, o: (
        "Tamanho da letra do texto",
        f"O texto usa letra tamanho {m.group(1)}. Letra menor só em citações longas, notas de rodapé, legendas, na "
        f"linha 'Fonte:' de figuras e tabelas e no número da página. No Word: selecione o trecho e escolha "
        f"{m.group(1)} no tamanho da letra (Página Inicial > Fonte).")),
    (r"^Título em destaque(?: \((.+)\))?$", lambda m, o: (
        f"Título da obra em {m.group(1)}" if m.group(1) else "Título da obra em destaque",
        f"Na referência, o título do livro (ou o nome da revista, quando é artigo) vai em {m.group(1)}. Use o mesmo "
        "destaque em toda a lista." if m.group(1) else
        "Na referência, o título do livro (ou o nome da revista, quando é artigo) vai destacado: em negrito, em "
        "itálico ou sublinhado, do mesmo jeito em toda a lista.")),
    (r"^Lista de (.+) confere com as legendas$", lambda m, o: (
        f"Lista de {m.group(1)} igual aos títulos",
        "Cada linha da lista tem o mesmo número e as mesmas palavras do título no texto. Atualize a lista "
        "automática: clique nela e aperte F9.")),
    (r"^(Resumo|Abstract): formato de '(.+)'$", lambda m, o: (
        "Como escrever as " + ("palavras-chave" if m.group(1) == "Resumo" else "keywords"),
        f"Escreva '{m.group(2)}:' e depois os termos separados por ponto, terminando com ponto. Ex.: '{m.group(2)}: "
        + ("Engenharia. Materiais. Ensaios." if m.group(1) == "Resumo" else "Engineering. Materials. Testing.")
        + "' Não use vírgula nem ponto e vírgula entre os termos.")),
    (r"^(Resumo|Abstract): parágrafo único, (\d+) a (\d+) palavras$", lambda m, o: (
        f"Tamanho do {m.group(1).lower()}",
        (f"O resumo é um texto de um parágrafo só, com {m.group(2)} a {m.group(3)} palavras (sem contar a referência "
         "que fica acima dele)." if m.group(1) == "Resumo" else
         f"O abstract é o resumo em inglês e segue as mesmas regras: um parágrafo só, com {m.group(2)} a "
         f"{m.group(3)} palavras."))),
    (r"^(Resumo|Abstract): referência do trabalho acima do texto$", lambda m, o: (
        f"Dados do trabalho acima do {m.group(1).lower()}", _resumo_ref(m.group(1), o))),
    (r"^(Resumo|Abstract): referência (?:do trabalho )?antes do texto$", lambda m, o: (
        f"Dados do trabalho acima do {m.group(1).lower()}",
        f"Confira: logo abaixo do título {m.group(1).upper()} vem a referência do próprio trabalho (autor, título, "
        "ano, tipo de trabalho e instituição), antes do texto.")),
    (r"^(.+): posição no trabalho$", lambda m, o: (
        f"Lugar da parte '{m.group(1)}'",
        f"Confira: '{m.group(1)}' é uma das partes que vêm antes da Introdução (com o resumo, as listas e o "
        "sumário). Mude de lugar, para antes da Introdução.")),
    (r"^(.+): título formatado$", lambda m, o: (
        f"Aparência do título {m.group(1).upper()}",
        "Títulos sem número (como RESUMO, SUMÁRIO, REFERÊNCIAS e APÊNDICE A) ficam centralizados, em letras "
        "maiúsculas e com o mesmo destaque (negrito, por exemplo) dos títulos dos capítulos.")),
    (r"^(.+): números de página conferem$", lambda m, o: (
        f"Números de página em '{m.group(1)}'",
        f"Os números de página em '{m.group(1)}' não batem com as páginas do trabalho. Atualize no Word: clique em "
        f"qualquer linha de '{m.group(1)}', aperte F9 e escolha 'Atualizar o índice inteiro'.")),
    (r"^(Resumo|Abstract|Sumário|Introdução|Referências)$", lambda m, o: (
        f"Parte obrigatória: {_nome_parte(m.group(1))}",
        f"Não encontramos o título {_nome_parte(m.group(1))}. Esta parte é obrigatória: escreva o título "
        f"{_nome_parte(m.group(1))} sozinho numa linha e o conteúdo logo abaixo.")),
]
_PADROES = [(re.compile(p), f) for p, f in PADROES]


def explicar(item, como_corrigir="", origem="regra", categoria=""):
    """(título simples, o que fazer) de um ponto. Sem explicação própria (regra criada pela Biblioteca no perfil,
    revisão por IA, ponto informativo): o nome e o texto da própria regra."""
    o = como_corrigir or ""
    if origem == "ia" or categoria == "Regras personalizadas":
        return item, o
    if categoria == "Sistema":
        return ("Parte que o verificador não conseguiu conferir",
                "Confira esta parte à vista. Se o erro continuar, avise quem cuida do verificador.")
    if item in SIMPLES:
        titulo, fazer = SIMPLES[item]
        return titulo, (fazer(o) if callable(fazer) else fazer)
    for rx, f in _PADROES:
        m = rx.match(item)
        if m:
            return f(m, o)
    return item, o


# "O que foi encontrado": troca os poucos termos da norma que aparecem nesses textos
_DETALHE = [(re.compile(a), b) for a, b in [
    (r"chamada\(s\) narrativa\(s\) em CAIXA ALTA", "citação(ões) com o sobrenome fora dos parênteses em MAIÚSCULAS"),
    (r"chamada\(s\) em CAIXA ALTA", "citação(ões) com o sobrenome em MAIÚSCULAS"),
    (r"chamada\(s\) em minúsculas", "citação(ões) com o sobrenome em minúsculas"),
    (r"chamada\(s\) com 'e' entre autores", "citação(ões) com 'e' entre os autores"),
    (r"chamada\(s\) com ';' entre autores da mesma obra", "citação(ões) com ';' entre os autores da mesma obra"),
    (r"trecho entre aspas e chamada sem página", "trecho entre aspas e citação sem a página"),
    (r"chamada\(s\) sem as iniciais do prenome", "citação(ões) sem a inicial do primeiro nome"),
    (r"chamadas autor-data identificadas", "citações (Autor, ano) encontradas"),
    (r"citação\(ões\) cuja entrada difere da referência", "citação(ões) com sobrenome ou ano diferente da referência"),
    (r"elemento\(s\) pré-textual\(is\) listados", "parte(s) de antes da Introdução listada(s) no sumário"),
    (r"páginas pré-textuais", "páginas antes da Introdução"),
    (r"texto antes das alíneas", "frase antes da lista a), b), c)"),
    (r"\[entrelinhas > simples\]", "[espaço entre as linhas maior que simples]"),
    (r"\[entrelinhas (\d+(?:[.,]\d+)?)\]", r"[espaço entre as linhas \1]"),
    (r"\bentrelinhas (\d+(?:[.,]\d+)?)", r"espaço entre as linhas \1"),
    (r"\bfonte (\d+(?:[.,]\d+)?)", r"letra tamanho \1"),   # "fonte" seguida de número é o tamanho da letra
    (r"com a fonte no mesmo parágrafo do título", "com o 'Fonte: ...' junto do título"),
]]


def detalhe_simples(texto):
    for rx, novo in _DETALHE:
        texto = rx.sub(novo, texto)
    return texto


# nomes dos grupos de pontos (o nome interno continua igual: é usado para achar o lugar do ponto no texto)
CATEGORIAS = {
    "Folha de rosto e pré-textuais": "Folha de rosto e páginas antes da Introdução",
    "Seções e títulos": "Títulos e capítulos",
    "Ilustrações": "Figuras e outras ilustrações",
    "Texto e tipografia": "Texto e tipo de letra",
    "Citações": "Citações no texto",
    "Elementos do trabalho": "Partes do trabalho",
}


def categoria_simples(c):
    return CATEGORIAS.get(c, c)


def referencia(secao, item="", titulo=""):
    """De onde vem a regra, para quem quiser ler na norma: 'Diretrizes USP (ABNT), seção 2.2 (na norma: “...”)'."""
    if secao == "perfil":
        base = "regra da norma escolhida pela Biblioteca"
    elif secao == "template":
        base = "modelo (template) da EESC para dissertação e tese"
    elif secao and secao != "—":
        base = f"Diretrizes USP (ABNT), seção {secao}"
    else:
        base = ""
    if not base:   # ponto sem seção (aviso do verificador): o nome técnico sozinho não ajuda ninguém
        return ""
    return f"{base} (na norma: “{item}”)" if item and titulo and titulo != item else base


def trecho_simples(t):
    """Trecho com um rótulo do verificador na frente ('[entrelinhas 1.5] texto'): só o rótulo é traduzido (o
    texto do aluno fica como está)."""
    m = re.match(r"\[[^\]]{1,60}\]", t)
    return detalhe_simples(m.group(0)) + t[m.end():] if m else t


def titulo(item):
    return explicar(item)[0]
