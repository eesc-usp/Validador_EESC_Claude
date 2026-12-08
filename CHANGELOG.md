# Histórico de versões

Versões do **Verificador ABNT** (`verificador-interno/VERSION`). Para publicar uma versão nova, aumente o número
em `VERSION`, descreva aqui e rode `scripts\enviar_para_github.bat -Versao`.

## 3.8.0
**Explicações em palavras simples e área de envio em destaque.**
- O que o aluno lê (comentários no Word, notas no PDF, cartões do visualizador e relatório) agora vem "traduzido",
  sem termos da norma: cada ponto tem um título simples e um "O que fazer" com exemplo e, quando ajuda, o caminho
  no Word. Ex.: "Alíneas" → "Listas com a), b), c)"; "Indicativo numérico sem ponto, hífen ou dois-pontos" →
  "Número na frente do título"; "Seções primárias em nova página" → "Cada capítulo começa numa página nova";
  "Entrada pelo sobrenome em MAIÚSCULAS" → "Sobrenome do autor em maiúsculas na referência"; "Toda seção com
  texto" → "Texto entre um título e o subtítulo seguinte". O "O que foi encontrado" também perdeu os termos
  técnicos ("chamada", "entrada", "pré-textuais"...), e os grupos de pontos ganharam nomes simples ("Folha de rosto
  e páginas antes da Introdução", "Títulos e capítulos"...).
- O nome técnico e a seção das Diretrizes continuam no fim de cada comentário ("Onde está a regra: Diretrizes USP
  (ABNT), seção 2.3.1 (na norma: “Alíneas”)"), para quem quiser ler a norma. Os valores (margens, recuo e letra da
  citação longa, tamanho do resumo...) continuam vindo da norma escolhida. Regras criadas pela Biblioteca e a
  revisão por IA ficam como foram escritas (no editor de normas, a coluna passou a se chamar "O que fazer", com a
  dica de escrever sem termos da norma). Os textos ficam todos em `verificador/explicacoes.py`; toda verificação
  nova precisa da sua explicação ali (`tests/test_explicacoes.py` confere; passo a passo em
  `docs/desenvolvimento.md`).
- Situação "Verificar" aparece como "Conferir" também no relatório (como no visualizador e nos comentários); a
  tabela de margens nos comentários mostra o nome das colunas.
- Área de envio: o quadro onde se solta o arquivo virou um quadro grande, tracejado e azul, com o título "Envie aqui
  o trabalho" e o botão em destaque; as explicações sobre .docx × PDF ficaram em letra menor dentro dele. Depois do
  envio, o quadro fica compacto ("Arquivo enviado"). Os 4 passos ficaram embaixo, sob "Como funciona".
- Referência de obra sem autor, que começa pelo título com só a primeira palavra em maiúsculas ("ANTEPROJETO de
  lei.", exemplo do próprio template da EESC), não é mais "Entrada pelo sobrenome em MAIÚSCULAS".

## 3.7.0
**Menos marcações erradas em PDF do modelo USPSC/abnTeX2, conferidas num TCC real de 145 páginas.** O TCC tinha
20 itens para ajustar e 15 para conferir; 12 e 8 eram falsos. Agora são 9 e 9, todos conferidos na página (com
a lista de siglas lida inteira, apareceram dois pontos reais: ordem alfabética e siglas que o texto não usa).
- Referência do trabalho acima do resumo e do abstract: com o título em negrito ocupando uma linha inteira
  ("...Estudo de caso Campo Grande - Brasília." / "2026. 143 p. Monografia..."), era partida em duas. Saíam
  "referência não encontrada", "sem 'Trabalho de Conclusão de Curso'" e "3 parágrafos".
- Título de apêndice e anexo centralizado em duas linhas, com a de cima ocupando a largura toda: era lido como
  "não centralizado" (e a 2ª linha virava outro parágrafo). "Apêndice/Anexo: título formatado" também pegava a
  linha do sumário ("APÊNDICE A – ... PARÂ-") em vez do título de verdade.
- Lista de siglas e de símbolos recuada (sigla, espaço, significado): a página não mede mais a margem ("3,8 cm"
  nas p. 21, 23 e 25) nem tira do lugar a centralização do título da lista.
- Folha de abertura "APÊNDICES" / "ANEXOS" sem número (o modelo não imprime): não é mais "página sem número".
- Listagem de código numa moldura: não é mais "quadro sem título". Imagens e códigos de apêndices e anexos
  (cartas, rotinas) não pedem mais "Figura N – ..." (eram 114 "imagens sem título").
- Referências: a que começa no alto de uma página de verso era colada na anterior (frente e verso têm margens
  diferentes); a da última página, com poucas referências, era partida numa quebra de linha. Saíam "termina com
  ponto", "ordem alfabética", "referência em dois parágrafos" e "não citada". Lista alinhada à esquerda com
  linhas que chegam à margem por acaso não é mais "justificada".
- "Destaque uniforme": referência sem destaque nenhum não conta como outro recurso (já aparece em "Título em
  destaque").
- Aspas: "UTGIB” (aspas retas digitadas no LaTeX) estão abertas e fechadas (eram 35 parágrafos).
- Siglas: nomes e códigos entre aspas ("ABUSE”, um waypoint), procedimentos ("PAJEM 4A"), cartas ("ENRC-H5") e
  MATLAB não são siglas. A lista de siglas era lida só até a 3ª linha ("AISWEB Aeronautical..." parecia título):
  57 siglas "fora da lista". Sigla da lista usada só numa tabela, "MACH" × "Mach", "VOR/DME" e sigla posta na
  lista de símbolos também contam.
- Fonte escrita dentro do título da figura ("Figura 2 – ... - fonte: (DECEA, 2026)", "... - Elaborado pelo
  autor"): sai "Conferir: fonte em linha própria", não "Ajustar: falta a fonte".
- Parágrafo interrompido por uma figura no pé da página (o título da figura "engolia" o texto da página seguinte)
  ou por uma tabela com título e fonte: o parágrafo continua depois dela. O último parágrafo do texto não é mais
  tratado como referência.
- Entidade citada num formato que o leitor de citações não separa ("(National Oceanic and Atmospheric
  Administration (NOAA) and ..., 1976)"): a referência conta como citada.
- Continuam apontados (estão nas Diretrizes): título das figuras embaixo da imagem, figuras e tabelas sem fonte,
  seção sem texto antes da subseção, abstract com menos de 150 palavras, "Acesso em" faltando, sobrenome fora de
  maiúsculas ("ANGéLICO"), lista de siglas fora de ordem e espaço antes da pontuação.
- PDF que já passou pelo verificador (o arquivo "_marcado" devolvido): ao conferir de novo, as notas antigas do
  verificador saem da cópia nova. Antes, as novas se somavam às antigas, inclusive às erradas (no TCC: 199 + 105).
  Anotações de outras pessoas e os links do PDF ficam.
- Novos testes: PDF sintético no modelo USPSC (`tests/dados/exemplo_latex_uspsc.tex/.pdf`) com esses casos, e
  conferir duas vezes o mesmo PDF.

## 3.6.9
**Abstract: o tipo de trabalho e a instituição em inglês não são mais apontados como erro.**
- Ex.: "DAROS, P. A. M. Failure Criticality Analysis... 2026. 61 p. Monograph (Conclusion Course Paper) - Escola
  de Engenharia de São Carlos..." saía "Ajustar: sem 'Trabalho de Conclusão de Curso (Graduação)'". Na referência
  acima do abstract, o tipo de trabalho e a instituição podem ficar em português (como no template) ou em inglês
  ("Monograph", "Final Paper", "Undergraduate thesis", "Dissertation (Master's degree)", "Thesis (Doctorate)",
  "São Carlos School of Engineering"...). Muda o que a 3.6.5 dizia.
- Continuam apontados: grau trocado (dissertação de mestrado com "Doctorate") e referência sem a instituição.
- No resumo em português, nada muda.
- Revistos os outros pontos do TCC de 63 páginas com a versão atual: os demais "Ajustar" estão nas Diretrizes
  (alíneas começando com maiúscula, seção sem texto antes da subseção, apêndice não centralizado, entidade autora
  fora de maiúsculas, "Acesso em" faltando, espaço antes da pontuação, margens das p. 41-63).
- Novos testes: referência do abstract em inglês (TCC, mestrado e doutorado) e os casos que continuam apontados.

## 3.6.8
**Desmarcar: quem confere pode tirar pontos que não fazem sentido.**
- No visualizador, ao abrir um ponto da lista: **"Desmarcar este ponto"** (o ponto inteiro) e, se ele aparece em
  vários trechos, **"Desmarcar só este trecho"**. Clicando numa marcação da página, o balão tem os mesmos botões.
- O que foi desmarcado sai das marcas da página, das contagens (Ajustar, Conferir, Comentários), do arquivo para
  o aluno (.docx com comentários ou PDF com marcações) e do relatório. O arquivo do aluno continua sem nenhuma
  palavra alterada: o ponto só deixa de ser apontado.
- Filtro **"Desmarcados"** na lista: mostra o que foi desmarcado, com **"Restaurar"**. Ponto desmarcado em parte
  mostra "N trecho(s) desmarcado(s) · Restaurar".
- A lista de desmarcados vale para o arquivo aberto: continua ao trocar TCC ↔ Dissertação/Tese e ao fechar e
  reabrir o mesmo arquivo; um arquivo novo começa sem nenhum.
- Ao desmarcar, o visualizador continua na mesma página (não recarrega). Também corrigido: a primeira ação depois
  de abrir um PDF (qualquer botão) recriava o visualizador e voltava à página 1.
- Funciona na versão web e na instalada. A instalada precisa do Streamlit 1.51 ou mais novo (requirements.txt
  atualizado; rodar instalar.bat de novo); num Streamlit mais antigo o app abre normalmente, só sem os botões.
- Novos testes: desmarcar ponto e trecho no .docx e no PDF (comentários, notas, relatório).

## 3.6.7
**Versão web conferida no navegador (Chrome), com o arquivo final aberto do disco.**
- Procurar no texto não achava nada em PDF: a busca só olhava o texto dos .docx. Agora procura também nas páginas
  de PDF (ex.: "FMECA" no TCC de 63 páginas: 33 ocorrências).
- Ao clicar num ponto da lista (ou ir para um resultado da busca), o contador de página às vezes mostrava a página
  vizinha (ponto no começo ou no fim da página). Agora mostra a página do ponto até a tela ser rolada.
- PDF só de imagem (digitalizado): em vez de um painel de análise com "Ajustar 1" e páginas em branco, aparece só
  a mensagem pedindo o .docx ou o PDF gerado pelo editor.
- PDF corrompido e erro na análise: mensagem em português simples; o detalhe técnico fica em letra menor.
- Conferido no navegador: 14 arquivos (4 .docx, PDFs do Word, LaTeX, abnTeX2 real de 63 p., gráfico pesado,
  protegido, 95 páginas, escaneado, corrompido e .doc renomeado), troca de tipo de trabalho, navegação, zoom,
  margens, busca, filtro e ordem da lista, clique em cada ponto, abas, downloads e "Fechar".

## 3.6.6
**Menos marcações erradas em PDF do LaTeX (abnTeX2), conferidas num TCC real de 63 páginas.** O TCC tinha 37
itens apontados; 23 eram falsos. Agora são 14, todos conferidos na página (notas no PDF do aluno: de 92 para 29).
- Margens: a margem de cada página é medida na própria página (início de linha mais à esquerda que se repete), não
  pelo valor mais comum do documento. Num trabalho que muda a margem no meio, as páginas certas eram acusadas
  ("4 cm em 39 de 39 páginas", quando só as do fim tinham 4 cm), e isso tirava do lugar a centralização dos
  títulos e o alinhamento dos parágrafos. Página só de lista ou com pouco texto usa a página vizinha.
- Tabelas de texto em estilo booktabs (três fios, células com frases longas): eram partidas a cada célula de
  várias linhas, e tabela de página inteira perdia o fio de baixo (limite de 12 cm entre fios). As células viravam
  parágrafos: entrelinhas, fonte, "citação com mais de 3 linhas", "tabela sem título" e parênteses falsos.
- Cabeçalho de tabela que passa um pouco da borda dos fios agora é da tabela (não um parágrafo em fonte 10).
- "Cabeçalho repetido em tabela longa": no PDF vale só para tabela que passa de página (antes, contava linhas, e
  cada linha de texto de uma célula contava como linha da tabela).
- Título de capítulo com o número numa linha e o nome na seguinte ("4" / "Resultados e Discussão"): é um título
  só. Antes: "sumário cita títulos que não existem" e "sequência 3.5 → 4.1" falsos. Esse número também não é
  mais tomado por número de página.
- Alinhamento: no LaTeX, parágrafo de 2 ou 3 linhas que chega à margem é justificado (o LaTeX justifica também
  encolhendo os espaços). Antes, 13 parágrafos saíam "à esquerda".
- Parênteses: "(Figura 2)", "(D = 3)" e "(Tabela 5)" não contam mais o ")" como marcador de alínea.
- Siglas: aceitas as formas "Nome (SIGLA - Name in English)" e "(Name in English - SIGLA)"; a forma completa
  numa lista também vale; códigos (KC-390, FC-01) e operadores lógicos (OR, AND) não são siglas.
- Chamada "FAA (2011)" em maiúsculas: sigla de entidade, mesmo que a referência tenha saído do BibTeX como
  pessoa ("FAA, F. A. A.").
- Títulos sem indicativo (Resumo, Sumário, Referências...): as Diretrizes pedem o mesmo destaque das seções
  primárias, não maiúsculas. Se os capítulos estão em maiúsculas e minúsculas ("1 Introdução"), "Resumo" também
  pode. (Vale também para o .docx.)
- Destaque das referências: o itálico de [S.l.], [s.n.], et al., apud e In: (obrigatório) não conta como
  destaque. (Corrige também uma marcação falsa no próprio template da EESC: "SANTOS, R. F. dos et al.")
- Página digitalizada com OCR (folha de aprovação assinada e escaneada): o texto é procurado dentro da imagem.
  Ficha catalográfica em imagem sem texto: o aviso indica a página.
- Tabela em página girada (deitada): o título ("Tabela 4 – ...") é lido. A numeração de tabelas aceita tabela
  inserida como imagem, se a legenda estiver no texto.
- Frente e verso (abnTeX2): capa e verso da capa em branco fora da contagem das folhas.
- "S : 8 → 6" (dois-pontos de fórmula) não é "espaço antes da pontuação".
- Novos testes: PDF sintético do LaTeX com esses casos (`tests/dados/exemplo_latex_booktabs.tex/.pdf`).

## 3.6.5
**Correção: abstract com a referência do trabalho em inglês era marcado como "2 parágrafos".**
- Ex.: "DAROS, P. A. M. Failure Criticality Analysis... 2026. 61 p. Monograph (Conclusion Course Paper) - Escola
  de Engenharia de São Carlos...". A referência acima do texto só era reconhecida com "Dissertação", "Tese",
  "Trabalho de Conclusão", "Monografia", "Thesis" ou "Dissertation" (este com maiúscula). Com o tipo traduzido
  ("Monograph", "Final Paper", "Undergraduate thesis"...), ela contava como o primeiro parágrafo do abstract:
  saía "Ajustar" com 2 parágrafos, e as palavras da referência entravam na contagem.
- Agora a referência é reconhecida pela forma ("SOBRENOME, A. B. ... ano", como já faziam as outras regras do
  resumo) ou pelo tipo de trabalho em português, inglês ou espanhol. Vale para o resumo e para o abstract, em
  .docx e PDF. Abstract dividido de verdade em dois parágrafos continua sendo apontado (teste novo).
- O tipo de trabalho na referência do abstract continua devendo ficar em português ("Monografia (Trabalho de
  Conclusão de Curso)"), como no template da EESC e no exemplo das Diretrizes; só o título vai em inglês. A
  explicação desse apontamento agora diz isso.

## 3.6.4
**Correção: na versão web, PDF protegido não gerava o PDF com marcações.**
- Ao clicar em "Preparar o PDF com marcações" num PDF protegido (com senha de permissões, criptografia AES),
  aparecia o erro "cryptography>=3.1 is required for AES algorithm" e o download não saía. A análise e o
  visualizador funcionavam.
- Causa: na versão web, a criptografia só é baixada quando aparece um PDF protegido (3.6.3). O leitor de PDF
  (pdfminer) recebia a biblioteca nova, mas o pypdf, que monta o PDF com marcações, já tinha escolhido a versão
  sem criptografia ao ser carregado. Agora os dois recebem a biblioteca.
- Novos testes: PDF protegido com a criptografia carregada depois e gráfico vetorial pesado tratado como figura.
- Conferido no navegador (Chrome), com o mesmo resultado da versão instalada:
  - 3 modelos .docx, PDF do Word, PDF do LaTeX, PDF com gráfico vetorial pesado e PDF protegido;
  - trabalho de 95 páginas: análise em ~5 s (PDF) e ~3 s (.docx); visualizador com as 95 páginas, e o clique
    num ponto da lista leva à página certa;
  - downloads (.docx comentado, PDF com marcações e relatório) com o mesmo número de comentários da tela;
  - aberto do disco, numa pasta com acento e com "(1)" no nome do arquivo.

## 3.6.3
**Versão web mais rápida para abrir e para analisar.** Medido no navegador (Chrome), com o TCC de 97 páginas:
abertura do site de 18 s para 14 s (sem contar o download, que também caiu) e análise de 34 s para 15 a 17 s
(variou entre as medições).
- Abertura:
  - python-docx, pypdf e pdfminer vão dentro do próprio arquivo .html: acabam as consultas ao PyPI a cada
    abertura;
  - deixam de ser baixadas bibliotecas que a versão web não usa (requests, cryptography e dependências, ~3 MB);
    a criptografia só é baixada se aparecer um PDF protegido;
  - o pandas (com o pyarrow) não é mais carregado na abertura: a tabela de elementos da versão web é
    desenhada sem ele.
- Análise:
  - gráfico ou mapa vetorial pesado inserido como bloco no PDF (centenas de milhares de traços, quase sem
    texto) é tratado como imagem, sem ler traço a traço (uma página caiu de ~20 s para menos de 1 s);
  - o registro interno do leitor de PDF (milhões de chamadas) foi desligado de vez;
  - o PDF com marcações só é montado quando se clica em "Preparar o PDF com marcações" (a contagem de notas
    continua aparecendo na hora).
- Leitura de PDF: legendas de subfigura lado a lado ("(a) ...  (b) ...") e rótulos miúdos dentro de gráficos
  (legenda de séries, eixos) deixam de virar tabela, equação, nota de rodapé ou texto; a busca da "Fonte:"
  abaixo da figura pula esses rótulos. Menos marcações falsas de "fonte indicada abaixo", "tabela sem título"
  e "nota de rodapé fora do padrão".

## 3.6.2
**Menos marcações erradas em PDF, conferidas em 6 trabalhos reais** (3 em LaTeX/abnTeX2, 1 LaTeX reimpresso,
2 do Google Docs). Marcações corrigidas:
- Listas com início em negrito, gráficos, equações e trechos de código não são mais lidos como títulos ou
  tabelas; legendas "Código/Listagem/Algoritmo/Programa" são reconhecidas.
- Tabelas: tabelas abertas (estilo booktabs/IBGE), tabelas de 3 ou mais páginas e legendas em duas linhas;
  o sumário em 3 colunas não vira mais tabela; rótulos de figura não viram texto.
- Referências do LaTeX separadas pelo espaço entre elas; referência de entidade ("ASSOCIAÇÃO ... .") não é
  mais emendada na seguinte; a zona de referências não abre na linha do sumário nem fecha em "Índice ...".
- Sumário e listas: entradas em várias linhas e pontilhado espaçado do LaTeX lidos corretamente.
- Páginas citadas nos apontamentos usam o número impresso no PDF.
- Margem direita só é medida em texto justificado; citação longa, notas e subtítulos não entram nas
  regras de corpo do texto.

## 3.6.1
**Correção: a leitura de PDF parava numa página com desenho pesado ("Lendo o PDF: página 92 de 97").**
- Páginas com milhares de traços (gráfico, mapa, papel milimetrado) ou centenas de rótulos soltos travavam a
  leitura. Havia quatro motivos:
  - o agrupamento das figuras comparava cada traço com todos os outros;
  - a busca de tabelas testava a grade inteira;
  - os rótulos soltos viravam uma "tabela" de 245 × 42 células;
  - montar essa tabela no .docx interno levava minutos, e um caso entrava em laço sem fim.
- Correções:
  - as figuras agora são agrupadas por uma grade de vizinhança;
  - grades densas (mais de 4000 cruzamentos) não são tratadas como tabela;
  - tabela sem fio só vale com até 30 colunas, 3000 células e conteúdo de verdade;
  - as células do .docx interno são criadas de uma vez.
- Medido: PDF de teste com essas páginas lido em 1 a 3 s (antes: mais de 10 min). No navegador, 87 páginas
  em 19 s. Tabelas e figuras do TCC de teste: idênticas às de antes.

## 3.6.0
**Menos marcações erradas na leitura de PDF.** Feita uma auditoria em duas frentes: o mesmo trabalho
analisado em .docx e em PDF (onde os dois discordam, um deles erra) e um TCC real conferido página por página.
- PDF marcado (o Word e o LibreOffice gravam a estrutura de acessibilidade): o verificador passa a usar as
  marcas do próprio arquivo. Parágrafos, títulos (H1, H2…) e cabeçalho/rodapé/número de página ("Artifact")
  vêm de lá, e as regras por aproximação ficam para PDFs sem marcas e para a troca de página.
- A linha "Referências ....... 75" do sumário fazia o leitor achar que a lista de referências começava ali.
  O trabalho inteiro era lido com as regras da lista, e parágrafos se partiam no meio ("Goiânia-GO. Além…").
- Citação longa com recuo menor que 4 cm (ex.: 2 cm), fonte menor e aspas: era tratada como texto comum e
  gerava "fonte 10", "recuo 0 cm" e "citação longa no meio do parágrafo". Agora é reconhecida como citação, e
  os problemas certos aparecem: recuo 2 cm, entrelinhas e aspas.
- A última linha curta de um bloco recuado parecia centralizada e virava um parágrafo à parte.
- Legendas ("Figura 5 – …") e "Fonte: …" no pé da página eram tomadas por rodapé ou número de página.
- Rótulos de gráfico (eixos, meses, valores) eram lidos como texto do trabalho.
- Parágrafo interrompido por uma figura no meio continua sendo o mesmo parágrafo.
- Alinhamento: linhas justificadas que param a ~1 mm da margem não viram mais "à esquerda".
- Margem direita no texto alinhado à esquerda: só acusa quando várias linhas provam que a margem é outra.
  Antes, linhas curtas davam "fora da margem". O aviso agora diz "margens fora do padrão", não "texto fora
  das margens".
- Sumário × páginas: a entrada "4 Estudo de Caso" não casa mais com o item "4. Implementação" de uma lista.
- Citações: "Bowersow e Closs (2001)" mostra os dois autores (antes só "Closs"). Entidades em inglês
  ("Council of Supply Chain Management Professionals") são reconhecidas inteiras.
- Detalhe da regra de citações longas sem "; " sobrando.

## 3.5.3
**Correção definitiva: o visualizador da versão web não aparecia ("having trouble loading the
app.area_trabalho component").**
- A correção da 3.5.2 cobria só nomes de arquivo com "( )". O aviso também aparecia quando o .html era aberto
  por um endereço `blob:` (pré-visualização de arquivos de outros programas, alguns navegadores e
  gerenciadores de download), porque o stlite não acha os componentes nesse caso.
- Na versão web, o visualizador agora vai como página fixa (`components.html`), com os dados dentro. Ele não
  depende mais do caminho do arquivo nem do endereço. Ele não devolve nada ao app, então nada se perde.
  O remendo da 3.5.2 foi retirado.
- Na versão web, o app não grava mais o código da sessão no endereço (`?t=`). No navegador, recarregar
  reinicia o Python de qualquer jeito, e em endereços `blob:` isso dava o erro "Bad message format".
- Testado aberto do disco, com "(1)" e acento no caminho, e por endereço `blob:`, no tema escuro. PDF de 9 MB:
  visualizador com 80 páginas em ~12 s; o clique num ponto da lista leva à página e destaca o trecho. .docx
  também testado.

## 3.5.2
**Correção: na versão web, o visualizador (PDF com os pontos ao lado) não aparecia.**
- Aparecia o aviso "Your app is having trouble loading the app.area_trabalho component".
- Causa: o stlite 1.13 acha o visualizador usando o caminho do arquivo .html como expressão regular, sem
  escapar caracteres especiais. Bastava o arquivo se chamar `verificador_web_v3.5.1 (1).html` (o nome que o
  Windows dá quando o arquivo é baixado de novo) ou estar numa pasta com `( )`, `+` ou `[ ]`.
- Correção no `gerar_web.py`: quando o caminho tem esses caracteres, ele é escapado só nessa expressão
  (substituída na 3.5.3). O registro do Streamlit também fica em "warning" pela configuração.
- Testado com o arquivo em `OneDrive - 3M/Área de Trabalho/verificador_web_v3.5.1 (1).html`, no tema escuro,
  com PDF de 9 MB.

## 3.5.1
**Correção: na versão web, o PDF enviado "não fazia nada".**
- Causa: no navegador o registro de mensagens do Python fica em nível DEBUG, e a biblioteca que lê o PDF
  (pdfminer) registra cada objeto lido. Um PDF de 77 páginas gerava centenas de milhares de mensagens: cada
  página levava ~10 s e a aba travava por falta de memória antes de mostrar qualquer coisa.
- Correção: as mensagens de depuração do pdfminer, pdfplumber, pypdf e Pillow ficam desligadas (só avisos e
  erros); na versão web, vale o mesmo para todo o app.
- Barra de progresso ao ler um PDF ("Lendo o PDF: página X de N"), na versão web e na instalada. O aviso
  "Analisando o documento..." agora aparece também na versão web.
- Leitura de PDF ~15% a 25% mais rápida: a busca de tabelas com fios só roda em páginas que têm fios; a
  identificação da fonte é guardada por nome; cada página é liberada da memória logo depois de lida.
- Testado no navegador: TCC real de 77 páginas em 11 s e PDF de 9 MB com fotos em 12 s, com o mesmo
  resultado da versão instalada (25 Ajustar, 18 Conferir, 67 OK).

## 3.5.0
**Versão web: o verificador inteiro num arquivo HTML que roda no navegador.**
- Novo `scripts/gerar_web.py`, que gera `verificador_web_vX.Y.Z.html` (o `empacotar.py` já gera junto). É só
  abrir o arquivo no Chrome, no Edge ou no Firefox: o app roda em Python dentro do navegador (Pyodide, via
  stlite 1.13, com Streamlit 1.65), sem instalação e sem servidor.
  - O trabalho do aluno é lido no próprio navegador e não sai do computador.
  - O app vai compactado dentro do HTML. As bibliotecas vêm do Pyodide e do PyPI, com versões fixas, as mesmas
    testadas.
  - Funciona também aberto direto do disco (`file://`).
- Modo web no app (`VERIFICADOR_WEB=1`):
  - aviso "roda no navegador" no topo;
  - revisão por IA e configuração de provedores desligadas (precisam do Ollama ou de chaves);
  - sem o botão de compartilhar servidor e sem a troca de tema, que recarregaria a página.
- PDF sem a biblioteca PDFium (caso do navegador): o visualizador mostra o texto de cada página nas posições
  certas, no lugar da imagem. As marcações e o PDF devolvido funcionam igual.
- Testado no navegador:
  - modelos .docx e um TCC real de 88 páginas (10 s);
  - PDF de exemplo;
  - downloads do .docx comentado e do PDF com marcações, com o mesmo número de comentários da versão
    instalada.

## 3.4.0
**Métodos aproveitados do Zotero.** Foram estudados o código do Zotero (`integration.js`, `duplicates.js`,
`intl.js`, `retractions.js`) e o citeproc-js. Os métodos úteis foram reescritos em Python, sem copiar código
(o Zotero tem licença AGPL).

**Campos de gerenciadores de referências no .docx** (`verificador/gerenciador.py`)
- São lidos os códigos de campo do Zotero (`ZOTERO_ITEM CSL_CITATION`, `ZOTERO_BIBL`), do Mendeley
  (`CSL_CITATION`) e do EndNote (`EN.CITE`), além das preferências do documento (estilo e idioma).
- Vínculo exato: uma citação dentro de um campo é ligada à referência pelos dados da obra. Citação por sigla
  (IBGE) com referência por extenso deixa de dar falso "sem referência".
- Novos apontamentos:
  - **Estilo do gerenciador** que não é ABNT (Ajustar);
  - **Idioma** diferente de português (Ajustar);
  - **Citação editada à mão** (Conferir): o texto difere do que o gerenciador gerou e a edição some na próxima
    atualização;
  - **Referência editada à mão** na lista do Zotero (Conferir);
  - **Obra citada pelo gerenciador sem referência na lista** (Ajustar), com aviso quando a lista foi digitada à
    mão.

**Referências** (`verificador/referencias.py`, `verificador/identificadores.py`)
- **DOI, ISBN e ISSN válidos** (Conferir): formato do DOI, dígito verificador do ISBN-10, ISBN-13 e ISSN. Para o
  ISBN-13, mostra o dígito esperado.
- **Referência repetida** pela regra do Zotero: mesmo DOI, ou mesmo ISBN de livro (ISBN-10 e ISBN-13
  equivalentes), ou mesmo título com ano vizinho e um sobrenome em comum. DOI ou ISBN diferentes indicam obras
  diferentes. A semelhança de texto continua só para erros de digitação, no mesmo ano. Cada repetição diz o motivo.
- **Sobrenomes iguais no mesmo ano com iniciais** (Ajustar): autores diferentes com o mesmo sobrenome no mesmo ano
  pedem as iniciais na chamada (Diretrizes USP / modelo EESC 3.7; NBR 10520), como na desambiguação por prenome do
  citeproc-js. Aceita o prenome escrito na narrativa ("Aldo Campos (2000)").
  - O próprio modelo da EESC passa a receber esse apontamento: os exemplos "Rezende (1999a)" e "(Rezende, 1999b)"
    citam dois autores Rezende diferentes da lista.
- **Ordem alfabética** como o Zotero (`Intl.Collator`): sem acentos e caixa, palavra por palavra e números pelo
  valor ("Anexo 2" antes de "Anexo 10").

**Rapidez**
- Citações e referências são comparadas só com as do mesmo ano (índice por ano), e as repetições são
  procuradas por DOI, ISBN e título.
- Numa lista de 250 referências com 800 chamadas, a parte de referências caiu de 0,27 s para 0,07 s.

**Testes**: novo `test_zotero.py`, com documentos que têm códigos de campo iguais aos do Zotero e do Mendeley.

## 3.3.0
**Acesso mais fácil ao servidor da biblioteca.**
- Novo botão **📲 Como outras pessoas acessam**, na barra lateral, com:
  - o endereço e um botão de copiar;
  - endereços alternativos (pelo IP);
  - QR code para o celular;
  - o link do site público para os alunos (só para o administrador);
  - uma **folha para imprimir ou mandar por e-mail**, com o endereço grande, o QR code e como usar.
- Ao iniciar, o servidor grava na pasta `compartilhar` a folha para imprimir e o `para_STI.txt`, com os dados que
  a STI pede para criar um nome na rede (nome do computador, IP, MAC, porta).
- **Endereço oficial pronto para usar**:
  - quando a STI criar o nome (ex.: `verificador.eesc.usp.br`), basta rodar `definir_endereco.bat` (ou
    `instalar.bat -Servidor -Endereco ... -PortaWeb ...`);
  - ele grava o nome em `rede.json`, confere se aponta para o servidor e reinicia o servidor;
  - os atalhos, a folha e o app passam a mostrar esse endereço primeiro;
  - opcionalmente, o servidor passa para a porta 80, para o endereço ficar sem `:8501`. O instalador confere se a
    porta está livre e libera o firewall.
- Novo módulo `verificador/acesso.py`, nova dependência `segno` (QR code) e novo teste `test_acesso.py`.

## 3.2.0
**Envio de trabalho em PDF.** O verificador agora aceita PDF gerado pelo editor de texto (Word, LibreOffice,
Google Docs, LaTeX), além do .docx. O texto do aluno continua sem alteração.

**Como o PDF é lido (`verificador/pdf.py`)**
- A estrutura é remontada pelo layout das páginas, como nos extratores GROBID e CERMINE:
  - os caracteres viram linhas e as linhas viram parágrafos. Os sinais usados são o espaço entre linhas, o
    recuo, a linha que termina antes da margem, a mudança de fonte, o início de alínea, legenda ou título e a
    frase que continua na linha de baixo;
  - cabeçalho, número de página e notas de rodapé (pelo fio separador) ficam fora do texto;
  - tabelas são reconhecidas com fios, só com fios horizontais (IBGE) ou sem fio (colunas alinhadas). Uma
    tabela que continua na página seguinte vira uma só;
  - figuras são reconhecidas por imagens e desenhos;
  - títulos de seção são reconhecidos pela numeração, pelo negrito ou caixa alta e pelo tamanho.
- Margens, alinhamento (justificado pelo espaço esticado entre palavras), recuos e entrelinhas são medidos na
  página. A entrelinha usa a régua do LaTeX quando o PDF vem dele (`\onehalfspacing` = 1,5).
- Também tratados:
  - acentos desenhados à parte (LaTeX) e ligaduras (ﬁ, ﬂ);
  - pontilhado do sumário, que vira tabulação;
  - hífen de fim de linha (juntado no LaTeX, mantido no Word);
  - espaços duplos digitados;
  - margens espelhadas (frente e verso).
- As mesmas verificações do .docx rodam sobre essa estrutura. No modelo da EESC e nos exemplos, o resultado do
  PDF coincide com o do .docx em mais de 97% dos itens. As diferenças restantes são reais no PDF (ex.: a
  numeração "2.1.3." como o LibreOffice a desenha).

**Verificações próprias do PDF (`verificador/pdf_regras.py`)**
- Margens medidas pela posição do texto em cada página, com tabela por grupo de páginas.
- Paginação: número no cabeçalho à direita (ou à esquerda no verso, em frente e verso), ausente nas
  pré-textuais e presente em todas as páginas do texto.
- Número da página segue a contagem das folhas.
- Notas de rodapé em fonte menor e espaço simples.
- Aviso para páginas digitalizadas. Um PDF só de imagens é recusado com explicação.

**Visualizador e devolução**
- O PDF aparece como ele é: a imagem de cada página com uma camada de texto transparente por cima (como no
  pdf.js). Busca, seleção, marcações e balões funcionam igual.
- Marcações que atravessam linhas são desenhadas em cada linha. Isso vale também para parágrafos do .docx
  divididos entre páginas.
- **PDF com marcações** (`nome_marcado.pdf`): o PDF do aluno com destaques e notas.
  - Vermelho: ajustar. Amarelo: conferir.
  - Cada nota traz o que está errado, como corrigir e a seção das Diretrizes.
  - Abre no Acrobat, no navegador ou no Foxit.
  - Os pontos gerais (margens, paginação) ficam numa nota na primeira página.

**Instalação**: novas dependências `pdfplumber`, `pypdfium2` e `Pillow` (o `instalar.ps1` instala). Novos
módulos `pdf.py` e `pdf_regras.py`.

**Testes**: novo `test_pdf.py`, com PDFs sintéticos em `tests/dados/`.

## 3.1.0
Esta versão melhora a identificação e o apontamento. Ela segue o que fazem ferramentas parecidas:
- **GROBID e CERMINE** primeiro dividem o trabalho em zonas e depois reconhecem cada elemento por vários sinais
  juntos (texto, posição, formatação).
- **Penelope e Recite** ligam cada problema ao trecho que o gerou.

**Cada marcação no lugar certo**
- Cada problema guarda o parágrafo e o trecho exato que o geraram (`Trecho` em `modelo.py`). O visualizador
  marca ali, sem procurar o texto de novo. Exemplos:
  - "Palavras-chaves" passa a ser marcada na linha das palavras-chave, e não no título RESUMO;
  - a legenda errada é marcada na figura, e não na lista de figuras;
  - o título numerado errado é marcado no texto, e não no sumário;
  - a chamada de citação é marcada exatamente.
- Quando só há o texto, a busca escolhe a ocorrência na zona certa. Linhas de sumário e listas só valem para
  problemas do sumário e das listas.
- A numeração automática do Word, o título da lista de referências e as frases de resumo passam a ter local.

**Identificação mais tolerante**
- Rótulo das palavras-chave em outras formas:
  - "Palavras chave –", "PALAVRAS-CHAVES.", "Key words";
  - rótulo sozinho com os termos na linha seguinte;
  - rótulo colado no resumo por uma quebra de linha, que agora é apontado.
- Títulos com letras espaçadas ("R E S U M O") ou enfeites ("– RESUMO –").
- Trabalho sem título "INTRODUÇÃO": a parte textual passa a começar na primeira seção "1 ...", com aviso para
  conferir. Antes, o trabalho inteiro era tratado como texto.
- A lista de referências termina no próximo título de seção, e não só em apêndice ou anexo.
- Citações:
  - entidade com nome longo na citação narrativa ("A Universidade de São Paulo (2014)" deixava de ser
    reconhecida);
  - nomes de entidade com espaço faltando na referência.
- Títulos "centralizados à mão" (com recuo ou espaços, comum em arquivos convertidos de PDF) viram *Conferir*,
  com a explicação, em vez de "não centralizado".

**Testes**: novo `test_identificacao.py`, com rótulos variados, título espaçado, texto sem INTRODUÇÃO e
apontamento fora do sumário e das listas.

## 3.0.0
O verificador passa a **só apontar**: ele não corrige nem edita mais o trabalho. O texto do aluno nunca é
alterado, e quem faz as correções é o próprio aluno, no Word.

**Removido**
- Correção automática (aba *Correções automáticas*, revisão dupla, aplicação das sugestões da IA).
- Edição de parágrafos pela tela, *Desfazer* e *Original*.
- Arquivos *Documento revisado* e *Versão limpa*, e a opção de controle de alterações nas configurações.
- Módulos `correcao.py` e `edicao.py`. O instalador apaga esses arquivos ao atualizar uma pasta antiga.

**Visualizador novo, somente leitura (como um leitor de PDF)**
- **Páginas reais**: segue a paginação que o Word grava ao salvar, inclusive os versos em branco. Por exemplo,
  o template da EESC sai com 52 páginas, e o Word mostra 53. Arquivos de outros programas são paginados pela
  altura do conteúdo. Cada folha mostra "Página N de T".
- **Todas as marcações à vista ao mesmo tempo**:
  - trechos realçados em vermelho (*Ajustar*) ou amarelo (*Conferir*);
  - barra na margem quando o problema vale para o parágrafo ou a tabela;
  - balões numerados na margem, na ordem do texto.
- Clique numa marcação para ver o problema, como corrigir e a seção das Diretrizes. Clique num item da lista
  para ir até o trecho.
- **Barra de ferramentas**:
  - página atual e ir para página;
  - zoom (largura, página inteira);
  - procurar no texto (Ctrl+F);
  - ligar e desligar as marcações;
  - mostrar as margens;
  - imprimir ou salvar em PDF com as marcações.
- **Lista**:
  - número e página de cada ponto;
  - ordem por tema ou pelo texto;
  - filtros que também escondem as marcações;
  - botão para esconder a lista e ler em tela cheia.

**Tela e arquivos**
- O botão principal passa a ser **⬇ Arquivo com comentários** (`nome_comentado.docx`): o arquivo do aluno
  exatamente como foi enviado, com um comentário do Word em cada ponto.
- O indicador "Alterações aplicadas" foi trocado por "Comentários" (quantos vão no arquivo do aluno).
- A revisão das referências por IA continua: as sugestões aparecem marcadas e entram como comentário.
- O relatório não tem mais a seção de alterações aplicadas.

**Testes**
- Novo `test_visualizador.py`:
  - confere que não existe correção nem edição;
  - confere que o visualizador não edita;
  - confere a paginação do Word;
  - confere que todo achado aponta para um trecho desenhado.
- Um teste confere que o arquivo com comentários tem exatamente o mesmo texto do enviado.
- Os achados de todos os documentos do retrato continuaram idênticos aos da 2.0. Mudaram só a página desenhada e
  a nota do relatório.

## 2.0.0
Versão de otimização: **os mesmos resultados, em bem menos tempo**. Todos os achados, correções, comentários,
páginas e relatórios continuam idênticos aos da 1.12, e os testes comparam isso a cada envio. A única
diferença de resultado é a correção descrita em "Detecção".

**Velocidade** (melhor de 3 execuções, mesmo computador):

| Documento | Análise | Página na tela | Correção automática (2 passadas) |
|---|---|---|---|
| TCC real de ~80 páginas | 2,5 s → 0,4 s | 2,9 s → 0,6 s | 8,2 s → 1,9 s |
| Template EESC de dissertação/tese | 1,0 s → 0,1 s | 1,0 s → 0,2 s | 4,2 s → 1,0 s |
| Trabalho longo sintético (~600 parágrafos) | 3,7 s → 0,2 s | 3,9 s → 0,1 s | 9,2 s → 1,0 s |

- Cache transparente (`verificador/cache.py`):
  - o estilo de cada parágrafo é guardado em vez de procurado de novo em todos os estilos do arquivo;
  - as expressões XPath são compiladas uma vez só;
  - durante uma análise, a formatação de cada parágrafo, a lista de referências e os títulos são calculados uma
    vez e reaproveitados por todas as verificações.
- Na correção, cada versão do arquivo é limpa e contada uma vez só, e o texto dos parágrafos é relido só depois
  de uma troca.
- Na tela, a versão limpa, a conferência de alterações controladas e o relatório não são mais refeitos a cada
  clique.

**Detecção**
- O **sumário automático do Word** (que fica dentro de um "controle de conteúdo") passa a ser lido. Antes, as
  linhas dele eram ignoradas, o que gerava "título não achado no sumário" por engano e deslocava a contagem de
  páginas. Ele também aparece na página da tela e pode ser editado.

**Robustez e qualidade**
- Seguro com várias pessoas usando ao mesmo tempo (site e rede): sem estado global na leitura das citações.
- Ordem das correções sempre igual entre execuções (antes podia variar a ordem no registro).
- Testes novos:
  - 17 documentos estranhos (vazio, só tabela, equações, campos, controles de conteúdo, estilos quebrados,
    tabelas aninhadas, parágrafo gigante...) passam por todas as funções;
  - os resultados com e sem cache são comparados;
  - um **retrato** dos resultados de todos os documentos públicos (`tests/retrato.py`) acusa qualquer mudança
    que não tenha sido feita de propósito.
- Lint automático (`ruff`) no GitHub; versões máximas nas dependências (`streamlit<2`, `python-docx<2`), para
  uma atualização grande de biblioteca não quebrar a instalação.

## 1.12.0
- Envio aceita **somente .docx**, com aviso claro e conferência de que o arquivo é mesmo um .docx do Word.
- Identificação tolerante a trabalhos fora do modelo: títulos com pontuação, "CAPÍTULO 1 – ...", grafia
  aproximada, títulos de seção sem estilo, legendas que são frases.
- Novas verificações: título de seção com ponto/centralizado/espaço após o número/texto na mesma linha;
  legendas "FIGURA"/"Fig."; imagem sem título; cor e realce no texto; mistura de fontes; alinhamento e recuo
  desiguais; espaços duplos e antes da pontuação; parênteses e aspas sem par; notas de rodapé e número de
  página em fonte menor; sigla por extenso na 1ª menção; sumário sem pré-textuais; "Índice" no lugar do
  sumário; ano de referência no futuro.
- Correção automática de espaços e de títulos de seção (sem alterar palavras).

## 1.11.0
- Aba **Elementos do trabalho**: cada elemento conferido em *aparece · formatação · conteúdo*, procurado no arquivo
  inteiro (sem exigir a posição/página do modelo).
- Conferências de consistência: autor, título e ano iguais na capa, folha de rosto, ficha e referências do
  resumo/abstract; orientador; nº de palavras-chave × keywords; figuras/tabelas/seções/apêndices citados existem;
  lista de siglas (uso e ordem); páginas do sumário e das listas pela paginação gravada pelo Word; epígrafe nas
  referências; errata.
- "Ordem dos elementos" passou a ser aviso. Tabela de elementos no relatório.

## 1.10.0
- Escolha inicial **TCC × dissertação/tese**, com detecção automática pela folha de rosto.
- Norma de dissertação/tese baseada no **template oficial da EESC** (nota de natureza, referência acima do resumo,
  declaração de uso de IA generativa, frases de fomento CAPES/FAPESP, textos de exemplo esquecidos). Botão para
  baixar o template.

## 1.9.0
- **Normas personalizáveis** (padrão EESC): valores, elementos, regras próprias (proibir/exigir texto), instruções
  para a IA, importação do manual da instituição com IA, salvar/baixar/importar.
- Verificações cruzadas: sumário × títulos, listas × legendas, ilustrações citadas, referências repetidas,
  mesmo autor e ano sem 2020a/2020b.

## 1.8.0
- **Site público** pelo PC da biblioteca (Tailscale Funnel, Cloudflare Tunnel ou túnel rápido), com modo público
  (limites de uso, privacidade, configurações só com senha).
- Modo escuro, tela cheia com a barra lateral fechada, trabalho preservado ao recarregar a página.

## 1.7.0
- Detecção mais robusta (referências quebradas em várias linhas, três métodos de ligação citação × referência,
  palavras de ligação, caixas de texto, citações longas × listas recuadas, arquivo convertido de PDF...).
- **Revisão dupla** na correção automática, com verificação de integridade do texto do aluno.

## 1.0 – 1.6
- Verificação por regras das Diretrizes USP, revisão das referências por IA (local com Ollama ou Gemini, ChatGPT,
  Claude e compatíveis), correção automática com controle de alterações, área de trabalho com visualização e
  edição do documento, aplicativo de desktop, identificação de tabelas e quadros, servidor na rede da
  biblioteca, original com apontamentos (comentários do Word) e relatório.
