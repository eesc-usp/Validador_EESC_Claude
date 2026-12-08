# Desenvolvimento

## Ambiente
```bash
cd verificador-interno
python -m venv .venv && . .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt pytest ruff
streamlit run app.py
```

## Testes
`python -m pytest` (pasta `verificador-interno`, cerca de 1 minuto) e `ruff check ..` (lint).

| Arquivo | O que garante |
|---|---|
| `test_exemplos.py`, `test_regras.py`, `test_fora_do_modelo.py` | exemplos com erros (23 pendências cada), exemplos corretos (0 pendências), arquivo com comentários com o texto idêntico ao enviado, normas personalizadas, template EESC, documento fora do modelo |
| `test_visualizador.py` | não existe correção nem edição; visualizador sem edição; páginas seguem a paginação do Word; todo achado aponta para um bloco desenhado |
| `test_robustez.py` | os documentos estranhos de `sinteticos.py` passam por análise, página, comentários e relatório sem erro |
| `test_cache.py` | resultados idênticos com o cache ligado e desligado (`cache.desligado()`) |
| `test_retrato.py` | tudo o que o verificador produz para os documentos públicos bate com `retrato_esperado.json` |
| `test_explicacoes.py` | todo ponto tem título e "o que fazer" em palavras simples, sem termos da norma; comentários e relatório usam essas explicações |

Se mudar os exemplos, regenere com `python exemplos/gerar_exemplo.py` e ajuste os números esperados em
`tests/test_exemplos.py`.

### Retrato dos resultados
`tests/retrato.py` registra, para cada documento público (exemplos, template e sintéticos), os achados nas duas
normas, as páginas, os locais, o arquivo com comentários e o relatório. Arquivos
`.docx` entram por um hash do XML canônico, sem datas e ids que mudam a cada execução.
- `python tests/retrato.py` mostra o que mudou em relação ao retrato guardado;
- `python tests/retrato.py --atualizar` grava o retrato novo. Use **só** quando a mudança for intencional (regra
  nova ou corrigida) e confira a diferença do `retrato_esperado.json` no commit: ela mostra exatamente quais
  achados mudaram.

## Desempenho e cache
`verificador/cache.py` acelera sem mudar resultados:
- **sempre ligado**: estilo por id guardado por documento; XPath compilado por thread; `qn()` guardado;
- **só dentro de `cache.leitura()`**, ou seja, enquanto o documento não muda (análise, página, localização dos
  achados): funções decoradas com `@por_elemento` (formatação efetiva de um parágrafo), `cache.memo(...)`
  (referências, títulos, listas de parágrafos), `Bloco.bruto` (texto cru do parágrafo).

### Trabalhos em PDF
`pdf.py` transforma o PDF num `.docx` interno com as medidas da página, e as verificações rodam sobre ele como
sobre qualquer `.docx`. Ao mexer numa regra, lembre que no PDF:
- não há estilos (o título é reconhecido pelo `outlineLvl` que `pdf.py` grava) nem numeração automática;
- `Documento.pdf` (a `LeituraPDF`) existe; regras que dependem de configurações do Word têm a sua versão em
  `pdf_regras.py`;
- `d.blocos[i]` corresponde a `d.pdf.blocos[i]` (mesma ordem), e `Paragrafo.mapa[k]` é a posição do caractere k.

`tests/test_pdf.py` compara a verificação do `exemplos/exemplo_tcc_com_erros.docx` com a do PDF exportado dele
(`tests/dados/`) e testa um PDF do LaTeX. Para conferir um PDF novo: `python -c "from verificador import pdf;
lt = pdf.ler(open('arq.pdf','rb').read()); print([b.texto[:60] for b in lt.blocos if hasattr(b, 'texto')])"`.

### Ligar cada apontamento ao trecho
Ao montar a lista de exemplos de um `Achado`, use `T(texto, bloco, marca)` (de `modelo.py`) em vez de um
texto solto. O `Trecho` continua sendo um texto comum, mas guarda o bloco de origem e, se for o caso, o pedaço
exato a marcar (ex.: a chamada "(SILVA, 2020)" dentro do parágrafo). Sem isso, o visualizador precisa procurar
o texto de novo e pode escolher outra ocorrência. `tests/test_identificacao.py` cobre esses casos.

Regras para quem mexe no código:
- função nova que **lê** um parágrafo e é chamada muitas vezes: decore com `@por_elemento` (em `docx_util.py`);
- **nunca** chame código que altera um documento dentro de `cache.leitura()`. A geração dos comentários
  (`anotacao.py`, que mexe numa cópia) roda fora dela de propósito;
- para medir, use `python -m cProfile -s tottime` sobre `verificador.analisar(...)`. Para depurar sem cache,
  defina `VERIFICADOR_SEM_CACHE=1`.

## Criar uma verificação nova
1. Escolha o módulo (veja `docs/arquitetura.md`) e escreva uma função que recebe `d` (Documento) e devolve
   `Achado`s. Use `PF.atual()` para os valores da norma — nunca números fixos.
2. Preencha `blocos=[...]` com os índices dos parágrafos: é o que faz o clique na interface levar ao trecho e o
   que gera os comentários no original.
3. Escreva em `verificador/explicacoes.py` o que o aluno vai ler: um título simples e o "o que fazer", sem
   termos da norma ("alínea", "indicativo", "elemento de entrada"...), com exemplo e, se ajudar, o caminho no
   Word. Valores da norma (margens, tamanhos) vêm do nome do ponto ou do texto de correção da regra, nunca
   fixos. `tests/test_explicacoes.py` falha se faltar a explicação.
4. Para tirar alarmes falsos, prefira status `VERIFICAR` quando a regra depende de interpretação.
5. Se o item pertencer a um elemento, inclua o nome em `elementos.catalogo()` para aparecer na tabela.
6. Acrescente um caso em `tests/` e, se fizer sentido, um erro plantado em `exemplos/gerar_exemplo.py`.
7. Rode `python tests/retrato.py`: devem aparecer só as mudanças que a regra nova deveria causar. Depois,
   `python tests/retrato.py --atualizar`.

## Publicar versão
1. Aumente `verificador-interno/VERSION` e escreva no `CHANGELOG.md`.
2. `scripts\enviar_para_github.bat -Versao` → o GitHub roda os testes, gera os `.zip` (`scripts/empacotar.py`)
   e publica em **Releases**. Na biblioteca: baixar o `.zip`, extrair por cima e rodar `instalar.bat`.
