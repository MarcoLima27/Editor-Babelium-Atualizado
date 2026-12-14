# BabeliUM Editor — contexto para o Claude Code

## O que é este projeto
Aplicação **Streamlit** do BabeliUM (Centro de Línguas da ELACH, Universidade do Minho). Serve para os docentes
transformarem fichas de exercícios (Word) em **Moodle XML**, prontas a importar no banco de questões do Moodle.
É o projeto do relatório de estágio do Marco Lima (Mestrado em Humanidades Digitais). A defesa é em meados de dezembro de 2026.

- Publicada em: https://editorbabelium.streamlit.app/ (atualiza-se sozinha a partir do `main` no GitHub)
- Executar localmente: `pip install -r requirements.txt` e depois `streamlit run app_combined.py`
- Python **3.11+** (não usar barras invertidas dentro de expressões de f-strings, porque partem no 3.11)
- Os ficheiros do repositório usam terminações de linha **CRLF** (Windows). Manter assim.

## Arquitetura (ficheiros ativos)
| Ficheiro | Função |
|---|---|
| `app_combined.py` | Interface: menu, Painel de Edição, Editor de Questão, Importar (campo único .docx/.xml), Painel de Triagem, Exportar, Gerador IA (simulação), Conversor PEAKIT |
| `models.py` | Dataclasses (`TA` = ficha, `Question`, `Blank`, `ChoiceOption`, `MatchPair`), listas `IDIOMAS`/`NIVEIS`/`COMPETENCIAS`/`PENALIZACOES`, serialização |
| `docx_import.py` | **Importador Word** (é aqui que se trabalha com cada ficha nova) |
| `xml_import.py` | Retomar ficha a partir de Moodle XML (exato se veio desta app; leitura genérica nos outros casos) |
| `export.py` | Gera o Moodle XML (`build_moodle_xml`) |
| `validators.py` | `validate_question` / `validate_ficha` (níveis ERRO e AVISO) |
| `utils.py` | Lacunas `[ ]`, escapes HTML, CDATA e Cloze |
| `tools/testar_ficha.py` | Teste do importador sem abrir a app |

Ficheiros antigos, **não usados** (não mexer): `app.py`, `Versão 1 - logica de importações/app_v1.py`.

**Fluxo:** há um só carrinho, `st.session_state.ta.questions` (objetos `Question`). O importador Word, o retomar de XML,
o Gerador IA e o editor manual escrevem todos nesta lista. O Painel de Triagem é uma tabela sobre ela (editável por
`qid`, nunca por posição). A exportação usa sempre `export.py`, só com as questões `export=True`.

**Moodle XML:** a categoria é `$course$/Idioma/Nível/Competência`. Cada questão leva um comentário
`<!-- babelium:q:BASE64 -->` com o JSON completo, e há um `<!-- babelium:ficha:... -->` no topo. É isto que permite retomar
a ficha. O Moodle ignora comentários. A penalização por tentativa é definida na ficha. Na escolha múltipla com várias
corretas, as opções erradas têm fração negativa. As lacunas de menu usam `MULTICHOICE_S` quando baralhadas.

## A tarefa em curso: afinar o importador com fichas reais
O Marco vai enviar fichas reais dos docentes (`.docx`). Para **cada ficha nova**:

1. Correr `python tools/testar_ficha.py ficha.docx --estrutura`.
2. Comparar o resultado com a **tabela "Chave de respostas"** da própria ficha: tipo de cada pergunta, opções, resposta
   correta, lacunas, pares.
3. Se algo estiver errado, **corrigir `docx_import.py` de forma geral** (regra que sirva para outras fichas), nunca
   com casos especiais para uma ficha.
4. **Teste de regressão:** correr de novo todas as fichas já testadas (ver tabela abaixo). Os números não podem piorar.
5. `python -m py_compile *.py`, de preferência com Python 3.11.
6. Mostrar ao Marco a tabela com o resultado (questões, erros, avisos, chave aplicada) e o que mudou.
   **Quem faz o commit é ele.**

### Regras do importador (não quebrar)
- **Nada se perde em silêncio.** O que não é reconhecido fica como Ensaio ou Texto de Apoio com `import_notes`, ou vai
  para `relatorio["ignorado"]`.
- **Nunca inventar uma resposta correta.** Sem `*`, `(x)` ou chave, a questão fica sem correta e com aviso (o validador
  dá ERRO e o docente corrige no editor).
- Um aviso que deixou de ser verdade (por exemplo, a chave resolveu a questão) é removido das `import_notes`.
- O tipo decide-se pela **estrutura** (opções, lacunas, tabela). A instrução só desempata (`tipo_por_instrucao`).
  Itens a), b) em blocos de Ensaio ou V/F são itens, não opções.

### Formatos já suportados
Fichas BabeliUM habituais:
- Títulos de secção a negrito ("Gramática", "Léxico", "Escrita"…). Dão a competência (`COMPETENCIA_POR_SECCAO`).
- "Nível A2" num título define o nível.
- Exercícios contados por secção (I, II, III…), pela ordem das instruções. O título da questão fica, por exemplo,
  "Gramática II 3)". Numeração "III." escrita à mão é removida da instrução.
- Escolha múltipla:
  - itens a)/1. seguidos de uma linha `( ) op1   ( ) op2` (`(x)` indica a correta);
  - ou opções a) b) c) em linhas próprias (também dentro do mesmo parágrafo, com quebras de linha).
- Lacunas: `___` (3 ou mais traços), com pista entre parênteses que se mantém no texto.
- Associação: tabela de 2 colunas, com ou sem cabeçalho, coluna B com numeração automática do Word ou com a) b) / 1. 2.,
  e opções a mais que ficam como distratores.
- V/F: afirmações com `( )` no fim, ou `(V)`/`(F)`. "Corrija as falsas" ativa a pergunta de correção.
- Ensaio: "Identifique e corrija", "Escreva…". A chave vai para `rubric` (graderinfo, só o docente vê).
- Ignora "Nome: ___ Data: ___" e tabelas de instruções do template.

Template BabeliUM (Guia Rápido): opções a) b) c) com `*` na correta (em linhas próprias ou na mesma linha da
pergunta: "1. Eu ___ em Braga. a) moro * b) moras") e V/F com `(V)`/`(F)`. "AULA:"/"TEMA:" são cabeçalho, não
secção. "Compreensão da Escrita"/"do Oral" dão a competência. Sem títulos de secção, as questões ficam "Exercício I…".

Outros formatos: associação em listas sem tabela ("A) …" + "Excerto 1: …"); instrução a negrito com numeração do
Word ou com "II." escrito à mão, mesmo sem palavra-chave; item a)/1. com a linha de alíneas por baixo
("a) Usa  b) Usas  c) Usar"); alíneas com lacuna ("a) comunicar → ___") são lacunas, não opções. Chave de escolha
múltipla só com a letra ("A") e chave V/F separada por espaços ("a) V  b) F") também são lidas.

Chave sem coluna de secção (cabeçalho só I | II | III…) também é lida.

**Chave de respostas:** a tabela depois do parágrafo "Chave de respostas" tem as linhas = secção e as colunas = I, II, III.
Formatos de célula já vistos:
- Escolha múltipla: uma resposta por linha ("Tenho acordado"), "b) pude", "1-b", "2- b", "1-a, 2-b, 3-b, 4-c".
- Lacunas: "comecei, tomo, vou" (uma linha, separada por vírgulas) ou uma por linha ("1. se sentiu"). Uma nota entre
  parênteses no fim é removida da resposta e vira aviso. "/" separa variantes aceites.
- Associação: "A–4  B–2" (letra → número) ou "1 – d) texto" (número → letra).
- V/F: "a) F: estudar → fazer exercício físico", "b) V". As correções vão para `rubric`.
- Ensaio / Escrita: texto livre, que vai para `rubric`.

### Fichas já testadas (resultado de referência)
| Ficha | Questões | Erros | Avisos | Chave aplicada |
|---|---|---|---|---|
| Curso_Semestral_de_PLE_A2.TA3 | 11 | 0 | 0 | 6 exercícios |
| Curso_Semestral_de_PLE_A2.TA4 | 10 | 0 | 0 | 4 |
| Curso_Semestral_de_PLE_A2.TA5 | 15 | 0 | 1 (nota do docente na lacuna 6 e «já» repetido na lacuna 3, intencionais) | 6 |
| Curso_Semestral_de_PLE_A2.TA7 | 10 | 0 | 0 | 6 |
| Curso_Semestral_de_PLE_A2.TA8 | 14 | 0 | 2 («sugestão:» em Gramática I; «já» repetido em Gramática II, intencionais) | 6 |
| Curso_Semestral_de_PLE_A2.TA9 | 8 | 0 | 1 («já» repetido em Gramática II, intencional) | 6 |
| Curso_Semestral_de_PLE_A2.TA10 | 7 | 0 | 1 (pronome repetido na chave do V, intencional) | 5 |
| Ficha_Demo_PLE_A2 (defesa) | 7 | 0 | 1 (texto de apoio marcado «rever», para a demonstração) | 2 |

Um bloco só com texto de apoio ("Leia o texto seguinte:" + texto) não conta como exercício I, II…; fica com o título
"Secção (texto de apoio)".

Template BabeliUM vazio (`Template BabeliUM.docx`): 19 questões, 9 erros só por campos por preencher; as alíneas
na mesma linha com `*` são lidas corretamente.

As fichas reais **não estão no repositório**. Pedir ao Marco a pasta onde estão para os testes de regressão
(sugestão: uma pasta `fichas_teste/` fora do git ou no `.gitignore`).

## Decisões do Marco (respeitar)
- **Só se corrige o que está no relatório.** Não acrescentar funcionalidades novas: nada de imagens ou áudio, feedback
  por resposta, limite de palavras, nem ligação direta ao Moodle.
- O Gerador IA é uma **simulação** (exemplos fixos) e fica assim.
- O Conversor PEAKIT não se mexe.
- Antes de mudar a interface, perguntar. As alterações no importador fazem-se sempre com teste de regressão.

## Pendentes conhecidos
- A importação **num Moodle real** ainda não foi testada (só a validade do XML e a ida e volta na app). O Marco vai
  testar no Moodle de teste. Se houver um erro do Moodle, corrigir em `export.py`.
- Nas lacunas (Cloze), o Moodle calcula a nota pelo número de lacunas e ignora o campo "Pontos".
