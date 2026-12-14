# docx_import.py
# Importador de fichas Word (.docx) do BabeliUM. Aceita dois formatos:
#
#  A) Fichas BabeliUM (formato habitual dos docentes)
#     - Títulos de secção a negrito (ex.: "Gramática", "Léxico"); "Nível A2" define o nível
#     - Exercícios introduzidos por uma instrução (ex.: "Selecione a opção mais adequada…")
#     - Escolha múltipla: itens a), b)… seguidos de uma linha de opções "( ) op1   ( ) op2"
#     - Lacunas: "_______" (com ou sem pista entre parênteses)
#     - Associação: tabela de 2 colunas (A., B., … ↔ lista numerada)
#     - V/F: afirmações terminadas em "( )"
#     - Tabela "Chave de respostas" (Secção × I, II, III…) -> preenche as respostas corretas
#
#  B) Template BabeliUM (Guia Rápido)
#     - Escolha múltipla com opções a), b), c) em linhas próprias e * na correta
#     - V/F com (V) ou (F) no fim de cada afirmação
#
# O tipo é decidido pela estrutura do bloco (opções, lacunas, tabela) e, quando não chega,
# pela instrução. Nada é descartado em silêncio: tudo o que não é reconhecido vai para o relatório.
import re
import unicodedata
from typing import List, Optional, Tuple, Dict

from models import Question, QuestionMeta, Blank, ChoiceOption, MatchPair, NIVEIS
from utils import new_id

UI_LABEL = {
    "cloze": "Texto com lacunas (Escrever)",
    "multichoice_single": "Escolha múltipla (1 correta)",
    "multichoice_multi": "Escolha múltipla (várias corretas)",
    "truefalse": "Verdadeiro/Falso",
    "matching": "Associação (Matching)",
    "essay": "Ensaio (Texto livre)",
    "description": "Texto de Apoio (Instrução)",
}

# Frases de instrução (PT e EN) -> tipo sugerido
INSTRUCOES = [
    ("matching", ["faça corresponder", "faz corresponder", "associe", "relacione", "ligue", "estabeleça a correspondência",
                  "match ", "match the", "complete as frases da coluna"]),
    ("multichoice", ["selecione", "seleccione", "escolha", "escolhendo", "alternativa", "assinale a opção", "assinale as opções", "indique a opção",
                     "choose the", "select the", "circle the", "tick the"]),
    ("cloze", ["complete", "preencha", "conjugue", "fill in", "fill the"]),
    ("essay", ["identifique e corrija", "identifique os erros", "corrija", "escreva", "redija", "responda",
               "descreva", "comente", "justifique", "reescreva", "transforme", "write", "describe", "answer the",
               "rewrite", "reorganize", "reordene", "ordene", "ponha por ordem", "put in order"]),
]

COMPETENCIA_POR_SECCAO = {
    "gramatica": "Gramática", "grammar": "Gramática",
    "lexico": "Lexicologia", "vocabulario": "Lexicologia", "vocabulary": "Lexicologia",
    "compreensao escrita": "Compreensão Escrita", "leitura": "Compreensão Escrita", "reading": "Compreensão Escrita",
    "compreensao oral": "Compreensão Oral", "audicao": "Compreensão Oral", "listening": "Compreensão Oral",
    "producao escrita": "Produção Escrita", "escrita": "Produção Escrita", "writing": "Produção Escrita",
    "producao oral": "Produção Oral", "oralidade": "Produção Oral", "speaking": "Produção Oral",
}

GAP_WORD = re.compile(r"_{3,}")
OPTION_LINE = re.compile(r"^\s*\(?([a-hA-H])[\)\.]\s+(.*)$")
ITEM_LABEL = re.compile(r"^\s*\(?([a-zA-Z]|\d{1,2})[\)\.]\s+(.*)$")
NUMBERED = re.compile(r"^\s*(\d{1,2})\s*[\.\)]\s+(.*)$")
CHOICE_BOX = re.compile(r"\(\s*([xX✓✔]?)\s*\)")         # "( )" ou "(x)" antes de cada opção
TF_MARK = re.compile(r"\s*[\(\[]\s*([VFTvft])\s*[\)\]]\s*$")
EMPTY_BOX = re.compile(r"\s*[\(\[]\s*[\)\]]\s*$")
IDENTIFICACAO = re.compile(r"^\s*(tema|aula|unidade)\b[^:\n]{0,12}:", re.I)   # "TEMA 10: …", "AULA: ___"
CABECALHO = re.compile(r"^\s*((nome|data|turma|n\.?º|número|curso|docente|professor\(a\)?|name|date|class|teacher)\s*:\s*_*\s*)+$", re.I)
NIVEL_TITULO = re.compile(r"\bn[íi]vel\s+([ABC][12])\b", re.I)
ROMANOS = {"I": 1, "II": 2, "III": 3, "IV": 4, "V": 5, "VI": 6, "VII": 7, "VIII": 8, "IX": 9, "X": 10}
MARCADORES_CORRETA = ("*", "✓", "✔", "☑")
MARCADORES_INSTRUCAO_TABELA = ["instrução:", "apague este bloco", "[[", "⚙", "[exemplo", "[template",
                               "guia rápido", "🚀", "🔵", "🟡", "🟢", "📝"]


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", re.sub(r"[^\w\s]", " ", s.lower())).strip()


def tipo_por_instrucao(texto: str) -> Optional[str]:
    t = " " + texto.lower() + " "
    if ("verdadeir" in t and "fals" in t) or ("true" in t and "false" in t) or "v/f" in t:
        return "truefalse"
    for tipo, chaves in INSTRUCOES:
        if any(k in t for k in chaves):
            return tipo
    return None


def _romano(n: int) -> str:
    return {v: k for k, v in ROMANOS.items()}.get(n, str(n))


# ------------------------------------------------------------------
# Leitura do documento
# ------------------------------------------------------------------
def _iter_block_items(doc):
    import docx.text.paragraph as _para
    import docx.table as _tbl
    for child in doc.element.body:
        tag = child.tag.split('}')[-1]
        if tag == 'p':
            yield ('paragraph', _para.Paragraph(child, doc))
        elif tag == 'tbl':
            yield ('table', _tbl.Table(child, doc))


def _texto(paragraph) -> str:
    return paragraph.text.replace("\xa0", " ").strip()


def _todo_negrito(paragraph) -> bool:
    runs = [r for r in paragraph.runs if r.text.strip()]
    return bool(runs) and all(r.bold for r in runs)


def _e_titulo_seccao(paragraph, txt: str) -> bool:
    if not _todo_negrito(paragraph):
        return False
    if len(txt) > 70 or txt.endswith((":", ".", "?", "!")):
        return False
    if NUMBERED.match(txt) or OPTION_LINE.match(txt) or GAP_WORD.search(txt):
        return False
    return tipo_por_instrucao(txt) is None


def _e_instrucao(paragraph, txt: str) -> bool:
    """Instrução de exercício: reconhecida pelas palavras-chave ou pela estrutura das fichas
    (parágrafo todo a negrito com numeração automática do Word, como 'I.', 'II.')."""
    if (OPTION_LINE.match(txt) or NUMBERED.match(txt) or GAP_WORD.search(txt)
            or _linha_de_opcoes(txt) or len(txt) >= 300):
        return False
    if tipo_por_instrucao(txt):
        return True
    numerado = paragraph._p.pPr is not None and paragraph._p.pPr.numPr is not None
    romano_manual = bool(re.match(r"^\s*[IVX]{1,4}\s*[\.\)]\s+\S", txt))     # "II. Encontre…"
    return (numerado or romano_manual) and _todo_negrito(paragraph)


def _tabela_e_instrucao(table) -> bool:
    texto = " ".join(c.text.strip().lower() for row in table.rows for c in row.cells)
    return any(m in texto for m in MARCADORES_INSTRUCAO_TABELA)


def _celulas(row) -> list:
    cells = []
    for c in row.cells:            # células unidas aparecem repetidas
        if not cells or c._tc is not cells[-1]._tc:
            cells.append(c)
    return cells


def _linhas_celula(cell) -> List[Tuple[str, bool]]:
    """Linhas de uma célula + se o parágrafo tem numeração automática do Word."""
    out = []
    for p in cell.paragraphs:
        numerado = p._p.pPr is not None and p._p.pPr.numPr is not None
        for l in p.text.split("\n"):
            if l.strip():
                out.append((l.strip(), numerado))
    return out


def _limpa_prefixo(s: str) -> str:
    return re.sub(r'^\s*\(?[A-Za-z0-9]{1,2}[\.\)]\s*', '', s).strip()


def _tabela_associacao(table) -> Optional[dict]:
    """Lê uma tabela de 2 colunas. Devolve rótulos e textos de cada coluna."""
    linhas = [_celulas(r) for r in table.rows]
    linhas = [r for r in linhas if len(r) >= 2]
    if not linhas:
        return None
    # cabeçalho (ex.: "Espaço | Atividade" ou "Coluna A | Coluna B")
    if len(linhas) > 1 and len(_linhas_celula(linhas[0][0])) <= 1 and len(_linhas_celula(linhas[0][1])) <= 1:
        primeira = linhas[0][0].text.strip()
        if not re.match(r"^\(?[A-Za-z0-9]{1,2}[\.\)]\s", primeira) or "coluna" in primeira.lower():
            linhas = linhas[1:]
    esq, dir_ = [], []
    for r in linhas:
        esq += _linhas_celula(r[0])
        dir_ += _linhas_celula(r[1])
    if not esq:
        return None

    def rotulos(itens, numeros_auto):
        out = []
        for i, (t, auto) in enumerate(itens, start=1):
            m = re.match(r'^\s*\(?([A-Za-z]|\d{1,2})[\.\)]\s*(.*)$', t)
            if m:
                out.append((m.group(1).upper(), m.group(2).strip()))
            else:
                out.append((str(i) if (auto or numeros_auto) else str(i), t.strip()))
        return out
    return {"esq": rotulos(esq, False), "dir": rotulos(dir_, True)}


# ------------------------------------------------------------------
# Classificação de um bloco (instrução + linhas + tabelas)
# ------------------------------------------------------------------
def _marcada(texto: str) -> Tuple[str, bool]:
    t = texto.strip()
    certa = any(m in t for m in MARCADORES_CORRETA)
    for m in MARCADORES_CORRETA:
        t = t.replace(m, "")
    return t.strip(), certa


def _nova(tipo: str, prompt: str, ctx: dict) -> Question:
    return Question(qid=new_id("q"), ui_type=UI_LABEL[tipo], moodle_type=tipo, prompt=prompt.strip(),
                    section=ctx.get("section") or "Sem secção",
                    meta=QuestionMeta(difficulty=ctx.get("level", "A2"), competence=ctx.get("competence", "")))


def _linha_de_opcoes(l: str) -> bool:
    return l.lstrip().startswith("(") and len(CHOICE_BOX.findall(l)) >= 2


def _opcoes_parenteses(l: str) -> List[Tuple[str, bool]]:
    partes = CHOICE_BOX.split(l)      # ['', marca, texto, marca, texto, ...]
    out = []
    for i in range(1, len(partes) - 1, 2):
        texto = partes[i + 1].strip()
        if texto:
            out.append((texto, bool(partes[i].strip())))
    return out


def _escolha_parenteses(instr: str, linhas: List[str], ctx: dict) -> List[Question]:
    """Itens a), b)… cada um seguido de uma linha '( ) op1   ( ) op2   ( ) op3'."""
    grupos, comum = [], []
    for l in linhas:
        if _linha_de_opcoes(l):
            if not grupos:
                grupos.append({"label": "", "stem": comum[:], "opts": []})
                comum = []
            grupos[-1]["opts"] += _opcoes_parenteses(l)
        else:
            m = ITEM_LABEL.match(l)
            if m or not grupos or grupos[-1]["opts"]:
                grupos.append({"label": m.group(1).lower() if m else "", "stem": [m.group(2) if m else l], "opts": []})
            else:
                grupos[-1]["stem"].append(l)
    perguntas = []
    for g in grupos:
        stem = "\n".join(g["stem"]).strip()
        if not g["opts"]:
            q = _nova("essay", "\n".join(p for p in [instr, stem] if p), ctx)
            q.import_notes.append("Item sem linha de opções '( )' — importado como Ensaio. Confirme o tipo.")
            q._item = g["label"]
            perguntas.append(q)
            continue
        n_certas = sum(1 for _, c in g["opts"] if c)
        q = _nova("multichoice_multi" if n_certas > 1 else "multichoice_single",
                  "\n".join(p for p in [instr, stem] if p), ctx)
        q.options = [ChoiceOption(new_id("o"), t, c) for t, c in g["opts"]]
        if n_certas == 0:
            q.import_notes.append("Resposta correta não indicada (nem na chave de respostas).")
        q._item = g["label"]
        perguntas.append(q)
    return perguntas


def _escolha_multipla(instr: str, linhas: List[str], ctx: dict) -> List[Question]:
    """Template: subperguntas numeradas; opções a), b), c)… em linhas próprias, * na correta."""
    grupos, atual = [], None
    for l in linhas:
        m_num, m_opt = NUMBERED.match(l), OPTION_LINE.match(l)
        if m_num and not m_opt:
            atual = {"label": m_num.group(1), "stem": [m_num.group(2)], "opts": []}
            grupos.append(atual)
        elif m_opt:
            if atual is None:
                atual = {"label": "", "stem": [], "opts": []}
                grupos.append(atual)
            atual["opts"].append(m_opt.group(2))
        else:
            if atual is None or atual["opts"]:
                atual = {"label": "", "stem": [l], "opts": []}
                grupos.append(atual)
            else:
                atual["stem"].append(l)
    comum = []
    while grupos and not grupos[0]["opts"]:
        comum += grupos.pop(0)["stem"]

    perguntas = []
    for g in grupos:
        if not g["opts"]:
            q = _nova("essay", "\n".join(g["stem"]), ctx)
            q.import_notes.append("Pergunta sem opções a), b)… — importada como Ensaio. Confirme o tipo.")
            q._item = g["label"]
            perguntas.append(q)
            continue
        opcoes = [_marcada(o) for o in g["opts"]]
        n_certas = sum(1 for _, c in opcoes if c)
        stem = "\n".join(g["stem"]).strip()
        partes = [instr] + (comum if len(grupos) == 1 else []) + [stem]
        q = _nova("multichoice_multi" if n_certas > 1 else "multichoice_single",
                  "\n".join(p for p in partes if p and p.strip()), ctx)
        q.options = [ChoiceOption(new_id("o"), t, c) for t, c in opcoes]
        if n_certas == 0:
            q.import_notes.append("Nenhuma opção marcada com * — indique a resposta correta.")
        q._item = g["label"]
        perguntas.append(q)
    if comum and len(grupos) > 1:
        perguntas.insert(0, _nova("description", "\n".join(comum), ctx))
    return perguntas


def _verdadeiro_falso(instr: str, linhas: List[str], ctx: dict) -> List[Question]:
    def e_afirmacao(l):
        return bool(ITEM_LABEL.match(l) or TF_MARK.search(l) or EMPTY_BOX.search(l) or _marcada(l)[1])

    # texto de leitura antes da 1.ª afirmação (sem rótulo nem "( )") -> fica no enunciado
    texto = []
    if any(e_afirmacao(l) for l in linhas):
        while linhas and not e_afirmacao(linhas[0]):
            texto.append(linhas.pop(0))
    enunciado = "\n".join(p for p in [instr] + texto if p) or "Classifique as afirmações como verdadeiras ou falsas."
    q = _nova("truefalse", enunciado, ctx)
    q.tf_require_correction = "corrij" in instr.lower() or "correct" in instr.lower()
    sem_marca = 0
    rotulos = []
    for l in linhas:
        m_item = ITEM_LABEL.match(l)
        txt = m_item.group(2) if m_item else l
        m = TF_MARK.search(txt)
        if m:
            valor, marcada = m.group(1).upper() in ("V", "T"), True
            txt = TF_MARK.sub("", txt)
        else:
            txt = EMPTY_BOX.sub("", txt)
            txt, marcada = _marcada(txt)
            valor = True
        sem_marca += 0 if marcada else 1
        if txt.strip():
            q.options.append(ChoiceOption(new_id("o"), txt.strip(), valor))
            rotulos.append(m_item.group(1).lower() if m_item else "")
    if sem_marca:
        q.import_notes.append(f"{sem_marca} afirmação(ões) sem V/F indicado — confirme as respostas.")
    q._sem_marca = sem_marca
    q._rotulos = rotulos
    return [q]


def _associacao(instr: str, linhas: List[str], tab: dict, ctx: dict) -> Question:
    q = _nova("matching", "\n".join([instr] + linhas) or "Faça corresponder os elementos das duas colunas.", ctx)
    esq, dir_ = tab["esq"], tab["dir"]
    esq_rotulados = all(re.match(r"^[A-Z]$", r) for r, _ in esq)
    # sem chave: correspondência linha a linha (confirmar)
    for i, (_, t) in enumerate(esq):
        q.pairs.append(MatchPair(new_id("p"), t, dir_[i][1] if i < len(dir_) else ""))
    q.distractors_right = [t for _, t in dir_[len(esq):]]
    if len(dir_) != len(esq) or esq_rotulados:
        q.import_notes.append("Pares definidos pela ordem das linhas — confirme as correspondências.")
    q._tab = tab
    return q


LISTA_LETRA = re.compile(r"^\s*\(?([a-hA-H])[\)\.]\s+(.*)$")
LISTA_NUMERO = re.compile(r"^\s*(?:[^\W\d]{2,20}\s+)?(\d{1,2})\s*[:\.\)]\s*(.*)$")


def _associacao_em_lista(linhas: List[str]) -> Optional[dict]:
    """Associação sem tabela: uma lista com letras (A) B) C)) e outra com números
    ("1.", "1:", "Excerto 1:"). Os itens numerados são o lado esquerdo; as letras, as respostas."""
    esq, dir_ = [], []
    for l in linhas:
        m_l, m_n = LISTA_LETRA.match(l), LISTA_NUMERO.match(l)
        if m_l:
            dir_.append((m_l.group(1).upper(), m_l.group(2).strip()))
        elif m_n and m_n.group(2).strip():
            esq.append((m_n.group(1), m_n.group(2).strip()))
        elif not l.rstrip().endswith(":"):       # só se aceitam cabeçalhos como "Títulos:"
            return None
    if len(esq) >= 2 and len(dir_) >= 2:
        return {"esq": esq, "dir": dir_}
    return None


def _opcoes_na_linha(l: str) -> Optional[Tuple[str, List[str]]]:
    """'1. Eu _______ em Braga.   a) moro *   b) moras' -> ('1. Eu _______ em Braga.', ['moro *', 'moras']).
    Só conta quando há pelo menos duas alíneas a), b)… pela ordem dentro da mesma linha."""
    marcas = list(re.finditer(r"(?:(?<=\s)|^)\(?([a-hA-H])\)\s", l))
    seq = []
    for m in marcas:
        if ord(m.group(1).lower()) - 97 == len(seq):
            seq.append(m)
    if len(seq) < 2:
        return None
    cortes = [m.start() for m in seq] + [len(l)]
    opcoes = [re.sub(r"^\(?[a-hA-H]\)\s*", "", l[a:b]).strip() for a, b in zip(cortes, cortes[1:])]
    return l[:cortes[0]].strip(), opcoes


def _escolha_em_linha(instr: str, linhas: List[str], ctx: dict) -> List[Question]:
    """Alíneas na mesma linha, depois da pergunta (template) ou numa linha só por baixo dela:
       '1. Eu ___ em Braga. a) moro * b) moras'   ou   'a) ___ menos tempo. (usar)' + 'a) Usa  b) Usas'."""
    grupos, stem = [], []
    for l in linhas:
        r = _opcoes_na_linha(l)
        if r is None:
            stem.append(l)
            continue
        antes, opcoes = r
        if antes:
            stem.append(antes)
        grupos.append({"stem": stem, "opts": opcoes})
        stem = []
    comum = []
    if grupos and len(grupos[0]["stem"]) > 1:          # texto antes da 1.ª pergunta
        comum, grupos[0]["stem"] = grupos[0]["stem"][:-1], grupos[0]["stem"][-1:]
    perguntas = []
    for g in grupos:
        m = ITEM_LABEL.match(g["stem"][0]) if g["stem"] else None
        enunciado = "\n".join(([m.group(2)] + g["stem"][1:]) if m else g["stem"]).strip()
        opcoes = [_marcada(o) for o in g["opts"]]
        n_certas = sum(1 for _, c in opcoes if c)
        partes = [instr] + (comum if len(grupos) == 1 else []) + [enunciado]
        q = _nova("multichoice_multi" if n_certas > 1 else "multichoice_single",
                  "\n".join(p for p in partes if p and p.strip()), ctx)
        q.options = [ChoiceOption(new_id("o"), t, c) for t, c in opcoes]
        if n_certas == 0:
            q.import_notes.append("Nenhuma opção marcada com * — indique a resposta correta.")
        q._item = m.group(1).lower() if m else ""
        perguntas.append(q)
    if stem:                                            # texto depois da última pergunta
        q = _nova("description", "\n".join(stem), ctx)
        q.import_notes.append("Texto depois das perguntas — importado como Texto de Apoio. Confirme.")
        perguntas.append(q)
    if comum and len(grupos) > 1:
        perguntas.insert(0, _nova("description", "\n".join(comum), ctx))
    return perguntas


def classificar_bloco(instr: str, linhas: List[str], tabelas: list, ctx: dict) -> List[Question]:
    """Decide o tipo de um bloco e devolve as perguntas correspondentes."""
    linhas = [l.strip() for l in linhas if l.strip()]
    sugestao = tipo_por_instrucao(instr) if instr else None
    tem_parenteses = any(_linha_de_opcoes(l) for l in linhas)
    # alíneas com lacuna ("a) comunicar → ____") são itens a preencher, não opções
    tem_opcoes = (sum(1 for l in linhas if OPTION_LINE.match(l) and not GAP_WORD.search(l)) >= 2
                  and sugestao not in ("essay", "truefalse"))
    tem_lacunas = any(GAP_WORD.search(l) for l in linhas) or bool(GAP_WORD.search(instr or ""))

    if tabelas and sugestao in (None, "matching"):
        tab = _tabela_associacao(tabelas[0])
        if tab and tab["dir"]:
            return [_associacao(instr, linhas, tab, ctx)]
    if not tabelas and sugestao == "matching":
        tab = _associacao_em_lista(linhas)
        if tab:
            q = _associacao(instr, [], tab, ctx)
            if "Pares definidos pela ordem das linhas — confirme as correspondências." not in q.import_notes:
                q.import_notes.append("Pares definidos pela ordem das linhas — confirme as correspondências.")
            return [q]

    # tabelas que não são de associação passam a texto
    for t in tabelas:
        for row in t.rows:
            linha = " | ".join(c.text.strip() for c in _celulas(row) if c.text.strip())
            if linha:
                linhas.append(linha)

    if tem_parenteses and sugestao != "truefalse":
        return _escolha_parenteses(instr, linhas, ctx)
    if sugestao == "truefalse":
        return _verdadeiro_falso(instr, linhas, ctx)
    if sugestao != "essay" and any(_opcoes_na_linha(l) for l in linhas):
        return _escolha_em_linha(instr, linhas, ctx)
    if tem_opcoes:
        return _escolha_multipla(instr, linhas, ctx)
    if tem_lacunas:
        texto = "\n".join([instr] + linhas).strip()
        n = len(GAP_WORD.findall(texto))
        q = _nova("cloze", GAP_WORD.sub("[ ]", texto), ctx)
        q.blanks = [Blank(new_id("b"), f"L{i+1}", [""], []) for i in range(n)]
        q.import_notes.append(f"{n} lacuna(s) sem resposta — preencha as respostas corretas no editor.")
        return [q]
    if sugestao == "essay" or (sugestao and linhas):
        q = _nova("essay", "\n".join([instr] + linhas), ctx)
        if sugestao != "essay":
            q.import_notes.append("A instrução sugere outro tipo, mas não foram encontradas opções/lacunas — importada como Ensaio.")
        return [q]
    if instr and not linhas:
        q = _nova("essay", instr, ctx)
        q.import_notes.append("Instrução sem conteúdo associado — importada como Ensaio. Confirme.")
        return [q]
    q = _nova("description", "\n".join(linhas), ctx)
    q.import_notes.append("Texto sem instrução reconhecida — importado como Texto de Apoio. Confirme.")
    return [q]


# ------------------------------------------------------------------
# Chave de respostas
# ------------------------------------------------------------------
def _ler_chave(tabelas: list) -> Dict[Tuple[str, int], str]:
    """Tabela Secção × I, II, III… -> {(secção normalizada, n.º do exercício): texto}"""
    chave = {}
    for t in tabelas:
        colunas, sem_seccao = None, False
        for row in t.rows:
            cells = [c.text.strip() for c in _celulas(row)]
            if len(cells) < 2:
                continue
            romanos = [ROMANOS.get(c.strip().upper().rstrip(".")) for c in cells]
            if all(romanos):                 # cabeçalho I | II | III… sem coluna de secção
                colunas, sem_seccao = romanos, True
                continue
            if all(romanos[1:]):
                colunas, sem_seccao = romanos[1:], False
                continue
            if colunas is None:
                colunas = list(range(1, len(cells)))
            secao, respostas = ("", cells) if sem_seccao else (_norm(cells[0]), cells[1:])
            for n, txt in zip(colunas, respostas):
                if txt.strip():
                    chave[(secao, n)] = txt.strip()
    return chave


def _linhas_chave(txt: str) -> List[Tuple[str, str]]:
    """Divide o texto da chave em (rótulo, resposta)."""
    out = []
    for l in [l.strip() for l in txt.split("\n") if l.strip()]:
        m = re.match(r"^\(?([a-zA-Z]|\d{1,2})[\)\.]\s*(.*)$", l)
        out.append((m.group(1).lower(), m.group(2).strip()) if m else ("", l))
    return out


def _corresponde(resposta: str, opcoes: List[ChoiceOption]) -> Optional[ChoiceOption]:
    r = _norm(resposta)
    for o in opcoes:
        if _norm(o.text) == r:
            return o
    candidatos = [o for o in opcoes if _norm(o.text) and (_norm(o.text) in r or r in _norm(o.text))]
    return max(candidatos, key=lambda o: len(o.text)) if len(candidatos) >= 1 else None


def _aplicar_chave(qs: List[Question], txt: str) -> bool:
    """Aplica a resposta da chave às questões de um exercício. Devolve True se aplicou."""
    if not qs:
        return False
    tipo = qs[0].moodle_type

    if tipo.startswith("multichoice"):
        # "1-b", "2 – a/ d" (várias corretas separadas por "/")
        num_letra = re.findall(r"(?<![\w])(\d{1,2})\s*[-–—]\s*(\(?[a-hA-H]\)?(?![\w])(?:\s*/\s*\(?[a-hA-H]\)?(?![\w]))*)",
                               txt)
        if num_letra:
            mapa = {int(n): re.findall(r"[a-h]", ls.lower()) for n, ls in num_letra}
            ok = 0
            for i, q in enumerate(qs):
                item = getattr(q, "_item", "")
                n = int(item) if item.isdigit() else i + 1
                ks = [ord(l) - 97 for l in mapa.get(n, [])]
                if ks and all(0 <= k < len(q.options) for k in ks):
                    for j, x in enumerate(q.options):
                        x.is_correct = j in ks
                    tipo_q = "multichoice_multi" if len(ks) > 1 else "multichoice_single"
                    q.moodle_type, q.ui_type = tipo_q, UI_LABEL[tipo_q]
                    q.import_notes = [x for x in q.import_notes if "correta" not in x.lower()]
                    ok += 1
                else:
                    q.import_notes.append(f"A chave não indica a resposta do item {n}.")
            return ok > 0
        itens = _linhas_chave(txt)
        if len(itens) == 1 and len(qs) > 1:
            itens = [("", p.strip()) for p in re.split(r"[;,]", itens[0][1]) if p.strip()]
        por_rotulo = {r: a for r, a in itens if r}
        pela_ordem = len(itens) == len(qs) or len(por_rotulo) < len(itens)
        ok = 0
        for i, q in enumerate(qs):
            item = getattr(q, "_item", "")
            if pela_ordem:
                rot, resp = itens[i] if i < len(itens) else ("", None)
            else:
                rot, resp = item, por_rotulo.get(item)
            if resp is None:
                continue
            so_letra = re.fullmatch(r"\(?([a-hA-H])\)?\.?", resp.strip())
            if so_letra:                   # chave só com a letra: "A", "b)"
                k = ord(so_letra.group(1).lower()) - 97
                o = q.options[k] if 0 <= k < len(q.options) else None
            else:
                o = _corresponde(resp, q.options)
            if o is None and pela_ordem and len(rot) == 1 and rot.isalpha():
                k = ord(rot) - 97          # "b) pude" -> 2.ª opção
                o = q.options[k] if 0 <= k < len(q.options) else None
            if o:
                for x in q.options:
                    x.is_correct = (x is o)
                q.moodle_type, q.ui_type = "multichoice_single", UI_LABEL["multichoice_single"]
                q.import_notes = [n for n in q.import_notes if "correta" not in n.lower()]
                ok += 1
            else:
                q.import_notes.append(f"A chave indica «{resp}», que não corresponde a nenhuma opção.")
        return ok > 0

    q = qs[0]
    if tipo == "cloze":
        linhas = []
        for l in [l.strip() for l in txt.split("\n") if l.strip()]:
            # "2.Ele senta-se no jardim. 3.Eu divirto-me na festa." -> duas respostas (só com numeração seguida)
            m = re.match(r"^(\d{1,2})\s*[\.\)]", l)
            while m:
                prox = re.search(r"\s(" + str(int(m.group(1)) + 1) + r")\s*[\.\)]\s*\S", l)
                if not prox:
                    break
                linhas.append(l[:prox.start()].strip())
                l = l[prox.start():].strip()
                m = re.match(r"^(\d{1,2})\s*[\.\)]", l)
            linhas.append(l)
        if len(linhas) > 1:
            respostas = linhas
        else:
            respostas = [a.strip() for a in re.split(r"[,;]", txt) if a.strip()]
        # rótulo "1.", "a)", "1 –" no início da resposta (o traço só depois de número: "ex-namorado" fica)
        prefixo = re.compile(r"^\(?(?:[a-z0-9]{1,2}[\.\)]|\d{1,2}\s*[\-–—])\s*(?=\S)")
        respostas = [prefixo.sub("", a).strip() for a in respostas]
        notas = [m.group(0).strip() for a in respostas for m in [re.search(r"\s*\([^)]*\)\s*$", a)] if m]
        respostas = [re.sub(r"\s*\([^)]*\)\s*$", "", a).strip() or a for a in respostas]
        # "sugestão: perto da" -> resposta "perto da", com aviso (o docente pode aceitar outras)
        sugestao = re.compile(r"^(sugest[ãa]o|resposta poss[íi]vel|por exemplo|exemplo|ex\.)\s*:\s*", re.I)
        sugeridas = [sugestao.sub("", a).strip() for a in respostas if sugestao.match(a)]
        respostas = [sugestao.sub("", a).strip() or a for a in respostas]
        # palavra que já está no texto antes da lacuna ("Já [ ]" + chave "já provaste")
        antes = [re.findall(r"[^\W\d_][\w'-]*", p)[-1:] for p in q.prompt.split("[ ]")[:-1]]
        repetidas = []
        for i, (b, a) in enumerate(zip(q.blanks, respostas)):
            b.answers = [v.strip() for v in a.split("/") if v.strip()] or [a]
            w = _norm(antes[i][0]) if i < len(antes) and antes[i] else ""
            if w and _norm(b.answers[0]).startswith(w + " "):
                resto = b.answers[0].split(None, 1)[1].strip()
                b.answers = [resto] + b.answers
                repetidas.append(f"«{a}» (L{i+1})")
            # frase completa com ponto final: aceita-se também sem o ponto
            for v in list(b.answers):
                if v.endswith(".") and len(v.split()) > 1 and v[:-1].strip() not in b.answers:
                    b.answers.append(v[:-1].strip())
        q.import_notes = [n for n in q.import_notes if "lacuna" not in n.lower()]
        if notas:
            q.import_notes.append("A chave tem observações do docente: " + " ".join(notas))
        if sugeridas:
            q.import_notes.append("A chave indica como sugestão: " + ", ".join(f"«{s}»" for s in sugeridas)
                                  + " — confirme se aceita outras respostas.")
        if repetidas:
            q.import_notes.append("A chave repete a palavra que antecede a lacuna em " + ", ".join(repetidas)
                                  + " — aceita-se a resposta com e sem essa palavra. Confirme.")
        if len(respostas) != len(q.blanks):
            q.import_notes.append(f"A chave tem {len(respostas)} resposta(s) para {len(q.blanks)} lacuna(s) — confirme.")
        return True

    if tipo == "matching" and hasattr(q, "_tab"):
        esq = {r: t for r, t in q._tab["esq"]}
        dir_ = {r: t for r, t in q._tab["dir"]}
        mapa = [(a.upper(), b.upper()) for a, b in
                re.findall(r"\b([A-Za-z]|\d{1,2})\s*\)?\s*[–\-—:→>]+\s*\(?([A-Za-z]|\d{1,2})\b", txt)]
        mapa = [(a, b) for a, b in mapa if a in esq and b in dir_]
        if not mapa:
            return False
        usados = set()
        q.pairs = []
        for a, b in mapa:
            if b not in usados:
                q.pairs.append(MatchPair(new_id("p"), esq[a], dir_[b]))
                usados.add(b)
        q.distractors_right = [t for r, t in q._tab["dir"] if r not in usados]
        if len(q.pairs) < len(esq):
            q.import_notes.append(f"A chave só define {len(q.pairs)} de {len(esq)} pares — confirme.")
        q.import_notes = [n for n in q.import_notes if "pares" not in n.lower()]
        return True

    if tipo == "truefalse":
        # uma afirmação por linha ("a) F: correção") ou várias na mesma linha ("1 – F, 2 – V")
        pedacos = []
        for l in [l.strip() for l in txt.split("\n") if l.strip()]:
            pedacos += [p.strip() for p in
                        re.split(r"(?:,\s*|\s+)(?=\(?(?:[a-zA-Z]|\d{1,2})\s*[\)\.\-–—]\s*[VFvf]\b)", l) if p.strip()]
        itens = []
        for p in pedacos:
            m = re.match(r"^\(?([a-zA-Z]|\d{1,2})\s*[\)\.\-–—]\s*(.*)$", p)
            if m and re.match(r"^[VFvf]\b", m.group(2)):
                itens.append((m.group(1).lower(), m.group(2).strip()))
            else:
                itens.append(("", p))
        rotulos = getattr(q, "_rotulos", [])
        correcoes, aplicadas = [], 0
        for i, o in enumerate(q.options):
            rot = (rotulos[i] if i < len(rotulos) else "") or chr(97 + i)
            linha = next((a for r, a in itens if r == rot), itens[i][1] if i < len(itens) else None)
            if not linha:
                continue
            m = re.match(r"^\s*([VFvf])\b\s*:?\s*(.*)$", linha)
            if m:
                o.is_correct = m.group(1).upper() == "V"
                aplicadas += 1
                if m.group(2).strip():
                    correcoes.append(f"{rot}) {m.group(2).strip()}")
        if not aplicadas:
            return False
        q.import_notes = [n for n in q.import_notes if "v/f" not in n.lower()]
        if aplicadas < len(q.options):
            q.import_notes.append(f"A chave só indica V/F para {aplicadas} de {len(q.options)} afirmações — confirme.")
        if correcoes:
            q.rubric = "Correções esperadas:\n" + "\n".join(correcoes)
        return True

    if tipo == "essay":
        q.rubric = "Chave de respostas:\n" + txt.strip()
        return True
    return False


# ------------------------------------------------------------------
# Função principal
# ------------------------------------------------------------------
def importar_docx(fonte, level: str = "A2", competence: str = "") -> Tuple[List[Question], dict]:
    import docx
    doc = docx.Document(fonte)
    perguntas: List[Question] = []
    relatorio = {"ignorado": [], "avisos": 0, "chave": 0, "nivel_doc": None}
    ctx = {"section": "", "level": level, "competence": competence}
    bloco = {"instr": "", "linhas": [], "tabelas": []}
    exercicios = []           # [(secção, n.º, [questões])]
    contador: Dict[str, int] = {}
    em_chave, tabelas_chave = False, []

    def fechar():
        if bloco["instr"] or bloco["linhas"] or bloco["tabelas"]:
            novas = classificar_bloco(bloco["instr"], bloco["linhas"], bloco["tabelas"], dict(ctx))
            secao = ctx["section"] or "Exercício"
            if all(q.moodle_type == "description" for q in novas):
                # só texto de apoio (ex.: "Leia o texto seguinte:"): não conta como exercício I, II…
                for q in novas:
                    q.title = f"{secao} (texto de apoio)"
                    perguntas.append(q)
                bloco.update(instr="", linhas=[], tabelas=[])
                return
            n_ex = contador[secao] = contador.get(secao, 0) + 1
            for q in novas:
                item = getattr(q, "_item", "")
                q.title = f"{secao} {_romano(n_ex)}" + (f" {item})" if item and len(novas) > 1 else "")
                perguntas.append(q)
            exercicios.append((secao, n_ex, [q for q in novas if q.moodle_type != "description"]))
        bloco.update(instr="", linhas=[], tabelas=[])

    for kind, obj in _iter_block_items(doc):
        if em_chave:
            if kind == "table":
                tabelas_chave.append(obj)
            continue
        if kind == "paragraph":
            txt = _texto(obj)
            if not txt:
                continue
            low = txt.lower()
            if "chave de respostas" in low or "chave das respostas" in low or "answer key" in low or low == "soluções":
                fechar()
                em_chave = True
                continue
            if IDENTIFICACAO.match(txt) and len(txt) < 120:
                fechar()                     # o cabeçalho acabou: o que vem antes não é secção
                ctx["section"], ctx["competence"] = "", competence
                relatorio["ignorado"].append(f"Linha de identificação: «{txt[:60]}»")
                continue
            if CABECALHO.match(txt):
                relatorio["ignorado"].append(f"Linha de identificação: «{txt[:60]}»")
                continue
            if _e_titulo_seccao(obj, txt):
                fechar()
                m = NIVEL_TITULO.search(txt)
                if m and m.group(1).upper() in NIVEIS:
                    ctx["level"] = relatorio["nivel_doc"] = m.group(1).upper()
                    continue
                ctx["section"] = txt
                # "Compreensão da Escrita" = "Compreensão Escrita"
                comp = COMPETENCIA_POR_SECCAO.get(re.sub(r"\b(da|do|de)\b\s*", "", _norm(txt)).strip())
                ctx["competence"] = competence or comp or ""
                continue
            if _e_instrucao(obj, txt):
                fechar()
                bloco["instr"] = re.sub(r"^\s*[IVX]{1,4}\s*[\.\)]\s*", "", txt)
                continue
            bloco["linhas"].extend(l.strip() for l in txt.split("\n") if l.strip())
        else:
            if _tabela_e_instrucao(obj):
                relatorio["ignorado"].append("Tabela de instruções do template.")
                continue
            bloco["tabelas"].append(obj)
    fechar()

    # Respostas da chave
    if tabelas_chave:
        chave = _ler_chave(tabelas_chave)
        def resposta(secao, n):         # chave sem coluna de secção fica com secção ""
            return chave.get((_norm(secao), n)) or chave.get(("", n))
        for secao, n_ex, qs in exercicios:
            txt = resposta(secao, n_ex)
            if txt and _aplicar_chave(qs, txt):
                relatorio["chave"] += 1
        def resolvida(q):              # já tem resposta na própria ficha (*, (x), (V)/(F)) ou é Ensaio
            if q.moodle_type.startswith("multichoice"):
                return any(o.is_correct for o in q.options)
            if q.moodle_type == "truefalse":
                return not getattr(q, "_sem_marca", 0)
            return q.moodle_type in ("essay", "description")
        sem = [f"{s} {_romano(n)}" for s, n, qs in exercicios
               if qs and not resposta(s, n) and not all(resolvida(q) for q in qs)]
        if sem:
            relatorio["ignorado"].append("Sem resposta na chave: " + ", ".join(sem))
    elif em_chave:
        relatorio["ignorado"].append("Secção 'Chave de respostas' sem tabela — respostas não lidas.")

    for q in perguntas:            # limpar atributos temporários
        for a in ("_item", "_tab", "_sem_marca", "_rotulos"):
            if hasattr(q, a):
                delattr(q, a)
    relatorio["avisos"] = sum(1 for q in perguntas if q.import_notes)
    return perguntas, relatorio
