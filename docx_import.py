# docx_import.py
# Importador de fichas Word (.docx) segundo o Template BabeliUM:
#  - Títulos de secção: parágrafo inteiro a negrito ("Gatilho do Negrito")
#  - Lacunas: traços "_______"
#  - Resposta correta (escolha múltipla): asterisco * junto da opção (também ✓ ✔ ☑)
#  - Associação: tabela de 2 colunas (coluna A ↔ coluna B, na mesma linha)
#  - Verdadeiro/Falso: (V) ou (F) no fim de cada afirmação
# O tipo de pergunta é decidido pela estrutura do bloco (opções, lacunas, tabela)
# e, quando a estrutura não chega, pela frase de instrução.
# Nada é descartado em silêncio: tudo o que não é reconhecido aparece no relatório.
import re
from typing import List, Optional, Tuple

from models import Question, QuestionMeta, Blank, ChoiceOption, MatchPair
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
    ("truefalse", ["verdadeiro ou falso", "verdadeiras ou falsas", "verdadeira ou falsa", "(v) ou (f)",
                   "v ou f", "true or false", "(t) or (f)"]),
    ("matching", ["faça corresponder", "faz corresponder", "associe", "relacione", "ligue", "estabeleça a correspondência",
                  "match ", "match the", "complete as frases da coluna"]),
    ("multichoice", ["selecione", "seleccione", "escolha a opção", "escolha a alternativa", "escolha a resposta",
                     "assinale", "indique a opção", "choose the", "select the", "circle the", "tick the"]),
    ("cloze", ["complete", "preencha", "conjugue", "fill in", "fill the", "complete the"]),
    ("essay", ["identifique e corrija", "identifique os erros", "corrija", "escreva", "redija", "responda",
               "descreva", "comente", "justifique", "reescreva", "transforme", "write", "describe", "answer the",
               "rewrite"]),
]

GAP_WORD = re.compile(r"_{3,}")
OPTION_LINE = re.compile(r"^\s*\(?([a-hA-H])[\)\.]\s+(.*)$")
NUMBERED = re.compile(r"^\s*(\d{1,2})\s*[\.\)]\s+(.*)$")
# Linhas de identificação do aluno (ex.: "Nome: ______  Data: ____") não são perguntas
CABECALHO = re.compile(r"^\s*((nome|data|turma|n\.?º|número|curso|docente|professor\(a\)?|name|date|class|teacher)\s*:\s*_*\s*)+$", re.I)
TF_MARK = re.compile(r"\s*[\(\[]\s*([VFTvft])\s*[\)\]]\s*$")
MARCADORES_CORRETA = ("*", "✓", "✔", "☑")
MARCADORES_INSTRUCAO_TABELA = ["instrução:", "apague este bloco", "[[", "⚙", "[exemplo", "[template",
                               "guia rápido", "🚀", "🔵", "🟡", "🟢", "📝"]


def tipo_por_instrucao(texto: str) -> Optional[str]:
    t = " " + texto.lower() + " "
    for tipo, chaves in INSTRUCOES:
        if any(k in t for k in chaves):
            return tipo
    return None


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


def _e_titulo_seccao(paragraph, txt: str) -> bool:
    runs = [r for r in paragraph.runs if r.text.strip()]
    if not runs or not all(r.bold for r in runs):
        return False
    if len(txt) > 60 or txt.endswith(":"):
        return False
    if NUMBERED.match(txt) or OPTION_LINE.match(txt) or GAP_WORD.search(txt):
        return False
    if re.match(r'^[IVX]+\.', txt.strip()):
        return False
    return tipo_por_instrucao(txt) is None


def _tabela_e_instrucao(table) -> bool:
    texto = " ".join(c.text.strip().lower() for row in table.rows for c in row.cells)
    return any(m in texto for m in MARCADORES_INSTRUCAO_TABELA)


def _limpa_prefixo(s: str) -> str:
    return re.sub(r'^\s*\(?[A-Za-z0-9]{1,2}[\.\)]\s*', '', s).strip()


def _tabela_para_pares(table) -> Tuple[List[Tuple[str, str]], List[str]]:
    """Devolve (pares, distratores da coluna B)."""
    pares, extra_direita = [], []
    linhas = []
    for row in table.rows:
        cells = []
        for c in row.cells:            # células unidas aparecem repetidas
            if not cells or c._tc is not cells[-1]._tc:
                cells.append(c)
        linhas.append([c.text.strip() for c in cells])
    if linhas and linhas[0] and any(h in linhas[0][0].lower() for h in ["coluna", "column"]):
        linhas = linhas[1:]
    for cells in linhas:
        if len(cells) < 2:
            continue
        esq = [l.strip() for l in cells[0].split("\n") if l.strip()]
        dir_ = [l.strip() for l in cells[1].split("\n") if l.strip()]
        if len(esq) > 1 or len(dir_) > 1:      # coluna inteira numa só célula
            for j, e in enumerate(esq):
                pares.append((_limpa_prefixo(e), _limpa_prefixo(dir_[j]) if j < len(dir_) else ""))
            extra_direita += [_limpa_prefixo(d) for d in dir_[len(esq):]]
        elif esq:
            pares.append((_limpa_prefixo(esq[0]), _limpa_prefixo(dir_[0]) if dir_ else ""))
        elif dir_:
            extra_direita.append(_limpa_prefixo(dir_[0]))
    return pares, extra_direita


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


def _escolha_multipla(instr: str, linhas: List[str], ctx: dict) -> List[Question]:
    """Divide em subperguntas numeradas; cada uma com as suas opções a), b), c)..."""
    grupos, atual = [], None
    for l in linhas:
        m_num, m_opt = NUMBERED.match(l), OPTION_LINE.match(l)
        if m_num and not m_opt:
            atual = {"stem": [m_num.group(2)], "opts": []}
            grupos.append(atual)
        elif m_opt:
            if atual is None:
                atual = {"stem": [], "opts": []}
                grupos.append(atual)
            atual["opts"].append(m_opt.group(2))
        else:
            if atual is None or atual["opts"]:
                atual = {"stem": [l], "opts": []}
                grupos.append(atual)
            else:
                atual["stem"].append(l)
    # texto sem opções antes da 1.ª pergunta passa para o enunciado comum
    comum = []
    while grupos and not grupos[0]["opts"]:
        comum += grupos.pop(0)["stem"]

    perguntas = []
    for g in grupos:
        if not g["opts"]:
            # pergunta numerada sem opções: não se perde, fica como texto
            q = _nova("essay", "\n".join(g["stem"]), ctx)
            q.import_notes.append("Pergunta sem opções a), b)… — importada como Ensaio. Confirme o tipo.")
            perguntas.append(q)
            continue
        opcoes = [_marcada(o) for o in g["opts"]]
        n_certas = sum(1 for _, c in opcoes if c)
        tipo = "multichoice_multi" if n_certas > 1 else "multichoice_single"
        stem = "\n".join(g["stem"]).strip()
        # cada pergunta leva a instrução (no Moodle as perguntas podem ser baralhadas)
        partes = [instr] + (comum if len(grupos) == 1 else []) + [stem]
        prompt = "\n".join(p for p in partes if p and p.strip())
        q = _nova(tipo, prompt, ctx)
        q.options = [ChoiceOption(new_id("o"), t, c) for t, c in opcoes]
        if n_certas == 0:
            q.import_notes.append("Nenhuma opção marcada com * — indique a resposta correta.")
        perguntas.append(q)
    if comum and len(grupos) > 1:
        # texto comum (ex.: excerto de leitura) fica como texto de apoio antes das perguntas
        perguntas.insert(0, _nova("description", "\n".join(comum), ctx))
    return perguntas


def _verdadeiro_falso(instr: str, linhas: List[str], ctx: dict) -> List[Question]:
    q = _nova("truefalse", instr or "Classifique as afirmações como verdadeiras ou falsas.", ctx)
    sem_marca = 0
    for l in linhas:
        txt = NUMBERED.sub(lambda m: m.group(2), l).strip()
        m = TF_MARK.search(txt)
        if m:
            valor = m.group(1).upper() in ("V", "T")
            txt = TF_MARK.sub("", txt).strip()
        else:
            txt, marcada = _marcada(txt)
            valor, sem_marca = True, sem_marca + (0 if marcada else 1)
        if txt:
            q.options.append(ChoiceOption(new_id("o"), txt, valor))
    if sem_marca:
        q.import_notes.append(f"{sem_marca} afirmação(ões) sem (V)/(F) — ficaram como Verdadeiras. Confirme.")
    return [q]


def classificar_bloco(instr: str, linhas: List[str], tabelas: list, ctx: dict) -> List[Question]:
    """Decide o tipo de um bloco e devolve as perguntas correspondentes."""
    linhas = [l for l in linhas if l.strip()]
    sugestao = tipo_por_instrucao(instr) if instr else None
    tem_opcoes = sum(1 for l in linhas if OPTION_LINE.match(l)) >= 2
    tem_lacunas = any(GAP_WORD.search(l) for l in linhas) or bool(GAP_WORD.search(instr or ""))
    pares, distratores = [], []
    for t in tabelas:
        p, d = _tabela_para_pares(t)
        pares += p
        distratores += d

    if pares and (sugestao in (None, "matching") or not linhas):
        q = _nova("matching", "\n".join([instr] + linhas) or "Faça corresponder os elementos das duas colunas.", ctx)
        q.pairs = [MatchPair(new_id("p"), a, b) for a, b in pares]
        q.distractors_right = distratores
        if any(not b for _, b in pares):
            q.import_notes.append("Há pares sem correspondência na coluna B.")
        return [q]

    # tabelas que não são de associação passam a texto
    for t in tabelas:
        for row in t.rows:
            linha = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
            if linha:
                linhas.append(linha)

    if tem_opcoes:
        return _escolha_multipla(instr, linhas, ctx)
    if sugestao == "truefalse":
        return _verdadeiro_falso(instr, linhas, ctx)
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
    # Só texto, sem instrução: texto de apoio (ex.: excerto para leitura)
    q = _nova("description", "\n".join(linhas), ctx)
    q.import_notes.append("Texto sem instrução reconhecida — importado como Texto de Apoio. Confirme.")
    return [q]


# ------------------------------------------------------------------
# Função principal
# ------------------------------------------------------------------
def importar_docx(fonte, level: str = "A2", competence: str = "") -> Tuple[List[Question], dict]:
    import docx
    doc = docx.Document(fonte)
    perguntas: List[Question] = []
    relatorio = {"ignorado": [], "avisos": 0}
    ctx = {"section": "", "level": level, "competence": competence}
    bloco = {"instr": "", "linhas": [], "tabelas": []}

    def fechar():
        if bloco["instr"] or bloco["linhas"] or bloco["tabelas"]:
            novas = classificar_bloco(bloco["instr"], bloco["linhas"], bloco["tabelas"], dict(ctx))
            secao = ctx["section"] or "Q"
            for q in novas:
                n = sum(1 for p in perguntas if p.section == q.section) + 1
                q.title = f"{secao} {n}"
                perguntas.append(q)
        bloco.update(instr="", linhas=[], tabelas=[])

    for kind, obj in _iter_block_items(doc):
        if kind == "paragraph":
            txt = _texto(obj)
            if not txt:
                continue
            if "chave de respostas" in txt.lower() or "answer key" in txt.lower():
                fechar()
                relatorio["ignorado"].append("Secção 'Chave de respostas' (e tudo o que vem depois).")
                break
            if CABECALHO.match(txt):
                relatorio["ignorado"].append(f"Linha de identificação: «{txt[:60]}»")
                continue
            if _e_titulo_seccao(obj, txt):
                fechar()
                ctx["section"] = txt
                continue
            # uma instrução nova (frase reconhecida, sem opções/lacunas) abre um novo bloco
            if (tipo_por_instrucao(txt) and not OPTION_LINE.match(txt) and not NUMBERED.match(txt)
                    and not GAP_WORD.search(txt) and len(txt) < 300):
                fechar()
                bloco["instr"] = txt
                continue
            # parágrafos com quebras de linha internas: uma linha de cada vez
            bloco["linhas"].extend(l.strip() for l in txt.split("\n") if l.strip())
        else:
            if _tabela_e_instrucao(obj):
                relatorio["ignorado"].append("Tabela de instruções do template.")
                continue
            bloco["tabelas"].append(obj)
    fechar()

    relatorio["avisos"] = sum(1 for q in perguntas if q.import_notes)
    return perguntas, relatorio
