# xml_import.py
# Retomar uma ficha a partir de um ficheiro Moodle XML.
#  - Ficheiros exportados pelo BabeliUM Editor: recuperação exata (dados guardados em comentários XML).
#  - Outros ficheiros Moodle XML: leitura dos tipos de pergunta suportados pelo editor.
import base64
import json
import re
import xml.etree.ElementTree as ET
from typing import List, Optional, Tuple

from models import (Question, QuestionMeta, Blank, ChoiceOption, MatchPair,
                    question_from_dict, IDIOMAS, NIVEIS, COMPETENCIAS)
from utils import new_id, html_to_text, cloze_unescape
from export import META_FICHA, META_QUESTAO

UI_LABEL = {
    "cloze": "Texto com lacunas (Escrever)",
    "cloze_mc": "Texto com lacunas (Menu/Seleção)",
    "multichoice_single": "Escolha múltipla (1 correta)",
    "multichoice_multi": "Escolha múltipla (várias corretas)",
    "truefalse": "Verdadeiro/Falso",
    "matching": "Associação (Matching)",
    "shortanswer": "Resposta Curta",
    "essay": "Ensaio (Texto livre)",
    "description": "Texto de Apoio (Instrução)",
}


def _decode(payload: str):
    return json.loads(base64.b64decode(payload.strip()).decode("utf-8"))


def _txt(el: Optional[ET.Element], path: str = "text") -> str:
    if el is None:
        return ""
    node = el.find(path)
    return (node.text or "") if node is not None else ""


def _frac(a: ET.Element) -> float:
    try:
        return float(a.get("fraction", "0"))
    except ValueError:
        return 0.0


def _meta_from_category(cat: str) -> QuestionMeta:
    meta = QuestionMeta()
    for part in [p.strip() for p in cat.replace("$course$", "").split("/") if p.strip()]:
        if part in NIVEIS:
            meta.difficulty = part
        elif part in COMPETENCIAS:
            meta.competence = part
    return meta


_CLOZE_RE = re.compile(r"\{(\d*):([A-Z_]+):(.*?)(?<!\\)\}", re.S)


def _parse_cloze(qtext_html: str) -> Tuple[str, List[Blank], bool]:
    blanks: List[Blank] = []
    is_menu = False

    def repl(m):
        nonlocal is_menu
        kind, body = m.group(2), m.group(3)
        items = re.split(r"(?<!\\)~", body)
        correct, wrong = [], []
        for it in items:
            it = re.sub(r"(?<!\\)#.*$", "", it)               # remove feedback
            if it.startswith("=") or it.startswith("%100%"):
                correct.append(cloze_unescape(re.sub(r"^(=|%100%)", "", it)))
            else:
                wrong.append(cloze_unescape(re.sub(r"^%-?\d+%", "", it)))
        b = Blank(new_id("b"), f"L{len(blanks)+1}", correct or [""], [])
        if kind.startswith("MULTICHOICE") or kind.startswith("MC"):
            is_menu = True
            b.distractors = [w for w in wrong if w]
        b.case_sensitive = kind.endswith("_C")
        blanks.append(b)
        return "[ ]"

    text = _CLOZE_RE.sub(repl, qtext_html)
    return html_to_text(text), blanks, is_menu


def _generic_question(qel: ET.Element, qtype: str, meta: QuestionMeta) -> Tuple[Optional[Question], Optional[str]]:
    name = _txt(qel.find("name"))
    qtext = _txt(qel.find("questiontext"))
    try:
        points = float(qel.findtext("defaultgrade") or 1)
    except ValueError:
        points = 1.0
    q = Question(qid=new_id("q"), ui_type="", moodle_type="", title=name,
                 meta=QuestionMeta(difficulty=meta.difficulty, competence=meta.competence, points=points))
    shuffle = (qel.findtext("shuffleanswers") or "true").strip().lower() in ("true", "1")

    if qtype == "multichoice":
        single = (qel.findtext("single") or "true").strip().lower() in ("true", "1")
        q.moodle_type = "multichoice_single" if single else "multichoice_multi"
        q.prompt = html_to_text(qtext)
        q.shuffle_options = shuffle
        for a in qel.findall("answer"):
            q.options.append(ChoiceOption(new_id("o"), html_to_text(_txt(a)), _frac(a) > 0))
    elif qtype == "truefalse":
        q.moodle_type = "truefalse"
        q.prompt = "Classifique a afirmação como verdadeira ou falsa."
        true_ok = any(_txt(a).strip().lower() == "true" and _frac(a) > 0 for a in qel.findall("answer"))
        q.options = [ChoiceOption(new_id("o"), html_to_text(qtext), true_ok)]
    elif qtype == "matching":
        q.moodle_type = "matching"
        q.prompt = html_to_text(qtext)
        q.shuffle_options = shuffle
        for s in qel.findall("subquestion"):
            left = html_to_text(_txt(s))
            right = html_to_text(_txt(s.find("answer")))
            if left:
                q.pairs.append(MatchPair(new_id("p"), left, right))
            elif right:
                q.distractors_right.append(right)
    elif qtype == "shortanswer":
        q.moodle_type = "shortanswer"
        q.prompt = html_to_text(qtext)
        q.sa_case_sensitive = (qel.findtext("usecase") or "0").strip() == "1"
        q.accepted_answers = [html_to_text(_txt(a)) for a in qel.findall("answer") if _frac(a) >= 100]
    elif qtype == "essay":
        q.moodle_type = "essay"
        q.prompt = html_to_text(qtext)
        q.rubric = html_to_text(_txt(qel.find("graderinfo")))
    elif qtype == "description":
        q.moodle_type = "description"
        q.prompt = html_to_text(qtext)
        q.meta.points = 0.0
    elif qtype == "cloze":
        q.prompt, q.blanks, is_menu = _parse_cloze(qtext)
        q.moodle_type = "cloze_mc" if is_menu else "cloze"
        if is_menu and any(not b.distractors for b in q.blanks):
            q.import_notes.append("Algumas lacunas de menu não têm opções erradas.")
    else:
        return None, f"Pergunta '{name}' do tipo '{qtype}' não é suportada pelo editor e foi ignorada."

    q.ui_type = UI_LABEL[q.moodle_type]
    if q.meta.points <= 0 and q.moodle_type != "description":
        q.meta.points = 1.0
    return q, None


def parse_moodle_xml(data: bytes):
    """
    Devolve (ficha_meta | None, lista de Question, lista de avisos).
    """
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True))
    try:
        root = ET.fromstring(data, parser=parser)
    except ET.ParseError as e:
        raise ValueError(f"O ficheiro não é um XML válido ({e}).")
    if root.tag != "quiz":
        raise ValueError("O ficheiro não parece ser um Moodle XML (falta o elemento <quiz>).")

    ficha_meta = None
    questions: List[Question] = []
    warnings: List[str] = []
    pending = None
    cat_meta = QuestionMeta()
    skip_next_correction = False

    for el in root:
        if el.tag is ET.Comment:
            txt = (el.text or "").strip()
            if txt.startswith(META_FICHA):
                try:
                    ficha_meta = _decode(txt[len(META_FICHA):])
                except Exception:
                    pass
            elif txt.startswith(META_QUESTAO):
                pending = txt[len(META_QUESTAO):]
            continue
        if el.tag != "question":
            continue
        qtype = el.get("type", "")
        if qtype == "category":
            cat_meta = _meta_from_category(_txt(el.find("category")))
            continue

        if pending:
            try:
                q = question_from_dict(_decode(pending))
                q.qid = new_id("q")
                for b in q.blanks: b.bid = new_id("b")
                for o in q.options: o.oid = new_id("o")
                for p in q.pairs: p.pid = new_id("p")
                questions.append(q)
                # A pergunta de correção do V/F é gerada automaticamente: não duplicar
                skip_next_correction = q.moodle_type == "truefalse" and q.tf_require_correction
                pending = None
                continue
            except Exception:
                pending = None   # dados danificados: lê como XML normal
        if skip_next_correction and qtype == "essay":
            skip_next_correction = False
            continue
        skip_next_correction = False

        q, warn = _generic_question(el, qtype, cat_meta)
        if q:
            questions.append(q)
        if warn:
            warnings.append(warn)

    if ficha_meta and ficha_meta.get("language") not in IDIOMAS:
        ficha_meta["language"] = "Outro"
    return ficha_meta, questions, warnings
