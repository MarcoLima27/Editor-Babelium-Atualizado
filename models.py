from __future__ import annotations
from dataclasses import dataclass, field, asdict, fields
from typing import List, Optional
import datetime as dt
import uuid

# Função auxiliar para gerar IDs (necessária para os valores default)
def new_id_default(prefix: str) -> str:
    return f"{prefix}_{uuid.uuid4().hex[:10]}"

# Listas usadas na categorização (Idioma / Nível QECR / Competência)
IDIOMAS = ["Português (PLE)", "Inglês", "Francês", "Alemão", "Espanhol", "Italiano",
           "Japonês", "Chinês", "Russo", "Árabe", "Outro"]
NIVEIS = ["A1", "A2", "B1", "B2", "C1", "C2"]
COMPETENCIAS = ["Gramática", "Lexicologia", "Compreensão Escrita", "Compreensão Oral",
                "Produção Escrita", "Produção Oral"]
# Penalização por cada tentativa errada (valores aceites pelo Moodle)
PENALIZACOES = {
    "Sem penalização (0%)": 0.0,
    "10%": 0.1,
    "20%": 0.2,
    "25%": 0.25,
    "33,3%": 0.3333333,
    "50%": 0.5,
    "100%": 1.0,
}

@dataclass
class ValidationIssue:
    level: str  # "ERRO" | "AVISO"
    where: str
    message: str
    qid: Optional[str] = None
    field_key: Optional[str] = None

@dataclass
class Blank:
    bid: str
    label: str  # L1, L2...
    answers: List[str] = field(default_factory=list)      # 1.ª = principal; restantes = variantes aceites
    distractors: List[str] = field(default_factory=list)  # Lista de erradas (para o Dropdown)
    case_sensitive: bool = False
    feedback: str = ""

@dataclass
class ChoiceOption:
    oid: str
    text: str
    is_correct: bool = False
    feedback: str = ""

@dataclass
class MatchPair:
    pid: str
    left: str
    right: str

@dataclass
class QuestionMeta:
    category: str = ""
    difficulty: str = "A2"      # Nível QECR
    competence: str = ""        # Competência avaliada
    points: float = 1.0
    feedback_general: str = ""

@dataclass
class Question:
    qid: str
    ui_type: str
    moodle_type: str
    title: str = ""
    section: str = "Sem secção"
    prompt: str = ""
    meta: QuestionMeta = field(default_factory=QuestionMeta)
    export: bool = True                                    # Incluir na exportação
    import_notes: List[str] = field(default_factory=list)  # Avisos deixados pelo importador

    # Cloze
    blanks: List[Blank] = field(default_factory=list)

    # Multichoice / V/F Múltiplo
    options: List[ChoiceOption] = field(default_factory=list)
    shuffle_options: bool = True

    # True/False Simples (Legado ou Único)
    truefalse_answer: Optional[bool] = None
    tf_require_correction: bool = False # Opção de pedir correção das falsas

    # Matching
    pairs: List[MatchPair] = field(default_factory=list)
    distractors_right: List[str] = field(default_factory=list)
    shuffle_pairs: bool = True

    # Shortanswer
    accepted_answers: List[str] = field(default_factory=list)
    sa_case_sensitive: bool = False

    # Essay
    rubric: str = ""
    word_limit: Optional[int] = None

@dataclass
class TA:
    ta_id: str
    course: str = "PLE A2"
    theme: str = "Tema 1"
    ta_name: str = "Ficha 1"
    language: str = "Português (PLE)"
    default_level: str = "A2"
    penalty: float = 0.3333333
    created_at: str = field(default_factory=lambda: dt.datetime.now().isoformat(timespec="seconds"))
    status: str = "RASCUNHO"  # RASCUNHO | VALIDADO | EXPORTADO | COM ERROS
    questions: List[Question] = field(default_factory=list)
    last_validation: List[ValidationIssue] = field(default_factory=list)


# ------------------------------------------------------------------
# Serialização (usada para guardar a ficha dentro do Moodle XML e
# poder retomá-la mais tarde na aplicação)
# ------------------------------------------------------------------
def _pick(cls, d: dict) -> dict:
    names = {f.name for f in fields(cls)}
    return {k: v for k, v in (d or {}).items() if k in names}

def question_to_dict(q: Question) -> dict:
    return asdict(q)

def question_from_dict(d: dict) -> Question:
    d = dict(d)
    meta = QuestionMeta(**_pick(QuestionMeta, d.pop("meta", {})))
    blanks = [Blank(**_pick(Blank, b)) for b in d.pop("blanks", [])]
    options = [ChoiceOption(**_pick(ChoiceOption, o)) for o in d.pop("options", [])]
    pairs = [MatchPair(**_pick(MatchPair, p)) for p in d.pop("pairs", [])]
    q = Question(**_pick(Question, d))
    q.meta, q.blanks, q.options, q.pairs = meta, blanks, options, pairs
    return q

def ficha_meta_to_dict(ta: TA) -> dict:
    return {"ta_name": ta.ta_name, "language": ta.language,
            "default_level": ta.default_level, "penalty": ta.penalty}
