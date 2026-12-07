# validators.py
from typing import List
# Importa as classes que definimos no models.py
from models import TA, Question, ValidationIssue
from utils import count_gaps


def validate_question(q: Question, where: str) -> List[ValidationIssue]:
    """Valida uma única questão."""
    issues: List[ValidationIssue] = []
    mt = q.moodle_type

    # Enunciado (obrigatório para todos)
    if not q.prompt.strip():
        issues.append(ValidationIssue("ERRO", where, "Enunciado em falta.", qid=q.qid, field_key="prompt"))

    # Pontuação (exceto Description que vale 0)
    if mt != "description":
        if q.meta.points is None or q.meta.points <= 0:
            issues.append(ValidationIssue("ERRO", where, "Pontuação inválida (tem de ser > 0).", qid=q.qid, field_key="points"))

    # --- REGRAS ESPECÍFICAS POR TIPO ---
    if mt in ("cloze", "cloze_mc"):
        n = count_gaps(q.prompt)
        if n < 1:
            issues.append(ValidationIssue("ERRO", where, "Texto sem lacunas. Use [ ] no texto.", qid=q.qid))
        for b_idx, b in enumerate(q.blanks[:n], start=1):
            ans = [a.strip() for a in b.answers if a.strip()]
            if not ans:
                issues.append(ValidationIssue("ERRO", f"{where} > Lacuna {b_idx}", "Lacuna sem resposta correta definida.", qid=q.qid))
            if mt == "cloze_mc" and not [d for d in b.distractors if d.strip()]:
                issues.append(ValidationIssue("ERRO", f"{where} > Lacuna {b_idx}", "Lacuna de menu sem opções erradas.", qid=q.qid))
        if len(q.blanks) < n:
            issues.append(ValidationIssue("ERRO", where, "Há lacunas sem resposta configurada. Abra a questão no editor.", qid=q.qid))

    elif mt.startswith("multichoice"):
        opts_with_text = [o for o in q.options if o.text.strip()]
        if len(opts_with_text) < 2:
            issues.append(ValidationIssue("ERRO", where, "A questão precisa de pelo menos 2 opções com texto.", qid=q.qid))
        marked_correct = [o for o in q.options if o.is_correct]
        if not marked_correct:
            issues.append(ValidationIssue("ERRO", where, "Nenhuma opção marcada como correta.", qid=q.qid))
        else:
            if not [o for o in marked_correct if o.text.strip()]:
                issues.append(ValidationIssue("ERRO", where, "A opção correta não tem texto.", qid=q.qid))
            if mt == "multichoice_single" and len(marked_correct) > 1:
                issues.append(ValidationIssue("ERRO", where, "Neste tipo só pode haver 1 correta.", qid=q.qid))
            if mt == "multichoice_multi" and len(marked_correct) == len(opts_with_text):
                issues.append(ValidationIssue("AVISO", where, "Todas as opções estão marcadas como corretas.", qid=q.qid))

    elif mt == "truefalse":
        if not [o for o in q.options if o.text.strip()]:
            issues.append(ValidationIssue("ERRO", where, "Adicione pelo menos uma afirmação V/F.", qid=q.qid))

    elif mt == "matching":
        complete_pairs = [p for p in q.pairs if p.left.strip() and p.right.strip()]
        if len(complete_pairs) < 2:
            issues.append(ValidationIssue("ERRO", where, "Associação requer pelo menos 2 pares completos.", qid=q.qid))
        rights = [p.right.strip() for p in complete_pairs]
        if len(set(rights)) != len(rights):
            issues.append(ValidationIssue("AVISO", where, "Há respostas (coluna B) repetidas. Confirme se é intencional.", qid=q.qid))

    elif mt == "shortanswer":
        if not [a.strip() for a in q.accepted_answers if a.strip()]:
            issues.append(ValidationIssue("ERRO", where, "Indique pelo menos uma resposta aceite.", qid=q.qid))

    # Avisos deixados pelo importador (Word / XML)
    for note in q.import_notes:
        issues.append(ValidationIssue("AVISO", where, f"Importação: {note}", qid=q.qid))

    return issues


def validate_ficha(ta: TA, only_selected: bool = True) -> List[ValidationIssue]:
    """
    Analisa a ficha inteira e devolve uma lista de problemas (Erros ou Avisos).
    Por defeito só valida as questões marcadas para exportar.
    """
    issues: List[ValidationIssue] = []
    questions = [q for q in ta.questions if q.export or not only_selected]

    if len(questions) == 0:
        issues.append(ValidationIssue("ERRO", "Ficha", "Não há questões selecionadas para exportar."))
        return issues

    if not ta.ta_name.strip():
        issues.append(ValidationIssue("ERRO", "Ficha", "Nome da ficha em falta."))

    for q in questions:
        pos = ta.questions.index(q) + 1
        issues.extend(validate_question(q, f"Questão {pos}"))
    return issues


def update_ficha_status(ta: TA, issues: List[ValidationIssue]):
    """Atualiza o estado da ficha (RASCUNHO/VALIDADO/COM ERROS) com base nos problemas encontrados."""
    ta.last_validation = issues
    has_errors = any(i.level == "ERRO" for i in issues)
    if has_errors:
        ta.status = "COM ERROS"
    else:
        ta.status = "VALIDADO" if ta.questions else "RASCUNHO"
