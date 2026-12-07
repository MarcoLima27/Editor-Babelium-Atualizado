# export.py
from typing import List, Optional
import base64
import json
import sys
import os

# Adiciona o diretório atual ao path para garantir que Python encontra os módulos
current_dir = os.path.dirname(os.path.abspath(__file__))
if current_dir not in sys.path:
    sys.path.insert(0, current_dir)

from models import TA, Question, question_to_dict, ficha_meta_to_dict  # type: ignore
from utils import escape_xml, text_to_html, cdata, cloze_escape, split_gaps  # type: ignore

# Marcadores escondidos (comentários XML) que permitem retomar a ficha na aplicação.
# O Moodle ignora comentários na importação.
META_FICHA = "babelium:ficha:"
META_QUESTAO = "babelium:q:"


def _b64(obj) -> str:
    return base64.b64encode(json.dumps(obj, ensure_ascii=False).encode("utf-8")).decode("ascii")


def _fmt_fraction(x: float) -> str:
    return f"{x:.5f}".rstrip("0").rstrip(".") if x not in (0, 100) else str(int(x))


def categoria(ta: TA, q: Question) -> str:
    """Categoria do banco de questões: Idioma / Nível / Competência."""
    if q.meta.category.strip():
        return q.meta.category.strip()
    parts = [ta.language, q.meta.difficulty or ta.default_level, q.meta.competence or "Geral"]
    return "/".join(p.strip().replace("/", "-") for p in parts if p and p.strip())


def _cloze_text(q: Question) -> str:
    """Converte '[ ]' nos códigos Cloze do Moodle, escapando o texto e as respostas."""
    parts = split_gaps(q.prompt)
    out = ""
    for i, part in enumerate(parts):
        out += text_to_html(part)
        if i >= len(parts) - 1:
            break
        b = q.blanks[i] if i < len(q.blanks) else None
        answers = [a for a in (b.answers if b else []) if a.strip()] or ["*"]
        if q.moodle_type == "cloze_mc":
            correct = answers[0]
            wrong = [d for d in b.distractors if d.strip() and d.strip() != correct.strip()]
            if q.shuffle_options:
                items = [f"={cloze_escape(correct)}"] + [cloze_escape(d) for d in wrong]
                out += "{1:MULTICHOICE_S:" + "~".join(items) + "}"
            else:
                # Sem baralhar: ordem alfabética (a correta não fica sempre em 1.º lugar)
                todas = sorted([correct] + wrong, key=lambda s: s.lower())
                items = [("=" if t == correct else "") + cloze_escape(t) for t in todas]
                out += "{1:MULTICHOICE:" + "~".join(items) + "}"
        else:
            code = "SHORTANSWER_C" if b and b.case_sensitive else "SHORTANSWER"
            out += "{1:" + code + ":" + "~".join("=" + cloze_escape(a) for a in answers) + "}"
    return out


def build_moodle_xml(ta: TA, only_selected: bool = True) -> str:
    """
    Gera o XML compatível com Moodle para importação.
    Suporta: Cloze (escrita e menu), V/F (simples e matriz), Escolha Múltipla,
    Associação, Resposta Curta, Ensaio e Texto de Apoio.
    """
    questions = [q for q in ta.questions if q.export or not only_selected]

    lines: List[str] = ['<?xml version="1.0" encoding="UTF-8"?>', "<quiz>"]
    lines.append(f"  <!-- {META_FICHA}{_b64(ficha_meta_to_dict(ta))} -->")

    last_cat: Optional[str] = None
    for n, q in enumerate(questions, start=1):
        mt = q.moodle_type

        # 1. Categoria (só quando muda)
        cat = categoria(ta, q)
        if cat != last_cat:
            lines.append('  <question type="category">')
            lines.append(f"    <category><text>{escape_xml('$course$/' + cat)}</text></category>")
            lines.append("  </question>")
            last_cat = cat

        # 2. Tipo real no XML
        if mt == "truefalse":
            stmts = [o for o in q.options if o.text.strip()]
            xml_type = "matching" if len(stmts) > 1 else "truefalse"
        elif mt in ("cloze", "cloze_mc"):
            xml_type = "cloze"
        elif mt.startswith("multichoice"):
            xml_type = "multichoice"
        else:
            xml_type = mt  # matching, shortanswer, essay, description

        lines.append(f"  <!-- {META_QUESTAO}{_b64(question_to_dict(q))} -->")
        lines.append(f'  <question type="{xml_type}">')

        qname = f"{ta.ta_name.strip() or 'Ficha'} — {q.title.strip() or f'Questão {n}'}"
        lines.append(f"    <name><text>{escape_xml(qname)}</text></name>")

        # 3. Enunciado (HTML)
        if xml_type == "cloze":
            texto = _cloze_text(q)
        elif xml_type == "truefalse" and mt == "truefalse":
            stmt = next((o.text for o in q.options if o.text.strip()), "")
            texto = text_to_html(q.prompt) + (f"<br><br><b>{text_to_html(stmt)}</b>" if stmt else "")
        else:
            texto = text_to_html(q.prompt)
        lines.append('    <questiontext format="html">')
        lines.append(f"      <text>{cdata(texto)}</text>")
        lines.append("    </questiontext>")

        if q.meta.feedback_general.strip():
            lines.append(f'    <generalfeedback format="html"><text>{cdata(text_to_html(q.meta.feedback_general))}</text></generalfeedback>')

        # Pontuação e penalização por tentativa errada
        if mt == "description":
            lines.append("    <defaultgrade>0</defaultgrade>")
            lines.append("    <penalty>0</penalty>")
        else:
            lines.append(f"    <defaultgrade>{q.meta.points}</defaultgrade>")
            lines.append(f"    <penalty>{ta.penalty if xml_type != 'essay' else 0}</penalty>")

        # 4. Detalhes por tipo
        if xml_type == "multichoice":
            single = (mt == "multichoice_single")
            opts = [o for o in q.options if o.text.strip()]
            corretas = [o for o in opts if o.is_correct]
            erradas = [o for o in opts if not o.is_correct]
            lines.append(f"    <single>{'true' if single else 'false'}</single>")
            lines.append(f"    <shuffleanswers>{'true' if q.shuffle_options else 'false'}</shuffleanswers>")
            lines.append("    <answernumbering>abc</answernumbering>")
            for o in opts:
                if single:
                    frac = 100 if o.is_correct else 0
                else:
                    # Várias corretas: as erradas descontam, para que marcar tudo não dê 100%
                    frac = (100 / max(1, len(corretas))) if o.is_correct else (-100 / max(1, len(erradas)))
                lines.append(f'    <answer fraction="{_fmt_fraction(frac)}" format="html">')
                lines.append(f"      <text>{cdata(text_to_html(o.text))}</text>")
                if o.feedback.strip():
                    lines.append(f'      <feedback format="html"><text>{cdata(text_to_html(o.feedback))}</text></feedback>')
                lines.append("    </answer>")

        elif xml_type == "truefalse":
            stmt = next((o for o in q.options if o.text.strip()), None)
            is_true = stmt.is_correct if stmt else True
            lines.append(f'    <answer fraction="{100 if is_true else 0}"><text>true</text></answer>')
            lines.append(f'    <answer fraction="{0 if is_true else 100}"><text>false</text></answer>')

        elif xml_type == "matching":
            lines.append(f"    <shuffleanswers>{'true' if q.shuffle_options else 'false'}</shuffleanswers>")
            if mt == "truefalse":
                # V/F com várias afirmações -> matriz (Associação com "Verdadeiro"/"Falso")
                usados = set()
                for opt in q.options:
                    if not opt.text.strip():
                        continue
                    ans = "Verdadeiro" if opt.is_correct else "Falso"
                    usados.add(ans)
                    lines.append('    <subquestion format="html">')
                    lines.append(f"      <text>{cdata(text_to_html(opt.text))}</text>")
                    lines.append(f"      <answer><text>{ans}</text></answer>")
                    lines.append("    </subquestion>")
                # Garante que as duas respostas aparecem sempre no menu
                for ans in ("Verdadeiro", "Falso"):
                    if ans not in usados:
                        lines.append(f'    <subquestion format="html"><text></text><answer><text>{ans}</text></answer></subquestion>')
            else:
                for p in q.pairs:
                    if not (p.left.strip() and p.right.strip()):
                        continue
                    lines.append('    <subquestion format="html">')
                    lines.append(f"      <text>{cdata(text_to_html(p.left))}</text>")
                    lines.append(f"      <answer><text>{escape_xml(p.right.strip())}</text></answer>")
                    lines.append("    </subquestion>")
                for dist in q.distractors_right:
                    if dist.strip():
                        lines.append(f'    <subquestion format="html"><text></text><answer><text>{escape_xml(dist.strip())}</text></answer></subquestion>')

        elif xml_type == "shortanswer":
            lines.append(f"    <usecase>{'1' if q.sa_case_sensitive else '0'}</usecase>")
            for a in [a.strip() for a in q.accepted_answers if a.strip()]:
                lines.append('    <answer fraction="100" format="moodle_auto_format">')
                lines.append(f"      <text>{escape_xml(a)}</text>")
                lines.append("    </answer>")

        elif xml_type == "essay":
            lines.append("    <responseformat>editor</responseformat>")
            lines.append("    <responserequired>1</responserequired>")
            lines.append("    <responsefieldlines>10</responsefieldlines>")
            lines.append('    <responsetemplate format="html"><text></text></responsetemplate>')
            if q.rubric.strip():
                lines.append(f'    <graderinfo format="html"><text>{cdata(text_to_html(q.rubric))}</text></graderinfo>')

        lines.append("  </question>")

        # 5. Pergunta de correção (opcional no V/F)
        if mt == "truefalse" and q.tf_require_correction:
            name_corr = f"{qname} (Correção)"
            lines.append('  <question type="essay">')
            lines.append(f"    <name><text>{escape_xml(name_corr)}</text></name>")
            lines.append('    <questiontext format="html">')
            lines.append("      <text><![CDATA[<p><b>Justificação / Correção:</b></p><p>Reescreva corretamente as afirmações que classificou como Falsas na pergunta anterior.</p>]]></text>")
            lines.append("    </questiontext>")
            lines.append("    <defaultgrade>1.0</defaultgrade>")
            lines.append("    <penalty>0</penalty>")
            lines.append("    <responseformat>editor</responseformat>")
            lines.append('    <responsetemplate format="html"><text></text></responsetemplate>')
            if q.rubric.strip():
                lines.append(f'    <graderinfo format="html"><text>{cdata(text_to_html(q.rubric))}</text></graderinfo>')
            lines.append("  </question>")

    lines.append("</quiz>")
    return "\n".join(lines)


# Nome antigo mantido por compatibilidade
build_moodle_xml_stub = build_moodle_xml
