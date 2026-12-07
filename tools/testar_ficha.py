# tools/testar_ficha.py
# Testa o importador Word com uma ou mais fichas, sem abrir a aplicação.
#
#   python tools/testar_ficha.py ficha.docx               -> resultado da importação + exportação XML
#   python tools/testar_ficha.py ficha.docx --estrutura   -> mostra também a estrutura bruta do Word
#   python tools/testar_ficha.py fichas/*.docx            -> várias fichas (teste de regressão)
#
# Legenda da estrutura: "B" = parágrafo todo a negrito, "#" = numeração automática do Word.
import os
import sys

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)

import docx  # noqa: E402
from docx_import import importar_docx, _iter_block_items  # noqa: E402
from models import TA  # noqa: E402
from validators import validate_ficha  # noqa: E402
from export import build_moodle_xml  # noqa: E402
from xml_import import parse_moodle_xml  # noqa: E402
import xml.etree.ElementTree as ET  # noqa: E402


def estrutura(caminho):
    d = docx.Document(caminho)
    for kind, o in _iter_block_items(d):
        if kind == "paragraph":
            t = o.text.strip()
            if not t:
                continue
            b = all(r.bold for r in o.runs if r.text.strip())
            num = o._p.pPr is not None and o._p.pPr.numPr is not None
            print(("B" if b else " ") + ("#" if num else " ") + "| " + t[:170].replace("\n", " ⏎ "))
        else:
            print(f"TABELA {len(o.rows)}x{len(o.columns)}")
            for r in o.rows:
                print("    ", [c.text.strip()[:90].replace("\n", " ⏎ ") for c in r.cells])


def resultado(caminho):
    qs, rel = importar_docx(caminho, "A2", "")
    for q in qs:
        print(f"[{q.title}] {q.moodle_type} | {q.meta.difficulty}/{q.meta.competence} | {q.prompt[:90]!r}")
        for o in q.options:
            print("      ", "✔" if o.is_correct else " ", o.text)
        for p in q.pairs:
            print("       par", p.left, "->", p.right)
        if q.distractors_right:
            print("       distratores", q.distractors_right)
        for b in q.blanks:
            print("       lacuna", b.answers, ("| erradas " + str(b.distractors)) if b.distractors else "")
        if q.accepted_answers:
            print("       aceites", q.accepted_answers)
        if q.rubric:
            print("       rubrica:", q.rubric.replace("\n", " | ")[:150])
        for n in q.import_notes:
            print("       ⚠", n)
    print("RELATÓRIO:", rel)

    ta = TA(ta_id="teste", ta_name=os.path.basename(caminho), questions=qs)
    erros = [i for i in validate_ficha(ta) if i.level == "ERRO"]
    xml = build_moodle_xml(ta)
    ET.fromstring(xml.encode("utf-8"))
    _, de_volta, avisos = parse_moodle_xml(xml.encode("utf-8"))
    print(f"RESUMO: {len(qs)} questões | {len(erros)} erros de validação | {rel['avisos']} com avisos | "
          f"chave aplicada em {rel['chave']} exercício(s) | XML válido | retoma {len(de_volta)} questões"
          + (f" | avisos XML: {avisos}" if avisos else ""))
    for e in erros:
        print("   ERRO:", e.where, "-", e.message)


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args:
        print(__doc__ or "Uso: python tools/testar_ficha.py ficha.docx [--estrutura]")
        sys.exit(1)
    for caminho in args:
        print("=" * 100)
        print(caminho)
        print("=" * 100)
        if "--estrutura" in sys.argv:
            estrutura(caminho)
            print("-" * 100)
        resultado(caminho)
