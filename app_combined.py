# app_combined.py
# BabeliUM — Aplicação Unificada
# Editor de Fichas + Importador Word / Moodle XML + Painel de Triagem, sobre um único "carrinho" de questões

import streamlit as st
import pandas as pd
import copy
import time
import re
import os
import sys
import string
import io

# --- GARANTIR QUE OS IMPORTS FUNCIONAM ---
current_dir = os.path.dirname(os.path.abspath(__file__))
if current_dir not in sys.path:
    sys.path.insert(0, current_dir)

try:
    import docx
except ImportError:
    docx = None

try:
    from models import (TA, Question, ChoiceOption, Blank, MatchPair,
                        IDIOMAS, NIVEIS, COMPETENCIAS, PENALIZACOES)
    from utils import new_id, count_gaps, split_gaps
    from validators import validate_ficha, validate_question, update_ficha_status
    from export import build_moodle_xml
    from docx_import import importar_docx, classificar_bloco, UI_LABEL as _UI_LABEL_IMP
    from xml_import import parse_moodle_xml
except ImportError as e:
    st.error(f"Erro crítico: {e}. Verifique se models.py, utils.py, validators.py, export.py, "
             f"docx_import.py e xml_import.py estão na pasta.")
    st.stop()


# ══════════════════════════════════════════════════════════════════
# CONFIGURAÇÃO DA PÁGINA
# ══════════════════════════════════════════════════════════════════
_ICONE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "img", "babelium_icone.png")
st.set_page_config(
    page_title="BabeliUM Editor",
    page_icon=_ICONE if os.path.exists(_ICONE) else "📝",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ══════════════════════════════════════════════════════════════════
# ESTILOS CSS (COMPATÍVEL COM LIGHT/DARK MODE)
# ══════════════════════════════════════════════════════════════════
st.markdown("""
<style>
div[data-testid="stExpander"],
div[data-testid="stMetric"],
div[data-testid="stForm"] {
    background-color: var(--secondary-background-color);
    border-radius: 8px;
    border: 1px solid rgba(128, 128, 128, 0.2);
    padding: 5px;
}
.stButton>button {
    border-radius: 6px;
    font-weight: 500;
}
img {
    border-radius: 0px !important;
    background-color: transparent !important;
}
div[data-testid="stDataFrameResizable"] {
    border-radius: 8px;
    overflow: hidden;
}
/* Cabeçalho da barra lateral: símbolos + nomes em texto */
.bb-marca { padding: 4px 2px 0 2px; }
.bb-linha { display: flex; align-items: center; gap: 14px; }
.bb-uminho { height: 40px; width: auto; flex: none; }
.bb-babel { height: 54px; width: auto; flex: none; }
.bb-inst { font-size: 0.95rem; font-weight: 600; line-height: 1.2; letter-spacing: 0.01em; }
.bb-app { font-size: 1.3rem; font-weight: 700; line-height: 1.15; letter-spacing: -0.01em; }
.bb-sub { font-size: 0.74rem; opacity: 0.62; line-height: 1.3; margin-top: 3px; }
.bb-sep { height: 1px; margin: 16px 0; background: rgba(128, 128, 128, 0.25); }
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════
# CONSTANTES
# ══════════════════════════════════════════════════════════════════
UI_TYPES = {
    "Texto com lacunas (Escrever)": "cloze",
    "Texto com lacunas (Menu/Seleção)": "cloze_mc",
    "Escolha múltipla (1 correta)": "multichoice_single",
    "Escolha múltipla (várias corretas)": "multichoice_multi",
    "Verdadeiro/Falso": "truefalse",
    "Associação (Matching)": "matching",
    "Resposta Curta": "shortanswer",
    "Ensaio (Texto livre)": "essay",
    "Texto de Apoio (Instrução)": "description"
}

TYPE_ICON = {
    "cloze": "📝", "cloze_mc": "📝", "multichoice_single": "🔘", "multichoice_multi": "☑️",
    "truefalse": "⚖️", "matching": "🔗", "shortanswer": "✍️", "essay": "📄", "description": "📃",
}

# Tipos usados no Gerador IA (simulação)
TIPOS_IA = ["Escolha Múltipla", "Lacunas (Cloze)", "Lacunas (Escrita)", "Associação", "Ensaio (Texto Livre)"]
LINGUAS = ["Português (PLE)", "Inglês"]
SEM_COMP = "—"

# ══════════════════════════════════════════════════════════════════
# GESTÃO DE ESTADO
# ══════════════════════════════════════════════════════════════════
defaults = {
    "view": "Dashboard",
    "return_view": "Dashboard",
    "active_qid": None,
    "triagem_ver": 0,
    "imp_report": None,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v
if "ta" not in st.session_state:
    st.session_state.ta = TA(ta_id=new_id("ta"))

ta = st.session_state.ta


# ══════════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════════
@st.cache_data
def _img_b64(caminho: str) -> str:
    """Imagem em data URI, para a pôr dentro de HTML (vazio se o ficheiro não existir)."""
    import base64
    if not os.path.exists(caminho):
        return ""
    with open(caminho, "rb") as f:
        return "data:image/png;base64," + base64.b64encode(f.read()).decode()

def go(view: str):
    st.session_state.view = view
    st.rerun()

def get_question_by_id(qid):
    for q in ta.questions:
        if q.qid == qid:
            return q
    return None

def index_of(qid) -> int:
    for i, q in enumerate(ta.questions):
        if q.qid == qid:
            return i
    return -1

def delete_question(idx):
    ta.questions.pop(idx)

def move_question(idx, direction):
    j = idx + direction
    if 0 <= j < len(ta.questions):
        ta.questions[idx], ta.questions[j] = ta.questions[j], ta.questions[idx]

def duplicate_question(idx):
    novo = copy.deepcopy(ta.questions[idx])
    novo.qid = new_id("q")
    novo.title = (novo.title + " (cópia)").strip() if novo.title else ""
    for b in novo.blanks: b.bid = new_id("b")
    for o in novo.options: o.oid = new_id("o")
    for p in novo.pairs: p.pid = new_id("p")
    ta.questions.insert(idx + 1, novo)

def open_editor(qid, return_view):
    st.session_state.pop("draft_q", None)
    st.session_state.active_qid = qid
    st.session_state.return_view = return_view
    go("Editor")

def nova_questao(tipo_ui="Escolha múltipla (1 correta)", base=None) -> Question:
    mt = UI_TYPES[tipo_ui]
    q = Question(qid=new_id("q"), ui_type=tipo_ui, moodle_type=mt, prompt="")
    q.meta.difficulty = ta.default_level
    if base is not None:
        q.section = base.section
        q.meta = copy.deepcopy(base.meta)
    reset_campos_tipo(q)
    return q

def reset_campos_tipo(q: Question):
    mt = q.moodle_type
    if mt == "truefalse":
        q.options = [ChoiceOption(new_id("o"), "", True)]
    elif mt.startswith("multichoice"):
        if len([o for o in q.options if o.text.strip()]) < 2:
            q.options = [ChoiceOption(new_id("o"), ""), ChoiceOption(new_id("o"), "")]
        if mt == "multichoice_single":
            primeira = True
            for o in q.options:
                if o.is_correct and primeira:
                    primeira = False
                else:
                    o.is_correct = False
    elif mt == "matching" and not q.pairs:
        q.pairs = [MatchPair(new_id("p"), "", ""), MatchPair(new_id("p"), "", "")]
    elif mt == "shortanswer" and not q.accepted_answers:
        q.accepted_answers = [""]

def sync_blanks(q: Question):
    n = count_gaps(q.prompt)
    while len(q.blanks) < n:
        q.blanks.append(Blank(new_id("b"), f"L{len(q.blanks)+1}", [""], []))
    q.blanks = q.blanks[:n]

def n_erros(q: Question) -> int:
    return sum(1 for i in validate_question(q, "") if i.level == "ERRO")

def split_sc(s: str):
    return [x.strip() for x in (s or "").split(";") if x.strip()]

def nome_ficheiro(s: str) -> str:
    s = re.sub(r"[^\w\- ]+", "", s or "ficha", flags=re.UNICODE).strip().replace(" ", "_")
    return s or "ficha"


# ══════════════════════════════════════════════════════════════════
# EXEMPLOS IA
# ══════════════════════════════════════════════════════════════════
EXEMPLOS_IA = {
    "Português (PLE)": {
        "A1": [
            {"tipo": "Escolha Múltipla", "enunciado": "Qual é a forma correta do verbo 'ser' na 3.ª pessoa do singular?\na) são\nb) somos\nc) é\nd) és"},
            {"tipo": "Lacunas (Escrita)", "enunciado": "Complete as frases com o artigo definido correto (o, a, os, as):\n1. _____ livro está na mesa.\n2. _____ professora chama-se Ana.\n3. _____ alunos são simpáticos."},
        ],
        "A2": [
            {"tipo": "Lacunas (Cloze)", "enunciado": "Escolha a opção correta para completar cada frase:\n1. Ontem eu _______ ao cinema. (fui / vou / irei)\n2. Nós _______ juntos todos os dias. (almoçamos / almoçam / almoçar)\n3. Eles já _______ em Lisboa há cinco anos. (vivem / vivo / vivemos)"},
            {"tipo": "Associação", "enunciado": "Associe cada profissão com a sua descrição.", "pares": [{"esquerda": "Médico", "direita": "Trata de doentes"}, {"esquerda": "Professor", "direita": "Ensina alunos"}, {"esquerda": "Engenheiro", "direita": "Constrói edifícios"}]},
        ],
        "B1": [
            {"tipo": "Ensaio (Texto Livre)", "enunciado": "Descreva um dia típico da sua semana. Inclua as suas rotinas matinais, o seu trabalho ou estudos, e as atividades que faz ao final do dia. (80–100 palavras)"},
        ],
    },
    "Inglês": {
        "A1": [
            {"tipo": "Escolha Múltipla", "enunciado": "Choose the correct form of the verb 'to be':\n1. She _______ a student. (is / are / am)\n2. They _______ from Brazil. (is / are / am)\n3. I _______ happy today. (is / are / am)"},
        ],
        "A2": [
            {"tipo": "Lacunas (Cloze)", "enunciado": "Choose the best option to complete each sentence:\n1. Yesterday, I _______ to the supermarket. (went / go / goes)\n2. She _______ English very well. (speaks / speak / speaking)\n3. We _______ dinner at 7 pm every night. (have / has / having)"},
            {"tipo": "Associação", "enunciado": "Match each word with its correct definition.", "pares": [{"esquerda": "Library", "direita": "A place to borrow books"}, {"esquerda": "Pharmacy", "direita": "A place to buy medicine"}, {"esquerda": "Bakery", "direita": "A place to buy bread"}]},
        ],
        "B1": [
            {"tipo": "Ensaio (Texto Livre)", "enunciado": "Write a short paragraph about your last holiday. Where did you go? Who did you go with? What did you do? (80–100 words)"},
        ],
    },
}

def obter_exemplo_ia(lingua, nivel, topico, tipo_pergunta):
    exemplos_lingua = EXEMPLOS_IA.get(lingua, {})
    exemplos_nivel  = exemplos_lingua.get(nivel, [])
    candidatos = [e for e in exemplos_nivel if e.get("tipo") == tipo_pergunta]
    if not candidatos:
        candidatos = exemplos_nivel
    if candidatos:
        exemplo = copy.deepcopy(candidatos[0])
        if topico and topico.lower() not in exemplo["enunciado"].lower():
            exemplo["enunciado"] = f"[Tópico: {topico}]\n\n" + exemplo["enunciado"]
        return exemplo
    lang_label = "em Português" if "Português" in lingua else "in English"
    return {
        "tipo": tipo_pergunta,
        "enunciado": (
            f"Exemplo de pergunta {lang_label} — Nível {nivel}."
            + (f"\nTópico: {topico}." if topico else "")
            + f"\n\n[Este é um exemplo ilustrativo. A integração com a API gerará conteúdo real.]"
        ),
        "pares": [],
    }


# ══════════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════════
with st.sidebar:
    pasta_atual = os.path.dirname(os.path.abspath(__file__))

    # Símbolos sem fundo (img/uminho_simbolo.png, img/babelium_simbolo.png); os nomes vão em texto,
    # na cor do tema, para se lerem bem no modo claro e no escuro.
    s_uminho = _img_b64(os.path.join(pasta_atual, "img", "uminho_simbolo.png"))
    s_babel = _img_b64(os.path.join(pasta_atual, "img", "babelium_simbolo.png"))
    st.markdown(f"""
<div class="bb-marca">
  <div class="bb-linha">
    {f'<img src="{s_uminho}" class="bb-uminho" alt="Universidade do Minho">' if s_uminho else ''}
    <div><div class="bb-inst">Universidade do Minho</div>
         <div class="bb-sub">Escola de Letras, Artes e Ciências Humanas</div></div>
  </div>
  <div class="bb-sep"></div>
  <div class="bb-linha">
    {f'<img src="{s_babel}" class="bb-babel" alt="BabeliUM">' if s_babel else ''}
    <div><div class="bb-app">BabeliUM Editor</div>
         <div class="bb-sub">Centro de Línguas · Moodle XML</div></div>
  </div>
</div>
""", unsafe_allow_html=True)

    st.markdown("---")

    def _nav(label, view):
        ativo = st.session_state.view == view or (view == "Dashboard" and st.session_state.view == "Editor"
                                                    and st.session_state.return_view == "Dashboard")
        if st.button(label, type="primary" if ativo else "secondary", width="stretch"):
            st.session_state.pop("draft_q", None)
            go(view)

    st.markdown("**1. CRIAR & IMPORTAR**")
    _nav("📝 Criar Ficha Manual", "Dashboard")
    _nav("📥 Importar Word / XML", "Importar")
    _nav("✨ Gerador IA", "Gerador_IA")

    st.markdown("---")
    st.markdown("**2. GESTÃO & EXPORTAÇÃO**")
    _nav("🛒 Painel de Triagem", "Triagem")
    _nav("📦 Exportar Moodle XML", "Exportar")

    st.markdown("**3. FERRAMENTAS ADMIN**")
    _nav("🔄 Conversor PEAKIT", "Conversor_CSV")

    st.markdown("---")
    st.markdown("⚡ *Métricas da Ficha*")
    sel = [q for q in ta.questions if q.export]
    c1, c2 = st.columns(2)
    c1.metric("Questões", f"{len(sel)}/{len(ta.questions)}", help="Selecionadas para exportar / total")
    pts = sum(q.meta.points for q in sel if q.moodle_type != "description" and q.meta.points)
    c2.metric("Pontos", f"{pts:g}")


# ══════════════════════════════════════════════════════════════════
# FICHA — DADOS GERAIS
# ══════════════════════════════════════════════════════════════════
def render_ficha_header():
    with st.container(border=True):
        c1, c2, c3, c4 = st.columns([3, 2, 1.2, 1.8])
        ta.ta_name = c1.text_input("Nome da Ficha", value=ta.ta_name, placeholder="Ex: Ficha 1")
        ta.language = c2.selectbox("Idioma", IDIOMAS,
                                   index=IDIOMAS.index(ta.language) if ta.language in IDIOMAS else 0)
        ta.default_level = c3.selectbox("Nível", NIVEIS,
                                        index=NIVEIS.index(ta.default_level) if ta.default_level in NIVEIS else 1,
                                        help="Nível QECR atribuído às novas questões.")
        labels = list(PENALIZACOES.keys())
        atual = next((k for k, v in PENALIZACOES.items() if abs(v - ta.penalty) < 1e-4), "33,3%")
        escolha = c4.selectbox("Penalização por tentativa", labels, index=labels.index(atual),
                               help="Percentagem descontada por cada tentativa errada. "
                                    "Só se aplica nos testes Moodle em modo 'Interativo com várias tentativas' "
                                    "ou 'Adaptativo'.")
        ta.penalty = PENALIZACOES[escolha]


# ══════════════════════════════════════════════════════════════════
# MÓDULO EDITOR — VIEWS
# ══════════════════════════════════════════════════════════════════
def render_editor_dashboard():
    st.title("Painel de Edição")
    render_ficha_header()

    c_a, c_b = st.columns([3, 1])
    with c_b:
        if st.button("➕ Nova Questão", type="primary", width="stretch"):
            open_editor(None, "Dashboard")

    if not ta.questions:
        with st.container(border=True):
            st.write("")
            col_center = st.columns([1, 2, 1])[1]
            with col_center:
                st.markdown("<div style='text-align: center; color: #888;'><h3>A ficha está vazia</h3><p>Adicione a sua primeira questão acima, importe um Word ou retome um ficheiro Moodle XML.</p></div>", unsafe_allow_html=True)
            st.write("")
        return

    c_tot, c_view = st.columns([4, 1.5])
    c_tot.subheader(f"Questões ({len(ta.questions)})")
    view_mode = c_view.radio("Ver como:", ["Lista Compacta", "Cartões"], horizontal=True, label_visibility="collapsed")
    st.divider()

    total = len(ta.questions)
    for idx, q in enumerate(ta.questions):
        icon = TYPE_ICON.get(q.moodle_type, "❓")
        titulo = q.title if q.title else f"Questão {idx+1}"
        erros = n_erros(q)
        badges = (" ⚠️" if erros or q.import_notes else "") + ("" if q.export else " 🚫")
        pts_txt = "" if q.moodle_type == "description" else f"  |  {q.meta.points:g} pts"

        def acoes(container, compact):
            cols = container.columns(5) if compact else [container] * 5
            if idx > 0 and cols[0].button("⬆️", key=f"up_{q.qid}", help="Subir", width="stretch"):
                move_question(idx, -1); st.rerun()
            if idx < total - 1 and cols[1].button("⬇️", key=f"dw_{q.qid}", help="Descer", width="stretch"):
                move_question(idx, 1); st.rerun()
            if cols[2].button("⧉", key=f"dup_{q.qid}", help="Duplicar", width="stretch"):
                duplicate_question(idx); st.rerun()
            if cols[3].button("✏️", key=f"ed_{q.qid}", help="Editar", width="stretch"):
                open_editor(q.qid, "Dashboard")
            if cols[4].button("🗑️", key=f"del_{q.qid}", help="Apagar", width="stretch"):
                delete_question(idx); st.rerun()

        if view_mode == "Lista Compacta":
            with st.expander(f"{idx+1}. {icon} {titulo}{pts_txt}{badges}"):
                c_info, c_acts = st.columns([3, 2])
                with c_info:
                    st.caption(f"{q.ui_type} | {q.section} | {q.meta.difficulty} {('· ' + q.meta.competence) if q.meta.competence else ''}")
                    st.markdown(f"_{q.prompt[:100]}{'…' if len(q.prompt) > 100 else ''}_")
                    if not q.export:
                        st.caption("🚫 Não será exportada (ver Painel de Triagem)")
                acoes(c_acts, True)
        else:
            with st.container(border=True):
                c_head, c_body, c_acts = st.columns([0.5, 4.5, 1])
                c_head.markdown(f"### {idx+1}")
                with c_body:
                    st.markdown(f"**{titulo}**{pts_txt.replace('  |  ', ' (') + ')' if pts_txt else ''}{badges}")
                    st.caption(f"{q.ui_type} | {q.meta.difficulty} {('· ' + q.meta.competence) if q.meta.competence else ''}")
                    st.markdown(q.prompt.replace("\n", "  \n"))
                with c_acts:
                    acoes(c_acts, False)

    st.markdown("---")
    st.markdown("### 📦 Finalizar Ficha")
    if st.button("🚀 Validar e Exportar para Moodle XML", type="primary"):
        st.session_state.return_view = "Dashboard"
        go("Exportar")


def render_editor_questao():
    if "draft_q" not in st.session_state:
        original = get_question_by_id(st.session_state.active_qid) if st.session_state.active_qid else None
        if original is not None:
            st.session_state.draft_q = copy.deepcopy(original)
        else:
            st.session_state.active_qid = None
            st.session_state.draft_q = nova_questao()
    q = st.session_state.draft_q
    voltar_para = st.session_state.return_view

    c_back, c_tit = st.columns([1, 6])
    if c_back.button("🔙 Voltar"):
        del st.session_state.draft_q
        go(voltar_para)
    pos = index_of(st.session_state.active_qid) if st.session_state.active_qid else -1
    c_tit.subheader("✏️ Editor de Questão" + (f" — {pos+1} de {len(ta.questions)}" if pos >= 0 else " — nova"))

    if q.import_notes:
        st.warning("**Notas da importação** (desaparecem quando guardar):\n\n" + "\n".join(f"- {n}" for n in q.import_notes))

    with st.container(border=True):
        c1, c2, c3 = st.columns([2, 1, 1])
        new_type = c1.selectbox(
            "Tipo", list(UI_TYPES.keys()),
            index=list(UI_TYPES.keys()).index(q.ui_type) if q.ui_type in UI_TYPES else 0,
            key=f"tipo_{q.qid}"
        )
        if new_type != q.ui_type:
            q.ui_type = new_type
            q.moodle_type = UI_TYPES[new_type]
            reset_campos_tipo(q)
            st.rerun()

        if q.moodle_type == "description":
            c2.text_input("Pontos", "0", disabled=True)
        else:
            q.meta.points = c2.number_input(
                "Pontos", value=float(q.meta.points) if q.meta.points and q.meta.points > 0 else 1.0,
                min_value=0.1, step=0.5, key=f"pts_{q.qid}"
            )
        q.title = c3.text_input("Título Interno", q.title, key=f"tit_{q.qid}")

        c4, c5, c6 = st.columns([1, 1, 2])
        q.meta.difficulty = c4.selectbox("Nível QECR", NIVEIS,
                                         index=NIVEIS.index(q.meta.difficulty) if q.meta.difficulty in NIVEIS else 1,
                                         key=f"niv_{q.qid}")
        comp_opts = [SEM_COMP] + COMPETENCIAS
        comp = c5.selectbox("Competência", comp_opts,
                            index=comp_opts.index(q.meta.competence) if q.meta.competence in comp_opts else 0,
                            key=f"comp_{q.qid}")
        q.meta.competence = "" if comp == SEM_COMP else comp
        q.export = c6.toggle("Incluir na exportação", value=q.export, key=f"exp_{q.qid}")

    mt = q.moodle_type
    st.markdown("##### 1. Enunciado")

    if mt in ["cloze", "cloze_mc"]:
        cb, ch = st.columns([1, 3])
        if cb.button("➕ Inserir [ ]", help="Adiciona uma lacuna ao texto", width="stretch"):
            q.prompt += " [ ] "
            st.session_state[f"prompt_{q.qid}"] = q.prompt
            st.rerun()
        with ch.expander("💡 Como funciona este tipo de pergunta?"):
            if mt == "cloze":
                st.markdown("**Lacunas de Escrever (Teclado)**\nO aluno terá de escrever a palavra no espaço vazio.\n\n**Exemplo:**\n> Ontem, eu [ ] (ir) ao cinema.\n\n*Nas 'Respostas' em baixo, indique a palavra correta (ex: fui). Se houver outras formas corretas, escreva-as em 'Variantes aceites', separadas por ponto e vírgula.*")
                st.info("⚠️ Se quer dar opções aos alunos (ex: a, b, c), mude o Tipo de Pergunta para **Escolha Múltipla** ou **Lacunas (Menu)**.")
            else:
                st.markdown("**Lacunas de Menu (Dropdown)**\nO aluno clica no espaço vazio e abre-se uma lista de opções.\n\n**Exemplo:**\n> O céu é [ ] e a erva é verde.\n\n*Nas 'Respostas' em baixo, coloque a opção correta (ex: azul) e as erradas separadas por ponto e vírgula (ex: vermelho; amarelo).*")
                st.info("⚠️ Se prefere o formato clássico de teste com as alíneas listadas debaixo do texto, mude o Tipo de Pergunta no topo para **Escolha Múltipla**.")

    q.prompt = st.text_area(
        "Texto", value=q.prompt, height=150,
        label_visibility="collapsed", key=f"prompt_{q.qid}"
    )

    st.markdown("##### 2. Respostas")

    if mt in ["cloze", "cloze_mc"]:
        n = count_gaps(q.prompt)
        if n == 0:
            st.warning("⚠️ Insira `[ ]` no texto.")
        else:
            sync_blanks(q)
            if mt == "cloze":
                cs = st.toggle("Distinguir maiúsculas/minúsculas", value=any(b.case_sensitive for b in q.blanks),
                               key=f"case_{q.qid}")
                for b in q.blanks:
                    b.case_sensitive = cs
            else:
                q.shuffle_options = st.toggle("Baralhar as opções de cada menu", value=q.shuffle_options,
                                              key=f"shuf_{q.qid}")
            cols = st.columns(2 if mt == "cloze_mc" else 3)
            for i, b in enumerate(q.blanks):
                with cols[i % len(cols)]:
                    with st.container(border=True):
                        st.markdown(f"**Lacuna {i+1}**")
                        principal = st.text_input("Correta", b.answers[0] if b.answers else "", key=f"a_{b.bid}")
                        if mt == "cloze":
                            var = st.text_input("Variantes aceites (sep. ;)", "; ".join(b.answers[1:]),
                                                key=f"v_{b.bid}", placeholder="Ex: Fui; fui eu")
                            b.answers = [principal] + [v for v in split_sc(var) if v != principal]
                        else:
                            b.answers = [principal]
                            ds = st.text_input("Erradas (sep. ;)", "; ".join(b.distractors), key=f"d_{b.bid}")
                            b.distractors = split_sc(ds)

    elif mt.startswith("multichoice"):
        q.shuffle_options = st.toggle("Baralhar as opções no Moodle", value=q.shuffle_options, key=f"shuf_{q.qid}")
        for i, o in enumerate(q.options):
            c1, c2, c3 = st.columns([0.5, 4, 1])
            if c1.button("🗑️", key=f"del_{o.oid}"):
                q.options.pop(i); st.rerun()
            o.text = c2.text_input(f"Op {i+1}", o.text, label_visibility="collapsed", key=f"txt_{o.oid}")
            o.is_correct = c3.checkbox(
                "Correta", o.is_correct, key=f"chk_{o.oid}",
                on_change=_so_uma_correta if mt == "multichoice_single" else None, args=(q, o.oid))
        if st.button("➕ Opção"):
            q.options.append(ChoiceOption(new_id("o"), "")); st.rerun()
        if mt == "multichoice_multi":
            st.caption("ℹ️ As opções erradas descontam pontos: um aluno que marque todas as opções não obtém a cotação total.")

    elif mt == "truefalse":
        c_t1, c_t2 = st.columns(2)
        q.tf_require_correction = c_t1.toggle("Pedir correção?", q.tf_require_correction, key=f"corr_{q.qid}")
        q.shuffle_options = c_t2.toggle("Baralhar as afirmações", q.shuffle_options, key=f"shuf_{q.qid}",
                                        help="Aplica-se quando há mais de uma afirmação.")
        for i, o in enumerate(q.options):
            with st.container(border=True):
                c1, c2, c3 = st.columns([0.5, 4, 2])
                if c1.button("🗑️", key=f"dvf_{o.oid}"):
                    q.options.pop(i); st.rerun()
                o.text = c2.text_input("Frase", o.text, label_visibility="collapsed", key=f"tvf_{o.oid}",
                                       placeholder="Escreva a afirmação")
                sel = c3.radio("R", ["V", "F"], 0 if o.is_correct else 1, horizontal=True, label_visibility="collapsed", key=f"rvf_{o.oid}")
                o.is_correct = (sel == "V")
        if st.button("➕ Frase"):
            q.options.append(ChoiceOption(new_id("o"), "", True)); st.rerun()
        if q.tf_require_correction:
            q.rubric = st.text_area("Correções esperadas (só o docente vê, ao corrigir no Moodle)", q.rubric,
                                    height=90, key=f"rub_{q.qid}")

    elif mt == "matching":
        q.shuffle_options = st.toggle("Baralhar as respostas no Moodle", value=q.shuffle_options, key=f"shuf_{q.qid}")
        for i, p in enumerate(q.pairs):
            c1, c2, c3 = st.columns([0.5, 2.5, 2.5])
            if c1.button("🗑️", key=f"dmat_{p.pid}"):
                q.pairs.pop(i); st.rerun()
            p.left  = c2.text_input("A", p.left,  label_visibility="collapsed", key=f"pl_{p.pid}", placeholder="Coluna A")
            p.right = c3.text_input("B", p.right, label_visibility="collapsed", key=f"pr_{p.pid}", placeholder="Coluna B")
        if st.button("➕ Par"):
            q.pairs.append(MatchPair(new_id("p"), "", "")); st.rerun()

    elif mt == "shortanswer":
        st.info("O aluno terá de escrever uma resposta curta. O Moodle fará a correção automática, por isso deve prever a(s) resposta(s) exata(s).")
        principal = st.text_input("Resposta correta", q.accepted_answers[0] if q.accepted_answers else "",
                                  key=f"sa_{q.qid}", placeholder="Ex: Lisboa")
        var = st.text_input("Variantes aceites (sep. ;)", "; ".join(q.accepted_answers[1:]),
                            key=f"sav_{q.qid}", placeholder="Ex: lisboa; Lisbon")
        q.accepted_answers = [principal] + [v for v in split_sc(var) if v != principal]
        q.sa_case_sensitive = st.toggle("Distinguir maiúsculas/minúsculas", value=q.sa_case_sensitive, key=f"sacase_{q.qid}")

    elif mt == "essay":
        st.caption("O aluno responde em texto livre; a correção é feita pelo docente no Moodle.")
        q.rubric = st.text_area("Respostas esperadas / critérios (só o docente vê, ao corrigir no Moodle)", q.rubric,
                                height=110, key=f"rub_{q.qid}")

    # Problemas desta questão
    probs = validate_question(q, "Esta questão")
    if probs:
        with st.container(border=True):
            for i in probs:
                if not i.message.startswith("Importação:"):
                    c = "red" if i.level == "ERRO" else "orange"
                    st.markdown(f":{c}[**{i.level}**] {i.message}")

    # Pré-visualização
    st.divider()
    with st.expander("👁️ Pré-visualização (Clique para expandir/recolher)", expanded=False):
        if mt == "cloze":
            st.markdown("[ ____ ]".join(p.replace("\n", "  \n") for p in split_gaps(q.prompt)))
        elif mt == "cloze_mc":
            st.markdown("[ ▼ ]".join(p.replace("\n", "  \n") for p in split_gaps(q.prompt)))
            if q.blanks:
                st.markdown("---")
                for i, b in enumerate(q.blanks):
                    st.markdown(f"**Opções da Lacuna {i+1}:**")
                    opcoes = []
                    if b.answers and b.answers[0].strip():
                        opcoes.append(b.answers[0].strip())
                    opcoes.extend([d.strip() for d in b.distractors if d.strip()])
                    opcoes = sorted(list(set(opcoes)))
                    for j, opt in enumerate(opcoes):
                        letra = string.ascii_lowercase[j % 26]
                        st.markdown(f"&nbsp;&nbsp;&nbsp; {letra}) {opt}")
        elif "multichoice" in mt:
            st.write(q.prompt)
            for o in q.options: st.write(f"{'⬜' if mt == 'multichoice_multi' else '⚪'} {o.text}")
        elif mt == "truefalse":
            st.write(q.prompt)
            st.write("---")
            for o in q.options: st.write(f"- {o.text} (V/F)")
        elif mt == "matching":
            st.write(q.prompt)
            st.write("---")
            ca, cb = st.columns(2)
            ca.markdown("**Coluna A (Perguntas)**")
            cb.markdown("**Coluna B (Opções)**")
            opcoes_b = []
            for p in q.pairs:
                ca.markdown(f"- {p.left}")
                if p.right.strip():
                    opcoes_b.append(p.right.strip())
            for opt in sorted(list(set(opcoes_b))):
                cb.markdown(f"🔹 {opt}")
        elif mt == "shortanswer":
            st.write(q.prompt)
            st.markdown("---")
            st.markdown("**O aluno verá uma caixa de texto vazia. O sistema vai considerar CERTO se ele escrever:**")
            for a in q.accepted_answers:
                if a.strip():
                    st.markdown(f"✔️ `{a}`")
        else:
            st.write(q.prompt)

    st.write("")
    cs, cn = st.columns(2)
    if cs.button("💾 Guardar e Sair", type="primary", width="stretch"):
        _editor_save(q)
        del st.session_state.draft_q
        st.session_state.active_qid = None
        go(voltar_para)
    if cn.button("⏩ Guardar e Seguir", width="stretch",
                 help="Questão existente: abre a seguinte. Questão nova: começa outra do mesmo tipo."):
        _editor_save(q)
        pos = index_of(q.qid)
        if st.session_state.active_qid and 0 <= pos < len(ta.questions) - 1:
            nxt = ta.questions[pos + 1]
            st.session_state.active_qid = nxt.qid
            st.session_state.draft_q = copy.deepcopy(nxt)
        else:
            st.session_state.active_qid = None
            st.session_state.draft_q = nova_questao(q.ui_type, base=q)
        st.rerun()


def _so_uma_correta(q, oid):
    """Escolha múltipla (1 correta): ao marcar uma opção, desmarca as outras."""
    if st.session_state.get(f"chk_{oid}"):
        for other in q.options:
            k = f"chk_{other.oid}"
            if other.oid != oid and k in st.session_state:
                st.session_state[k] = False


def _editor_save(q):
    q.import_notes = []          # a questão foi revista pelo docente
    if q.moodle_type in ("cloze", "cloze_mc"):
        sync_blanks(q)
    saved = copy.deepcopy(q)
    pos = index_of(st.session_state.active_qid) if st.session_state.active_qid else -1
    if pos >= 0:
        ta.questions[pos] = saved
    else:
        ta.questions.append(saved)
        st.session_state.active_qid = saved.qid


def render_editor_exportar():
    c_back, c_tit = st.columns([1, 6])
    if c_back.button("🔙 Voltar"):
        go(st.session_state.return_view if st.session_state.return_view != "Exportar" else "Dashboard")

    c_tit.header("📦 Exportar Ficha")

    issues = validate_ficha(ta)
    update_ficha_status(ta, issues)

    n_sel = len([q for q in ta.questions if q.export])
    st.caption(f"Ficha **{ta.ta_name}** · {ta.language} · {n_sel} de {len(ta.questions)} questões selecionadas · "
               f"categorias no Moodle: *Idioma / Nível / Competência*")

    ok = not any(i.level == "ERRO" for i in issues)
    if ok:
        st.success("Ficha pronta!")
    else:
        st.error("Resolva os erros abaixo.")

    vistos = set()
    for i in issues:
        c = "red" if i.level == "ERRO" else "orange"
        c_msg, c_btn = st.columns([6, 1])
        c_msg.markdown(f":{c}[**{i.level}**] {i.message} ({i.where})")
        if i.qid and i.qid not in vistos:
            vistos.add(i.qid)
            if c_btn.button("✏️ Corrigir", key=f"fix_{i.qid}"):
                open_editor(i.qid, "Exportar")

    if ok:
        xml = build_moodle_xml(ta)
        st.download_button("📥 Descarregar XML", xml, f"{nome_ficheiro(ta.ta_name)}.xml", "application/xml", type="primary")
        st.caption("💡 Guarde este ficheiro: para continuar a trabalhar nesta ficha mais tarde, "
                   "use **Importar** (aceita o ficheiro .xml).")


# ══════════════════════════════════════════════════════════════════
# PAINEL DE TRIAGEM
# ══════════════════════════════════════════════════════════════════
def render_triagem():
    st.title("🛒 Painel de Triagem")

    if not ta.questions:
        with st.container(border=True):
            st.write("")
            col_center = st.columns([1, 2, 1])[1]
            with col_center:
                st.markdown(
                    "<div style='text-align:center; color:#888;'>"
                    "<h3>O carrinho está vazio</h3>"
                    "<p>Use o menu à esquerda para <b>Importar Word</b>, <b>Retomar um XML</b>, "
                    "usar o <b>Assistente IA</b> ou <b>Criar Ficha Manual</b>.</p>"
                    "</div>",
                    unsafe_allow_html=True
                )
            st.write("")
        return

    st.subheader(f"Questões no carrinho ({len(ta.questions)})")
    st.markdown(
        "Marque **Exportar?**, ajuste **Nível**, **Competência** e **Pontos** diretamente na tabela. "
        "Selecione linhas e prima `Delete` para eliminar. "
        "Para alterar o enunciado, as opções ou a resposta correta use **Editar**."
    )

    rows = []
    for i, q in enumerate(ta.questions, start=1):
        erros = n_erros(q)
        estado = "❌ " + str(erros) + " erro(s)" if erros else ("⚠️ rever" if q.import_notes else "✅")
        rows.append({
            "qid": q.qid,
            "Exportar": q.export,
            "Nº": i,
            "Estado": estado,
            "Secção": q.section,
            "Tipo": f"{TYPE_ICON.get(q.moodle_type, '')} {q.ui_type}",
            "Nível": q.meta.difficulty if q.meta.difficulty in NIVEIS else ta.default_level,
            "Competência": q.meta.competence or SEM_COMP,
            "Pontos": float(q.meta.points) if q.moodle_type != "description" else 0.0,
            "Enunciado": q.prompt.replace("\n", " ⏎ ")[:200],
        })
    df = pd.DataFrame(rows).set_index("qid")

    c_all, c_none, _ = st.columns([1, 1, 4])
    if c_all.button("☑️ Selecionar todas", width="stretch"):
        for q in ta.questions: q.export = True
        st.session_state.triagem_ver += 1; st.rerun()
    if c_none.button("⬜ Desmarcar todas", width="stretch"):
        for q in ta.questions: q.export = False
        st.session_state.triagem_ver += 1; st.rerun()

    edited = st.data_editor(
        df,
        width="stretch",
        hide_index=True,
        num_rows="delete",
        column_config={
            "Exportar":    st.column_config.CheckboxColumn("Exportar?", width="small"),
            "Nº":          st.column_config.NumberColumn("Nº", disabled=True, width="small"),
            "Secção":      st.column_config.TextColumn("Secção", disabled=True, width="small"),
            "Tipo":        st.column_config.TextColumn("Tipo", disabled=True, width="medium"),
            "Nível":       st.column_config.SelectboxColumn("Nível", options=NIVEIS, required=True, width="small"),
            "Competência": st.column_config.SelectboxColumn("Competência", options=[SEM_COMP] + COMPETENCIAS, required=True, width="medium"),
            "Pontos":      st.column_config.NumberColumn("Pontos", min_value=0.0, step=0.5, width="small"),
            "Enunciado":   st.column_config.TextColumn("Enunciado", disabled=True, width="large"),
            "Estado":      st.column_config.TextColumn("Estado", disabled=True, width="small"),
        },
        key=f"triagem_{st.session_state.triagem_ver}",
    )

    # Aplicar alterações à ficha (por identificador, nunca por posição)
    restantes = set(edited.index)
    apagadas = [q for q in ta.questions if q.qid not in restantes]
    for qid, row in edited.iterrows():
        q = get_question_by_id(qid)
        if q is None:
            continue
        q.export = bool(row["Exportar"])
        q.meta.difficulty = row["Nível"] or q.meta.difficulty
        q.meta.competence = "" if row["Competência"] in (None, SEM_COMP) else row["Competência"]
        if q.moodle_type != "description" and pd.notna(row["Pontos"]) and row["Pontos"] > 0:
            q.meta.points = float(row["Pontos"])
    if apagadas:
        ta.questions[:] = [q for q in ta.questions if q.qid in restantes]
        st.session_state.triagem_ver += 1
        st.rerun()

    st.divider()
    c_edit, c_exp = st.columns([1.5, 1])

    with c_edit:
        st.markdown("#### ✏️ Edição Profunda")
        opcoes = {f"{i}. {q.title or q.ui_type} — {q.prompt[:50].replace(chr(10), ' ')}…": q.qid
                  for i, q in enumerate(ta.questions, start=1)}
        sel = st.selectbox("Pergunta:", list(opcoes.keys()), label_visibility="collapsed")
        if st.button("✏️ Editar Selecionada", type="primary", width="stretch"):
            open_editor(opcoes[sel], "Triagem")

    with c_exp:
        st.markdown("#### 💾 Exportação de Conteúdos")
        # CSV para o Excel em português: ";" como separador, vírgula decimal e BOM (acentos corretos).
        # Usa a tabela já editada e mantém o Estado ("rever"), sem os ícones.
        tabela = edited.copy()
        tabela["Exportar"] = tabela["Exportar"].map(lambda v: "Sim" if v else "Não")
        tabela["Estado"] = tabela["Estado"].map(
            lambda e: "OK" if e == "✅" else e.replace("❌ ", "").replace("⚠️ ", "").strip())
        tabela["Tipo"] = [q.ui_type if (q := get_question_by_id(qid)) else t
                          for qid, t in zip(tabela.index, tabela["Tipo"])]
        csv = tabela.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
        st.download_button(
            label="📥 Descarregar Tabela (CSV)",
            data=csv,
            file_name="triagem_babelium.csv",
            mime="text/csv",
            width="stretch",
            type="secondary"
        )
        if st.button("📦 Validar e Exportar para Moodle XML", type="primary", width="stretch"):
            st.session_state.return_view = "Triagem"
            go("Exportar")


# ══════════════════════════════════════════════════════════════════
# IMPORTAR (WORD / MOODLE XML)
# ══════════════════════════════════════════════════════════════════
def _mostrar_relatorio():
    rep = st.session_state.imp_report
    if not rep:
        return
    with st.container(border=True):
        st.markdown(f"#### ✅ {rep['titulo']}")
        if rep.get("por_tipo"):
            st.markdown(" · ".join(f"{TYPE_ICON.get(t, '')} {_UI_LABEL_IMP.get(t, t)}: **{n}**"
                                   for t, n in rep["por_tipo"].items()))
        if rep.get("chave"):
            st.info(f"🔑 Respostas corretas lidas da **Chave de respostas** em {rep['chave']} exercício(s).")
        if rep.get("nivel_doc"):
            st.caption(f"Nível indicado no documento: **{rep['nivel_doc']}** (aplicado às questões).")
        if rep.get("rever"):
            st.warning(f"**{len(rep['rever'])} questão(ões) precisam de revisão** (marcadas com ⚠️ no painel):")
            for linha in rep["rever"]:
                st.markdown(f"- {linha}")
        for linha in rep.get("ignorado", []):
            st.caption(f"ℹ️ Ignorado: {linha}")
        if st.button("🛒 Abrir no Painel de Triagem", type="primary"):
            st.session_state.imp_report = None
            go("Triagem")


def _contar_tipos(qs):
    por_tipo = {}
    for q in qs:
        por_tipo[q.moodle_type] = por_tipo.get(q.moodle_type, 0) + 1
    return por_tipo


def render_importar():
    st.title("📥 Importar")
    st.caption("Carregue uma **ficha Word (.docx)** para extrair as perguntas, ou um **ficheiro Moodle XML (.xml)** "
               "exportado por esta aplicação para continuar a trabalhar numa ficha.")

    with st.container(border=True):
        up = st.file_uploader("Arraste ou selecione um ficheiro .docx ou .xml", type=["docx", "xml"], key="up_ficheiro")

    if up is not None and up.name.lower().endswith(".docx"):
        if docx is None:
            st.error("A biblioteca `python-docx` não está instalada. Execute `pip install python-docx`.")
        else:
            with st.container(border=True):
                st.markdown(f"#### 📄 Ficha Word: {up.name}")
                c_nivel, c_comp = st.columns(2)
                nivel = c_nivel.selectbox("Nível QECR (se o documento não o indicar)", NIVEIS,
                                          index=NIVEIS.index(ta.default_level) if ta.default_level in NIVEIS else 1)
                comp = c_comp.selectbox("Competência (se a secção não a indicar)", [SEM_COMP] + COMPETENCIAS)
                if st.button("🔄 Processar e Adicionar ao Carrinho", type="primary", width="stretch"):
                    with st.spinner("A extrair perguntas do documento..."):
                        try:
                            novas, rel = importar_docx(up, nivel, "" if comp == SEM_COMP else comp)
                        except Exception as e:
                            novas, rel = [], None
                            st.error(f"Não foi possível ler o documento: {e}")
                    if novas:
                        inicio = len(ta.questions)
                        if inicio == 0 and ta.ta_name.strip() in ("", "Ficha 1"):
                            ta.ta_name = os.path.splitext(up.name)[0]
                        if rel.get("nivel_doc"):
                            ta.default_level = rel["nivel_doc"]
                        ta.questions.extend(novas)
                        st.session_state.imp_report = {
                            "titulo": f"{len(novas)} questões importadas de «{up.name}»",
                            "por_tipo": _contar_tipos(novas),
                            "rever": [f"**{inicio + i + 1}. {q.title}** — " + " ".join(q.import_notes)
                                      for i, q in enumerate(novas) if q.import_notes],
                            "ignorado": rel["ignorado"],
                            "chave": rel.get("chave", 0),
                            "nivel_doc": rel.get("nivel_doc"),
                        }
                        st.rerun()
                    elif rel is not None:
                        st.error("Nenhuma pergunta encontrada neste ficheiro. Verifique se o documento "
                                 "segue o formato das fichas BabeliUM.")

    elif up is not None and up.name.lower().endswith(".xml"):
        with st.container(border=True):
            st.markdown(f"#### 🔁 Retomar ficha: {up.name}")
            modo = st.radio("O que fazer com a ficha atual?",
                            ["Substituir a ficha atual", "Acrescentar à ficha atual"],
                            index=0 if not ta.questions else 1, horizontal=True)
            if st.button("🔁 Abrir ficha", type="primary", width="stretch"):
                try:
                    meta, novas, avisos = parse_moodle_xml(up.getvalue())
                except ValueError as e:
                    st.error(str(e))
                    meta, novas, avisos = None, [], None
                if novas:
                    if modo.startswith("Substituir"):
                        nova_ta = TA(ta_id=new_id("ta"))
                        if meta:
                            nova_ta.ta_name = meta.get("ta_name", nova_ta.ta_name)
                            nova_ta.language = meta.get("language", nova_ta.language)
                            nova_ta.default_level = meta.get("default_level", nova_ta.default_level)
                            nova_ta.penalty = float(meta.get("penalty", nova_ta.penalty))
                        else:
                            nova_ta.ta_name = os.path.splitext(up.name)[0]
                        nova_ta.questions = novas
                        st.session_state.ta = nova_ta
                    else:
                        ta.questions.extend(novas)
                    st.session_state.imp_report = {
                        "titulo": f"{len(novas)} questões recuperadas de «{up.name}»"
                                  + ("" if meta else " (ficheiro Moodle XML externo)"),
                        "por_tipo": _contar_tipos(novas),
                        "rever": [f"**{q.title or q.ui_type}** — " + " ".join(q.import_notes)
                                  for q in novas if q.import_notes],
                        "ignorado": avisos or [],
                    }
                    st.rerun()
                elif avisos is not None:
                    st.error("Não foram encontradas perguntas neste ficheiro.")

    _mostrar_relatorio()


# ══════════════════════════════════════════════════════════════════
# GERADOR IA (pré-visualização)
# ══════════════════════════════════════════════════════════════════
def render_gerador_ia():
    st.title("✨ Assistente IA")
    st.caption(
        "Modo de pré-visualização — simula a futura integração com a API OpenAI. "
        "As perguntas geradas usam exemplos pedagógicos reais alinhados com os descritores QECR."
    )

    with st.container(border=True):
        st.markdown("#### Parâmetros de Geração")
        c1, c2 = st.columns(2)
        lingua = c1.selectbox("Língua", LINGUAS)
        nivel  = c2.selectbox("Nível QECR", NIVEIS, index=1)

        c3, c4 = st.columns(2)
        topico    = c3.text_input("Tópico / Tema", placeholder="Ex: Rotinas diárias, Viagens…")
        tipo_perg = c4.selectbox("Tipo de Pergunta", TIPOS_IA)

        st.markdown("---")

        with st.expander("ℹ️ Como funcionará a integração OpenAI?", expanded=False):
            st.markdown("""
            **Fase 2 — Motor RAG + OpenAI**

            O sistema enviará à API um *system prompt* contendo:
            - Os **descritores QECR** do nível selecionado
            - O **contexto do BabeliUM** (língua, tópico, tipo de exercício)
            - A **estrutura JSON esperada** para integração direta no carrinho

            *Por agora, o botão abaixo injeta um exemplo pedagógico real.*
            """)

        if st.button("🪄 Gerar e Adicionar ao Carrinho", type="primary", width="stretch"):
            with st.spinner("A simular geração IA…"):
                time.sleep(1.2)

            exemplo = obter_exemplo_ia(lingua, nivel, topico, tipo_perg)
            ctx = {"section": f"IA — {lingua}", "level": nivel, "competence": ""}
            linhas = [l for l in exemplo["enunciado"].split("\n") if l.strip()]
            instr, resto = (linhas[0], linhas[1:]) if linhas else ("", [])
            if exemplo.get("pares"):
                q = Question(qid=new_id("q"), ui_type="Associação (Matching)", moodle_type="matching",
                             prompt=exemplo["enunciado"], section=ctx["section"])
                q.meta.difficulty = nivel
                q.pairs = [MatchPair(new_id("p"), p["esquerda"], p["direita"]) for p in exemplo["pares"]]
                novas = [q]
            else:
                novas = classificar_bloco(instr, resto, [], ctx)
            for i, q in enumerate(novas, start=1):
                q.title = f"IA {nivel} {i}"
            ta.questions.extend(novas)
            st.success(f"✅ {len(novas)} questão(ões) de **{lingua} — {nivel}** adicionada(s) ao carrinho!")
            time.sleep(1)
            go("Triagem")


# ══════════════════════════════════════════════════════════════════
# VIEW: CONVERSOR PEAKIT -> MOODLE
# ══════════════════════════════════════════════════════════════════

def render_conversor_CSV():
    st.title("🔄 Conversor PEAKIT -> Moodle")
    
    with st.expander("📖 GUIA DE UTILIZAÇÃO: Como converter e importar"):
        st.markdown("""
        ### 1. No Portal PEAKIT
        * Exporte a listagem de inscritos em formato **CSV**.
        * Garanta que o ficheiro inclui as colunas: *ID*, *Nome*, *Email* e *Serviço Educativo*.

        ### 2. No BabeliUM Editor (Aqui)
        * Carregue o ficheiro no campo abaixo.
        * A aplicação separa automaticamente nomes próprio/apelido e identifica o curso.
        * **Verifique a tabela:** Se o nome do curso na coluna `course1` não coincidir com o *Shortname* do Moodle, corrija-o diretamente na célula da tabela.
        * Clique em **Descarregar CSV para Moodle**.

        ### 3. No MOODLE
        Vá a *Administração do Site > Utilizadores > Contas > Carregar utilizadores*:
        1. **Ficheiro:** Submeta o CSV que descarregou desta app.
        2. **Delimitador:** Selecione obrigatoriamente **Vírgula (,)**.
        3. **Posteriormente à importação - Senha de novo utilizador:** Selecione `Criar senha, se necessário, e enviar por e-mail`.
        4. **Forçar mudança de senha:** Selecione `Todos`.
        """)

    st.divider()

    uploaded_file = st.file_uploader("Selecione o ficheiro CSV do Peakit", type=["csv"])
    
    if uploaded_file:
        try:
            raw_data = uploaded_file.read()
            try:
                content = raw_data.decode('utf-8')
            except UnicodeDecodeError:
                content = raw_data.decode('latin-1')
            
            sep = ';' if ';' in content.split('\n')[0] else ','
            df = pd.read_csv(io.StringIO(content), sep=sep, header=None)
            df = df.dropna(how='all')

            if not str(df.iloc[0, 0]).isdigit():
                df = df.iloc[1:].reset_index(drop=True)
            
            def process_names(full_name):
                name = str(full_name).strip().replace('?', ' ') 
                parts = name.split(' ', 1)
                first = parts[0]
                last = parts[1] if len(parts) > 1 else ' '
                return first, last

            new_data = []
            for _, row in df.iterrows():
                if pd.isna(row[0]) or str(row[0]).strip() == "":
                    continue
                
                num_cols = len(row)
                idx_email = 2 
                if num_cols > 3 and "@" in str(row[3]):
                    idx_email = 3
                
                username = str(row[0]).strip().lower()
                
                if idx_email == 3:
                    fname = str(row[1]).strip()
                    lname = str(row[2]).strip()
                    email = str(row[3]).strip()
                    course = str(row[4]).strip() if num_cols > 4 else ""
                else:
                    fname, lname = process_names(row[1])
                    email = str(row[2]).strip()
                    course = str(row[3]).strip() if num_cols > 3 else ""

                new_data.append({
                    "username": username,
                    "firstname": fname,
                    "lastname": lname,
                    "email": email,
                    "course1": course,
                    "role1": "student"
                })
            
            df_moodle = pd.DataFrame(new_data).dropna(subset=['username', 'firstname'])
            
            st.success("✅ Ficheiro processado com sucesso!")
            
            df_final = st.data_editor(df_moodle, width="stretch", hide_index=True)
            
            csv_ready = df_final.to_csv(
                index=False, sep=',', encoding='utf-8', quoting=1, lineterminator='\n'
            )
            
            st.download_button(
                label="📥 Descarregar CSV para Moodle",
                data=csv_ready,
                file_name=f"moodle_inscricao_{time.strftime('%Y%m%d')}.csv",
                mime="text/csv",
                type="primary",
                width="stretch"
            )
            
        except Exception as e:
            st.error(f"Erro ao processar o ficheiro: {e}")

# ══════════════════════════════════════════════════════════════════
# ROUTER PRINCIPAL
# ══════════════════════════════════════════════════════════════════
view = st.session_state.view
if   view == "Dashboard":     render_editor_dashboard()
elif view == "Editor":        render_editor_questao()
elif view == "Exportar":      render_editor_exportar()
elif view == "Importar":      render_importar()
elif view == "Gerador_IA":    render_gerador_ia()
elif view == "Triagem":       render_triagem()
elif view == "Conversor_CSV": render_conversor_CSV()
else:                          render_editor_dashboard()
