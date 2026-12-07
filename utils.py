import uuid
import re
import html

# Gera um ID único (ex: "q_a1b2c3d4")
def new_id(prefix: str) -> str:
    return f"{prefix}_{uuid.uuid4().hex[:10]}"

# Lacuna no editor: "[ ]" (também aceita "[]" ou "[   ]")
GAP_RE = re.compile(r"\[\s*\]")

# Conta quantas lacunas existem no texto
def count_gaps(text: str) -> int:
    return len(GAP_RE.findall(text or ""))

# Divide o texto pelas lacunas
def split_gaps(text: str):
    return GAP_RE.split(text or "")

# Prepara texto para XML (substitui & < > " ')
def escape_xml(s: str) -> str:
    if s is None:
        return ""
    return (str(s).replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
            .replace("'", "&apos;"))

# Texto simples -> HTML (mantém as quebras de linha no Moodle)
def text_to_html(s: str) -> str:
    if not s:
        return ""
    return html.escape(str(s), quote=False).replace("\r\n", "\n").replace("\n", "<br>")

# Protege o conteúdo de um bloco CDATA
def cdata(s: str) -> str:
    return "<![CDATA[" + str(s or "").replace("]]>", "]]]]><![CDATA[>") + "]]>"

# Caracteres especiais do formato Cloze do Moodle: } # ~ / " \
_CLOZE_SPECIAL = re.compile(r'([}#~/"\\])')

def cloze_escape(s: str) -> str:
    return _CLOZE_SPECIAL.sub(r"\\\1", html.escape(str(s or "").strip(), quote=False))

def cloze_unescape(s: str) -> str:
    return html.unescape(re.sub(r"\\([}#~/\"\\])", r"\1", s or ""))

# HTML -> texto simples (usado ao reimportar XML)
def html_to_text(s: str) -> str:
    if not s:
        return ""
    s = re.sub(r"(?i)<br\s*/?>", "\n", s)
    s = re.sub(r"(?i)</p\s*>\s*<p[^>]*>", "\n", s)
    s = re.sub(r"(?i)</?(p|div)[^>]*>", "", s)
    s = re.sub(r"<[^>]+>", "", s)
    return html.unescape(s).strip()
