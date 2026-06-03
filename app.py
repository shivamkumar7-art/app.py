import os
import re
import tempfile
import shutil
from io import BytesIO
from pathlib import Path

from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename
from docx import Document
from docx.oxml.ns import qn

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024  # 30 MB

# ---------------- KrutiDev / legacy Hindi -> Unicode converter ----------------

KRUTI_FIND = [
    "ñ","Q+Z","sas","aa",")Z","ZZ","‘","’","“","”",
    "å", "ƒ", "„", "…", "†", "‡", "ˆ", "‰", "Š", "‹",
    "¶+", "d+", "[+k","[+", "x+", "T+", "t+", "M+", "<+", "Q+", ";+", "j+", "u+",
    "Ùk", "Ù", "Dr", "–", "—","é","™","=kk","f=k",
    "à", "á", "â", "ã", "ºz", "º", "í", "{k", "{", "=", "«",
    "Nî", "Vî", "Bî", "Mî", "<î", "|", "K", "}",
    "J", "Vª", "Mª", "<ªª", "Nª", "Ø", "Ý", "nzZ", "æ", "ç", "Á", "xz", "#", ":",
    "v‚","vks", "vkS", "vk", "v", "b±", "Ã", "bZ", "b", "m", "Å", ",s", ",", "_",
    "ô", "d", "Dk", "D", "[k", "[", "x","Xk", "X", "Ä", "?k", "?", "³",
    "pkS", "p", "Pk", "P", "N", "t", "Tk", "T", ">", "÷", "¥",
    "ê", "ë", "V", "B", "ì", "ï", "M+", "<+", "M", "<", ".k", ".",
    "r", "Rk", "R", "Fk", "F", ")", "n", "/k", "èk", "/", "Ë", "è", "u", "Uk", "U",
    "i", "Ik", "I", "Q", "¶", "c", "Ck", "C", "Hk", "H", "e", "Ek", "E",
    ";", "¸", "j", "y", "Yk", "Y", "G", "o", "Ok", "O",
    "'k", "'", "\"k", "\"", "l", "Lk", "L", "g",
    "È", "z",
    "Ì", "Í", "Î", "Ï", "Ñ", "Ò", "Ó", "Ô", "Ö", "Ø", "Ù","Ük", "Ü",
    "‚", "ks", "kS", "k", "h", "q", "w", "`", "s", "S",
    "a", "¡", "%", "W", "•", "·", "∙", "·", "~j", "~", "\\","+"," ः",
    "^", "*", "Þ", "ß", "(", "¼", "½", "¿", "À", "¾", "A", "-", "&", "&", "Œ", "]","~ ","@"
]

KRUTI_REPLACE = [
    "॰","QZ+","sa","a","र्द्ध","Z","\"","\"","'","'",
    "०", "१", "२", "३", "४", "५", "६", "७", "८", "९",
    "फ़्", "क़", "ख़", "ख़्", "ग़", "ज़्", "ज़", "ड़", "ढ़", "फ़", "य़", "ऱ", "ऩ",
    "त्त", "त्त्", "क्त", "दृ", "कृ","न्न","न्न्","=k","f=",
    "ह्न", "ह्य", "हृ", "ह्म", "ह्र", "ह्", "द्द", "क्ष", "क्ष्", "त्र", "त्र्",
    "छ्य", "ट्य", "ठ्य", "ड्य", "ढ्य", "द्य", "ज्ञ", "द्व",
    "श्र", "ट्र", "ड्र", "ढ्र", "छ्र", "क्र", "फ्र", "र्द्र", "द्र", "प्र", "प्र", "ग्र", "रु", "रू",
    "ऑ", "ओ", "औ", "आ", "अ", "ईं", "ई", "ई", "इ", "उ", "ऊ", "ऐ", "ए", "ऋ",
    "क्क", "क", "क", "क्", "ख", "ख्", "ग", "ग", "ग्", "घ", "घ", "घ्", "ङ",
    "चै", "च", "च", "च्", "छ", "ज", "ज", "ज्", "झ", "झ्", "ञ",
    "ट्ट", "ट्ठ", "ट", "ठ", "ड्ड", "ड्ढ", "ड़", "ढ़", "ड", "ढ", "ण", "ण्",
    "त", "त", "त्", "थ", "थ्", "द्ध", "द", "ध", "ध", "ध्", "ध्", "ध्", "न", "न", "न्",
    "प", "प", "प्", "फ", "फ्", "ब", "ब", "ब्", "भ", "भ्", "म", "म", "म्",
    "य", "य्", "र", "ल", "ल", "ल्", "ळ", "व", "व", "व्",
    "श", "श्", "ष", "ष्", "स", "स", "स्", "ह",
    "ीं", "्र",
    "द्द", "ट्ट","ट्ठ","ड्ड","कृ","भ","्य","ड्ढ","झ्","क्र","त्त्","श","श्",
    "ॉ", "ो", "ौ", "ा", "ी", "ु", "ू", "ृ", "े", "ै",
    "ं", "ँ", "ः", "ॅ", "ऽ", "ऽ", "ऽ", "ऽ", "्र", "्", "?", "़",":",
    "‘", "’", "“", "”", ";", "(", ")", "{", "}", "=", "।", ".", "-", "µ", "॰", ",","् ","/"
]

DEVANAGARI_RE = re.compile(r"[\u0900-\u097F]")
KRUTI_FONT_MARKERS = ("kruti", "krutidev", "kruti dev", "devlys", "chanakya")
KRUTI_HINT_RE = re.compile(
    r"(\b(?:dk|esa|ls|gS|dh|ij|rFkk|vkSj|uhps|fn,|x,|fodYi|mÙkj|pqfu|fuEufyf|vfHk|ç|Ø)\b|[‚ÙçØª¶¼½¾])"
)

ELEMENTS = {
    "H","He","Li","Be","B","C","N","O","F","Ne","Na","Mg","Al","Si","P","S","Cl","Ar","K","Ca","Sc","Ti","V","Cr","Mn","Fe","Co","Ni","Cu","Zn","Ga","Ge","As","Se","Br","Kr","Rb","Sr","Y","Zr","Nb","Mo","Tc","Ru","Rh","Pd","Ag","Cd","In","Sn","Sb","Te","I","Xe","Cs","Ba","La","Ce","Pr","Nd","Pm","Sm","Eu","Gd","Tb","Dy","Ho","Er","Tm","Yb","Lu","Hf","Ta","W","Re","Os","Ir","Pt","Au","Hg","Tl","Pb","Bi","Po","At","Rn","Fr","Ra","Ac","Th","Pa","U","Np","Pu","Am","Cm","Bk","Cf","Es","Fm","Md","No","Lr","Rf","Db","Sg","Bh","Hs","Mt","Ds","Rg","Cn","Nh","Fl","Mc","Lv","Ts","Og"
}
ACRONYMS = {"STP", "IUPAC", "DNA", "RNA", "EDTA", "BOD", "COD", "TLC", "HPLC"}
SUB_SUP = "₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻³²"


def normalize_protected_token(token: str) -> str:
    return token.replace("¼", "(").replace("½", ")").replace("¾", "=")


def can_parse_as_elements(letters: str) -> bool:
    if not letters:
        return False
    i = 0
    found = False
    while i < len(letters):
        if not letters[i].isupper():
            return False
        sym = letters[i]
        if i + 1 < len(letters) and letters[i + 1].islower():
            two = letters[i:i+2]
            if two in ELEMENTS:
                i += 2
                found = True
                continue
        if sym in ELEMENTS:
            i += 1
            found = True
            continue
        return False
    return found


def is_formula_like(token: str) -> bool:
    t = normalize_protected_token(token).strip("[]{}.,;:")
    if not t:
        return False
    if t in ACRONYMS:
        return True
    if any(ch in t for ch in "Δ°⇌=<>≤≥"):
        return True
    if re.fullmatch(r"[A-D]-[IVX]+", t):
        return True
    if re.fullmatch(r"\([A-D]\)", t):
        return True
    t_for_letters = re.sub(r"\((?:g|s|l|aq)\)", "", t, flags=re.IGNORECASE)
    letters_only = re.sub(r"[^A-Za-z]", "", t_for_letters)
    if not letters_only:
        return False
    has_upper = any(c.isupper() for c in letters_only)
    if not has_upper:
        return False
    if t in ELEMENTS:
        return True
    if re.fullmatch(r"[A-Z]{2,6}", t):
        return True
    if re.fullmatch(r"\d*[A-Z][A-Z0-9]*(?:\((?:g|s|l|aq)\))?", t):
        return True
    if any(c.isdigit() for c in t) or any(c in SUB_SUP for c in t) or any(c in "()+-–−·" for c in t):
        if can_parse_as_elements(letters_only) or re.fullmatch(r"[A-Z0-9()]+", re.sub(r"[₀-₉⁰-⁹⁺⁻³²+\-–−·.]", "", t)):
            return True
    if can_parse_as_elements(letters_only) and len(letters_only) <= 8:
        return True
    return False


def protect_special_tokens(text: str):
    protected = []

    def add(token: str) -> str:
        placeholder = chr(0xE000 + len(protected))
        protected.append(normalize_protected_token(token))
        return placeholder

    def sub_pattern(pattern: str, s: str, flags=0, filter_func=None):
        regex = re.compile(pattern, flags)

        def repl(m):
            token = m.group(0)
            if filter_func and not filter_func(token):
                return token
            return add(token)

        return regex.sub(repl, s)

    # Protect mixed science/English notation before glyph conversion.
    # Important: protect these BEFORE plain numbers, otherwise patterns like
    # Z = 38 get split and the KrutiDev glyph "=" becomes त्र.
    text = sub_pattern(r"(?<![A-Za-z])(?:s|p|d|f)\s*[-–—.]\s*(?=Cy)", text)  # s-/p-/d-/f-block prefix
    text = sub_pattern(r"(?<=\bZ\s)[=¾](?=\s*\d)", text)  # Z = 38 / Z ¾ 38
    text = sub_pattern(r"(?<=\s)[=¾](?=\s)", text)  # spaced equals sign as operator

    # Protect numbering/option labels and plain numeric values before glyph conversion.
    # This prevents question numbers like 54. and options like (1) from becoming Hindi glyphs
    # when a full paragraph contains mixed normal-font numbers + KrutiDev Hindi.
    text = sub_pattern(r"(?<!\w)\d+\.(?!\d)", text)
    text = sub_pattern(r"\(\d+\)", text)
    text = sub_pattern(r"\b\d+(?:\.\d+)?\b", text)
    text = sub_pattern(r"\b[A-Z]{1,4}(?=\s*:)", text)
    text = sub_pattern(r"[–—%⇌→←]", text)
    text = sub_pattern(r"(?<=\s)\+(?=\s)", text)

    text = sub_pattern(r"\[[A-Za-z0-9¼½().+\-–−\s]+\][0-9₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻+\-–−]*", text)
    text = sub_pattern(r"\b[A-Za-zΔ][A-Za-z0-9Δ°₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻+\-–−]*\s*(?:=|¾|<|>|≤|≥)\s*[0-9.]+(?:\s*(?:[A-Za-zµ%°]+|[+\-–−][0-9]+))*", text)
    text = sub_pattern(r"\b[A-D]-(?:I|II|III|IV|V|VI|VII|VIII|IX|X)\b", text)
    text = sub_pattern(r"\([A-D]\)", text)
    text = sub_pattern(r"(?<=-)(?:I|II|III|IV|V|VI|VII|VIII|IX|X)\b", text)
    text = sub_pattern(r"\b\d+(?:\.\d+)?\s*(?:K|V|M|L|g|J|mol(?:[\-–−][0-9]+)?|K[\-–−][0-9]+)\b", text)
    text = sub_pattern(r"(?<![A-Za-z])\d*[A-Z][A-Za-z0-9₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻+\-–−·°]*(?:\((?:g|s|l|aq)\))?(?![A-Za-zª;])", text, filter_func=is_formula_like)

    token_re = r"(?<![A-Za-z])(?:\d*[A-ZΔ][A-Za-z0-9₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻+\-–−·°().]*)(?![A-Za-zª;])"
    text = sub_pattern(token_re, text, filter_func=is_formula_like)
    return text, protected


def restore_special_tokens(text: str, protected) -> str:
    for i, token in enumerate(protected):
        text = text.replace(chr(0xE000 + i), token)
    return text



def build_kruti_map():
    """Create a longest-match map for KrutiDev glyph tokens.

    Important: the old converter moved every `f` only one character forward.
    That breaks combined KrutiDev tokens like fHk -> भि and fØ -> क्रि,
    producing invalid Unicode sequences such as भ्िा. This parser keeps
    those clusters together.
    """
    mapping = {}
    for src, dst in zip(KRUTI_FIND, KRUTI_REPLACE):
        if src and src not in mapping:
            mapping[src] = dst
    # These are handled specially, not as ordinary replacements.
    mapping.pop('f', None)
    mapping.pop('Z', None)
    mapping.pop(':', None)
    mapping.setdefault('ä', 'क्त')
    return mapping


KRUTI_MAP = build_kruti_map()
KRUTI_KEYS = sorted(KRUTI_MAP.keys(), key=len, reverse=True)
RAW_MATRAS_FOR_REPH = sorted([
    'ks', 'kS', '‚', 'k', 'h', 'q', 'w', '`', 's', 'S', 'a', '¡', '%', 'W', '·', '~ '
], key=len, reverse=True)


def preprocess_reph_z(text: str) -> str:
    """Handle KrutiDev Z reph marker by moving raw j~ before the base glyph.

    Example: iwoZ -> iwj~o -> पूर्व after glyph conversion.
    """
    while 'Z' in text:
        pos = text.find('Z')
        prefix = text[:pos]
        suffix = text[pos + 1:]

        # Move before vowel matra if the base consonant has one after it.
        matra_len = 0
        for matra in RAW_MATRAS_FOR_REPH:
            if prefix.endswith(matra):
                matra_len = len(matra)
                break

        insert_at = max(0, len(prefix) - matra_len - 1)
        text_without_z = prefix + suffix
        text = text_without_z[:insert_at] + 'j~' + text_without_z[insert_at:]
    return text


def match_kruti_token(text: str, index: int):
    """Return (unicode, next_index) using longest KrutiDev token match."""
    for key in KRUTI_KEYS:
        if text.startswith(key, index):
            return KRUTI_MAP[key], index + len(key)
    return text[index], index + 1


def convert_krutidev_segment(segment: str) -> str:
    """Convert one protected-free KrutiDev segment to Unicode."""
    if not segment:
        return segment

    segment = preprocess_reph_z(segment)
    out = []
    i = 0
    n = len(segment)

    while i < n:
        ch = segment[i]

        # ':' is real punctuation in many question lines (gS:, I:, A:),
        # but in KrutiDev it is also used for रू at the start of words like :i=रूप, :ch=रूबी.
        if ch == ':':
            prev = segment[i - 1] if i > 0 else ' '
            nxt = segment[i + 1] if i + 1 < n else ''
            if (i == 0 or prev.isspace() or prev in '([{') and nxt and (nxt.islower() or nxt in 'pcmi'):
                out.append('रू')
            else:
                out.append(':')
            i += 1
            continue

        # KrutiDev pre-base short-i marker. Convert next full glyph token,
        # then append Unicode vowel sign ि. This fixes fHk/fØ/f= etc.
        if ch == 'f':
            if i + 1 < n:
                uni, j = match_kruti_token(segment, i + 1)
                # If the first glyph is a half-consonant, consume the following
                # glyph(s) as the same cluster. Example: fLFk -> स्थि, not स्िथ.
                while uni.endswith('्') and j < n:
                    uni2, j2 = match_kruti_token(segment, j)
                    uni += uni2
                    j = j2
                out.append(uni + 'ि')
                i = j
            else:
                out.append('ि')
                i += 1
            continue

        uni, j = match_kruti_token(segment, i)
        out.append(uni)
        i = j

    converted = ''.join(out)

    # Clean up common invalid sequences created by unusual legacy typing.
    converted = converted.replace('्ि', '्') if False else converted
    converted = re.sub(r'\u093f\u093e', '\u093f', converted)  # िा -> ि, safety only
    return converted


def krutidev_to_unicode(text: str) -> str:
    if not text:
        return text

    text, protected = protect_special_tokens(text)

    # Convert around protected placeholders. Private-use placeholders must be
    # restored unchanged so formulas/numbers like NH3, ΔG°, H2SO4 remain safe.
    pieces = []
    current = []
    for ch in text:
        if 0xE000 <= ord(ch) <= 0xF8FF:
            if current:
                pieces.append(convert_krutidev_segment(''.join(current)))
                current = []
            pieces.append(ch)
        else:
            current.append(ch)
    if current:
        pieces.append(convert_krutidev_segment(''.join(current)))

    text = ''.join(pieces)
    text = restore_special_tokens(text, protected)
    return text

def has_kruti_font(run) -> bool:
    names = []
    try:
        if run.font.name:
            names.append(run.font.name)
    except Exception:
        pass

    try:
        if run.style and run.style.font and run.style.font.name:
            names.append(run.style.font.name)
    except Exception:
        pass

    try:
        rPr = run._element.rPr
        if rPr is not None and rPr.rFonts is not None:
            for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                val = rPr.rFonts.get(qn(f"w:{attr}"))
                if val:
                    names.append(val)
    except Exception:
        pass

    joined = " ".join(names).lower()
    return any(marker in joined for marker in KRUTI_FONT_MARKERS)


def looks_like_legacy_hindi(text: str) -> bool:
    if not text or DEVANAGARI_RE.search(text):
        return False

    letters = sum(1 for c in text if c.isalpha())
    if letters < 3:
        return False

    return bool(KRUTI_HINT_RE.search(text))


def set_unicode_font(run, font_name="Mangal"):
    try:
        run.font.name = font_name
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()

        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            rFonts.set(qn(f"w:{attr}"), font_name)
    except Exception:
        pass


def iter_paragraphs(container):
    for p in getattr(container, "paragraphs", []):
        yield p

    for table in getattr(container, "tables", []):
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def run_has_non_text_content(run) -> bool:
    """Return True for inline images, drawings, objects, equations etc.
    We avoid changing such runs so diagrams/images stay untouched.
    """
    try:
        for child in run._element:
            tag = child.tag.lower()
            if any(x in tag for x in (
                'drawing', 'pict', 'object', 'oleobject', 'omath', 'fldchar', 'instrtext'
            )):
                return True
    except Exception:
        pass
    return False


def paragraph_has_non_text_content(para) -> bool:
    return any(run_has_non_text_content(run) for run in para.runs)


def convert_runs_fallback(para, auto_detect=True, force=False, font_name="Mangal"):
    """Fallback mode for paragraphs containing images/equations.
    It preserves non-text content and only converts safe text runs.
    """
    converted_count = 0
    unchanged_count = 0

    for run in para.runs:
        if run_has_non_text_content(run):
            unchanged_count += 1
            continue

        original = run.text
        if not original or DEVANAGARI_RE.search(original):
            unchanged_count += 1
            continue

        should_convert = force or has_kruti_font(run) or (auto_detect and looks_like_legacy_hindi(original))
        if should_convert:
            converted = krutidev_to_unicode(original)
            if converted != original:
                run.text = converted
                set_unicode_font(run, font_name)
                converted_count += 1
            else:
                unchanged_count += 1
        else:
            unchanged_count += 1

    return converted_count, unchanged_count


def convert_plain_paragraph(para, auto_detect=True, force=False, font_name="Mangal"):
    """Convert an entire paragraph as one text block.

    This fixes the common QBG/TinyMCE problem where Word splits KrutiDev
    syllables across many runs/spans. If half letters or matras are split across
    runs, browsers can show dotted circles like ◌. Converting the whole paragraph
    and storing it in one run makes the pasted text clean Unicode.
    """
    if not para.runs:
        return 0, 0

    if paragraph_has_non_text_content(para):
        return convert_runs_fallback(para, auto_detect=auto_detect, force=force, font_name=font_name)

    full_text = ''.join(run.text for run in para.runs)
    if not full_text or DEVANAGARI_RE.search(full_text):
        return 0, len(para.runs)

    should_convert = force or any(has_kruti_font(run) for run in para.runs) or (auto_detect and looks_like_legacy_hindi(full_text))
    if not should_convert:
        return 0, len(para.runs)

    converted = krutidev_to_unicode(full_text)
    if converted == full_text:
        return 0, len(para.runs)

    # Put clean Unicode text into the first text run and clear the rest.
    # This removes Word's internal formatting splits, which are the main cause
    # of dotted-circle/half-letter display in QBG after paste.
    first = para.runs[0]
    first.text = converted
    set_unicode_font(first, font_name)
    for run in para.runs[1:]:
        run.text = ''

    return 1, max(0, len(para.runs) - 1)


def convert_docx(input_path: str, output_path: str, auto_detect=True, force=False, font_name="Mangal"):
    doc = Document(input_path)
    stats = {"converted_paragraphs": 0, "unchanged_runs": 0}

    containers = [doc]
    for section in doc.sections:
        containers.extend([
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ])

    seen = set()

    for container in containers:
        key = id(container)
        if key in seen:
            continue

        seen.add(key)

        for para in iter_paragraphs(container):
            converted_count, unchanged_count = convert_plain_paragraph(
                para,
                auto_detect=auto_detect,
                force=force,
                font_name=font_name,
            )
            stats["converted_paragraphs"] += converted_count
            stats["unchanged_runs"] += unchanged_count

    doc.save(output_path)
    return stats


PAGE = """
<!doctype html>
<html lang="hi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>QBG Unicode Converter</title>
  <style>
    :root {
      --black: #070707;
      --black-2: #101010;
      --panel: rgba(20, 20, 20, .92);
      --panel-2: rgba(255, 255, 255, .045);
      --gold: #d4af37;
      --gold-2: #ffd36a;
      --gold-3: #8a6a13;
      --text: #fff8e8;
      --muted: #b8aa86;
      --line: rgba(212, 175, 55, .32);
      --success-bg: rgba(28, 113, 74, .15);
      --success-border: rgba(58, 190, 128, .45);
      --success-text: #aaf0ca;
      --error-bg: rgba(156, 42, 42, .16);
      --error-border: rgba(255, 114, 114, .45);
      --error-text: #ffb4b4;
    }

    * { box-sizing: border-box; }

    body {
      font-family: Inter, Segoe UI, Arial, sans-serif;
      margin: 0;
      min-height: 100vh;
      color: var(--text);
      background:
        radial-gradient(circle at 14% 8%, rgba(255, 211, 106, .22), transparent 28%),
        radial-gradient(circle at 88% 14%, rgba(212, 175, 55, .18), transparent 30%),
        linear-gradient(135deg, #020202 0%, #10100f 52%, #000 100%);
      overflow-x: hidden;
    }

    body::before {
      content: "";
      position: fixed;
      inset: 0;
      pointer-events: none;
      opacity: .12;
      background-image:
        linear-gradient(rgba(255,255,255,.05) 1px, transparent 1px),
        linear-gradient(90deg, rgba(255,255,255,.05) 1px, transparent 1px);
      background-size: 44px 44px;
      mask-image: radial-gradient(circle at center, black, transparent 76%);
    }

    .shell {
      width: min(1120px, calc(100% - 28px));
      margin: 28px auto 44px;
      position: relative;
      z-index: 1;
    }

    .topbar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 14px;
      margin-bottom: 18px;
    }

    .brand {
      display: flex;
      align-items: center;
      gap: 12px;
      font-weight: 900;
      letter-spacing: .3px;
    }

    .logo {
      width: 46px;
      height: 46px;
      border-radius: 14px;
      display: grid;
      place-items: center;
      color: #080808;
      background: linear-gradient(135deg, var(--gold-2), var(--gold), #9f7815);
      box-shadow: 0 0 35px rgba(212,175,55,.35), inset 0 1px 0 rgba(255,255,255,.55);
      font-size: 22px;
    }

    .tag {
      color: var(--gold-2);
      border: 1px solid var(--line);
      background: rgba(212,175,55,.08);
      padding: 8px 12px;
      border-radius: 999px;
      font-size: 13px;
      white-space: nowrap;
    }

    .hero {
      border: 1px solid var(--line);
      background: linear-gradient(145deg, rgba(25,25,25,.96), rgba(9,9,9,.92));
      border-radius: 28px;
      padding: 28px;
      box-shadow: 0 24px 70px rgba(0,0,0,.55), inset 0 1px 0 rgba(255,255,255,.06);
      position: relative;
      overflow: hidden;
    }

    .hero::after {
      content: "";
      position: absolute;
      width: 420px;
      height: 420px;
      right: -160px;
      top: -180px;
      background: radial-gradient(circle, rgba(255,211,106,.28), transparent 62%);
      pointer-events: none;
    }

    .hero-grid {
      display: grid;
      grid-template-columns: 1.1fr .9fr;
      gap: 26px;
      position: relative;
      z-index: 1;
    }

    h1 {
      margin: 0 0 12px;
      font-size: clamp(30px, 5vw, 56px);
      line-height: 1.05;
      letter-spacing: -1.4px;
    }

    .gold-text {
      background: linear-gradient(90deg, var(--gold-2), var(--gold), #fff1b8);
      -webkit-background-clip: text;
      background-clip: text;
      color: transparent;
    }

    .subtitle {
      color: #d7c9a5;
      font-size: 16px;
      line-height: 1.7;
      max-width: 740px;
      margin: 0;
    }

    .features {
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 12px;
      margin-top: 22px;
    }

    .feature {
      border: 1px solid rgba(212,175,55,.22);
      background: rgba(255,255,255,.04);
      border-radius: 16px;
      padding: 13px;
      color: #f8edcc;
      font-weight: 700;
      font-size: 13px;
    }

    .feature span {
      display: block;
      color: var(--muted);
      font-weight: 500;
      margin-top: 5px;
      line-height: 1.4;
    }

    .status-card {
      border: 1px solid rgba(212,175,55,.3);
      border-radius: 22px;
      padding: 18px;
      background: linear-gradient(180deg, rgba(212,175,55,.13), rgba(255,255,255,.035));
      min-height: 100%;
      box-shadow: inset 0 1px 0 rgba(255,255,255,.08);
    }

    .status-card h3 { margin: 0 0 12px; color: var(--gold-2); }
    .status-line { display: flex; align-items: center; gap: 10px; margin: 14px 0; color: #f4ead0; }
    .dot { width: 10px; height: 10px; border-radius: 999px; background: var(--gold); box-shadow: 0 0 16px var(--gold); }
    .mini { color: var(--muted); font-size: 13px; line-height: 1.6; }

    .main-grid {
      display: grid;
      grid-template-columns: 1fr;
      gap: 20px;
      margin-top: 22px;
    }

    .box {
      border: 1px solid var(--line);
      border-radius: 24px;
      padding: 24px;
      background: var(--panel);
      box-shadow: 0 18px 50px rgba(0,0,0,.38), inset 0 1px 0 rgba(255,255,255,.05);
    }

    .box-head {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 14px;
      margin-bottom: 16px;
    }

    h2 { margin: 0; font-size: 22px; letter-spacing: -.3px; }
    .muted { color: var(--muted); font-size: 14px; }
    .small { font-size: 13px; }

    .step-badge {
      min-width: 36px;
      height: 36px;
      border-radius: 12px;
      display: grid;
      place-items: center;
      color: #111;
      background: linear-gradient(135deg, var(--gold-2), var(--gold));
      font-weight: 900;
    }

    label { display: block; margin: 14px 0 8px; font-weight: 800; color: #fff3cd; }

    input[type=text], textarea {
      width: 100%;
      padding: 13px 14px;
      border: 1px solid rgba(212,175,55,.35);
      border-radius: 14px;
      font-size: 15px;
      background: #0e0e0e;
      color: var(--text);
      outline: none;
      transition: .18s ease;
    }

    input[type=text]:focus, textarea:focus {
      border-color: var(--gold-2);
      box-shadow: 0 0 0 4px rgba(212,175,55,.12);
    }

    textarea { min-height: 135px; font-size: 16px; resize: vertical; line-height: 1.6; }

    .drop-zone {
      border: 2px dashed rgba(255,211,106,.62);
      border-radius: 22px;
      padding: 38px 20px;
      text-align: center;
      background:
        linear-gradient(180deg, rgba(212,175,55,.10), rgba(255,255,255,.03)),
        #0b0b0b;
      transition: .18s ease;
      cursor: pointer;
      user-select: none;
      position: relative;
      overflow: hidden;
    }

    .drop-zone::before {
      content: "";
      position: absolute;
      inset: 12px;
      border: 1px solid rgba(212,175,55,.12);
      border-radius: 17px;
      pointer-events: none;
    }

    .drop-zone.dragover {
      border-color: var(--gold-2);
      background: linear-gradient(180deg, rgba(255,211,106,.18), rgba(255,255,255,.055)), #111;
      transform: translateY(-2px);
      box-shadow: 0 18px 38px rgba(212,175,55,.18);
    }

    .drop-icon {
      width: 72px;
      height: 72px;
      border-radius: 22px;
      display: grid;
      place-items: center;
      margin: 0 auto 14px;
      font-size: 34px;
      background: linear-gradient(135deg, rgba(255,211,106,.18), rgba(212,175,55,.08));
      border: 1px solid rgba(212,175,55,.25);
    }

    .drop-title { font-size: 21px; font-weight: 950; margin-bottom: 7px; }
    .file-input { display: none; }

    .file-name {
      margin: 16px auto 0;
      padding: 12px 14px;
      border-radius: 14px;
      background: rgba(212,175,55,.11);
      border: 1px solid rgba(212,175,55,.25);
      color: #ffe7a0;
      display: none;
      word-break: break-word;
      max-width: 760px;
    }

    .row {
      display:flex;
      gap: 16px;
      flex-wrap: wrap;
      align-items: center;
      margin-top: 12px;
    }

    .check-label {
      display: inline-flex;
      align-items: center;
      gap: 9px;
      font-weight: 700;
      margin: 0;
      color: #efe2bd;
    }

    .check-label input { accent-color: var(--gold); }

    button {
      border: 0;
      padding: 13px 20px;
      border-radius: 14px;
      font-weight: 950;
      cursor: pointer;
      font-size: 15px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 9px;
      transition: .18s ease;
    }

    .primary-btn {
      color: #0a0a0a;
      background: linear-gradient(135deg, var(--gold-2), var(--gold), #b8891c);
      box-shadow: 0 12px 28px rgba(212,175,55,.24), inset 0 1px 0 rgba(255,255,255,.55);
    }

    .primary-btn:hover { transform: translateY(-1px); filter: brightness(1.06); }

    .secondary-btn {
      color: var(--gold-2);
      background: rgba(255,255,255,.035);
      border: 1px solid rgba(212,175,55,.34);
    }

    .secondary-btn:hover { background: rgba(212,175,55,.10); transform: translateY(-1px); }

    .actions { margin-top: 18px; display: flex; gap: 12px; flex-wrap: wrap; align-items: center; }

    .ok, .err {
      padding: 13px 14px;
      border-radius: 14px;
      margin: 16px 0;
      font-weight: 700;
    }

    .ok { background: var(--success-bg); border: 1px solid var(--success-border); color: var(--success-text); }
    .err { background: var(--error-bg); border: 1px solid var(--error-border); color: var(--error-text); }

    .footer-note {
      margin-top: 20px;
      text-align: center;
      color: #9f936e;
      font-size: 12px;
    }

    @media (max-width: 860px) {
      .hero-grid { grid-template-columns: 1fr; }
      .features { grid-template-columns: 1fr; }
      .topbar { align-items: flex-start; flex-direction: column; }
      .hero, .box { padding: 20px; border-radius: 22px; }
    }
  </style>
</head>
<body>
  <div class="shell">
    <div class="topbar">
      <div class="brand">
        <div class="logo">अ</div>
        <div>
          <div>QBG Unicode Studio</div>
          <div class="muted small">KrutiDev/Legacy Hindi Conversion Tool</div>
        </div>
      </div>
      <div class="tag">⚡ Fast DOCX Converter</div>
    </div>

    <section class="hero">
      <div class="hero-grid">
        <div>
          <h1>KrutiDev से <span class="gold-text">Clean Unicode Hindi</span></h1>
          <p class="subtitle">Word DOCX को drag & drop करें और QBG-ready Unicode Hindi file download करें. Questions, options और tables preserve रहेंगे; images/diagrams untouched रहेंगे.</p>
          <div class="features">
            <div class="feature">📄 DOCX Upload <span>Drag & drop support</span></div>
            <div class="feature">🔒 Safe Convert <span>Numbers/formulas protect</span></div>
            <div class="feature">✅ QBG Ready <span>Direct paste Unicode Hindi</span></div>
          </div>
        </div>
        <div class="status-card">
          <h3>Tool Status</h3>
          <div class="status-line"><span class="dot"></span><span>Converter online and ready</span></div>
          <div class="status-line"><span class="dot"></span><span>Auto-detect legacy Hindi enabled</span></div>
          <div class="status-line"><span class="dot"></span><span>Output font: Mangal / Unicode</span></div>
          <p class="mini">Tip: पहले Auto-detect mode से convert करें. Force option केवल तब use करें जब font info missing हो.</p>
        </div>
      </div>
    </section>

    {% if message %}<div class="ok">{{ message }}</div>{% endif %}
    {% if error %}<div class="err">{{ error }}</div>{% endif %}

    <div class="main-grid">
      <section class="box">
        <div class="box-head">
          <div>
            <h2>Word file convert करें</h2>
            <div class="muted">DOCX file drop करें, conversion के बाद download automatically start होगा.</div>
          </div>
          <div class="step-badge">1</div>
        </div>

        <form id="docxForm" action="/convert-docx" method="post" enctype="multipart/form-data">
          <input id="fileInput" class="file-input" type="file" name="file" accept=".docx" required>

          <div id="dropZone" class="drop-zone" tabindex="0" role="button" aria-label="DOCX file upload area">
            <div class="drop-icon">📄</div>
            <div class="drop-title">DOCX file यहाँ drag & drop करें</div>
            <div class="muted">या file choose करने के लिए click करें</div>
            <div id="fileName" class="file-name"></div>
          </div>

          <label>Unicode font name</label>
          <input type="text" name="font" value="Mangal">

          <div class="row">
            <label class="check-label"><input type="checkbox" name="auto" checked> Auto-detect legacy Hindi runs</label>
            <label class="check-label"><input type="checkbox" name="force"> Force convert all non-Unicode text</label>
          </div>

          <p class="muted small">Recommended: Auto-detect ON रखें. Force option से chemical/formula text पर extra conversion risk हो सकता है.</p>

          <div class="actions">
            <button class="primary-btn" type="submit">✨ Convert DOCX</button>
            <button type="button" id="clearBtn" class="secondary-btn">Clear file</button>
            <span id="statusText" class="muted small"></span>
          </div>
        </form>
      </section>

      <section class="box">
        <div class="box-head">
          <div>
            <h2>Quick text test</h2>
            <div class="muted">Single question/line test करने के लिए KrutiDev text paste करें.</div>
          </div>
          <div class="step-badge">2</div>
        </div>

        <form action="/convert-text" method="post">
          <label>KrutiDev/legacy text</label>
          <textarea name="text" placeholder="uhps fn, x, fodYiksa esa ls lgh mÙkj pqfu,">{{ input_text or '' }}</textarea>
          <div class="actions"><button class="primary-btn" type="submit">Convert Text</button></div>
        </form>

        {% if output_text %}
          <label>Unicode output</label>
          <textarea readonly>{{ output_text }}</textarea>
        {% endif %}
      </section>
    </div>

    <div class="footer-note">Built for fast QBG question entry • Black & Gold Edition</div>
  </div>

<script>
  const dropZone = document.getElementById('dropZone');
  const fileInput = document.getElementById('fileInput');
  const fileName = document.getElementById('fileName');
  const clearBtn = document.getElementById('clearBtn');
  const statusText = document.getElementById('statusText');
  const form = document.getElementById('docxForm');

  function showFile(file) {
    if (!file) {
      fileName.style.display = 'none';
      fileName.textContent = '';
      statusText.textContent = '';
      return;
    }
    fileName.style.display = 'block';
    fileName.textContent = 'Selected: ' + file.name;
    statusText.textContent = '';
  }

  function setFile(file) {
    if (!file) return;

    if (!file.name.toLowerCase().endsWith('.docx')) {
      statusText.textContent = 'Only .docx file upload करें.';
      fileInput.value = '';
      showFile(null);
      return;
    }

    const dataTransfer = new DataTransfer();
    dataTransfer.items.add(file);
    fileInput.files = dataTransfer.files;
    showFile(file);
  }

  dropZone.addEventListener('click', () => fileInput.click());
  dropZone.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault();
      fileInput.click();
    }
  });

  fileInput.addEventListener('change', () => {
    showFile(fileInput.files[0]);
  });

  ['dragenter', 'dragover'].forEach(eventName => {
    dropZone.addEventListener(eventName, (event) => {
      event.preventDefault();
      event.stopPropagation();
      dropZone.classList.add('dragover');
    });
  });

  ['dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, (event) => {
      event.preventDefault();
      event.stopPropagation();
      dropZone.classList.remove('dragover');
    });
  });

  dropZone.addEventListener('drop', (event) => {
    const file = event.dataTransfer.files[0];
    setFile(file);
  });

  clearBtn.addEventListener('click', () => {
    fileInput.value = '';
    showFile(null);
  });

  form.addEventListener('submit', () => {
    statusText.textContent = 'Converting... download automatically start होगा.';
  });
</script>
</body>
</html>
"""


@app.route("/", methods=["GET"])
def index():
    return render_template_string(PAGE)


@app.route("/healthz")
def healthz():
    return "ok"


@app.route("/convert-text", methods=["POST"])
def convert_text():
    input_text = request.form.get("text", "")
    output_text = krutidev_to_unicode(input_text)
    return render_template_string(PAGE, input_text=input_text, output_text=output_text)


@app.route("/convert-docx", methods=["POST"])
def convert_docx_route():
    f = request.files.get("file")

    if not f or not f.filename.lower().endswith(".docx"):
        return render_template_string(PAGE, error="Please upload a .docx file."), 400

    font = request.form.get("font", "Mangal").strip() or "Mangal"
    auto_detect = "auto" in request.form
    force = "force" in request.form

    safe_name = secure_filename(f.filename) or "input.docx"
    tmpdir = tempfile.mkdtemp(prefix="qbg_converter_")
    input_path = os.path.join(tmpdir, safe_name)
    stem = Path(safe_name).stem
    output_path = os.path.join(tmpdir, f"{stem}_Unicode_for_QBG.docx")

    f.save(input_path)

    try:
        convert_docx(input_path, output_path, auto_detect=auto_detect, force=force, font_name=font)
    except Exception as e:
        return render_template_string(PAGE, error=f"Conversion failed: {e}"), 500

    with open(output_path, "rb") as fp:
        data = BytesIO(fp.read())

    data.seek(0)

    try:
        shutil.rmtree(tmpdir, ignore_errors=True)
    except Exception:
        pass

    download_name = f"{stem}_Unicode_for_QBG.docx"

    return send_file(
        data,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)