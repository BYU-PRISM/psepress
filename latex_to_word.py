from __future__ import annotations

import argparse
import copy
import posixpath
import re
import secrets
import struct
import unicodedata
import zipfile
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
import xml.etree.ElementTree as ET
from xml.sax.saxutils import quoteattr

from conference_templates import (
    CONFERENCE_PRESETS,
    CUSTOM_CONFERENCE_KEY,
    DEFAULT_CONFERENCE_KEY,
    LATEX_CONFERENCE_KEY,
    ConferenceInfo,
    resolve_conference_selection,
    word_template,
    update_conference_header_entries,
    validate_conference,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WP14_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
W16CEX_NS = "http://schemas.microsoft.com/office/word/2018/wordml/cex"
W16CID_NS = "http://schemas.microsoft.com/office/word/2016/wordml/cid"
W16_NS = "http://schemas.microsoft.com/office/word/2018/wordml"
W16DU_NS = "http://schemas.microsoft.com/office/word/2023/wordml/word16du"
W16SDTDH_NS = "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash"
W16SDTFL_NS = "http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock"
W16SE_NS = "http://schemas.microsoft.com/office/word/2015/wordml/symex"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_NS = "http://www.w3.org/XML/1998/namespace"
XMLNS_NS = "http://www.w3.org/2000/xmlns/"
EMU_PER_CM = 360000
DEFAULT_DPI = 96.0
MIN_IMAGE_WIDTH_CM = 2.5
MAX_COLUMN_IMAGE_WIDTH_CM = 8.5
MAX_WIDE_IMAGE_WIDTH_CM = 17.0

NS = {
    "w": W_NS,
    "r": R_NS,
    "rel": REL_NS,
    "ct": CT_NS,
    "wps": WPS_NS,
    "wp": WP_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "w14": W14_NS,
    "wp14": WP14_NS,
    "mc": MC_NS,
    "m": M_NS,
}

for prefix, uri in (
    ("w", W_NS),
    ("r", R_NS),
    ("wps", WPS_NS),
    ("wp", WP_NS),
    ("a", A_NS),
    ("pic", PIC_NS),
    ("w14", W14_NS),
    ("wp14", WP14_NS),
    ("mc", MC_NS),
    ("w15", W15_NS),
    ("w16cex", W16CEX_NS),
    ("w16cid", W16CID_NS),
    ("w16", W16_NS),
    ("w16du", W16DU_NS),
    ("w16sdtdh", W16SDTDH_NS),
    ("w16sdtfl", W16SDTFL_NS),
    ("w16se", W16SE_NS),
    ("m", M_NS),
):
    ET.register_namespace(prefix, uri)

IGNORABLE_PREFIXES = "w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14"
EXTRA_DOCUMENT_NAMESPACES = {
    "mc": MC_NS,
    "w14": W14_NS,
    "wp14": WP14_NS,
    "w15": W15_NS,
    "w16cex": W16CEX_NS,
    "w16cid": W16CID_NS,
    "w16": W16_NS,
    "w16du": W16DU_NS,
    "w16sdtdh": W16SDTDH_NS,
    "w16sdtfl": W16SDTFL_NS,
    "w16se": W16SE_NS,
}


def qn(prefix: str, local: str) -> str:
    return f"{{{NS[prefix]}}}{local}"


def root_namespace_declarations(xml: bytes) -> dict[str, str]:
    declarations = {}
    for event, value in ET.iterparse(BytesIO(xml), events=("start-ns", "start")):
        if event == "start":
            break
        prefix, uri = value
        if prefix:
            declarations[prefix] = uri
    return declarations


def serialize_xml(
    root: ET.Element,
    *,
    default_namespace: str | None = None,
    root_namespaces: dict[str, str] | None = None,
) -> bytes:
    if default_namespace is not None:
        ET.register_namespace("", default_namespace)
    xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    if not root_namespaces:
        return xml
    # ElementTree drops prefixes used only in attribute values such as mc:Ignorable.
    existing = root_namespace_declarations(xml)
    declarations = "".join(
        f" xmlns:{prefix}={quoteattr(uri)}" for prefix, uri in root_namespaces.items() if prefix not in existing
    )
    start = re.search(rb"<[\w:.-]+", xml).end()
    return xml[:start] + declarations.encode("utf-8") + xml[start:]


def serialize_document_xml(root: ET.Element) -> bytes:
    root.set(f"{{{MC_NS}}}Ignorable", IGNORABLE_PREFIXES)
    return serialize_xml(root, root_namespaces=EXTRA_DOCUMENT_NAMESPACES)


def normalize_space(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def normalize_tex_dashes(value: str) -> str:
    return value.replace("---", "\u2014").replace("--", "\u2013")


def normalize_tex_quotes(value: str) -> str:
    return value.replace("``", "“").replace("''", "”")


def strip_leading_tex_comment_lines(value: str) -> str:
    cleaned = value.lstrip()
    while cleaned.startswith("%"):
        line, _, remainder = cleaned.partition("\n")
        if line.strip("% ").strip():
            break
        cleaned = remainder.lstrip()
    return cleaned.lstrip()


def split_tex_lines(value: str) -> list[str]:
    parts: list[str] = []
    current: list[str] = []
    depth = 0
    i = 0
    while i < len(value):
        if value.startswith("\\\\", i) and depth == 0:
            parts.append("".join(current).strip())
            current = []
            i += 2
            continue
        ch = value[i]
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth = max(0, depth - 1)
        current.append(ch)
        i += 1
    final = "".join(current).strip()
    if final or not parts:
        parts.append(final)
    return [part for part in parts if part]


def parse_braced(text: str, start: int) -> tuple[str, int]:
    if start >= len(text) or text[start] != "{":
        raise ValueError(f"Expected '{{' at position {start}")
    depth = 0
    buf: list[str] = []
    i = start
    while i < len(text):
        ch = text[i]
        if ch == "{" and (i == 0 or text[i - 1] != "\\"):
            depth += 1
            if depth > 1:
                buf.append(ch)
        elif ch == "}" and (i == 0 or text[i - 1] != "\\"):
            depth -= 1
            if depth == 0:
                return "".join(buf), i + 1
            buf.append(ch)
        else:
            buf.append(ch)
        i += 1
    raise ValueError("Unbalanced braces in LaTeX input.")


def extract_command_body(text: str, command_name: str) -> str | None:
    for marker in (
        f"\\renewcommand{{\\{command_name}}}",
        f"\\newcommand{{\\{command_name}}}",
    ):
        idx = text.find(marker)
        if idx == -1:
            continue
        pos = idx + len(marker)
        while pos < len(text) and text[pos].isspace():
            pos += 1
        if pos < len(text) and text[pos] == "[":
            end = text.find("]", pos)
            pos = end + 1 if end != -1 else pos
            while pos < len(text) and text[pos].isspace():
                pos += 1
        if pos < len(text) and text[pos] == "{":
            body, _ = parse_braced(text, pos)
            return body
    return None


def extract_command_arguments(text: str, command_name: str, argument_count: int) -> list[tuple[int, list[str]]]:
    invocations: list[tuple[int, list[str]]] = []
    pattern = re.compile(r"\\" + re.escape(command_name) + r"\b")
    for match in pattern.finditer(text):
        position = match.end()
        arguments: list[str] = []
        try:
            for _ in range(argument_count):
                while position < len(text) and text[position].isspace():
                    position += 1
                if position >= len(text) or text[position] != "{":
                    raise ValueError
                argument, position = parse_braced(text, position)
                arguments.append(argument)
        except ValueError as exc:
            raise ValueError(
                f"\\{command_name} must have {argument_count} braced argument(s)."
            ) from exc
        invocations.append((match.start(), arguments))
    return invocations


def strip_comments(text: str) -> str:
    out: list[str] = []
    i = 0
    while i < len(text):
        if text[i] == "%" and (i == 0 or text[i - 1] != "\\"):
            while i < len(text) and text[i] != "\n":
                i += 1
            continue
        out.append(text[i])
        i += 1
    return "".join(out)


def is_in_tex_line_comment(text: str, pos: int) -> bool:
    line_start = text.rfind("\n", 0, pos) + 1
    i = line_start
    while i < pos:
        comment = text.find("%", i, pos)
        if comment == -1:
            return False
        if comment == 0 or text[comment - 1] != "\\":
            return True
        i = comment + 1
    return False


def strip_comment_environments(text: str) -> str:
    begin_re = re.compile(r"\\begin\s*\{\s*comment\s*\}")
    end_re = re.compile(r"\\end\s*\{\s*comment\s*\}")
    out: list[str] = []
    pos = 0
    while True:
        begin = begin_re.search(text, pos)
        while begin is not None and is_in_tex_line_comment(text, begin.start()):
            begin = begin_re.search(text, begin.end())
        if begin is None:
            out.append(text[pos:])
            break
        out.append(text[pos:begin.start()])
        end = end_re.search(text, begin.end())
        if end is None:
            out.append("\n" * text[begin.start():].count("\n"))
            break
        removed = text[begin.start():end.end()]
        out.append("\n" * removed.count("\n"))
        pos = end.end()
    return "".join(out)


def extract_label(text: str) -> tuple[str, str | None]:
    match = re.search(r"\\label\{([^}]+)\}", text)
    if match:
        label = match.group(1)
        text = text[:match.start()] + text[match.end():]
        return text, label
    return text, None


def strip_math_labels(text: str) -> str:
    return re.sub(r"\\label\s*\{[^}]*\}", "", text)


def strip_math_delimiters(text: str) -> str:
    value = text.strip()
    if value.startswith("$$") and value.endswith("$$") and len(value) >= 4:
        return value[2:-2].strip()
    if value.startswith("$") and value.endswith("$") and len(value) >= 2:
        return value[1:-1].strip()
    if value.startswith(r"\(") and value.endswith(r"\)"):
        return value[2:-2].strip()
    if value.startswith(r"\[") and value.endswith(r"\]"):
        return value[2:-2].strip()
    return value


def sanitize_math_text(text: str) -> str:
    return strip_math_delimiters(strip_math_labels(text))


LATEX_ACCENT_REPLACEMENTS = {
    r"\'a": "á",
    r"\'e": "é",
    r"\'i": "í",
    r"\'o": "ó",
    r"\'u": "ú",
    r"\'A": "Á",
    r"\'E": "É",
    r"\'I": "Í",
    r"\'O": "Ó",
    r"\'U": "Ú",
    r'\\"a': "ä",
    r'\\"e': "ë",
    r'\\"i': "ï",
    r'\\"o': "ö",
    r'\\"u': "ü",
    r'\\"A': "Ä",
    r'\\"E': "Ë",
    r'\\"I': "Ï",
    r'\\"O': "Ö",
    r'\\"U': "Ü",
    r"\~n": "ñ",
    r"\~N": "Ñ",
    r"\^i": "î",
    r"\^I": "Î",
}


def decode_latex_text(value: str) -> str:
    value = value.replace("\n", " ")
    value = re.sub(r"\\([ij])(?![A-Za-z])", r"\1", value)
    accents = {"'": "\u0301", '"': "\u0308", "`": "\u0300", "^": "\u0302", "~": "\u0303", "=": "\u0304", "c": "\u0327", "v": "\u030c"}
    value = re.sub(r"\\(['\"`^~=cv])\s*\{?([A-Za-z])\}?", lambda m: unicodedata.normalize("NFC", m[2] + accents[m[1]]), value)
    for latex, replacement in LATEX_ACCENT_REPLACEMENTS.items():
        value = value.replace(latex, replacement)
        value = value.replace("{" + latex + "}", replacement)
    value = re.sub(r"\\['\"~^`=.uvHtcdbkro]\{?([A-Za-z])\}?", r"\1", value)
    value = value.replace("\\&", "&")
    value = value.replace("\\_", "_")
    value = value.replace("\\%", "%")
    value = value.replace("\\#", "#")
    value = value.replace("\\$", "$")
    value = re.sub(r"[{}]", "", value)
    return normalize_space(normalize_tex_dashes(value))


def clean_bib_value(value: str) -> str:
    value = value.strip()
    if value.startswith("{") and value.endswith("}"):
        value = value[1:-1]
    value = value.replace("~", " ")
    return decode_latex_text(value)


def project_file(path: Path, root: Path | None) -> Path:
    path = path.resolve()
    if root is not None and not path.is_relative_to(root):
        raise ValueError("Manuscript references must stay inside the uploaded project.")
    return path


def load_latex_source(tex_path: Path, seen: set[Path] | None = None, root: Path | None = None) -> str:
    tex_path = tex_path.resolve()
    if seen is None:
        seen = set()
    if tex_path in seen:
        raise ValueError(f"Recursive LaTeX input detected: {tex_path}")
    seen = set(seen)
    seen.add(tex_path)
    text = tex_path.read_text(encoding="utf-8")

    def replace(match: re.Match[str]) -> str:
        raw_target = match.group(1).strip()
        if not raw_target:
            return match.group(0)
        target = Path(raw_target)
        if target.suffix == "":
            target = target.with_suffix(".tex")
        target_path = project_file(tex_path.parent / target, root)
        if not target_path.is_file():
            return match.group(0)
        return load_latex_source(target_path, seen, root)

    return re.sub(r"\\(?:input|include)\{([^}]+)\}", replace, text)
@dataclass
class RunSpec:
    text: str
    bold: bool = False
    italic: bool = False
    superscript: bool = False
    subscript: bool = False
    smallcaps: bool = False
    hyperlink: str | None = None
    math_node: MathNode | None = None


@dataclass
class HeadingBlock:
    level: int
    title: str


@dataclass
class ParagraphBlock:
    text: str


@dataclass
class FigureBlock:
    path: str
    caption: str
    wide: bool = False
    width_hint: str | None = None
    label: str | None = None


@dataclass
class TableBlock:
    caption: str
    rows: list[list[str]]
    label: str | None = None
    wide: bool = False
    font_half_points: int | None = None


@dataclass
class EquationBlock:
    text: str
    label: str | None = None


@dataclass
class MathTextNode:
    text: str
    literal: bool = False


@dataclass
class MathAccentNode:
    accent: str
    base: MathNode


@dataclass
class MathBoldNode:
    node: MathNode


@dataclass
class MathSequenceNode:
    items: list["MathNode"]


@dataclass
class MathFractionNode:
    numerator: "MathNode"
    denominator: "MathNode"


@dataclass
class MathScriptNode:
    base: "MathNode"
    sub: "MathNode | None" = None
    sup: "MathNode | None" = None


@dataclass
class MathNaryNode:
    operator: str
    body: "MathNode"
    sub: "MathNode | None" = None
    sup: "MathNode | None" = None
    lim_loc: str = "subSup"


@dataclass
class MathMatrixNode:
    rows: list[list["MathNode"]]


MathNode = MathTextNode | MathSequenceNode | MathFractionNode | MathScriptNode | MathNaryNode | MathMatrixNode | MathBoldNode


@dataclass
class MathToken:
    kind: str
    value: str


@dataclass
class CodeBlock:
    lines: list[str]


@dataclass
class DefinitionBlock:
    title: str
    body: str


@dataclass
class CommandBlock:
    name: str


Block = HeadingBlock | ParagraphBlock | FigureBlock | TableBlock | EquationBlock | CodeBlock | DefinitionBlock | CommandBlock


@dataclass
class ParsedDocument:
    metadata: dict[str, str]
    blocks: list[Block]
    bib_path: Path
    nocite_all: bool = False
    cited_keys: list[str] = field(default_factory=list)


@dataclass
class BibEntry:
    entry_type: str
    key: str
    fields: dict[str, str]


def strip_outer_braces(value: str) -> str:
    value = value.strip()
    while value.startswith("{") and value.endswith("}"):
        depth = 0
        balanced_outer = True
        for index, ch in enumerate(value):
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0 and index != len(value) - 1:
                    balanced_outer = False
                    break
        if not balanced_outer:
            break
        value = value[1:-1].strip()
    return value


def split_bibtex_top_level(value: str, separator: str) -> list[str]:
    parts: list[str] = []
    current: list[str] = []
    depth = 0
    i = 0
    while i < len(value):
        ch = value[i]
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth = max(0, depth - 1)
        if depth == 0 and value.startswith(separator, i):
            parts.append("".join(current).strip())
            current = []
            i += len(separator)
            continue
        current.append(ch)
        i += 1
    parts.append("".join(current).strip())
    return [part for part in parts if part]


def split_bibtex_names(value: str) -> list[str]:
    return split_bibtex_top_level(value, " and ")


def split_bibtex_name_parts(value: str) -> list[str]:
    return split_bibtex_top_level(value, ",")


def looks_like_protected_corporate_name(value: str) -> bool:
    stripped = value.strip()
    return stripped.startswith("{") and stripped.endswith("}") and len(split_bibtex_name_parts(stripped)) == 1


def initials_from_given_names(value: str) -> str:
    value = decode_latex_text(strip_outer_braces(value))
    groups = []
    for token in value.split():
        initials = []
        for part in token.split("-"):
            letters = [char for char in part if char.isalpha()]
            if letters:
                selected = letters if len(letters) > 1 and "".join(letters).isupper() else letters[:1]
                initials.append(" ".join(char.upper() + "." for char in selected))
        if initials:
            groups.append("-".join(initials))
    return " ".join(groups)


def looks_like_name_suffix(value: str) -> bool:
    normalized = decode_latex_text(strip_outer_braces(value)).strip(". ").lower()
    return normalized in {"jr", "sr", "ii", "iii", "iv", "v"}


def format_bibtex_name(value: str) -> str:
    value = value.strip()
    if value == "others":
        return "et al."
    if looks_like_protected_corporate_name(value):
        return decode_latex_text(strip_outer_braces(value))

    parts = split_bibtex_name_parts(value)
    suffix = ""
    if len(parts) >= 3:
        family = parts[0]
        if looks_like_name_suffix(parts[-1]):
            given = " ".join(parts[1:-1])
            suffix = parts[-1]
        else:
            suffix = parts[1]
            given = " ".join(parts[2:])
    elif len(parts) == 2:
        family, given = parts
    else:
        tokens = decode_latex_text(value).split()
        if len(tokens) <= 1:
            return decode_latex_text(value)
        family = tokens[-1]
        given = " ".join(tokens[:-1])

    family_text = decode_latex_text(strip_outer_braces(family))
    given_initials = initials_from_given_names(given)
    initials = given_initials.replace(".", "").replace(" ", "")
    name = f"{family_text} {initials}".strip() if initials else family_text
    suffix_text = decode_latex_text(strip_outer_braces(suffix))
    if suffix_text:
        name = f"{name}, {suffix_text}"
    return name


def format_bibtex_names(value: str) -> str:
    names = [format_bibtex_name(name) for name in split_bibtex_names(value) if name.strip()]
    return ", ".join(name for name in names if name)


class LatexMathParser:
    GREEK_MAP = {
        "\\dag": "†",
        "\\bullet": "•",
        "\\approx": "≈",
        "\\neq": "≠",
        "\\leq": "≤",
        "\\geq": "≥",
        "\\cdots": "⋯",
        "\\vdots": "⋮",
        "\\ddots": "⋱",
        "\\alpha": "α",
        "\\beta": "β",
        "\\gamma": "γ",
        "\\delta": "δ",
        "\\epsilon": "ε",
        "\\mu": "μ",
        "\\pi": "π",
        "\\sigma": "σ",
        "\\theta": "θ",
        "\\omega": "ω",
        "\\infty": "∞",
    }
    SYMBOL_COMMANDS = {
        "\\forall": "\u2200",
        "\\exists": "\u2203",
        "\\in": "\u2208",
        "\\notin": "\u2209",
        "\\setminus": "\u2216",
        "\\emptyset": "\u2205",
        "\\varnothing": "\u2205",
        "\\cup": "\u222a",
        "\\cap": "\u2229",
        "\\subset": "\u2282",
        "\\subseteq": "\u2286",
        "\\supset": "\u2283",
        "\\supseteq": "\u2287",
        "\\le": "\u2264",
        "\\leq": "\u2264",
        "\\ge": "\u2265",
        "\\geq": "\u2265",
        "\\neq": "\u2260",
        "\\ne": "\u2260",
        "\\approx": "\u2248",
        "\\sim": "\u223c",
        "\\times": "\u00d7",
        "\\cdot": "\u22c5",
        "\\pm": "\u00b1",
        "\\mp": "\u2213",
        "\\to": "\u2192",
        "\\rightarrow": "\u2192",
        "\\leftarrow": "\u2190",
        "\\Rightarrow": "\u21d2",
        "\\leftrightarrow": "\u2194",
        "\\Leftrightarrow": "\u21d4",
        "\\rightleftharpoons": "\u21CC",  # ⇌
        "\\leftrightharpoons": "\u21CB",  # ⇋
        "\\rightharpoonup": "\u21C0",     # ⇀
        "\\leftharpoonup": "\u21BC",      # ↼
        "\\rightharpoondown": "\u21C1",   # ⇁
        "\\leftharpoondown": "\u21BD",    # ↽
        "\\partial": "\u2202",
        "\\nabla": "\u2207",
        "\\top": "\u22a4",
        "\\ldots": "\u2026",
        "\\cdots": "\u22ef",
        "\\lambda": "\u03bb",
        "\\phi": "\u03c6",
        "\\varphi": "\u03c6",
        "\\rho": "\u03c1",
        "\\eta": "\u03b7",
        "\\tau": "\u03c4",
        "\\kappa": "\u03ba",
        "\\psi": "\u03c8",
        "\\Psi": "\u03a8",
    }
    SPACING_COMMANDS = {"\\,", "\\;", "\\!", "\\:", "\\enspace", "\\quad", "\\qquad", "\\thinspace", "\\medspace"}
    NOOP_COMMANDS = {
                    "\\limits", 
                    "\\nolimits", 
                    "\\displaylimits", 
                    "\\notag", 
                    "\\nonumber",
                    "\\bigl",
                    "\\bigr",
                    "\\Bigl",
                    "\\Bigr",
                    "\\biggl",
                    "\\biggr",
                    "\\Biggl",
                    "\\Biggr",
                    "\\big",
                    "\\Big",
                    "\\bigg",
                    "\\Bigg",
                    }

    def __init__(self, text: str):
        self.tokens = self._tokenize(text)
        self.index = 0

    def parse(self) -> MathNode:
        node = self._parse_sequence()
        return self._collapse(node)

    def _tokenize(self, text: str) -> list[MathToken]:
        tokens: list[MathToken] = []
        i = 0
        while i < len(text):
            if text[i].isspace():
                i += 1
                continue
            if text.startswith("\\begin{matrix}", i) or text.startswith("\\begin{aligned}", i):
                tokens.append(MathToken("BEGIN_MATRIX", "matrix"))
                i += text.find("}", i) + 1 - i
                continue
            if text.startswith("\\end{matrix}", i) or text.startswith("\\end{aligned}", i):
                tokens.append(MathToken("END_MATRIX", "matrix"))
                i += text.find("}", i) + 1 - i
                continue
            if text.startswith("\\\\", i):
                tokens.append(MathToken("NEWROW", "\\\\"))
                i += 2
                continue
            if text[i] == "\\":
                if i + 1 < len(text) and text[i + 1] in ",;!":
                    i += 2
                    continue
                if i + 1 < len(text) and text[i + 1] in "{}_^&":
                    tokens.append(MathToken("TEXT", text[i + 1]))
                    i += 2
                    continue
                j = i + 1
                while j < len(text) and text[j].isalpha():
                    j += 1
                command = text[i:j]
                if command in self.SPACING_COMMANDS:
                    i = j
                    continue
                if command == "\\left":
                    tokens.append(MathToken("LEFT", command))
                    i = j
                    continue
                if command == "\\right":
                    tokens.append(MathToken("RIGHT", command))
                    i = j
                    continue
                tokens.append(MathToken("COMMAND", command))
                i = j if j > i + 1 else i + 1
                continue
            if text[i] == "{":
                tokens.append(MathToken("LBRACE", "{"))
                i += 1
                continue
            if text[i] == "}":
                tokens.append(MathToken("RBRACE", "}"))
                i += 1
                continue
            if text[i] == "_":
                tokens.append(MathToken("SUB", "_"))
                i += 1
                continue
            if text[i] == "^":
                tokens.append(MathToken("SUP", "^"))
                i += 1
                continue
            if text[i] == "&":
                tokens.append(MathToken("ALIGN", "&"))
                i += 1
                continue
            if text[i] in "=+-()[]":
                tokens.append(MathToken("TEXT", text[i]))
                i += 1
                continue
            j = i
            while j < len(text) and not text[j].isspace() and text[j] not in "\\{}_^&=+-()[]":
                j += 1
            tokens.append(MathToken("TEXT", text[i:j]))
            i = j
        tokens.append(MathToken("EOF", ""))
        return tokens

    def _current(self) -> MathToken:
        return self.tokens[self.index]

    def _advance(self) -> MathToken:
        token = self.tokens[self.index]
        self.index += 1
        return token

    def _match(self, kind: str, value: str | None = None) -> bool:
        token = self._current()
        if token.kind != kind:
            return False
        if value is not None and token.value != value:
            return False
        self.index += 1
        return True

    def _expect(self, kind: str, value: str | None = None) -> MathToken:
        token = self._current()
        if token.kind != kind or (value is not None and token.value != value):
            raise ValueError(f"Expected {kind} {value or ''} in LaTeX math, found {token.kind} {token.value!r}")
        self.index += 1
        return token

    def _parse_sequence(self, stop_kinds: set[str] | None = None, stop_text: set[str] | None = None) -> MathNode:
        items: list[MathNode] = []
        stop_kinds = stop_kinds or set()
        stop_text = stop_text or set()
        while True:
            token = self._current()
            if token.kind == "EOF" or token.kind in stop_kinds:
                break
            if token.kind == "TEXT" and token.value in stop_text:
                break
            items.append(self._parse_item())
        return self._collapse(items)

    def _parse_item(self) -> MathNode:
        token = self._current()
        if token.kind == "COMMAND" and token.value == "\\int":
            return self._parse_nary("\u222b", "subSup")
        if token.kind == "COMMAND" and token.value == "\\sum":
            return self._parse_nary("\u2211", "undOvr")
        base = self._parse_base()
        sub: MathNode | None = None
        sup: MathNode | None = None
        while self._current().kind in {"SUB", "SUP"}:
            if self._match("SUB"):
                sub = self._parse_script_argument()
                continue
            if self._match("SUP"):
                sup = self._parse_script_argument()
                continue
        if sub is not None or sup is not None:
            return MathScriptNode(base=base, sub=sub, sup=sup)
        return base

    def _parse_base(self) -> MathNode:
        token = self._current()
        if token.kind == "LBRACE":
            self._advance()
            node = self._parse_sequence(stop_kinds={"RBRACE"})
            self._expect("RBRACE")
            return node
        if token.kind == "LEFT":
            self._advance()
            left = self._parse_delimiter()
            inner = self._parse_sequence(stop_kinds={"RIGHT"})
            self._expect("RIGHT")
            right = self._parse_delimiter()
            items = [MathTextNode(left, literal=True), *self._flatten(inner), MathTextNode(right, literal=True)]
            return self._collapse(items)
        if token.kind == "BEGIN_MATRIX":
            return self._parse_matrix()
        if token.kind == "COMMAND":
            self._advance()
            cmd = token.value
            if cmd in self.NOOP_COMMANDS:
                return MathTextNode("")
            if cmd == "\\label":
                self._parse_group()
                return MathTextNode("")
            if cmd in ("\\boldsymbol", "\\mathbf"):
                return MathBoldNode(self._parse_group())
            if cmd in ("\\mathclap", "\\smash", "\\vphantom", "\\hphantom", "\\phantom"):
                return self._parse_group()
            if cmd == "\\substack":
                return self._parse_substack()
            if cmd == "\\underset":
                sub = self._parse_group()
                base = self._parse_group()
                return MathScriptNode(base, sub, None)
            if cmd in ("\\mathrm", "\\text", "\\operatorname", "\\mathcal", "\\mathbb", "\\mathsf", "\\mathtt"):
                return self._parse_group()
            if cmd == "\\frac":
                numerator = self._parse_group_or_item()
                denominator = self._parse_group_or_item()
                return MathFractionNode(numerator=numerator, denominator=denominator)
            if cmd in self.SYMBOL_COMMANDS:
                return MathTextNode(self.SYMBOL_COMMANDS[cmd])
            if cmd == "\\ldots":
                return MathTextNode("…")
            if cmd == "\\varphi":
                return MathTextNode("φ")
            if cmd == "\\in":
                return MathTextNode("∈")
            if cmd == "\\top":
                return MathTextNode("⊤")
            if cmd == "\\partial":
                return MathTextNode("∂")
            if cmd == "\\nabla":
                return MathTextNode("∇")
            if cmd == "\\hat":
                return MathAccentNode(accent="̂", base=self._parse_group_or_item())
            if cmd == "\\tilde":
                return MathAccentNode(accent="̃", base=self._parse_group_or_item())
            if cmd == "\\bar":
                return MathAccentNode(accent="̄", base=self._parse_group_or_item())
            if cmd == "\\vec":
                return MathAccentNode(accent="⃗", base=self._parse_group_or_item())
            if cmd == "\\dot":
                return MathAccentNode(accent="̇", base=self._parse_group_or_item())
            if cmd == "\\ddot":
                return MathAccentNode(accent="̈", base=self._parse_group_or_item())
            if cmd in ("\\log", "\\det", "\\min", "\\max", "\\exp", "\\sin", "\\cos", "\\tan"):
                return MathTextNode(cmd[1:])
            if cmd in self.GREEK_MAP:
                return MathTextNode(self.GREEK_MAP[cmd])
            if cmd in ("\\Gamma", "\\Delta", "\\Theta", "\\Lambda", "\\Xi", "\\Pi", "\\Sigma", "\\Upsilon", "\\Phi", "\\Psi", "\\Omega"):
                cap_greek_map = {
                    "\\Gamma": "Γ", "\\Delta": "Δ", "\\Theta": "Θ", "\\Lambda": "Λ", "\\Xi": "Ξ", "\\Pi": "Π",
                    "\\Sigma": "Σ", "\\Upsilon": "Υ", "\\Phi": "Φ", "\\Psi": "Ψ", "\\Omega": "Ω"
                }
                return MathTextNode(cap_greek_map[cmd])
            return MathTextNode(cmd.lstrip("\\"))
        if token.kind == "TEXT":
            self._advance()
            return MathTextNode(token.value, literal=token.value in "{}")
        raise ValueError(f"Unsupported LaTeX math token: {token.kind} {token.value!r}")

    def _parse_group(self) -> MathNode:
        self._expect("LBRACE")
        node = self._parse_sequence(stop_kinds={"RBRACE"})
        self._expect("RBRACE")
        return node

    def _parse_substack(self) -> MathNode:
        self._expect("LBRACE")
        rows: list[list[MathNode]] = []
        while self._current().kind not in {"RBRACE", "EOF"}:
            cell = self._parse_sequence(stop_kinds={"NEWROW", "RBRACE"})
            rows.append([cell])
            if self._match("NEWROW"):
                continue
        self._expect("RBRACE")
        if not rows:
            return MathTextNode("")
        if len(rows) == 1:
            return rows[0][0]
        return MathMatrixNode(rows=rows)

    def _parse_group_or_item(self) -> MathNode:
        if self._current().kind == "LBRACE":
            return self._parse_group()
        return self._parse_item()

    def _parse_script_argument(self) -> MathNode:
        if self._current().kind == "LBRACE":
            return self._parse_group()
        return self._parse_base()

    def _parse_delimiter(self) -> str:
        token = self._current()
        if token.kind == "TEXT":
            self._advance()
            if token.value == ".":
                return ""
            return token.value
        if token.kind == "COMMAND" and token.value in self.GREEK_MAP:
            self._advance()
            return self.GREEK_MAP[token.value]
        raise ValueError(f"Unsupported delimiter in LaTeX math: {token.kind} {token.value!r}")

    def _parse_matrix(self) -> MathNode:
        self._expect("BEGIN_MATRIX")
        rows: list[list[MathNode]] = []
        current_row: list[MathNode] = []
        while True:
            cell = self._parse_sequence(stop_kinds={"ALIGN", "NEWROW", "END_MATRIX"})
            current_row.append(cell)
            if self._match("ALIGN"):
                continue
            if self._match("NEWROW"):
                rows.append(current_row)
                current_row = []
                continue
            self._expect("END_MATRIX")
            rows.append(current_row)
            break
        return MathMatrixNode(rows=rows)

    def _parse_nary(self, operator: str, lim_loc: str = "subSup") -> MathNode:
        self._advance()
        while self._current().kind == "COMMAND" and self._current().value in self.NOOP_COMMANDS:
            self._advance()
        sub: MathNode | None = None
        sup: MathNode | None = None
        while self._current().kind in {"SUB", "SUP"}:
            if self._match("SUB"):
                sub = self._parse_script_argument()
                continue
            if self._match("SUP"):
                sup = self._parse_script_argument()
                continue
        body = self._parse_sequence(stop_kinds={"RBRACE", "RIGHT", "ALIGN", "NEWROW", "END_MATRIX"}, stop_text={"+", "-"})
        return MathNaryNode(operator=operator, body=body, sub=sub, sup=sup, lim_loc=lim_loc)

    def _collapse(self, node_or_items: MathNode | list[MathNode]) -> MathNode:
        if isinstance(node_or_items, list):
            items = [item for item in node_or_items if not self._is_empty(item)]
        else:
            return node_or_items
        if not items:
            return MathTextNode("")
        if len(items) == 1:
            return items[0]
        return MathSequenceNode(items=items)

    def _flatten(self, node: MathNode) -> list[MathNode]:
        if isinstance(node, MathSequenceNode):
            return node.items
        return [node]

    def _is_empty(self, node: MathNode) -> bool:
        return isinstance(node, MathTextNode) and node.text == ""


class BibParser:
    @staticmethod
    def parse(path: Path) -> list[BibEntry]:
        if not path.exists(): return []
        text = path.read_text(encoding="utf-8")
        entries: list[BibEntry] = []
        i = 0
        while i < len(text):
            at = text.find("@", i)
            if at == -1:
                break
            j = at + 1
            while j < len(text) and (text[j].isalnum() or text[j] in "-_"):
                j += 1
            entry_type = text[at + 1 : j].strip().lower()
            while j < len(text) and text[j].isspace():
                j += 1
            if j >= len(text) or text[j] != "{":
                i = j + 1
                continue
            body, end = parse_braced(text, j)
            key, fields_blob = BibParser._split_key_and_fields(body)
            fields = BibParser._parse_fields(fields_blob)
            entries.append(BibEntry(entry_type=entry_type, key=key.strip(), fields=fields))
            i = end
        return entries

    @staticmethod
    def _split_key_and_fields(body: str) -> tuple[str, str]:
        depth = 0
        for i, ch in enumerate(body):
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth = max(0, depth - 1)
            elif ch == "," and depth == 0:
                return body[:i], body[i + 1 :]
        return body, ""

    @staticmethod
    def _parse_fields(blob: str) -> dict[str, str]:
        fields: dict[str, str] = {}
        i = 0
        while i < len(blob):
            while i < len(blob) and blob[i] in " \t\r\n,":
                i += 1
            if i >= len(blob):
                break
            start = i
            while i < len(blob) and (blob[i].isalnum() or blob[i] in "-_"):
                i += 1
            name = blob[start:i].strip().lower()
            while i < len(blob) and blob[i].isspace():
                i += 1
            if i < len(blob) and blob[i] == "=":
                i += 1
            while i < len(blob) and blob[i].isspace():
                i += 1
            if i >= len(blob):
                fields[name] = ""
                break
            if blob[i] == "{":
                value, i = parse_braced(blob, i)
            elif blob[i] == '"':
                i += 1
                start = i
                while i < len(blob):
                    if blob[i] == '"' and blob[i - 1] != "\\":
                        break
                    i += 1
                value = blob[start:i]
                i += 1
            else:
                start = i
                while i < len(blob) and blob[i] not in ",\n":
                    i += 1
                value = blob[start:i]
            fields[name] = value.strip()
        return fields


class LatexParser:
    METADATA_KEYS = [
        "PaperTitle",
        "PaperAuthors",
        "PaperAffiliations",
        "PaperAbstract",
        "PaperKeywords",
        "PaperCopyrightText",
        "HeaderArticleType",
        "HeaderReviewType",
        "HeaderConference",
        "HeaderLocation",
        "FooterJournalInfo",
        "FirstPageFooterID",
        "BodyPageFooterID",
    ]

    def __init__(self, tex_path: Path, project_root: Path | None = None):
        self.tex_path = tex_path
        self.text = strip_comment_environments(load_latex_source(tex_path, root=project_root))
        self.active_text = strip_comments(self.text)
        self.metadata = {key: extract_command_body(self.active_text, key) or "" for key in self.METADATA_KEYS}
        self._apply_conference_commands()
        self.document_body = self._resolve_macros(self._extract_document_body())
        self.bib_path = project_file(self._extract_bib_path(), project_root)
        self.active_document_body = strip_comments(strip_comment_environments(self.document_body))
        self.nocite_all = re.search(r"\\nocite\s*\{\s*\*\s*\}", self.active_document_body) is not None

    def _apply_conference_commands(self) -> None:
        document_start = self.active_text.find("\\begin{document}")
        preamble = self.active_text if document_start == -1 else self.active_text[:document_start]
        commands: list[tuple[int, ConferenceInfo]] = []
        for position, arguments in extract_command_arguments(preamble, "PSESelectConference", 1):
            key = normalize_space(arguments[0]).lower()
            try:
                conference = CONFERENCE_PRESETS[key]
            except KeyError as exc:
                choices = ", ".join(CONFERENCE_PRESETS)
                raise ValueError(
                    f"Unknown LaTeX conference preset {arguments[0]!r}. Choose one of: {choices}."
                ) from exc
            commands.append((position, conference))
        for position, arguments in extract_command_arguments(preamble, "PSESetConference", 2):
            commands.append((position, ConferenceInfo(name=arguments[0], location=arguments[1])))
        if commands:
            _, conference = max(commands, key=lambda item: item[0])
            self.metadata["HeaderConference"] = conference.name
            self.metadata["HeaderLocation"] = conference.location

    def _resolve_macros(self, text: str) -> str:
        macros = {}
        preamble = self.active_text.split(r"\begin{document}", 1)[0]
        pattern = r"\\(?:re)?newcommand\s*\{\\([a-zA-Z]+)\}\s*(?:\[(\d)\])?\s*"
        for match in re.finditer(pattern, preamble):
            name = match.group(1)
            if name in self.METADATA_KEYS:
                continue
            if match.end() < len(preamble) and preamble[match.end()] == "{":
                body, _ = parse_braced(preamble, match.end())
                macros[name] = (int(match.group(2) or 0), body)
        # Use literal replacements: TeX backslashes are not regex replacements.
        for _ in range(20):
            previous = text
            for name, (count, body) in macros.items():
                def expand(match):
                    pos = match.end()
                    arguments = []
                    for _ in range(count):
                        while pos < len(text) and text[pos].isspace():
                            pos += 1
                        if pos >= len(text) or text[pos] != "{":
                            raise ValueError(f"Macro \\{name} requires {count} braced arguments.")
                        argument, pos = parse_braced(text, pos)
                        arguments.append(argument)
                    replacement = re.sub(r"#([1-9])", lambda m: arguments[int(m[1])-1], body) if count else body
                    return match.start(), pos, replacement
                changes = []
                consumed = 0
                for match in re.finditer(r"\\" + name + r"(?![a-zA-Z])", text):
                    if match.start() >= consumed:
                        change = expand(match)
                        changes.append(change)
                        consumed = change[1]
                for start, end, replacement in reversed(changes):
                    text = text[:start] + replacement + text[end:]
            if text == previous:
                if any(re.search(r"\\" + name + r"(?![a-zA-Z])", text) for name in macros):
                    raise ValueError("Recursive macro definition.")
                return text
        raise ValueError("Macro expansion exceeded 20 passes (possibly recursive definitions).")

    def _extract_document_body(self) -> str:
        start = self.active_text.find("\\begin{document}")
        end = self.active_text.find("\\end{document}")
        if start == -1 or end == -1:
            raise ValueError("Could not find a complete document body in the LaTeX input.")
        return self.active_text[start + len("\\begin{document}") : end]

    def _extract_bib_path(self) -> Path:
        match = re.search(r"\\addbibresource\{([^}]+)\}", self.active_text)
        if match:
            return (self.tex_path.parent / match.group(1)).resolve()
        return (self.tex_path.parent / "refs.bib").resolve()

    def parse(self) -> ParsedDocument:
        body = self.active_document_body
        lines = body.splitlines()
        blocks: list[Block] = []
        i = 0
        while i < len(lines):
            line = lines[i].strip()
            if not line:
                i += 1
                continue
            if re.fullmatch(r"\\label\{[^}]*\}", line):
                i += 1
                continue
            if line in {"\\psemaketitle", "\\balance"} or line.startswith("\\nocite"):
                i += 1
                continue
            if line == "\\pseprintreferences":
                blocks.append(CommandBlock("references"))
                i += 1
                continue
            if line == "\\pseprintcopyright":
                blocks.append(CommandBlock("copyright"))
                i += 1
                continue
            heading = self._parse_heading(line)
            if heading is not None:
                blocks.append(heading)
                i += 1
                continue
            if line.startswith("\\begin{figure"):
                block, i = self._parse_figure(lines, i)
                blocks.append(block)
                continue
            if line.startswith("\\begin{table"):
                block, i = self._parse_table(lines, i)
                blocks.append(block)
                continue
            if line.startswith("\\begin{equation") or line.startswith("\\begin{align") or line.startswith("\\begin{eqnarray"):
                block, i = self._parse_equation(lines, i)
                blocks.append(block)
                continue
            if line.startswith("$$"):
                block, i = self._parse_display_math(lines, i)
                blocks.append(block)
                continue
            if line.startswith("\\["):
                block, i = self._parse_bracket_display_math(lines, i)
                blocks.append(block)
                continue
            if line.startswith("\\begin{lstlisting"):
                block, i = self._parse_code(lines, i)
                blocks.append(block)
                continue
            if line.startswith("\\begin{psedefinition"):
                block, i = self._parse_definition(lines, i)
                blocks.append(block)
                continue

            paragraph_lines: list[str] = []
            while i < len(lines):
                current = lines[i].strip()
                if not current:
                    break
                if current.startswith("\\section{") or current.startswith("\\subsection{") or current.startswith("\\subsubsection{") or current.startswith("\\paragraph{"):
                    break
                if current.startswith("\\begin{") or current.startswith("\\[") or current in {"\\pseprintreferences", "\\pseprintcopyright", "\\psemaketitle", "\\balance"} or current.startswith("\\nocite"):
                    break
                paragraph_lines.append(current)
                i += 1
            if paragraph_lines:
                blocks.append(ParagraphBlock(text=" ".join(paragraph_lines)))
            else:
                i += 1
        return ParsedDocument(metadata=self.metadata, blocks=blocks, bib_path=self.bib_path, nocite_all=self.nocite_all)

    def _parse_heading(self, line: str) -> HeadingBlock | None:
        for command, level in (("\\section", 1), ("\\subsection", 2), ("\\subsubsection", 3), ("\\paragraph", 4)):
            if line.startswith(f"{command}{{"):
                title, _ = parse_braced(line, len(command))
                return HeadingBlock(level=level, title=title)
        return None

    def _parse_figure(self, lines: list[str], start: int) -> tuple[FigureBlock, int]:
        wide = lines[start].strip().startswith("\\begin{figure*")
        image_path = ""
        caption = ""
        width_hint: str | None = None
        i = start + 1
        while i < len(lines):
            line = lines[i].strip()
            if line.startswith("\\includegraphics"):
                path_match = re.search(r"\{([^}]+)\}", line)
                if path_match:
                    image_path = path_match.group(1).strip()
                opt = re.search(r"\[([^\]]+)\]", line)
                if opt:
                    width_hint = opt.group(1)
            elif line.startswith("\\caption"):
                caption, _ = parse_braced(line, len("\\caption"))
            elif line.startswith("\\end{figure"):
                body_text = " ".join(lines[start:i+1])
                _, label = extract_label(body_text)
                return FigureBlock(path=image_path, caption=caption, wide=wide, width_hint=width_hint, label=label), i + 1
            i += 1
        raise ValueError("Unclosed figure environment.")

    def _parse_table(self, lines: list[str], start: int) -> tuple[TableBlock, int]:
        caption = ""
        rows: list[list[str]] = []
        in_tabular = False
        pending = ""
        i = start + 1
        while i < len(lines):
            line = lines[i].strip()
            if line.startswith("\\caption"):
                caption, _ = parse_braced(line, len("\\caption"))
            elif line.startswith("\\begin{tabular"):
                in_tabular = True
            elif line.startswith("\\end{tabular"):
                in_tabular = False
            elif line.startswith("\\end{table"):
                body_text = " ".join(lines[start:i+1])
                _, label = extract_label(body_text)
                return TableBlock(caption=caption, rows=rows, label=label, wide="table*" in lines[start], font_half_points=16 if r"\footnotesize" in body_text else None), i + 1
            elif in_tabular:
                if re.fullmatch(r"\\(?:toprule|midrule|bottomrule|addlinespace)(?:\[[^]]*\])?", line) or not line:
                    i += 1
                    continue
                pending = f"{pending} {line}".strip()
                if pending.endswith("\\\\"):
                    row_text = pending[:-2].strip()
                    rows.append([cell.strip() for cell in self._split_table_row(row_text)])
                    pending = ""
            i += 1
        raise ValueError("Unclosed table environment.")

    def _split_table_row(self, row: str) -> list[str]:
        parts: list[str] = []
        current: list[str] = []
        depth = 0
        for ch in row:
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth = max(0, depth - 1)
            elif ch == "&" and depth == 0:
                parts.append("".join(current))
                current = []
                continue
            current.append(ch)
        parts.append("".join(current))
        processed_parts: list[str] = []
        for part in parts:
            part = part.strip()
            if part.startswith("\\makecell{") and part.endswith("}"):
                inner = part[len("\\makecell{"):-1]
                inner = re.sub(r"\\\\", " ", inner)
                part = inner.strip()
            if part.startswith("\\multicolumn{"):
                try:
                    span_str, pos1 = parse_braced(part, len("\\multicolumn"))
                    align_str, pos2 = parse_braced(part, pos1)
                    content_str, pos3 = parse_braced(part, pos2)
                    part = f"__MULTICOLUMN:{span_str.strip()}__{content_str.strip()}"
                except ValueError:
                    pass
            processed_parts.append(part)
        return processed_parts

    def _parse_display_math(self, lines: list[str], start: int) -> tuple[EquationBlock, int]:
        body_lines: list[str] = []
        first_line = lines[start].strip()
        if first_line.startswith("$$") and first_line.endswith("$$") and len(first_line) > 2:
            math_text = first_line[2:-2].strip()
            math_text, label = extract_label(math_text)
            return EquationBlock(text=math_text, label=label), start + 1
        if len(first_line) > 2:
            body_lines.append(first_line[2:].strip())
        i = start + 1
        while i < len(lines):
            line = lines[i].rstrip()
            if line.strip().endswith("$$"):
                if len(line.strip()) > 2:
                    body_lines.append(line.strip()[:-2].strip())
                math_text = " ".join(part.strip() for part in body_lines if part.strip())
                math_text, label = extract_label(math_text)
                return EquationBlock(text=math_text, label=label), i + 1
            body_lines.append(line)
            i += 1
        raise ValueError("Unclosed $$ equation environment.")

    def _parse_bracket_display_math(self, lines: list[str], start: int) -> tuple[EquationBlock, int]:
        body_lines: list[str] = []
        first_line = lines[start].strip()
        if first_line.startswith("\\[") and first_line.endswith("\\]") and len(first_line) > 4:
            math_text = first_line[2:-2].strip()
            math_text, label = extract_label(math_text)
            return EquationBlock(text=math_text, label=label), start + 1
        if len(first_line) > 2:
            body_lines.append(first_line[2:].strip())
        i = start + 1
        while i < len(lines):
            line = lines[i].rstrip()
            if line.strip().endswith("\\]"):
                if len(line.strip()) > 2:
                    body_lines.append(line.strip()[:-2].strip())
                math_text = " ".join(part.strip() for part in body_lines if part.strip())
                math_text, label = extract_label(math_text)
                return EquationBlock(text=math_text, label=label), i + 1
            body_lines.append(line)
            i += 1
        raise ValueError("Unclosed \\[ equation environment.")

    def _parse_equation(self, lines: list[str], start: int) -> tuple[EquationBlock, int]:
        body_lines: list[str] = []
        i = start + 1
        is_align = "align" in lines[start] or "eqnarray" in lines[start]
        while i < len(lines):
            line = lines[i].rstrip()
            if line.strip().startswith("\\end{equation}") or line.strip().startswith("\\end{align}") or line.strip().startswith("\\end{align*}") or line.strip().startswith("\\end{eqnarray}") or line.strip().startswith("\\end{eqnarray*}"):
                math_text = " ".join(part.strip() for part in body_lines if part.strip())
                math_text, label = extract_label(math_text)
                if is_align:
                    math_text = f"\\begin{{aligned}} {math_text} \\end{{aligned}}"
                return EquationBlock(text=math_text, label=label), i + 1
            body_lines.append(line)
            i += 1
        raise ValueError("Unclosed equation environment.")

    def _parse_code(self, lines: list[str], start: int) -> tuple[CodeBlock, int]:
        code_lines: list[str] = []
        i = start + 1
        while i < len(lines):
            line = lines[i].rstrip("\r")
            if line.strip().startswith("\\end{lstlisting"):
                return CodeBlock(lines=code_lines), i + 1
            code_lines.append(line)
            i += 1
        raise ValueError("Unclosed lstlisting environment.")

    def _parse_definition(self, lines: list[str], start: int) -> tuple[DefinitionBlock, int]:
        title, _ = parse_braced(lines[start].strip(), len("\\begin{psedefinition}"))
        body_lines: list[str] = []
        i = start + 1
        while i < len(lines):
            line = lines[i].strip()
            if line.startswith("\\end{psedefinition"):
                return DefinitionBlock(title=title, body=" ".join(body_lines).strip()), i + 1
            if line:
                body_lines.append(line)
            i += 1
        raise ValueError("Unclosed psedefinition environment.")


class InlineLatexConverter:
    SIMPLE_ESCAPES = {
        "\\&": "&",
        "\\%": "%",
        "\\_": "_",
        "\\#": "#",
        "\\$": "$",
        "\\{": "{",
        "\\}": "}",
        "\\,": " ",
        "\\;": " ",
    }
    SIMPLE_COMMANDS = {
        "\\textemdash": "\u2014",
        "\\emdash": "\u2014",
        "\\textendash": "\u2013",
        "\\endash": "\u2013",
    }

    def __init__(self, citation_numbers: dict[str, int], cited_keys: list[str], reference_numbers: dict[str, str] | None = None):
        self.citation_numbers = citation_numbers
        self.cited_keys = cited_keys
        self.reference_numbers = reference_numbers if reference_numbers is not None else {}

    def to_runs(self, text: str) -> list[RunSpec]:
        runs: list[RunSpec] = []
        i = 0
        text = normalize_tex_quotes(normalize_tex_dashes(text.replace("\r", "")))
        while i < len(text):
            if text.startswith("$$", i):
                end = text.find("$$", i + 2)
                if end != -1:
                    self._append_math_run(runs, text[i + 2:end].strip())
                    i = end + 2
                    continue
            if text.startswith(r"\(", i):
                end = text.find(r"\)", i + 2)
                if end != -1:
                    self._append_math_run(runs, text[i + 2:end].strip())
                    i = end + 2
                    continue
            if text.startswith(r"\[", i):
                end = text.find(r"\]", i + 2)
                if end != -1:
                    self._append_math_run(runs, text[i + 2:end].strip())
                    i = end + 2
                    continue
            if text[i] == "$":
                end = text.find("$", i + 1)
                if end != -1:
                    self._append_math_run(runs, text[i + 1:end].strip())
                    i = end + 1
                    continue
            if text[i] == "%" and (i == 0 or text[i - 1] != "\\"):
                while i < len(text) and text[i] != "\n":
                    i += 1
                continue
            if text.startswith("\\\\", i):
                self._append_run(runs, " ")
                i += 2
                continue
            if text.startswith("\\href", i):
                url, pos = parse_braced(text, i + len("\\href"))
                label, pos = parse_braced(text, pos)
                self._append_styled_runs(runs, self.to_runs(label), hyperlink=self.to_plain(url))
                i = pos
                continue
            if text.startswith("\\autoref", i) or text.startswith("\\ref", i):
                cmd_len = len("\\autoref") if text.startswith("\\autoref", i) else len("\\ref")
                key, pos = parse_braced(text, i + cmd_len)
                ref_text = self.reference_numbers.get(key, f"ref{{{key}}}")
                if text.startswith("\\autoref", i) and ref_text.isdigit():
                    ref_text = f"Eq. {ref_text}"
                if text.startswith("\\ref", i):
                    ref_text = re.sub(r"^(?:Table|Fig\.)\s+", "", ref_text)
                self._append_run(runs, ref_text)
                i = pos
                continue
            if text.startswith("\\eqref", i):
                key, pos = parse_braced(text, i + len("\\eqref"))
                ref_text = self.reference_numbers.get(key, f"ref{{{key}}}")
                self._append_run(runs, f"({ref_text})")
                i = pos
                continue
            if text.startswith("\\url", i):
                url, pos = parse_braced(text, i + len("\\url"))
                url_text = self.to_plain(url)
                self._append_run(runs, url_text, hyperlink=url_text)
                i = pos
                continue
            if text.startswith("\\rotatebox", i):
                pos = i + len("\\rotatebox")
                if text[pos:pos+1] == "[":
                    pos = text.index("]", pos) + 1
                _, pos = parse_braced(text, pos)
                content, pos = parse_braced(text, pos)
                self._append_styled_runs(runs, self.to_runs(content))
                i = pos
                continue
            if text.startswith("\\dag", i) and self._command_boundary(text, i + 4):
                self._append_run(runs, "†")
                i += 4
                continue
            if text.startswith("\\textsuperscript", i):
                inner, pos = parse_braced(text, i + len("\\textsuperscript"))
                self._append_styled_runs(runs, self.to_runs(inner), superscript=True)
                i = pos
                continue
            if text.startswith("\\texttt", i):
                inner, pos = parse_braced(text, i + len("\\texttt"))
                self._append_styled_runs(runs, self.to_runs(inner))
                i = pos
                continue
            if text.startswith("\\cite", i):
                keys, pos = parse_braced(text, i + len("\\cite"))
                numbers: list[int] = []
                for key in [item.strip() for item in keys.split(",") if item.strip()]:
                    if key not in self.cited_keys:
                        self.cited_keys.append(key)
                    if key not in self.citation_numbers:
                        self.citation_numbers[key] = len(self.citation_numbers) + 1
                    numbers.append(self.citation_numbers[key])
                numbers = sorted(dict.fromkeys(numbers))
                self._append_run(runs, "[" + ",".join(str(number) for number in numbers) + "]")
                i = pos
                continue
            if text.startswith("\\textbf", i):
                inner, pos = parse_braced(text, i + len("\\textbf"))
                self._append_styled_runs(runs, self.to_runs(inner), bold=True)
                i = pos
                continue
            if text.startswith("\\textit", i) or text.startswith("\\emph", i):
                command = "\\textit" if text.startswith("\\textit", i) else "\\emph"
                inner, pos = parse_braced(text, i + len(command))
                self._append_styled_runs(runs, self.to_runs(inner), italic=True)
                i = pos
                continue
            if text.startswith("\\textcopyright", i):
                self._append_run(runs, "©")
                i += len("\\textcopyright")
                continue
            if text.startswith("\\string\\", i):
                j = i + len("\\string\\")
                start = j
                while j < len(text) and (text[j].isalpha() or text[j] in "@*"):
                    j += 1
                self._append_run(runs, "\\" + text[start:j])
                i = j
                continue
            replaced = False
            for escape, replacement in self.SIMPLE_ESCAPES.items():
                if text.startswith(escape, i):
                    self._append_run(runs, replacement)
                    i += len(escape)
                    replaced = True
                    break
            if replaced:
                continue
            for command, replacement in self.SIMPLE_COMMANDS.items():
                if text.startswith(command, i) and self._command_boundary(text, i + len(command)):
                    pos = i + len(command)
                    if pos < len(text) and text[pos] == "{":
                        _, pos = parse_braced(text, pos)
                    self._append_run(runs, replacement)
                    i = pos
                    replaced = True
                    break
            if replaced:
                continue
            if text[i] == "\\":
                j = i + 1
                while j < len(text) and (text[j].isalpha() or text[j] == "*"):
                    j += 1
                if j < len(text) and text[j] == "{":
                    inner, pos = parse_braced(text, j)
                    self._append_styled_runs(runs, self.to_runs(inner))
                    i = pos
                    continue
                i = j if j > i + 1 else i + 1
                continue
            if text[i] in "{}":
                i += 1
                continue
            if text[i] == "~" or text[i] == "\n":
                self._append_run(runs, " ")
                i += 1
                continue
            start = i
            while i < len(text) and text[i] not in "\\{}~%\n$":
                i += 1
            self._append_run(runs, text[start:i])
        return self._normalize_runs(runs)

    def _append_math_run(self, runs: list[RunSpec], math_text: str) -> None:
        math_text = sanitize_math_text(math_text)
        if not math_text:
            return
        try:
            math_node = LatexMathParser(math_text).parse()
        except Exception:
            math_node = MathTextNode(self.to_plain(math_text))
        runs.append(RunSpec(text="", math_node=math_node))

    def to_plain(self, text: str) -> str:
        return normalize_space("".join(run.text for run in self.to_runs(text)))

    def _command_boundary(self, text: str, pos: int) -> bool:
        return pos >= len(text) or not text[pos].isalpha()

    def _append_styled_runs(
        self,
        runs: list[RunSpec],
        styled_runs: list[RunSpec],
        *,
        superscript: bool = False,
        hyperlink: str | None = None,
        bold: bool = False,
        italic: bool = False,
    ) -> None:
        for run in styled_runs:
            if run.math_node is not None:
                current = copy.deepcopy(run)
                current.bold = current.bold or bold
                current.italic = current.italic or italic
                current.superscript = current.superscript or superscript
                current.hyperlink = current.hyperlink or hyperlink
                runs.append(current)
                continue
            self._append_run(
                runs,
                run.text,
                superscript=run.superscript or superscript,
                hyperlink=run.hyperlink or hyperlink,
                bold=run.bold or bold,
                italic=run.italic or italic,
            )

    def _append_run(
        self,
        runs: list[RunSpec],
        text: str,
        *,
        superscript: bool = False,
        hyperlink: str | None = None,
        bold: bool = False,
        italic: bool = False,
    ) -> None:
        if not text:
            return
        if runs and runs[-1].math_node is None and (runs[-1].superscript, runs[-1].hyperlink, runs[-1].bold, runs[-1].italic) == (superscript, hyperlink, bold, italic):
            runs[-1].text += text
        else:
            runs.append(RunSpec(text=text, superscript=superscript, hyperlink=hyperlink, bold=bold, italic=italic))

    def _normalize_runs(self, runs: list[RunSpec]) -> list[RunSpec]:
        normalized: list[RunSpec] = []
        for run in runs:
            if run.math_node is not None:
                normalized.append(run)
                continue
            text = re.sub(r"\s+", " ", run.text)
            if not text:
                continue
            if normalized and normalized[-1].text.endswith(" ") and text.startswith(" "):
                text = text.lstrip()
            if normalized and normalized[-1].math_node is None and (normalized[-1].superscript, normalized[-1].hyperlink, normalized[-1].bold, normalized[-1].italic) == (
                run.superscript,
                run.hyperlink,
                run.bold,
                run.italic,
            ):
                normalized[-1].text += text
            else:
                normalized.append(RunSpec(text=text, superscript=run.superscript, hyperlink=run.hyperlink, bold=run.bold, italic=run.italic))
        return normalized


def next_rel_id(rel_root: ET.Element) -> str:
    max_id = 0
    for rel in rel_root.findall(f"{{{REL_NS}}}Relationship"):
        match = re.fullmatch(r"rId(\d+)", rel.attrib.get("Id", ""))
        if match:
            max_id = max(max_id, int(match.group(1)))
    return f"rId{max_id + 1}"


def add_content_type(content_root: ET.Element, ext: str) -> None:
    ext = ext.lstrip(".").lower()
    existing = {elem.attrib.get("Extension", "").lower() for elem in content_root.findall(f"{{{CT_NS}}}Default")}
    if ext in existing:
        return
    content_type = {
        "png": "image/png",
        "gif": "image/gif",
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "tif": "image/tiff",
        "tiff": "image/tiff",
    }.get(ext)
    if not content_type:
        raise ValueError(f"Unsupported image type for DOCX packaging: .{ext}")
    default = ET.SubElement(content_root, f"{{{CT_NS}}}Default")
    default.set("Extension", ext)
    default.set("ContentType", content_type)


def remove_content_type_default(package_entries: dict[str, bytes], ext: str) -> None:
    if "[Content_Types].xml" not in package_entries:
        return
    ext = ext.lstrip(".").lower()
    root = ET.fromstring(package_entries["[Content_Types].xml"])
    for elem in list(root):
        if elem.tag == f"{{{CT_NS}}}Default" and elem.attrib.get("Extension", "").lower() == ext:
            root.remove(elem)
    package_entries["[Content_Types].xml"] = serialize_xml(root, default_namespace=CT_NS)


EMBEDDED_FONT_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
EMBEDDED_FONT_KEEP_PREFIXES = ("inter", "stix two")


def keep_embedded_font(font_name: str) -> bool:
    normalized = re.sub(r"\s+", " ", font_name).strip().lower()
    return any(normalized == prefix or normalized.startswith(f"{prefix} ") for prefix in EMBEDDED_FONT_KEEP_PREFIXES)


def font_table_relationship_path(font_table_name: str) -> str:
    font_table_dir = posixpath.dirname(font_table_name)
    font_table_file = posixpath.basename(font_table_name)
    return f"{font_table_dir}/_rels/{font_table_file}.rels"


def strip_embedded_fonts(package_entries: dict[str, bytes]) -> None:
    embed_tags = {
        qn("w", "embedRegular"),
        qn("w", "embedBold"),
        qn("w", "embedItalic"),
        qn("w", "embedBoldItalic"),
    }
    retained_font_parts: set[str] = set()
    for font_table_name in ("word/fontTable.xml", "word/glossary/fontTable.xml"):
        if font_table_name not in package_entries:
            continue
        rels_name = font_table_relationship_path(font_table_name)
        rel_root = ET.fromstring(package_entries[rels_name]) if rels_name in package_entries else None
        rels_by_id = {rel.attrib.get("Id", ""): rel for rel in rel_root} if rel_root is not None else {}
        keep_rel_ids: set[str] = set()
        root = ET.fromstring(package_entries[font_table_name])
        for parent in root.findall(qn("w", "font")):
            font_name = parent.attrib.get(qn("w", "name"), "")
            keep_font = keep_embedded_font(font_name)
            for child in list(parent):
                if child.tag in embed_tags:
                    rel_id = child.attrib.get(qn("r", "id"), "")
                    rel = rels_by_id.get(rel_id)
                    if keep_font and rel is not None:
                        keep_rel_ids.add(rel_id)
                        retained_font_parts.add(resolve_package_target(font_table_name, rel.attrib.get("Target", "")))
                    else:
                        parent.remove(child)
        package_entries[font_table_name] = serialize_xml(
            root, root_namespaces=root_namespace_declarations(package_entries[font_table_name])
        )
        if rel_root is not None:
            for rel in list(rel_root):
                if rel.attrib.get("Type") == EMBEDDED_FONT_REL_TYPE and rel.attrib.get("Id", "") not in keep_rel_ids:
                    rel_root.remove(rel)
            if any(rel.attrib.get("Type") == EMBEDDED_FONT_REL_TYPE for rel in rel_root):
                package_entries[rels_name] = serialize_xml(rel_root, default_namespace=REL_NS)
            else:
                package_entries.pop(rels_name, None)
    for name in list(package_entries):
        if name.startswith("word/fonts/") and name not in retained_font_parts:
            del package_entries[name]
    if not any(name.startswith("word/fonts/") for name in package_entries):
        remove_content_type_default(package_entries, "odttf")


def relationship_source_part(rels_path: str) -> str | None:
    if not rels_path.endswith(".rels") or "/_rels/" not in rels_path:
        return None
    prefix, rels_name = rels_path.rsplit("/_rels/", 1)
    return f"{prefix}/{rels_name[:-5]}"


def relationship_ids_in_xml(xml_bytes: bytes) -> set[str]:
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return set()
    rel_attrs = {qn("r", "id"), qn("r", "embed"), qn("r", "link")}
    return {value for node in root.iter() for attr, value in node.attrib.items() if attr in rel_attrs}


def resolve_package_target(source_part: str, target: str) -> str:
    base_dir = posixpath.dirname(source_part)
    return posixpath.normpath(posixpath.join(base_dir, target)).lstrip("/")


def prune_unused_media_relationships(package_entries: dict[str, bytes]) -> None:
    referenced_media: set[str] = set()
    prunable_types = {
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
    }
    image_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
    for rels_name in [name for name in list(package_entries) if name.endswith(".rels")]:
        source_part = relationship_source_part(rels_name)
        if source_part is None or source_part not in package_entries:
            continue
        used_ids = relationship_ids_in_xml(package_entries[source_part])
        root = ET.fromstring(package_entries[rels_name])
        changed = False
        for rel in list(root):
            rel_type = rel.attrib.get("Type", "")
            rel_id = rel.attrib.get("Id", "")
            if rel_type in prunable_types and rel_id not in used_ids:
                root.remove(rel)
                changed = True
                continue
            if rel_type == image_type and rel.attrib.get("TargetMode") != "External":
                referenced_media.add(resolve_package_target(source_part, rel.attrib.get("Target", "")))
        if changed:
            package_entries[rels_name] = serialize_xml(root, default_namespace=REL_NS)
    for name in list(package_entries):
        if name.startswith("word/media/") and name not in referenced_media:
            del package_entries[name]


def cleanup_docx_package(package_entries: dict[str, bytes]) -> None:
    strip_embedded_fonts(package_entries)
    prune_unused_media_relationships(package_entries)


def unique_media_name_in_set(existing_names: set[str], stem: str, suffix: str) -> str:
    safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "-", stem) or "image"
    candidate = f"{safe_stem}{suffix}"
    counter = 1
    while candidate in existing_names:
        candidate = f"{safe_stem}-{counter}{suffix}"
        counter += 1
    return candidate


def raster_image_for_eps(path: Path) -> Path:
    if path.suffix.lower() != ".eps":
        return path
    for suffix in (".png", ".jpg", ".jpeg"):
        sibling = path.with_suffix(suffix)
        if sibling.exists():
            return sibling.resolve()
    png_path = path.with_suffix(".png")
    try:
        from PIL import Image
    except ImportError as exc:
        raise ValueError(
            f"EPS image requires a PNG/JPEG sibling or Pillow/Ghostscript conversion support: {path}"
        ) from exc
    try:
        with Image.open(path) as img:
            img.load(scale=5)
            img.save(png_path, "PNG", dpi=(300, 300))
    except Exception as exc:  # noqa: BLE001
        raise ValueError(
            f"Could not convert EPS image to PNG. Add a PNG/JPEG with the same basename as {path.name}."
        ) from exc
    return png_path.resolve()


def resolve_image_path(base_dir: Path, image_ref: str, root: Path | None = None) -> Path:
    raw = image_ref.strip()
    candidate = Path(raw)
    search_paths: list[Path] = []
    if candidate.is_absolute():
        search_paths.append(candidate)
    else:
        search_paths.extend(
            [
                base_dir / raw,
                base_dir / "media" / raw,
                base_dir / "latex_assets" / "media" / raw,
                base_dir.parent / raw,
                base_dir.parent / "media" / raw,
            ]
        )
    if root is not None:
        search_paths = [path for path in search_paths if path.resolve().is_relative_to(root)]
    if candidate.suffix:
        for path in search_paths:
            if path.exists():
                if path.suffix.lower() == ".eps":
                    return raster_image_for_eps(path)
                return path.resolve()
    else:
        for base in search_paths:
            for ext in (".png", ".jpg", ".jpeg", ".gif", ".tif", ".tiff", ".eps"):
                path = base.with_suffix(ext)
                if path.exists():
                    if ext == ".eps":
                        return raster_image_for_eps(path)
                    return path.resolve()
    raise FileNotFoundError(f"Could not resolve image referenced from LaTeX: {image_ref}")


def compute_column_widths(
    rows: list[list[str]], col_count: int, total_width: int = 4820, *, compact: bool = False
) -> list[int]:
    if col_count < 1 or total_width < col_count:
        raise ValueError("Table width must accommodate every column.")
    scores = [1] * col_count
    for row in rows:
        if any(cell.startswith("__MULTICOLUMN:") for cell in row):
            continue
        for index, cell in enumerate(row[:col_count]):
            scores[index] = max(scores[index], len(InlineLatexConverter({}, []).to_plain(cell).strip()))
    minimum = min(400, total_width // col_count)
    widths = [minimum] * col_count
    if compact and min(scores) <= 5 < max(scores):
        # Reserve only the space short labels need at 8 pt and give prose the rest.
        compact_widths = [max(350, 80 + score * 106) if score <= 5 else minimum for score in scores]
        if sum(compact_widths) < total_width:
            widths = compact_widths
            scores = [score if score > 5 else 0 for score in scores]
    available = total_width - sum(widths)
    total_score = sum(scores)
    widths = [width + available * score // total_score for width, score in zip(widths, scores)]
    remainder_column = scores.index(max(scores)) if compact else -1
    widths[remainder_column] += total_width - sum(widths)
    return widths


def looks_numeric(value: str) -> bool:
    candidate = normalize_space(value)
    if not candidate:
        return False
    return bool(
        re.fullmatch(
            r"\(?[-+]?(?:\d+(?:,\d{3})*|\d*\.\d+|\d+)(?:\s*(?:[%°]|[A-Za-zµ°][A-Za-z0-9µ°/%^.+-]*))*\)?",
            candidate,
        )
    )


def parse_png_size(path: Path) -> tuple[int, int]:
    data = path.read_bytes()
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError("Invalid PNG file.")
    width = struct.unpack(">I", data[16:20])[0]
    height = struct.unpack(">I", data[20:24])[0]
    return width, height


def parse_png_dpi(path: Path) -> tuple[float, float] | None:
    data = path.read_bytes()
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    offset = 8
    while offset + 12 <= len(data):
        chunk_length = struct.unpack(">I", data[offset : offset + 4])[0]
        chunk_type = data[offset + 4 : offset + 8]
        chunk_data_start = offset + 8
        chunk_data_end = chunk_data_start + chunk_length
        if chunk_data_end + 4 > len(data):
            break
        if chunk_type == b"pHYs" and chunk_length >= 9:
            pixels_per_unit_x = struct.unpack(">I", data[chunk_data_start : chunk_data_start + 4])[0]
            pixels_per_unit_y = struct.unpack(">I", data[chunk_data_start + 4 : chunk_data_start + 8])[0]
            unit_specifier = data[chunk_data_start + 8]
            if unit_specifier == 1:
                return pixels_per_unit_x * 0.0254, pixels_per_unit_y * 0.0254
            return None
        offset = chunk_data_end + 4
    return None


def parse_gif_size(path: Path) -> tuple[int, int]:
    data = path.read_bytes()
    width, height = struct.unpack("<HH", data[6:10])
    return width, height


def parse_jpeg_size(path: Path) -> tuple[int, int]:
    data = path.read_bytes()
    if data[:2] != b"\xff\xd8":
        raise ValueError("Invalid JPEG file.")
    i = 2
    while i < len(data):
        if data[i] != 0xFF:
            i += 1
            continue
        marker = data[i + 1]
        if marker in {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}:
            height = struct.unpack(">H", data[i + 5 : i + 7])[0]
            width = struct.unpack(">H", data[i + 7 : i + 9])[0]
            return width, height
        length = struct.unpack(">H", data[i + 2 : i + 4])[0]
        i += 2 + length
    raise ValueError("Could not determine JPEG dimensions.")


def parse_jpeg_dpi(path: Path) -> tuple[float, float] | None:
    data = path.read_bytes()
    if data[:2] != b"\xff\xd8":
        return None
    i = 2
    while i + 4 <= len(data):
        if data[i] != 0xFF:
            i += 1
            continue
        marker = data[i + 1]
        if marker == 0xD9:
            break
        if marker in {0xD8, 0x01} or 0xD0 <= marker <= 0xD7:
            i += 2
            continue
        length = struct.unpack(">H", data[i + 2 : i + 4])[0]
        if i + 2 + length > len(data):
            break
        segment = data[i + 4 : i + 2 + length]
        if marker == 0xE0 and segment.startswith(b"JFIF\x00") and len(segment) >= 14:
            units = segment[7]
            x_density = struct.unpack(">H", segment[8:10])[0]
            y_density = struct.unpack(">H", segment[10:12])[0]
            if units == 1:
                return float(x_density), float(y_density)
            if units == 2:
                return x_density * 2.54, y_density * 2.54
            return None
        i += 2 + length
    return None


def image_size(path: Path) -> tuple[int, int]:
    suffix = path.suffix.lower()
    if suffix == ".png":
        return parse_png_size(path)
    if suffix == ".gif":
        return parse_gif_size(path)
    if suffix in {".jpg", ".jpeg"}:
        return parse_jpeg_size(path)
    raise ValueError(f"Unsupported image format for sizing: {path.suffix}")


def image_dpi(path: Path) -> tuple[float, float]:
    suffix = path.suffix.lower()
    dpi: tuple[float, float] | None = None
    if suffix == ".png":
        dpi = parse_png_dpi(path)
    elif suffix in {".jpg", ".jpeg"}:
        dpi = parse_jpeg_dpi(path)
    if dpi is None:
        return DEFAULT_DPI, DEFAULT_DPI
    x_dpi, y_dpi = dpi
    return (
        x_dpi if x_dpi > 0 else DEFAULT_DPI,
        y_dpi if y_dpi > 0 else DEFAULT_DPI,
    )


def parse_width_hint_cm(width_hint: str | None, wide: bool) -> float:
    max_cm = MAX_WIDE_IMAGE_WIDTH_CM if wide else MAX_COLUMN_IMAGE_WIDTH_CM
    if not width_hint:
        return max_cm
    match = re.search(r"width\s*=\s*([0-9.]+)\s*(cm|mm|in|pt)", width_hint)
    if match:
        value = float(match.group(1))
        unit = match.group(2)
        if unit == "cm":
            cm = value
        elif unit == "mm":
            cm = value / 10.0
        elif unit == "in":
            cm = value * 2.54
        else:
            cm = value * 0.0352778
        return cm
    if "\\columnwidth" in width_hint:
        return MAX_COLUMN_IMAGE_WIDTH_CM
    if "\\textwidth" in width_hint:
        return MAX_WIDE_IMAGE_WIDTH_CM if wide else MAX_COLUMN_IMAGE_WIDTH_CM
    return max_cm


def native_image_width_cm(path: Path) -> float:
    width_px, height_px = image_size(path)
    x_dpi, y_dpi = image_dpi(path)
    native_width_from_x = (width_px / max(x_dpi, 1.0)) * 2.54
    native_height_from_y = (height_px / max(y_dpi, 1.0)) * 2.54
    native_width_from_y = native_height_from_y * width_px / max(height_px, 1)
    return min(native_width_from_x, native_width_from_y)


def compute_image_extent(path: Path, width_hint: str | None, wide: bool) -> tuple[int, int]:
    width_px, height_px = image_size(path)
    native_width_cm = native_image_width_cm(path)
    requested_width_cm = parse_width_hint_cm(width_hint, wide)
    if width_hint:
        width_cm = requested_width_cm
    else:
        width_cm = max(MIN_IMAGE_WIDTH_CM, min(requested_width_cm, max(native_width_cm, MIN_IMAGE_WIDTH_CM)))
    width_emu = int(width_cm * EMU_PER_CM)
    height_emu = max(1, int(width_emu * height_px / max(1, width_px)))
    return width_emu, height_emu


class MediaManager:
    IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

    def __init__(self, package_entries: dict[str, bytes], rel_root: ET.Element, content_root: ET.Element):
        self.package_entries = package_entries
        self.rel_root = rel_root
        self.content_root = content_root
        self.existing_names = {Path(name).name for name in package_entries if name.startswith("word/media/")}
        self.cache: dict[Path, str] = {}

    def add_image(self, source_path: Path) -> str:
        source_path = raster_image_for_eps(source_path).resolve()
        if source_path in self.cache:
            return self.cache[source_path]
        target_name = unique_media_name_in_set(self.existing_names, source_path.stem, source_path.suffix.lower())
        self.package_entries[f"word/media/{target_name}"] = source_path.read_bytes()
        self.existing_names.add(target_name)
        add_content_type(self.content_root, source_path.suffix)
        rid = next_rel_id(self.rel_root)
        rel = ET.SubElement(self.rel_root, f"{{{REL_NS}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", self.IMAGE_REL_TYPE)
        rel.set("Target", f"media/{target_name}")
        self.cache[source_path] = rid
        return rid


class DocxTemplateConverter:
    HYPERLINK_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"

    def __init__(
        self,
        template_path: Path,
        tex_path: Path,
        output_path: Path,
        conference: ConferenceInfo | None = None,
        project_root: Path | None = None,
    ):
        self.project_root = project_root.resolve() if project_root else None
        self.template_path = template_path
        self.tex_path = tex_path
        self.output_path = output_path
        self.parsed = LatexParser(tex_path, self.project_root).parse()
        self.bib_entries = BibParser.parse(self.parsed.bib_path)
        self.citation_numbers: dict[str, int] = {}
        self.reference_numbers: dict[str, str] = {}
        self.inline = InlineLatexConverter(self.citation_numbers, self.parsed.cited_keys, self.reference_numbers)
        if conference is None:
            latex_name = self.inline.to_plain(self.parsed.metadata.get("HeaderConference", ""))
            latex_location = self.inline.to_plain(self.parsed.metadata.get("HeaderLocation", ""))
            if not latex_name or not latex_location:
                raise ValueError(
                    "The LaTeX manuscript must define both conference header lines with "
                    "\\PSESelectConference, \\PSESetConference, or the legacy HeaderConference/HeaderLocation macros."
                )
            conference = ConferenceInfo(name=latex_name, location=latex_location)
        self.conference = validate_conference(conference)
        self.max_docpr_id = 100
        self.body_section_break: ET.Element | None = None
        self.final_section: ET.Element | None = None
        self.figure_paragraph_template: ET.Element | None = None
        self.cc_logo_paragraph_template: ET.Element | None = None
        self.equation_ppr_template: ET.Element | None = None
        self.table_anchor: ET.Element | None = None
        self.sample_table_pr: ET.Element | None = None
        self.rel_root: ET.Element | None = None
        self.hyperlinks: dict[str, str] = {}

    def _next_docpr_id(self) -> int:
        self.max_docpr_id += 1
        return self.max_docpr_id

    def convert(self) -> None:
        with zipfile.ZipFile(self.template_path) as archive:
            package_entries = {info.filename: archive.read(info.filename) for info in archive.infolist()}

        self._load_templates(package_entries)
        doc_tree = ET.ElementTree(ET.fromstring(package_entries["word/document.xml"]))
        rel_tree = ET.ElementTree(ET.fromstring(package_entries["word/_rels/document.xml.rels"]))
        content_tree = ET.ElementTree(ET.fromstring(package_entries["[Content_Types].xml"]))

        self.rel_root = rel_tree.getroot()
        self.max_docpr_id = self._compute_max_docpr_id(doc_tree.getroot())
        media = MediaManager(package_entries, self.rel_root, content_tree.getroot())

        self._build_document(doc_tree.getroot(), media)

        package_entries["word/document.xml"] = serialize_document_xml(doc_tree.getroot())
        package_entries["word/_rels/document.xml.rels"] = serialize_xml(rel_tree.getroot(), default_namespace=REL_NS)
        package_entries["[Content_Types].xml"] = serialize_xml(content_tree.getroot(), default_namespace=CT_NS)
        # Preserve the typesetter's runs, tabs and positioning in approved headers.
        if not any(self.conference == info and self.template_path.resolve() == word_template(key)
                   for key, info in CONFERENCE_PRESETS.items()):
            update_conference_header_entries(package_entries, self.conference)
        for name, data in list(package_entries.items()):
            if name.startswith("word/header") and name.endswith(".xml") and b"[Remaining Page" in data:
                root = ET.fromstring(data)
                for paragraph in root.findall(".//w:p", NS):
                    nodes = paragraph.findall(".//w:t", NS)
                    text = "".join(node.text or "" for node in nodes)
                    if text.strip() in {"[Remaining Page s]", "[Remaining Page Headers]"}:
                        for node in nodes:
                            node.text = ""
                package_entries[name] = serialize_xml(root, root_namespaces=root_namespace_declarations(data))
        cleanup_docx_package(package_entries)

        with zipfile.ZipFile(self.output_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for name in sorted(package_entries):
                archive.writestr(name, package_entries[name])

    def _load_templates(self, package_entries: dict[str, bytes]) -> None:
        document = ET.fromstring(package_entries["word/document.xml"])
        body = document.find("w:body", NS)
        if body is None:
            raise ValueError("Template DOCX is missing the document body.")
        self.table_anchor = next((anchor for anchor in body.findall(".//wp:anchor", NS)
                                  if anchor.find(".//wps:txbx", NS) is not None), None)
        table = body.find("w:tbl", NS)
        if table is not None:
            self.sample_table_pr = copy.deepcopy(table.find("w:tblPr", NS))
        paragraphs = body.findall("w:p", NS)
        self.figure_paragraph_template = copy.deepcopy(paragraphs[19])
        self.cc_logo_paragraph_template = copy.deepcopy(paragraphs[70])
        for paragraph in paragraphs:
            style = paragraph.find("w:pPr/w:pStyle", NS)
            if style is not None and style.attrib.get(qn("w", "val")) == "PSEEquation":
                ppr = paragraph.find("w:pPr", NS)
                if ppr is not None:
                    self.equation_ppr_template = copy.deepcopy(ppr)
                break
        sect_p = paragraphs[8].find("w:pPr/w:sectPr", NS)
        final_sect = body.find("w:sectPr", NS)
        if sect_p is None or final_sect is None:
            raise ValueError("Could not find the expected section properties in template.docx.")
        self.body_section_break = copy.deepcopy(sect_p)
        self.final_section = copy.deepcopy(final_sect)

    def _compute_max_docpr_id(self, root: ET.Element) -> int:
        max_id = 100
        for node in root.findall(".//wp:docPr", NS):
            try:
                max_id = max(max_id, int(node.attrib.get("id", "0")))
            except ValueError:
                pass
        return max_id

    def _build_document(self, document: ET.Element, media: MediaManager) -> None:
        body = document.find("w:body", NS)
        if body is None:
            raise ValueError("Template DOCX body missing.")
        for child in list(body):
            body.remove(child)

        metadata = self.parsed.metadata
        title_text = strip_leading_tex_comment_lines(metadata["PaperTitle"])
        authors_text = strip_leading_tex_comment_lines(metadata["PaperAuthors"])
        affiliations_text = strip_leading_tex_comment_lines(metadata["PaperAffiliations"])
        abstract_text = strip_leading_tex_comment_lines(metadata["PaperAbstract"])
        keywords_text = strip_leading_tex_comment_lines(metadata["PaperKeywords"])
        copyright_text = strip_leading_tex_comment_lines(metadata["PaperCopyrightText"])

        body.append(self._paragraph("PSETitle", self.inline.to_runs(title_text)))
        body.append(self._paragraph("PSEAuthorList", self.inline.to_runs(authors_text)))
        for line in split_tex_lines(affiliations_text):
            body.append(self._paragraph("PSEAuthorAffiliation", self._affiliation_runs(line)))
        body.append(self._paragraph("PSEAbstractHead", self.inline.to_runs("Abstract")))
        body.append(self._paragraph("PSEAbstractText", self.inline.to_runs(abstract_text)))
        keyword_runs = [RunSpec("Keywords:", bold=True)]
        if keywords_text:
            keyword_runs.extend(self.inline.to_runs(f" {keywords_text.lstrip()}"))
        body.append(self._paragraph("PSEKeywords", keyword_runs))
        body.append(self._section_break_paragraph())

        # First pass: map labels to figure/table/equation numbers
        fig_idx, tab_idx, eq_idx = 0, 0, 0
        for block in self.parsed.blocks:
            if isinstance(block, FigureBlock):
                fig_idx += 1
                if block.label:
                    self.reference_numbers[block.label] = f"Fig. {fig_idx}"
            elif isinstance(block, TableBlock):
                tab_idx += 1
                if block.label:
                    self.reference_numbers[block.label] = f"Table {tab_idx}"
            elif isinstance(block, EquationBlock):
                eq_idx += 1
                if block.label:
                    self.reference_numbers[block.label] = str(eq_idx)

        figure_index = 0
        table_index = 0
        equation_index = 0
        current_section = ""
        for block in self.parsed.blocks:
            if isinstance(block, HeadingBlock):
                current_section = normalize_space(self.inline.to_plain(block.title)).lower()
                style = {1: "PSEHead1", 2: "PSEHead2", 3: "PSEHead3", 4: "PSEHead4"}[block.level]
                body.append(self._paragraph(style, self.inline.to_runs(block.title)))
            elif isinstance(block, ParagraphBlock):
                body.append(self._paragraph_from_block(block))
            elif isinstance(block, FigureBlock):
                figure_index += 1
                image_path = resolve_image_path(self.tex_path.parent, block.path, self.project_root)
                rel_id = media.add_image(image_path)
                # A wide figure and its caption belong in one floating text box.
                # The picture itself must be inline INSIDE that box, not a separate anchor.
                figure = self._figure_paragraph(rel_id, image_path, block.width_hint, False,
                                                full_width=block.wide)
                caption_runs = [RunSpec(f"Figure {figure_index}. ", bold=True)]
                caption_runs.extend(self.inline.to_runs(block.caption.lstrip()))
                caption = self._paragraph("PSEFigureAndCaption", caption_runs)
                if block.wide:
                    body.append(self._floating_full_width_content(
                        "figure", figure=figure, caption=caption,
                        image_height_emu=compute_image_extent(image_path, block.width_hint, True)[1],
                    ))
                else:
                    body.extend((figure, caption))
            elif isinstance(block, TableBlock):
                table_index += 1
                caption_runs = [RunSpec(f"Table {table_index}: ", bold=True)]
                caption_runs.extend(self.inline.to_runs(block.caption.lstrip()))
                caption = self._paragraph("PSETableCaption", caption_runs)
                props = caption.find(qn("w", "pPr"))
                ET.SubElement(props, qn("w", "keepNext"))
                ET.SubElement(props, qn("w", "keepLines"))
                compact = block.wide and block.font_half_points == 16
                table = self._table_element(block.rows, block.wide, compact=compact)
                if block.font_half_points is not None:
                    # Caption inherits 9 pt from PSE_TableCaption, even with footnotesize cells.
                    for run in table.findall(".//w:r", NS):
                        props = run.find(qn("w", "rPr"))
                        if props is None:
                            props = ET.Element(qn("w", "rPr"))
                            run.insert(0, props)
                        ET.SubElement(props, qn("w", "sz"), {qn("w", "val"): str(block.font_half_points)})
                if block.wide:
                    body.append(self._floating_table(caption, table))
                else:
                    body.extend((caption, table))
            elif isinstance(block, EquationBlock):
                equation_index += 1
                body.append(self._equation_paragraph(block.text, equation_index))
            elif isinstance(block, CodeBlock):
                for line in block.lines:
                    body.append(self._paragraph("PSECode", [RunSpec(line)] if line else []))
            elif isinstance(block, DefinitionBlock):
                body.append(self._paragraph("PSETheoremTitle", self.inline.to_runs(block.title)))
                body.append(self._paragraph("PSEDefinition", self.inline.to_runs(block.body)))
            elif isinstance(block, CommandBlock) and block.name == "references":
                body.append(self._paragraph("PSEHead1", self.inline.to_runs("References")))
                for entry in self._selected_bib_entries():
                    body.append(self._paragraph("PSECitation", self.inline.to_runs(self._format_bib_entry(entry))))
            elif isinstance(block, CommandBlock) and block.name == "copyright":
                body.append(self._paragraph("PSECopyright", self.inline.to_runs(copyright_text)))
                body.append(self._copyright_logo_paragraph())

        body.append(self.final_section if self.final_section is not None else ET.Element(qn("w", "sectPr")))

    def _selected_bib_entries(self) -> list[BibEntry]:
        for key in self.parsed.cited_keys:
            if key not in self.citation_numbers:
                self.citation_numbers[key] = len(self.citation_numbers) + 1
        if self.parsed.nocite_all or not self.parsed.cited_keys:
            for entry in self.bib_entries:
                if entry.key not in self.citation_numbers:
                    self.citation_numbers[entry.key] = len(self.citation_numbers) + 1
        entries_by_key = {entry.key: entry for entry in self.bib_entries}
        result = []
        for key in sorted(self.citation_numbers.keys(), key=lambda k: self.citation_numbers[k]):
            if key in entries_by_key:
                result.append(entries_by_key[key])
        return result

    def _affiliation_runs(self, line: str) -> list[RunSpec]:
        return self.inline.to_runs(self._sanitize_corresponding_author_line(line.lstrip()))

    def _sanitize_corresponding_author_line(self, line: str) -> str:
        emails = re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", line)
        if "Corresponding Author:" not in line or len(set(emails)) != 1:
            return line
        line = re.sub(r"\\textsuperscript\{\*\}", "*", line, count=1)

        def clean_email(value: str) -> str:
            return value.strip().rstrip(".;,")

        href_pattern = re.compile(r"\\href\{mailto:(?P<email>[^}]+)\}\{(?P<label>[^}]+)\}")
        href_match = href_pattern.search(line)
        if href_match is not None:
            email = clean_email(href_match.group("email"))
            label = clean_email(href_match.group("label")) or email
            cleaned = f"\\href{{mailto:{email}}}{{{label}}}"
            remainder = line[href_match.end() :]
            remainder = remainder[1:] if remainder.startswith(".") else remainder
            return line[: href_match.start()] + cleaned + remainder

        plain_email = re.search(r"(?P<email>[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})(?P<trailing>\.)?", line)
        if plain_email is None:
            return line
        email = clean_email(plain_email.group("email"))
        replacement = f"\\href{{mailto:{email}}}{{{email}}}"
        suffix = line[plain_email.end() :]
        suffix = suffix[1:] if plain_email.group("trailing") and suffix.startswith(".") else suffix
        return line[: plain_email.start()] + replacement + suffix

    def _format_bib_entry(self, entry: BibEntry) -> str:
        result = self._format_bib_entry_base(entry)
        fields = entry.fields
        for name in ("doi", "url", "eprint", "note", "location", "address"):
            value = clean_bib_value(fields.get(name, ""))
            if not value or value in result:
                continue
            if name == "url" and fields.get("doi"):
                continue
            if name == "doi":
                value = "\\url{https://doi.org/" + value + "}"
            elif name == "url":
                value = "\\url{" + value + "}"
            elif name == "eprint":
                value = clean_bib_value(fields.get("eprinttype", fields.get("archiveprefix", "eprint"))) + ": " + value
                subject = clean_bib_value(fields.get("eprintclass", fields.get("primaryclass", "")))
                if subject:
                    value += " [" + subject + "]"
            result += " " + value
        return result.replace("?.", "?").replace("!.", "!")

    def _format_bib_entry_base(self, entry: BibEntry) -> str:
        fields = entry.fields
        authors = format_bibtex_names(fields.get("author", "")).rstrip(".")
        title = clean_bib_value(fields.get("title", ""))
        year = clean_bib_value(fields.get("date", fields.get("year", "")))
        doi = clean_bib_value(fields.get("doi", ""))
        doi_text = f" \\url{{https://doi.org/{doi}}}" if doi else ""
        if entry.entry_type == "article":
            journal = clean_bib_value(fields.get("journaltitle", fields.get("journal", "")))
            volume = clean_bib_value(fields.get("volume", ""))
            number = clean_bib_value(fields.get("number", ""))
            pages = clean_bib_value(fields.get("pages", ""))
            volume_issue = f"{volume}({number})" if volume and number else volume
            journal_bits = journal
            if volume_issue and pages:
                journal_bits = f"{journal_bits} {volume_issue}:{pages}".strip()
            elif volume_issue:
                journal_bits = f"{journal_bits} {volume_issue}".strip()
            elif pages:
                journal_bits = f"{journal_bits}:{pages}".strip(":")
            base = normalize_space(f"{authors}. {title}. {journal_bits} ({year}).")
            return f"{base}{doi_text}" if doi_text else base
        if entry.entry_type == "patent":
            base = (
                f"{authors}. {title}. "
                f"{clean_bib_value(fields.get('type', 'Patent'))} {clean_bib_value(fields.get('number', ''))}. "
                f"({year})."
            )
            return normalize_space(base)
        if entry.entry_type == "book":
            base = (
                f"{authors}. {title}. "
                f"{clean_bib_value(fields.get('publisher', ''))} "
                f"({year})."
            )
            isbn = clean_bib_value(fields.get("isbn", ""))
            return normalize_space(f"{base} ISBN {isbn}") if isbn else normalize_space(base)
        if entry.entry_type in {"incollection", "inbook", "inproceedings", "conference"}:
            editors = format_bibtex_names(fields.get("editor", ""))
            pages = clean_bib_value(fields.get("pages", ""))
            pages_text = f":{pages}" if pages else ""
            publisher = clean_bib_value(fields.get("publisher", ""))
            editor_text = f" Ed: {editors}." if editors else ""
            return (
                f"{authors}. {title}. In: "
                f"{clean_bib_value(fields.get('booktitle', ''))}.{editor_text} "
                f"{publisher}{pages_text} ({year}).{doi_text}"
            )
        if entry.entry_type == "online":
            author_text = f"{authors}. " if authors else ""
            organization = clean_bib_value(fields.get("organization", ""))
            publisher = f" {organization}." if organization else ""
            publication_year = f" ({year})." if year else ""
            url = clean_bib_value(fields.get("url", ""))
            link = rf" \url{{{url}}}" if url else ""
            access_date = clean_bib_value(fields.get("urldate", ""))
            accessed = f" [accessed {access_date}]" if url and access_date else ""
            return normalize_space(f"{author_text}{title}.{publisher}{publication_year}{link}{accessed}")
        if entry.entry_type == "techreport":
            institution = clean_bib_value(fields.get("institution", ""))
            return normalize_space(f"{authors}. {title}. {institution} ({year}).{doi_text}")
        return normalize_space(f"{authors}. {title}. ({year}).{doi_text}")

    def _equation_paragraph(self, value: str, equation_index: int) -> ET.Element:
        paragraph = ET.Element(qn("w", "p"))
        if self.equation_ppr_template is not None:
            paragraph.append(copy.deepcopy(self.equation_ppr_template))
        else:
            pPr = ET.SubElement(paragraph, qn("w", "pPr"))
            pStyle = ET.SubElement(pPr, qn("w", "pStyle"))
            pStyle.set(qn("w", "val"), "PSEEquation")
            
        def repl_ref(m):
            cmd, key = m.group(1), m.group(2)
            ref_text = self.reference_numbers.get(key, key)
            if cmd == "eqref": return f"({ref_text})"
            if cmd == "autoref" and ref_text.isdigit(): return f"Eq. {ref_text}"
            return ref_text
        value = sanitize_math_text(re.sub(r"\\(ref|autoref|eqref)\{([^}]+)\}", repl_ref, value))

        try:
            math_node = LatexMathParser(value).parse()
        except Exception:
            paragraph.append(self._run(RunSpec(self.inline.to_plain(value))))
        else:
            equation_root = ET.SubElement(paragraph, qn("m", "oMath"))
            self._build_math_node(equation_root, math_node)
        paragraph.append(self._tab_run())
        paragraph.append(self._tab_text_run(f"({equation_index})"))
        return paragraph

    def _build_math_node(self, parent: ET.Element, node: MathNode, bold: bool = False) -> None:
        if isinstance(node, MathSequenceNode):
            for item in node.items:
                self._build_math_node(parent, item, bold)
            return
        if isinstance(node, MathBoldNode):
            return self._build_math_node(parent, node.node, bold=True)
        if isinstance(node, MathAccentNode):
            acc = ET.SubElement(parent, qn("m", "acc"))
            acc_pr = ET.SubElement(acc, qn("m", "accPr"))
            chr_elem = ET.SubElement(acc_pr, qn("m", "chr"))
            chr_elem.set(qn("m", "val"), node.accent)
            self._append_math_ctrl_pr(acc_pr)
            base = ET.SubElement(acc, qn("m", "e"))
            self._build_math_node(base, node.base, bold)
            return
        if isinstance(node, MathTextNode):
            if node.text:
                parent.append(self._math_run(node.text, literal=node.literal, bold=bold))
            return
        if isinstance(node, MathFractionNode):
            frac = ET.SubElement(parent, qn("m", "f"))
            frac_pr = ET.SubElement(frac, qn("m", "fPr"))
            self._append_math_ctrl_pr(frac_pr)
            num = ET.SubElement(frac, qn("m", "num"))
            den = ET.SubElement(frac, qn("m", "den"))
            self._build_math_node(num, node.numerator)
            self._build_math_node(den, node.denominator)
            return
        if isinstance(node, MathScriptNode):
            if node.sub is not None and node.sup is not None:
                script = ET.SubElement(parent, qn("m", "sSubSup"))
                script_pr = ET.SubElement(script, qn("m", "sSubSupPr"))
                base = ET.SubElement(script, qn("m", "e"))
                sub = ET.SubElement(script, qn("m", "sub"))
                sup = ET.SubElement(script, qn("m", "sup"))
                self._append_math_ctrl_pr(script_pr)
                self._build_math_node(base, node.base, bold)
                self._build_math_node(sub, node.sub)
                self._build_math_node(sup, node.sup)
                return
            if node.sub is not None:
                script = ET.SubElement(parent, qn("m", "sSub"))
                script_pr = ET.SubElement(script, qn("m", "sSubPr"))
                base = ET.SubElement(script, qn("m", "e"))
                sub = ET.SubElement(script, qn("m", "sub"))
                self._append_math_ctrl_pr(script_pr)
                self._build_math_node(base, node.base, bold)
                self._build_math_node(sub, node.sub)
                return
            if node.sup is not None:
                script = ET.SubElement(parent, qn("m", "sSup"))
                script_pr = ET.SubElement(script, qn("m", "sSupPr"))
                base = ET.SubElement(script, qn("m", "e"))
                sup = ET.SubElement(script, qn("m", "sup"))
                self._append_math_ctrl_pr(script_pr)
                self._build_math_node(base, node.base, bold)
                self._build_math_node(sup, node.sup)
                return
            self._build_math_node(parent, node.base, bold)
            return
        if isinstance(node, MathNaryNode):
            nary = ET.SubElement(parent, qn("m", "nary"))
            nary_pr = ET.SubElement(nary, qn("m", "naryPr"))
            symbol = ET.SubElement(nary_pr, qn("m", "chr"))
            symbol.set(qn("m", "val"), node.operator)
            lim_loc = ET.SubElement(nary_pr, qn("m", "limLoc"))
            lim_loc.set(qn("m", "val"), node.lim_loc)
            self._append_math_ctrl_pr(nary_pr)
            if node.sub is not None:
                sub = ET.SubElement(nary, qn("m", "sub"))
                self._build_math_node(sub, node.sub)
            if node.sup is not None:
                sup = ET.SubElement(nary, qn("m", "sup"))
                self._build_math_node(sup, node.sup)
            expr = ET.SubElement(nary, qn("m", "e"))
            self._build_math_node(expr, node.body)
            return
        if isinstance(node, MathMatrixNode):
            matrix = ET.SubElement(parent, qn("m", "m"))
            matrix_pr = ET.SubElement(matrix, qn("m", "mPr"))
            mcs = ET.SubElement(matrix_pr, qn("m", "mcs"))
            mc = ET.SubElement(mcs, qn("m", "mc"))
            mc_pr = ET.SubElement(mc, qn("m", "mcPr"))
            column_count = max((len(row) for row in node.rows), default=1)
            count = ET.SubElement(mc_pr, qn("m", "count"))
            count.set(qn("m", "val"), str(column_count))
            column_align = ET.SubElement(mc_pr, qn("m", "mcJc"))
            column_align.set(qn("m", "val"), "center")
            self._append_math_ctrl_pr(matrix_pr)
            for row in node.rows:
                matrix_row = ET.SubElement(matrix, qn("m", "mr"))
                for cell in row:
                    cell_expr = ET.SubElement(matrix_row, qn("m", "e"))
                    self._build_math_node(cell_expr, cell)
            return
        raise ValueError(f"Unsupported math node: {type(node)!r}")

    def _append_math_ctrl_pr(self, parent: ET.Element) -> None:
        ctrl_pr = ET.SubElement(parent, qn("m", "ctrlPr"))
        ctrl_pr.append(self._math_word_rpr())

    def _math_word_rpr(self) -> ET.Element:
        rPr = ET.Element(qn("w", "rPr"))
        fonts = ET.SubElement(rPr, qn("w", "rFonts"))
        fonts.set(qn("w", "ascii"), "Cambria Math")
        fonts.set(qn("w", "hAnsi"), "Cambria Math")
        return rPr

    def _math_run(self, text: str, *, literal: bool = False, bold: bool = False) -> ET.Element:
        run = ET.Element(qn("m", "r"))
        if literal or all(ch in "=+-/()[]" for ch in text) or bold:
            math_rpr = ET.SubElement(run, qn("m", "rPr"))
            if literal:
                ET.SubElement(math_rpr, qn("m", "lit"))
            if all(ch in "=+-/()[]" for ch in text):
                style = ET.SubElement(math_rpr, qn("m", "sty"))
                style.set(qn("m", "val"), "p")
            elif bold:
                style = ET.SubElement(math_rpr, qn("m", "sty"))
                style.set(qn("m", "val"), "b")
        run.append(self._math_word_rpr())
        math_text = ET.SubElement(run, qn("m", "t"))
        if text.startswith(" ") or text.endswith(" ") or "  " in text:
            math_text.set(f"{{{XML_NS}}}space", "preserve")
        math_text.text = text
        return run

    def _tab_run(self) -> ET.Element:
        run = ET.Element(qn("w", "r"))
        ET.SubElement(run, qn("w", "tab"))
        return run

    def _tab_text_run(self, text: str) -> ET.Element:
        run = ET.Element(qn("w", "r"))
        ET.SubElement(run, qn("w", "tab"))
        t = ET.SubElement(run, qn("w", "t"))
        t.text = text
        return run

    def _paragraph(self, style_id: str, runs: list[RunSpec]) -> ET.Element:
        p = ET.Element(qn("w", "p"))
        pPr = ET.SubElement(p, qn("w", "pPr"))
        pStyle = ET.SubElement(pPr, qn("w", "pStyle"))
        pStyle.set(qn("w", "val"), style_id)
        if style_id == "PSECopyright":
            ET.SubElement(pPr, qn("w", "keepNext"))
            ET.SubElement(pPr, qn("w", "keepLines"))
        for run in runs:
            if run.math_node is not None:
                self._build_math_node(ET.SubElement(p, qn("m", "oMath")), run.math_node)
            elif run.hyperlink:
                if style_id == "PSECitation" and run.hyperlink.startswith("https://doi.org/") and run.text == run.hyperlink:
                    # Discretionary, zero-width break opportunities: the layout
                    # engine uses these only when the URL does not fit. Keep the
                    # hyperlink destination byte-for-byte unchanged.
                    run = copy.deepcopy(run)
                    prefix = "https://doi.org/"
                    identifier = run.text[len(prefix):]
                    run.text = prefix + "\u200b" + re.sub(r"([/.-])(?=.)", r"\1" + "\u200b", identifier)
                hyperlink = ET.SubElement(p, qn("w", "hyperlink"))
                hyperlink.set(qn("r", "id"), self._hyperlink_rel(run.hyperlink))
                
                word_run = self._run(run)
                
                rPr = word_run.find(qn("w", "rPr"))
                if rPr is None:
                    rPr = ET.Element(qn("w", "rPr"))
                    word_run.insert(0, rPr)
                
                rStyle = ET.Element(qn("w", "rStyle"))
                rStyle.set(qn("w", "val"), "Hyperlink")
                rPr.insert(0, rStyle)
                
                hyperlink.append(word_run)
            else:
                p.append(self._run(run))
        return p

    def _paragraph_from_block(self, block: ParagraphBlock) -> ET.Element:
        # Word stores the style ID in pStyle, not its display name (PSE_Text).
        return self._paragraph("PSEText", self.inline.to_runs(block.text))

    def _run(self, spec: RunSpec) -> ET.Element:
        run = ET.Element(qn("w", "r"))
        if spec.bold or spec.italic or spec.superscript:
            rPr = ET.SubElement(run, qn("w", "rPr"))
            if spec.bold:
                ET.SubElement(rPr, qn("w", "b"))
                ET.SubElement(rPr, qn("w", "bCs"))
            if spec.italic:
                ET.SubElement(rPr, qn("w", "i"))
                ET.SubElement(rPr, qn("w", "iCs"))
            if spec.superscript:
                vert = ET.SubElement(rPr, qn("w", "vertAlign"))
                vert.set(qn("w", "val"), "superscript")
        text = ET.SubElement(run, qn("w", "t"))
        if spec.text.startswith(" ") or spec.text.endswith(" ") or "  " in spec.text:
            text.set(f"{{{XML_NS}}}space", "preserve")
        text.text = spec.text
        return run

    def _hyperlink_rel(self, url: str) -> str:
        if self.rel_root is None:
            raise RuntimeError("Relationship root is not initialized.")
        if url in self.hyperlinks:
            return self.hyperlinks[url]
        rid = next_rel_id(self.rel_root)
        rel = ET.SubElement(self.rel_root, f"{{{REL_NS}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", self.HYPERLINK_REL_TYPE)
        rel.set("Target", url)
        rel.set("TargetMode", "External")
        self.hyperlinks[url] = rid
        return rid

    def _section_break_paragraph(self) -> ET.Element:
        p = ET.Element(qn("w", "p"))
        pPr = ET.SubElement(p, qn("w", "pPr"))
        pStyle = ET.SubElement(pPr, qn("w", "pStyle"))
        pStyle.set(qn("w", "val"), "PSEKeywords")
        if self.body_section_break is not None:
            pPr.append(copy.deepcopy(self.body_section_break))
        return p

    def _figure_paragraph(self, rel_id: str, image_path: Path, width_hint: str | None, wide: bool, *, full_width: bool = False) -> ET.Element:
        p = copy.deepcopy(self.figure_paragraph_template)
        for child in list(p):
            p.remove(child)
        pPr = ET.SubElement(p, qn("w", "pPr"))
        ET.SubElement(pPr, qn("w", "pStyle"), {qn("w", "val"): "PSEFigureAndCaption"})
        ET.SubElement(pPr, qn("w", "jc"), {qn("w", "val"): "center"})
        run = ET.SubElement(p, qn("w", "r"))
        drawing = ET.SubElement(run, qn("w", "drawing"))
        width, height = compute_image_extent(image_path, width_hint, wide or full_width)
        
        if wide:
            container = ET.SubElement(drawing, qn("wp", "anchor"))
            container.set("distT", "0")
            container.set("distB", "0")
            container.set("distL", "0")
            container.set("distR", "0")
            container.set("simplePos", "0")
            container.set("relativeHeight", "251658240")
            container.set("behindDoc", "0")
            container.set("locked", "0")
            container.set("layoutInCell", "1")
            container.set("allowOverlap", "1")
            simplePos = ET.SubElement(container, qn("wp", "simplePos"))
            simplePos.set("x", "0")
            simplePos.set("y", "0")
            positionH = ET.SubElement(container, qn("wp", "positionH"))
            positionH.set("relativeFrom", "margin")
            posOffsetH = ET.SubElement(positionH, qn("wp", "posOffset"))
            posOffsetH.text = "0"
            positionV = ET.SubElement(container, qn("wp", "positionV"))
            positionV.set("relativeFrom", "paragraph")
            posOffsetV = ET.SubElement(positionV, qn("wp", "posOffset"))
            posOffsetV.text = "0"
            extent = ET.SubElement(container, qn("wp", "extent"))
            extent.set("cx", str(width))
            extent.set("cy", str(height))
            effectExtent = ET.SubElement(container, qn("wp", "effectExtent"))
            effectExtent.set("l", "0")
            effectExtent.set("t", "0")
            effectExtent.set("r", "0")
            effectExtent.set("b", "0")
            wrapTopAndBottom = ET.SubElement(container, qn("wp", "wrapTopAndBottom"))
        else:
            container = ET.SubElement(drawing, qn("wp", "inline"))
            container.set("distT", "0")
            container.set("distB", "0")
            container.set("distL", "0")
            container.set("distR", "0")
            extent = ET.SubElement(container, qn("wp", "extent"))
            extent.set("cx", str(width))
            extent.set("cy", str(height))
            effectExtent = ET.SubElement(container, qn("wp", "effectExtent"))
            effectExtent.set("l", "0")
            effectExtent.set("t", "0")
            effectExtent.set("r", "0")
            effectExtent.set("b", "0")
            
        docPr = ET.SubElement(container, qn("wp", "docPr"))
        docPr.set("id", str(self._next_docpr_id()))
        docPr.set("name", f"Picture {self.max_docpr_id}")
        cNvGraphicFramePr = ET.SubElement(container, qn("wp", "cNvGraphicFramePr"))
        graphicFrameLocks = ET.SubElement(cNvGraphicFramePr, qn("a", "graphicFrameLocks"))
        graphicFrameLocks.set("xmlns:a", "http://schemas.openxmlformats.org/drawingml/2006/main")
        graphicFrameLocks.set("noChangeAspect", "1")
        graphic = ET.SubElement(container, qn("a", "graphic"))
        graphic.set("xmlns:a", "http://schemas.openxmlformats.org/drawingml/2006/main")
        graphicData = ET.SubElement(graphic, qn("a", "graphicData"))
        graphicData.set("uri", "http://schemas.openxmlformats.org/drawingml/2006/picture")
        pic = ET.SubElement(graphicData, qn("pic", "pic"))
        pic.set("xmlns:pic", "http://schemas.openxmlformats.org/drawingml/2006/picture")
        nvPicPr = ET.SubElement(pic, qn("pic", "nvPicPr"))
        cNvPr = ET.SubElement(nvPicPr, qn("pic", "cNvPr"))
        cNvPr.set("id", str(self._next_docpr_id()))
        cNvPr.set("name", f"Picture {self.max_docpr_id}")
        cNvPicPr = ET.SubElement(nvPicPr, qn("pic", "cNvPicPr"))
        blipFill = ET.SubElement(pic, qn("pic", "blipFill"))
        blip = ET.SubElement(blipFill, qn("a", "blip"))
        blip.set(qn("r", "embed"), rel_id)
        stretch = ET.SubElement(blipFill, qn("a", "stretch"))
        fillRect = ET.SubElement(stretch, qn("a", "fillRect"))
        spPr = ET.SubElement(pic, qn("pic", "spPr"))
        xfrm = ET.SubElement(spPr, qn("a", "xfrm"))
        off = ET.SubElement(xfrm, qn("a", "off"))
        off.set("x", "0")
        off.set("y", "0")
        ext = ET.SubElement(xfrm, qn("a", "ext"))
        ext.set("cx", str(width))
        ext.set("cy", str(height))
        prstGeom = ET.SubElement(spPr, qn("a", "prstGeom"))
        prstGeom.set("prst", "rect")
        avLst = ET.SubElement(prstGeom, qn("a", "avLst"))
        return p

    def _copyright_logo_paragraph(self) -> ET.Element:
        if self.cc_logo_paragraph_template is None:
            raise ValueError("Copyright logo paragraph template is unavailable.")
        paragraph = copy.deepcopy(self.cc_logo_paragraph_template)
        self._refresh_drawing_markup_ids(paragraph)
        return paragraph

    def _refresh_drawing_markup_ids(self, paragraph: ET.Element) -> None:
        anchor_attr = f"{{{WP14_NS}}}anchorId"
        edit_attr = f"{{{WP14_NS}}}editId"
        for node in paragraph.iter():
            if anchor_attr in node.attrib:
                node.set(anchor_attr, secrets.token_hex(4).upper())
            if edit_attr in node.attrib:
                node.set(edit_attr, secrets.token_hex(4).upper())

    def _floating_table(self, caption: ET.Element, table: ET.Element) -> ET.Element:
        """Compatibility wrapper: preserve the existing wide-table behavior."""
        return self._floating_full_width_content("table", caption=caption, table=table)

    def _floating_full_width_content(
        self, content_type: str, *, caption: ET.Element,
        table: ET.Element | None = None, figure: ET.Element | None = None,
        image_height_emu: int | None = None,
    ) -> ET.Element:
        """Place a wide table or figure with its caption in one editable Word text box."""
        if content_type not in {"table", "figure"}:
            raise ValueError(f"Unknown floating content type: {content_type}")
        if content_type == "table" and table is None:
            raise ValueError("Wide table content is missing.")
        if content_type == "figure" and (figure is None or image_height_emu is None):
            raise ValueError("Wide figure or its dimensions are missing.")
        if self.table_anchor is None:
            raise ValueError("The Word template needs a floating text box for page-width content.")
        anchor = copy.deepcopy(self.table_anchor)
        for attr in ("anchorId", "editId"):
            anchor.attrib.pop(qn("wp14", attr), None)
        shape_id = self._next_docpr_id()
        doc_pr = anchor.find("wp:docPr", NS)
        if doc_pr is None:
            raise ValueError("Floating text box lacks drawing properties.")
        doc_pr.attrib.update(id=str(shape_id), name=f"{content_type.title()} box {shape_id}")
        anchor.attrib.update(locked="1", allowOverlap="0", behindDoc="0")
        for axis, align in (("H", "left"), ("V", "top")):
            position = anchor.find(f"wp:position{axis}", NS)
            if position is None:
                raise ValueError("Floating text box lacks position properties.")
            position.clear()
            position.set("relativeFrom", "margin")
            ET.SubElement(position, qn("wp", "align")).text = align
        if content_type == "table":
            height = round((1.6 + 0.48 * len(table.findall("w:tr", NS))) * EMU_PER_CM)
            elements = [caption, table, ET.Element(qn("w", "p"))]
        else:
            # Initial height includes the picture plus a caption allowance.
            # spAutoFit below allows Word to grow for wrapped captions.
            height = image_height_emu + round(1.6 * EMU_PER_CM)
            elements = [figure, caption]
        for path in ("wp:extent", ".//wps:spPr/a:xfrm/a:ext"):
            extent = anchor.find(path, NS)
            if extent is None:
                raise ValueError(f"Floating text box lacks {path}.")
            extent.attrib.update(cx=str(round(17.5 * EMU_PER_CM)), cy=str(height))
        line = anchor.find(".//wps:spPr/a:ln", NS)
        if line is not None:
            line.clear()
            ET.SubElement(line, qn("a", "noFill"))
        props = anchor.find(".//wps:bodyPr", NS)
        if props is None:
            raise ValueError("Floating text box lacks body properties.")
        props.attrib.update(lIns="90000", rIns="90000", anchor="t")
        props[:] = [ET.Element(qn("a", "spAutoFit"))]
        content = anchor.find(".//w:txbxContent", NS)
        if content is None:
            raise ValueError("Floating text box lacks content container.")
        content[:] = elements
        paragraph = self._paragraph("PSEText", [])
        drawing = ET.SubElement(ET.SubElement(paragraph, qn("w", "r")), qn("w", "drawing"))
        drawing.append(anchor)
        return paragraph

    def _table_element(self, rows: list[list[str]], wide: bool = False, *, compact: bool = False) -> ET.Element:
        tbl = ET.Element(qn("w", "tbl"))
        tblPr = copy.deepcopy(self.sample_table_pr) if self.sample_table_pr is not None else ET.Element(qn("w", "tblPr"))
        floating = tblPr.find(qn("w", "tblpPr"))
        if floating is not None:
            tblPr.remove(floating)
        margins = tblPr.find(qn("w", "tblCellMar"))
        if margins is None:
            margins = ET.SubElement(tblPr, qn("w", "tblCellMar"))
        for side in ("left", "right"):
            node = margins.find(qn("w", side))
            if node is None:
                node = ET.SubElement(margins, qn("w", side))
            node.set(qn("w", "w"), "40")
            node.set(qn("w", "type"), "dxa")
        tbl.append(tblPr)
        column_count = max((sum(int(m[1]) if (m := re.match(r"__MULTICOLUMN:(\d+)__", cell)) else 1 for cell in row) for row in rows), default=1)
        widths = compute_column_widths(rows, column_count, 9638 if wide else 4820, compact=compact)
        for tag, attrs in [("tblW", {"w": str(sum(widths)), "type": "dxa"}), ("tblLayout", {"type": "fixed"})]:
            old = tblPr.find(qn("w", tag))
            if old is not None:
                tblPr.remove(old)
            node = ET.SubElement(tblPr, qn("w", tag))
            for key, value in attrs.items():
                node.set(qn("w", key), value)
        grid = ET.SubElement(tbl, qn("w", "tblGrid"))
        for width in widths:
            col = ET.SubElement(grid, qn("w", "gridCol"))
            col.set(qn("w", "w"), str(width))
        for row_index, row in enumerate(rows):
            tr = ET.SubElement(tbl, qn("w", "tr"))
            trPr = ET.SubElement(tr, qn("w", "trPr"))
            ET.SubElement(trPr, qn("w", "cantSplit"))
            if row_index == 0:
                ET.SubElement(trPr, qn("w", "tblHeader"))
                cnf = ET.SubElement(trPr, qn("w", "cnfStyle"))
                for key, value in {
                    "val": "100000000000",
                    "firstRow": "1",
                    "lastRow": "0",
                    "firstColumn": "0",
                    "lastColumn": "0",
                    "oddVBand": "0",
                    "evenVBand": "0",
                    "oddHBand": "0",
                    "evenHBand": "0",
                    "firstRowFirstColumn": "0",
                    "firstRowLastColumn": "0",
                    "lastRowFirstColumn": "0",
                    "lastRowLastColumn": "0",
                }.items():
                    cnf.set(qn("w", key), value)
            padded = row + [""] * (column_count - len(row))
            col_index = 0
            cell_index = 0
            while col_index < column_count:
                cell_text = padded[cell_index]
                cell_index += 1
                span = 1
                if cell_text.startswith("__MULTICOLUMN:"):
                    end_marker = cell_text.find("__", 14)
                    if end_marker != -1:
                        span = int(cell_text[14:end_marker])
                        cell_text = cell_text[end_marker+2:]
                tc = ET.SubElement(tr, qn("w", "tc"))
                tcPr = ET.SubElement(tc, qn("w", "tcPr"))
                tcW = ET.SubElement(tcPr, qn("w", "tcW"))
                span_width = sum(widths[col_index : min(col_index + span, column_count)])
                tcW.set(qn("w", "w"), str(span_width))
                tcW.set(qn("w", "type"), "dxa")
                if span > 1:
                    gridSpan = ET.SubElement(tcPr, qn("w", "gridSpan"))
                    gridSpan.set(qn("w", "val"), str(span))
                p = ET.SubElement(tc, qn("w", "p"))
                pPr = ET.SubElement(p, qn("w", "pPr"))
                pStyle = ET.SubElement(pPr, qn("w", "pStyle"))
                pStyle.set(qn("w", "val"), "PSETableContent")
                if span == column_count:
                    ET.SubElement(pPr, qn("w", "keepNext"))
                if compact:
                    ET.SubElement(pPr, qn("w", "spacing"), {
                        qn("w", "before"): "0", qn("w", "after"): "0",
                        qn("w", "line"): "240", qn("w", "lineRule"): "auto",
                    })
                if col_index + span - 1 == column_count - 1 and looks_numeric(cell_text):
                    jc = ET.SubElement(pPr, qn("w", "jc"))
                    jc.set(qn("w", "val"), "right")
                if row_index == 0:
                    rPr = ET.SubElement(pPr, qn("w", "rPr"))
                    ET.SubElement(rPr, qn("w", "b"))
                    ET.SubElement(rPr, qn("w", "bCs"))
                runs = self.inline.to_runs(cell_text) or [RunSpec("")]
                for run in runs:
                    current = copy.deepcopy(run)
                    if row_index == 0:
                        current.bold = True
                    if current.math_node is not None:
                        oMath = ET.SubElement(p, qn("m", "oMath"))
                        self._build_math_node(oMath, current.math_node)
                    else:
                        p.append(self._run(current))
                col_index += span
        return tbl

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert the LaTeX manuscript back into a DOCX that reuses template.docx styling."
    )
    parser.add_argument("--input", default="main.tex", help="Path to the LaTeX file. Defaults to main.tex.")
    parser.add_argument("--template", help="Override the conference Word template.")
    parser.add_argument("--output", default="main-from-latex.docx", help="Path to the generated DOCX.")
    parser.add_argument(
        "--conference",
        choices=[*CONFERENCE_PRESETS, LATEX_CONFERENCE_KEY, CUSTOM_CONFERENCE_KEY],
        default=DEFAULT_CONFERENCE_KEY,
        help=(
            "Conference header preset. Use 'latex' to read conference information from the manuscript "
            "or 'custom' with --conference-name and --conference-location."
        ),
    )
    parser.add_argument("--conference-name", default="", help="Custom conference name.")
    parser.add_argument(
        "--conference-location",
        default="",
        help="Custom conference location and dates, as they should appear in the Word header.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    tex_path = Path(args.input).resolve()
    template_path = Path(args.template).resolve() if args.template else word_template(args.conference)
    output_path = Path(args.output).resolve()
    if not tex_path.is_file():
        raise FileNotFoundError(f"LaTeX input not found: {tex_path}")
    if not template_path.is_file():
        raise FileNotFoundError(f"Template DOCX not found: {template_path}")
    if args.conference != CUSTOM_CONFERENCE_KEY and (args.conference_name or args.conference_location):
        raise ValueError("--conference-name and --conference-location may only be used with --conference custom.")
    conference = resolve_conference_selection(
        args.conference,
        custom_name=args.conference_name,
        custom_location=args.conference_location,
    )
    DocxTemplateConverter(
        template_path=template_path,
        tex_path=tex_path,
        output_path=output_path,
        conference=conference,
    ).convert()
    print(f"Wrote {output_path}")


if __name__ == "__main__":
    main()
