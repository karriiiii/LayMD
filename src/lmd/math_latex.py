"""Parse a small, non-executable LaTeX math grammar into editable Office Math."""

import re

from docx.oxml.ns import nsmap, qn
from lxml import etree

from .errors import LmdError

SYMBOLS = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "omicron": "ο", "pi": "π", "varpi": "ϖ",
    "rho": "ρ", "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ",
    "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π",
    "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "pm": "±", "mp": "∓", "times": "×", "div": "÷", "cdot": "⋅", "ast": "∗", "circ": "∘",
    "bullet": "∙", "oplus": "⊕", "otimes": "⊗", "odot": "⊙", "lnot": "¬", "neg": "¬",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠", "equiv": "≡",
    "approx": "≈", "sim": "∼", "simeq": "≃", "cong": "≅", "propto": "∝", "ll": "≪", "gg": "≫",
    "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "subseteq": "⊆", "supset": "⊃",
    "supseteq": "⊇", "cup": "∪", "cap": "∩", "setminus": "∖", "emptyset": "∅", "varnothing": "∅",
    "forall": "∀", "exists": "∃", "nexists": "∄", "land": "∧", "lor": "∨", "wedge": "∧", "vee": "∨",
    "partial": "∂", "nabla": "∇", "infty": "∞", "angle": "∠", "triangle": "△", "degree": "°",
    "parallel": "∥", "perp": "⊥", "mid": "∣", "dots": "…", "ldots": "…", "cdots": "⋯",
    "vdots": "⋮", "ddots": "⋱", "prime": "′", "hbar": "ℏ", "ell": "ℓ", "Re": "ℜ", "Im": "ℑ",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "gets": "←", "leftrightarrow": "↔",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔", "mapsto": "↦", "iff": "⇔",
    "uparrow": "↑", "downarrow": "↓", "implies": "⇒", "therefore": "∴", "because": "∵",
    "cdotp": "⋅", "star": "⋆", "diamond": "⋄", "ominus": "⊖", "oslash": "⊘",
    "longrightarrow": "⟶", "longleftarrow": "⟵", "Longrightarrow": "⟹", "Longleftarrow": "⟸",
    "longleftrightarrow": "⟷", "Longleftrightarrow": "⟺", "longmapsto": "⟼",
    "leqslant": "⩽", "geqslant": "⩾", "prec": "≺", "succ": "≻", "asymp": "≍",
    "aleph": "ℵ", "top": "⊤", "bot": "⊥", "imath": "ı", "jmath": "ȷ", "varkappa": "ϰ",
}
NARY = {
    "sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬", "iiint": "∭",
    "oint": "∮", "oiint": "∯", "oiiint": "∰", "bigcup": "⋃", "bigcap": "⋂",
    "bigvee": "⋁", "bigwedge": "⋀", "bigoplus": "⨁", "bigotimes": "⨂",
}
FUNCTIONS = frozenset(
    "sin cos tan cot sec csc arcsin arccos arctan arccot sinh cosh tanh coth log ln lg exp "
    "lim liminf limsup max min sup inf det dim ker gcd arg deg hom Pr tg ctg".split()
)
ACCENTS = {
    "hat": "\u0302", "widehat": "\u0302", "bar": "\u0305", "vec": "\u20d7", "overrightarrow": "\u20d7",
    "dot": "\u0307", "ddot": "\u0308", "tilde": "\u0303", "widetilde": "\u0303", "check": "\u030c",
    "acute": "\u0301", "grave": "\u0300", "breve": "\u0306",
}
DELIMITERS = {
    "{": "{", "}": "}", "lbrace": "{", "rbrace": "}", "langle": "⟨", "rangle": "⟩",
    "lceil": "⌈", "rceil": "⌉", "lfloor": "⌊", "rfloor": "⌋", "vert": "|", "Vert": "‖",
    "lvert": "|", "rvert": "|", "lVert": "‖", "rVert": "‖", "|": "‖", "backslash": "\\",
    "lbrack": "[", "rbrack": "]",
}
_MATRICES = {
    "matrix": None, "smallmatrix": None, "aligned": None, "pmatrix": "()", "bmatrix": "[]",
    "Bmatrix": "{}", "vmatrix": "||", "Vmatrix": "‖‖", "cases": ("{", ""),
}
_SPACES = {" ": " ", ",": "\u2009", ":": "\u2005", ";": "\u2004", "quad": "\u2003", "qquad": "\u2003\u2003"}
_ESCAPES = {c: c for c in "_^{%}#&$~"}
_TEXT_ESCAPES = {**_ESCAPES, "\\": "\\", "backslash": "\\", "textbackslash": "\\", " ": " "}
_SCRIPTS = {"mathbb": "double-struck", "mathcal": "script", "mathfrak": "fraktur"}
_STYLES = {"mathbf": "b", "mathrm": "p", "mathit": "i", "boldsymbol": "bi"}
_TOKEN = re.compile(r"\\(?:[a-zA-Z]+|.)|.", re.DOTALL)
_MAX_LENGTH = 16384
_MAX_DEPTH = 64


def _node(tag: str, *children: etree._Element, val: str | None = None) -> etree._Element:
    element = etree.Element(qn("m:" + tag))
    if val is not None:
        element.set(qn("m:val"), val)
    element.extend(children)
    return element


def _run(value: str, *, normal: bool = False) -> etree._Element:
    text = _node("t")
    if value != value.strip():
        text.set(qn("xml:space"), "preserve")
    text.text = value
    return _node("r", _node("rPr", _node("nor")), text) if normal else _node("r", text)


def _delimited(left, right, groups, separator=None):
    props = _node("dPr", _node("begChr", val=left))
    if separator is not None:
        props.append(_node("sepChr", val=separator))
    props.append(_node("endChr", val=right))
    return _node("d", props, *(_node("e", *group) for group in groups))


def _matrix_properties(environment: str, columns: int) -> etree._Element:
    """Declare the column count explicitly so Word keeps the original grid."""
    specs = _node("mcs")
    if environment == "aligned":
        groups = [(1, "right" if i % 2 == 0 else "left") for i in range(columns)]
    else:
        groups = [(columns, "left" if environment == "cases" else "center")]
    for count, align in groups:
        props = _node("mcPr", _node("count", val=str(count)), _node("mcJc", val=align))
        specs.append(_node("mc", props))
    return _node("mPr", specs)


def _scripted(base, scripts):
    if not scripts:
        return base
    kind = "sSubSup" if len(scripts) == 2 else "sSub" if "_" in scripts else "sSup"
    result = _node(kind, _node("e", *base))
    for marker, name in (("_", "sub"), ("^", "sup")):
        if marker in scripts:
            result.append(_node(name, *scripts[marker]))
    return [result]


def _format(nodes, name):
    for node in nodes:
        for run in node.iter(qn("m:r")):
            props = run.find(qn("m:rPr"))
            if props is None:
                props = _node("rPr")
                run.insert(0, props)
            if name in _SCRIPTS:
                if props.find(qn("m:scr")) is None:
                    props.insert(0, _node("scr", val=_SCRIPTS[name]))
            else:
                style = props.find(qn("m:sty"))
                if style is None:
                    props.append(_node("sty", val=_STYLES[name]))
                elif {style.get(qn("m:val")), _STYLES[name]} == {"b", "i"}:
                    style.set(qn("m:val"), "bi")
    return nodes


class _Parser:
    def __init__(self, source: str):
        self.source = source
        self.pos = 0
        self.depth = 0

    def fail(self, message):
        raise LmdError(f"LaTeX, позиция {self.pos + 1}. {message}")

    def peek(self, *, spaces=False):
        if not spaces:
            while self.pos < len(self.source) and self.source[self.pos].isspace():
                self.pos += 1
        match = _TOKEN.match(self.source, self.pos)
        return match[0] if match else ""

    def take(self, *, spaces=False):
        token = self.peek(spaces=spaces)
        if not token:
            self.fail("Неожиданный конец формулы")
        self.pos += len(token)
        return token

    def expect(self, expected):
        if self.peek() != expected:
            self.fail(f"Ожидалось {expected!r}")
        self.take()

    def sequence(self, *stops):
        nodes = []
        open_parens: list[int] = []
        pending = 0
        while token := self.peek():
            if token in stops and not pending:
                break
            if ")" in stops:
                pending += (token == "(") - (token == ")")
            base = self.atom()
            is_plain_open = (
                len(base) == 1
                and base[0].tag == qn("m:r")
                and base[0].find(qn("m:rPr")) is None
                and base[0].find(qn("m:t")) is not None
                and base[0].find(qn("m:t")).text == "("
            )
            is_plain_close = (
                len(base) == 1
                and base[0].tag == qn("m:r")
                and base[0].find(qn("m:rPr")) is None
                and base[0].find(qn("m:t")) is not None
                and base[0].find(qn("m:t")).text == ")"
            )
            scripts = self.scripts()
            if is_plain_open and not scripts:
                open_parens.append(len(nodes))
                nodes.extend(base)
            elif is_plain_close and open_parens:
                start_idx = open_parens.pop()
                if scripts:
                    inner = nodes[start_idx + 1:]
                    del nodes[start_idx:]
                    nodes.extend(_scripted([_delimited("(", ")", [inner])], scripts))
                else:
                    nodes.extend(base)
            else:
                nodes.extend(_scripted(base, scripts))
        return nodes

    def scripts(self):
        result = {}
        while self.peek() in ("^", "_"):
            key = self.take()
            if key in result:
                self.fail("Повторный индекс")
            result[key] = self.atom()
        return result

    def literal(self):
        self.expect("{")
        chars = []
        while self.peek(spaces=True) != "}":
            tok = self.take(spaces=True)
            if tok.startswith("\\"):
                tok = _TEXT_ESCAPES.get(tok[1:])
                if tok is None:
                    self.fail("Недопустимая команда в тексте формулы")
            elif tok == "{":
                self.fail("Для фигурной скобки в тексте используйте экранирование")
            chars.append(tok)
        self.take()
        if not chars:
            self.fail("Пустой текстовый аргумент")
        return "".join(chars)

    def atom(self, *, allow_empty=False):
        self.depth += 1
        if self.depth > _MAX_DEPTH:
            self.fail("Превышена допустимая глубина вложенности формулы")
        try:
            token = self.take()
            if token == "{":
                group = self.sequence("}")
                self.expect("}")
                if not group and not allow_empty:
                    self.fail("Пустая группа в формуле")
                return group
            if token in ("}", "^", "_", "&", "$", "#", "%", "\\"):
                self.fail(f"Неожиданный знак {token!r}")
            if token.startswith("\\"):
                return self.command(token[1:])
            return [_run({"-": "−", "~": "\u00a0"}.get(token, token))]
        finally:
            self.depth -= 1

    def delimiter(self):
        token = self.take()
        if token.startswith("\\") and token[1:] in DELIMITERS:
            return DELIMITERS[token[1:]]
        if token in "()[]|⟨⟩⌊⌋⌈⌉‖/":
            return token
        if token in (".", "<", ">"):
            return {".": "", "<": "⟨", ">": "⟩"}[token]
        self.fail("Недопустимый разделитель")

    def delimiters(self):
        left = self.delimiter()
        groups = []
        separator = None
        while True:
            groups.append(self.sequence(r"\middle", r"\right"))
            if self.peek() != r"\middle":
                break
            self.take()
            delimiter = self.delimiter()
            if separator is not None and separator != delimiter:
                self.fail("Разные разделители внутри одной группы не поддерживаются")
            separator = delimiter
        self.expect(r"\right")
        return _delimited(left, self.delimiter(), groups, separator)

    def matrix(self):
        env = self.literal()
        if env not in _MATRICES:
            self.fail(f"Неизвестное окружение {env!r}")
        rows = []
        while True:
            cells = []
            while True:
                cells.append(_node("e", *self.sequence("&", r"\\", r"\end")))
                if self.peek() != "&":
                    break
                self.take()
            if rows and len(rows[0]) != len(cells):
                self.fail("В строках матрицы разное число столбцов")
            rows.append(_node("mr", *cells))
            if self.peek() != r"\\":
                break
            self.take()
            if self.peek() == r"\end":
                break
        self.expect(r"\end")
        if self.literal() != env:
            self.fail("Не совпадают начало и конец окружения")
        if not any(len(cell) for row in rows for cell in row):
            self.fail("Пустая матрица")
        matrix = _node("m", _matrix_properties(env, len(rows[0])), *rows)
        pair = _MATRICES[env]
        return _delimited(*pair, [[matrix]]) if pair else matrix

    def operand(self):
        # Stop before a binary operator or a surrounding group's closing token.
        token = self.peek()
        if not token or token in ("}", ")", "]", "+", "-", "=", "<", ">", "&", ",", ";",
                                  r"\end", r"\\", r"\right", r"\middle"):
            return []
        if token == "{":
            return self.atom(allow_empty=True)
        if token == "(":
            self.take()
            values = self.sequence(")")
            self.expect(")")
            return _scripted([_delimited("(", ")", [values])], self.scripts())
        return _scripted(self.atom(), self.scripts())

    def nary(self, name):
        location = "subSup" if name.endswith("int") else "undOvr"
        if self.peek() in (r"\limits", r"\nolimits"):
            location = "undOvr" if self.take() == r"\limits" else "subSup"
        scripts = self.scripts()
        props = _node("naryPr", _node("chr", val=NARY[name]), _node("limLoc", val=location))
        for key, tag in (("_", "subHide"), ("^", "supHide")):
            if key not in scripts:
                props.append(_node(tag, val="1"))
        return _node("nary", props, _node("sub", *scripts.get("_", [])),
                     _node("sup", *scripts.get("^", [])), _node("e", *self.operand()))

    def function(self, name):
        label = self.literal() if name == "operatorname" else name
        base = _format([_run(label)], "mathrm")
        limits = name in ("lim", "liminf", "limsup", "min", "max", "sup", "inf")
        if self.peek() in (r"\limits", r"\nolimits"):
            limits = self.take() == r"\limits"
        scripts = self.scripts()
        if limits and "_" in scripts:
            base = [_node("limLow", _node("e", *base), _node("lim", *scripts.pop("_")))]
        return [_node("func", _node("fName", *_scripted(base, scripts)), _node("e", *self.operand()))]

    def command(self, name):
        for symbols in (SYMBOLS, DELIMITERS, _SPACES, _ESCAPES):
            if name in symbols:
                return [_run(symbols[name])]
        if name in ("frac", "dfrac", "tfrac", "binom"):
            frac = _node("f", _node("num", *self.atom()), _node("den", *self.atom()))
            if name == "binom":
                frac.insert(0, _node("fPr", _node("type", val="noBar")))
                return [_delimited("(", ")", [[frac]])]
            return [frac]
        if name == "sqrt":
            degree = []
            if self.peek() == "[":
                self.take()
                degree = self.sequence("]")
                self.expect("]")
                if not degree:
                    self.fail("Пустая степень корня")
            props = _node("radPr", _node("degHide", val="0" if degree else "1"))
            return [_node("rad", props, _node("deg", *degree), _node("e", *self.atom()))]
        if name == "left":
            return [self.delimiters()]
        if name == "begin":
            return [self.matrix()]
        if name in NARY:
            return [self.nary(name)]
        if name in FUNCTIONS or name == "operatorname":
            return self.function(name)
        if name in ("text", "mbox"):
            return [_run(self.literal(), normal=True)]
        if name in ("mod", "bmod", "pmod"):
            mod = _format([_run("mod")], "mathrm")
            if name == "pmod":
                return [_delimited("(", ")", [[*mod, _run(" "), *self.atom()]])]
            return mod
        if name in _STYLES or name in _SCRIPTS:
            return _format(self.atom(), name)
        if name in ACCENTS:
            props = _node("accPr", _node("chr", val=ACCENTS[name]))
            return [_node("acc", props, _node("e", *self.atom()))]
        if name in ("overline", "underline"):
            props = _node("barPr", _node("pos", val="top" if name == "overline" else "bot"))
            return [_node("bar", props, _node("e", *self.atom()))]
        if name in ("overbrace", "underbrace"):
            mark, pos = ("⏞", "top") if name == "overbrace" else ("⏟", "bot")
            props = _node("groupChrPr", _node("chr", val=mark), _node("pos", val=pos))
            return [_node("groupChr", props, _node("e", *self.atom()))]
        if name in ("overset", "underset"):
            limit = self.atom()
            element = "limUpp" if name == "overset" else "limLow"
            return [_node(element, _node("e", *self.atom()), _node("lim", *limit))]
        if name == "boxed":
            return [_node("borderBox", _node("e", *self.atom()))]
        self.fail(f"Неизвестная или неуместная команда \\{name}")


def to_omml(latex: str) -> etree._Element:
    """Return an editable m:oMath tree from a formula body without dollar signs."""
    if not isinstance(latex, str) or not latex.strip():
        raise LmdError("Пустая формула LaTeX")
    if len(latex) > _MAX_LENGTH:
        raise LmdError(f"Длина формулы LaTeX превышает {_MAX_LENGTH} символов")
    try:
        nodes = _Parser(latex).sequence()
        root = etree.Element(qn("m:oMath"), nsmap={"m": nsmap["m"]})
        root.extend(nodes)
        return root
    except LmdError:
        raise
    except (ValueError, RecursionError) as exc:
        raise LmdError("Недопустимые символы или вложенность формулы LaTeX") from exc
