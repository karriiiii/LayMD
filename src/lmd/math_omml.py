"""Read a native Word equation as editable LaTeX, or explicitly request fallback."""

import re
from collections.abc import Iterable

from lxml.etree import _Element

from .errors import LmdError
from .math_latex import ACCENTS, DELIMITERS, FUNCTIONS, NARY, SYMBOLS

_M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_INTEGRALS = {"int", "iint", "iiint", "oint", "oiint", "oiiint"}
_STYLE = {"p": "mathrm", "b": "mathbf", "i": "mathit"}
_SCRIPT = {"double-struck": "mathbb", "script": "mathcal", "fraktur": "mathfrak"}
_SPACE = {
    " ": "\\ ", "\u2009": r"\,", "\u2005": r"\:", "\u2004": r"\;", "\u2003": r"\quad",
    "\u00a0": "~",
}
_COMMAND = re.compile(r"\\[a-zA-Z]+$")
_SPECIAL = {c: "\\" + c for c in "#$%&_{}^~"}
_SPECIAL["\\"] = r"\backslash"


def _reverse(commands: dict[str, str]) -> dict[str, str]:
    # Prefer the first spelling where LaTeX has aliases, e.g. le and leq.
    return {value: key for key, value in reversed(commands.items())}


_SYMBOLS = _reverse(SYMBOLS)
_OPERATORS = _reverse(NARY)
_ACCENTS = _reverse(ACCENTS)
_ACCENTS.update({"^": "hat", "ˆ": "hat", "→": "vec", "~": "tilde", "¯": "bar"})
_DELIMITERS = _reverse(DELIMITERS)


def _join(parts: Iterable[str]) -> str:
    """A command ending in a letter needs a separator before the next ASCII letter."""
    out = []
    for part in parts:
        if part:
            if out and part[0].isascii() and part[0].isalpha() and _COMMAND.search(out[-1]):
                out.append(" ")
            out.append(part)
    return "".join(out)


def _char(char: str) -> str:
    if char in _SPECIAL:
        return _SPECIAL[char]
    if char in _SPACE:
        return _SPACE[char]
    if char in _SYMBOLS:
        return "\\" + _SYMBOLS[char]
    if char in _OPERATORS:
        return "\\" + _OPERATORS[char]
    if char == "−":
        return "-"
    if char.isspace():
        raise LmdError("Неизвестный вид пробела или переноса внутри формулы OMML")
    return char


def _tag(node: _Element) -> str:
    if not isinstance(node.tag, str) or not node.tag.startswith(_M):
        raise LmdError("Неизвестная разметка в формуле Word")
    return node.tag[len(_M):]


def _property(node: _Element, prop: str, default: str = "") -> str:
    child = node.find(f"{_M}{_tag(node)}Pr/{_M}{prop}")
    return child.get(_M + "val", "1") if child is not None else default


def _on(node: _Element, prop: str) -> bool:
    return _property(node, prop) in {"1", "true", "on"}


def _children(node: _Element) -> list[_Element]:
    ignored = {_M + _tag(node) + "Pr", _M + "argPr", _M + "ctrlPr"}
    if node.tag == _M + "r":
        ignored.add(_W + "rPr")
    if (node.text or "").strip() or any((child.tail or "").strip() for child in node):
        raise LmdError("Текст вне m:t в формуле Word")
    return [child for child in node if child.tag not in ignored]


def _sequence(node: _Element, *, optional: bool = False) -> str:
    value = _join(_expression(child) for child in _children(node))
    if not value and not optional:
        raise LmdError(f"Пустой элемент m:{_tag(node)} формулы Word")
    return value


def _args(node: _Element, *allowed: str) -> dict[str, _Element]:
    values = {}
    for child in _children(node):
        name = _tag(child)
        if name not in allowed or name in values:
            raise LmdError(f"Неожиданный m:{name} в m:{_tag(node)}")
        values[name] = child
    return values


def _run(node: _Element) -> str:
    items = _children(node)
    if any(child.tag != _M + "t" or len(child) for child in items):
        raise LmdError("В m:r встречен нетекстовый элемент")
    text = "".join(child.text or "" for child in items)
    if not text:
        return ""
    if _on(node, "nor") or _on(node, "lit"):
        return r"\text{" + _literal(text) + "}"
    value = _join(_char(c) for c in text)
    script = _property(node, "scr", "roman")
    if script != "roman":
        if script not in _SCRIPT:
            raise LmdError(f"Неизвестный математический шрифт {script}")
        value = "\\" + _SCRIPT[script] + "{" + value + "}"
    style = _property(node, "sty")
    if style == "bi":
        return r"\mathbf{\mathit{" + value + "}}"
    if style in _STYLE:
        return "\\" + _STYLE[style] + "{" + value + "}"
    if style:
        raise LmdError(f"Неизвестный стиль формулы {style}")
    return value


def _literal(text: str) -> str:
    return "".join(r"\\" if c == "\\" else _SPECIAL.get(c, c) for c in text)


def _base(value: str) -> str:
    if len(value) == 1 or re.fullmatch(r"\\[a-zA-Z]+", value):
        return value
    return "{" + value + "}"


def _scripts(node: _Element, *, function: bool = False) -> str:
    name = _tag(node)
    slots = {"sSub": ("sub",), "sSup": ("sup",), "sSubSup": ("sub", "sup")}[name]
    args = _args(node, "e", *slots)
    result = _function_name(args["e"]) if function else _base(_sequence(args["e"]))
    for slot in slots:
        symbol = "_" if slot == "sub" else "^"
        result += symbol + "{" + _sequence(args[slot]) + "}"
    return result


def _function_name(node: _Element) -> str:
    children = _children(node)
    if len(children) == 1:
        child = children[0]
        if _tag(child) in {"sSub", "sSup", "sSubSup"}:
            return _scripts(child, function=True)
        if _tag(child) in {"limLow", "limUpp"}:
            return _limit(child, function=True)
    if children and all(item.tag == _M + "r" for item in children):
        for item in children:
            _run(item)  # Reject unexpected non-text content before joining split runs.
        name = "".join(t.text or "" for r in children for t in r.findall(_M + "t")).strip()
        if name in FUNCTIONS:
            return "\\" + name
        if name:
            return r"\operatorname{" + _literal(name) + "}"
    raise LmdError("Неподдерживаемое имя функции OMML")


def _limit(node: _Element, *, function: bool = False) -> str:
    args = _args(node, "e", "lim")
    below = node.tag == _M + "limLow"
    limit = _sequence(args["lim"])
    if function:
        return _function_name(args["e"]) + ("_" if below else "^") + "{" + limit + "}"
    command = r"\underset" if below else r"\overset"
    return command + "{" + limit + "}{" + _sequence(args["e"]) + "}"


def _nary(node: _Element) -> str:
    args = _args(node, "sub", "sup", "e")
    sign = _property(node, "chr", "∫")
    if sign not in _OPERATORS:
        raise LmdError(f"Неизвестный оператор m:nary {sign!r}")
    command = _OPERATORS[sign]
    result = "\\" + command
    usual = "subSup" if command in _INTEGRALS else "undOvr"
    location = _property(node, "limLoc", usual)
    if location != usual:
        result += {"subSup": r"\nolimits", "undOvr": r"\limits"}[location]
    for slot, symbol in (("sub", "_"), ("sup", "^")):
        if slot in args and not _on(node, slot + "Hide"):
            value = _sequence(args[slot], optional=True)
            if value:
                result += symbol + "{" + value + "}"
    body = _sequence(args["e"], optional=True) if "e" in args else ""
    return result + "{" + body + "}"


def _matrix(node: _Element, environment: str) -> str:
    rows = []
    width = None
    for row in _children(node):
        if node.tag == _M + "eqArr" and row.tag == _M + "e":
            rows.append(_sequence(row))
            continue
        if row.tag != _M + "mr":
            raise LmdError("Некорректная строка матрицы OMML")
        cells = _children(row)
        if not cells or any(c.tag != _M + "e" for c in cells):
            raise LmdError("Некорректная ячейка матрицы OMML")
        if width is not None and len(cells) != width:
            raise LmdError("Разное число столбцов в строках матрицы OMML")
        width = len(cells)
        rows.append(" & ".join(_sequence(cell, optional=True) for cell in cells))
    if not rows or not any(row.strip(" &") for row in rows):
        raise LmdError("Пустая матрица OMML")
    return r"\begin{" + environment + "}" + r" \\ ".join(rows) + r"\end{" + environment + "}"


def _delimiter(char: str) -> str:
    if not char:
        return "."
    if char in "()[]|/<>" and len(char) == 1:
        return char
    if char in _DELIMITERS:
        return "\\" + _DELIMITERS[char]
    raise LmdError(f"Неизвестная скобка OMML {char!r}")


def _delimited(node: _Element) -> str:
    slots = _children(node)
    if not slots or any(child.tag != _M + "e" for child in slots):
        raise LmdError("Некорректная структура m:d")
    left, right = _property(node, "begChr", "("), _property(node, "endChr", ")")
    if len(slots) == 1 and len(content := _children(slots[0])) == 1:
        item = content[0]
        if (left, right) == ("{", "") and _tag(item) in {"m", "eqArr"}:
            return _matrix(item, "cases")
        matrix_pair = {"()": "pmatrix", "[]": "bmatrix", "{}": "Bmatrix",
                       "||": "vmatrix", "‖‖": "Vmatrix"}
        if _tag(item) == "m" and len(left) == len(right) == 1 and left + right in matrix_pair:
            return _matrix(item, matrix_pair[left + right])
        if (left, right) == ("(", ")") and _tag(item) == "f" and _property(item, "type") == "noBar":
            args = _args(item, "num", "den")
            return r"\binom{" + _sequence(args["num"]) + "}{" + _sequence(args["den"]) + "}"
    result = [r"\left" + _delimiter(left)]
    for i, slot in enumerate(slots):
        if i:
            result.append(r"\middle" + _delimiter(_property(node, "sepChr", "|")))
        result.append(_sequence(slot, optional=True))
    result.append(r"\right" + _delimiter(right))
    return _join(result)


def _expression(node: _Element) -> str:
    name = _tag(node)
    if name == "r":
        return _run(node)
    if name == "f":
        args = _args(node, "num", "den")
        if _property(node, "type", "bar") not in {"bar", "lin", "skw"}:
            raise LmdError("Дробь без черты вне биномиального коэффициента")
        return r"\frac{" + _sequence(args["num"]) + "}{" + _sequence(args["den"]) + "}"
    if name == "rad":
        args = _args(node, "deg", "e")
        degree = ""
        if "deg" in args and not _on(node, "degHide"):
            degree = _sequence(args["deg"], optional=True)
        index = "[" + degree + "]" if degree else ""
        return r"\sqrt" + index + "{" + _sequence(args["e"]) + "}"
    if name in {"sSub", "sSup", "sSubSup"}:
        return _scripts(node)
    if name in {"limLow", "limUpp"}:
        return _limit(node)
    if name == "nary":
        return _nary(node)
    if name == "func":
        args = _args(node, "fName", "e")
        return _function_name(args["fName"]) + "{" + _sequence(args["e"], optional=True) + "}"
    if name == "d":
        return _delimited(node)
    if name in {"m", "eqArr"}:
        columns = node.findall(f"{_M}mPr/{_M}mcs/{_M}mc/{_M}mcPr/{_M}mcJc")
        alignment = [col.get(_M + "val") for col in columns]
        aligned = alignment and all(val == ("left" if i % 2 else "right")
                                    for i, val in enumerate(alignment))
        return _matrix(node, "aligned" if name == "eqArr" or aligned else "matrix")
    if name in {"bar", "groupChr", "acc", "borderBox"}:
        body = _sequence(_args(node, "e")["e"])
        if name == "acc":
            command = _ACCENTS[_property(node, "chr", "\u0302")]
        elif name == "bar":
            command = {"top": "overline", "bot": "underline"}[_property(node, "pos", "bot")]
        elif name == "groupChr":
            command = {"⏞": "overbrace", "⏟": "underbrace"}[_property(node, "chr", "⏟")]
        else:
            if any(_on(node, p) for p in ("hideTop", "hideBot", "hideLeft", "hideRight",
                                          "strikeH", "strikeV", "strikeBLTR", "strikeTLBR")):
                raise LmdError("Неподдерживаемая рамка m:borderBox")
            command = "boxed"
        return "\\" + command + "{" + body + "}"
    raise LmdError(f"Неподдерживаемая конструкция формулы Word: m:{name}")


def to_latex(element: _Element) -> str:
    """Convert exactly one equation. The caller retains original OMML on LmdError."""
    try:
        if _tag(element) == "oMathPara":
            element = _args(element, "oMath")["oMath"]
        if _tag(element) != "oMath":
            raise LmdError("Ожидался элемент формулы m:oMath")
        value = _sequence(element)
        if not any((item.text or "").strip() for item in element.iter(_M + "t")):
            if element.find(f".//{_M}nary") is None:
                raise LmdError("Формула Word не содержит видимых значений")
        return value
    except (KeyError, RecursionError) as exc:
        raise LmdError(f"Неполная или неподдерживаемая формула OMML: {exc}") from exc
