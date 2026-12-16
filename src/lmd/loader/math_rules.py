"""Dollar-delimited math for markdown-it and plain structured table cells."""

import re

from markdown_it.rules_block import StateBlock
from markdown_it.rules_inline import StateInline

from ..errors import LmdError

_AMOUNT = r"\d+(?:[.,]\d+)*"
_SEPARATOR = r"(?:[\s,./:;–—-]+|[.,:;]?\s+[^\d\s]+(?:\s+[^\d\s]+)*\s+)"
_PREFIX_PRICE = re.compile(_AMOUNT + _SEPARATOR)
_SUFFIX_PRICE = re.compile(_SEPARATOR + _AMOUNT)


def _closing(text: str, start: int, limit: int, marker: str, *, markdown: bool) -> int:
    """Return the first unescaped closing delimiter on this line, or -1."""
    pos = start + len(marker)
    while pos < limit:
        if text[pos] in "\n\r" or (markdown and text[pos] == "`"):
            return -1
        if text[pos] == "\\" and pos + 1 < limit and text[pos + 1] not in "\n\r":
            pos += 2  # Leave both characters intact for the LaTeX parser.
        elif text.startswith(marker, pos, limit):
            return pos
        else:
            pos += 1
    return -1


def _inline_end(text: str, start: int, limit: int, *, markdown: bool) -> int:
    end = _closing(text, start, limit, "$", markdown=markdown)
    if end < 0:
        return -1
    # A digit next to the outside of a delimiter is valid in 2$x$ and
    # $x$2. Treat the pair as money only if the *inside* also looks like
    # two currency amounts, e.g. "$5 and $10" or "5$ and 10$".
    body = text[start + 1:end]
    if not body.strip():
        return -1
    before, after = start - 1, end + 1
    while before >= 0 and text[before] in " \t":
        before -= 1
    while after < limit and text[after] in " \t":
        after += 1
    if after < limit and text[after].isdigit() and _PREFIX_PRICE.fullmatch(body.lstrip()):
        return -1
    if before >= 0 and text[before].isdigit() and _SUFFIX_PRICE.fullmatch(body.rstrip()):
        return -1
    if text[end - 1].isspace():
        # Avoid pairing two spaced currency signs, or swallowing the next
        # opener in e.g. "price $5 and $x$". Allow spaces inside "$ x $".
        if end + 1 < limit and (text[end + 1].isalpha() or text[end + 1] in "\\({"):
            return -1
    return end


def _block_value(content: str, line: int) -> str:
    value = content.strip()
    if not value:
        raise LmdError(f"Пустая формула в блоке $$ на строке {line}.")
    return value


def _unclosed(line: int) -> LmdError:
    return LmdError(f"Не закрыт блок формулы $$ на строке {line}.")


def math_inline(state: StateInline, silent: bool) -> bool:
    start, limit = state.pos, state.posMax
    if state.src[start] != "$":
        return False
    if state.src.startswith("$$", start, limit):
        # A double delimiter is meaningful only as a standalone block.
        if not silent:
            state.push("text", "", 0).content = "$$"
        state.pos += 2
        return True
    end = _inline_end(state.src, start, limit, markdown=True)
    if end < 0:
        return False
    if not silent:
        token = state.push("math_inline", "", 0)
        token.content = state.src[start + 1:end].strip()
    state.pos = end + 1
    return True


def math_block(state: StateBlock, start: int, stop: int, silent: bool) -> bool:
    """Recognize a single display line or a block fenced by separate $$ lines."""
    pos = state.bMarks[start] + state.tShift[start]
    limit = state.eMarks[start]
    if state.sCount[start] - state.blkIndent >= 4 or not state.src.startswith("$$", pos, limit):
        return False
    line = state.src[pos:limit].rstrip()
    if line != "$$":
        end = _closing(line, 0, len(line), "$$", markdown=False)
        if end >= 0 and end + 2 != len(line):
            return False
        if silent:
            return True
        if end < 0:
            raise _unclosed(start + 1)
        content = line[2:end]
        final = start + 1
    else:
        if silent:
            return True
        for index in range(start + 1, stop):
            if state.sCount[index] < state.blkIndent and not state.isEmpty(index):
                raise _unclosed(start + 1)
            begin = state.bMarks[index] + state.tShift[index]
            if state.src[begin:state.eMarks[index]].rstrip() == "$$":
                content = state.getLines(start + 1, index, state.sCount[start], False)
                final = index + 1
                break
        else:
            raise _unclosed(start + 1)
    token = state.push("math_block", "", 0)
    token.content = _block_value(content, start + 1)
    token.map = [start, final]
    state.line = final
    return True


def split_math(text: str) -> list[tuple[str, str]]:
    r"""Parse each table-cell line separately. Outside math only \$ is unescaped."""
    parts = []
    plain = []
    for number, line in enumerate(text.splitlines(keepends=True), 1):
        if "$" not in line:
            plain.append(line)
            continue
        pos, limit = 0, len(line)
        first = limit - len(line.lstrip())
        while pos < limit:
            if line[pos] == "\\" and pos + 1 < limit:
                pair = line[pos:pos + 2]
                plain.append("$" if pair == "\\$" else pair)
                pos += 2
                continue
            if line[pos] != "$":
                plain.append(line[pos])
                pos += 1
                continue
            if line.startswith("$$", pos):
                end = _closing(line, pos, limit, "$$", markdown=False) if pos == first else -1
                if pos == first and end < 0:
                    raise _unclosed(number)
                if end < 0 or line[end + 2:].strip():
                    plain.append("$$")
                    pos += 2
                    continue
                fragment = ("math_block", _block_value(line[pos + 2:end], number))
                pos = end + 2
            else:
                end = _inline_end(line, pos, limit, markdown=False)
                if end < 0:
                    plain.append("$")
                    pos += 1
                    continue
                fragment = ("math_inline", line[pos + 1:end].strip())
                pos = end + 1
            if plain:
                parts.append(("text", "".join(plain)))
                plain.clear()
            parts.append(fragment)
    if plain:
        parts.append(("text", "".join(plain)))
    return parts
