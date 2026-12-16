"""Parse once during validation. The renderer consumes this same syntax tree."""

from markdown_it import MarkdownIt
from markdown_it.rules_inline import StateInline
from markdown_it.token import Token
from markdown_it.tree import SyntaxTreeNode

from ..errors import LmdError
from ..models.table import MAX_COLUMNS
from .math_rules import math_block, math_inline, split_math

__all__ = ["parse_markdown", "split_math"]


def _word_span(state: StateInline, silent: bool) -> bool:
    """Only three paired inline tags are recognized. Literal HTML remains text."""
    if state.src[state.pos] != "<" or state.level >= state.md.options["maxNesting"]:
        return False
    for tag in ("u", "sup", "sub"):
        if not state.src.startswith(f"<{tag}>", state.pos):
            continue
        start = state.pos + len(tag) + 2
        stop = state.src.find(f"</{tag}>", start, state.posMax)
        if stop <= start:
            return False
        if not silent:
            children: list[Token] = []
            nested = StateInline(state.src[start:stop], state.md, state.env, children)
            nested.level = state.level + 1
            state.md.inline.tokenize(nested)
            for rule in state.md.inline.ruler2.getRules(""):
                rule(nested)
            state.push(tag, tag, 0).children = children
        state.pos = stop + len(tag) + 3
        return True
    return False


def parse_markdown(text: str, *, math: bool = True) -> SyntaxTreeNode:
    parser = MarkdownIt("commonmark", {"html": False}).enable(["table", "strikethrough"])
    if math:
        parser.inline.ruler.after("backticks", "math_inline", math_inline)
        parser.block.ruler.after(
            "fence", "math_block", math_block,
            {"alt": ["paragraph", "reference", "blockquote", "list"]},
        )
    parser.inline.ruler.before("html_inline", "word_span", _word_span)
    root = SyntaxTreeNode(parser.parse(text))
    for node in root.walk():
        if node.type == "tr" and len(node.children) > MAX_COLUMNS:
            raise LmdError(
                f"В Markdown-таблице {len(node.children)} столбцов. "
                f"Word поддерживает до {MAX_COLUMNS} столбцов."
            )
    return root
