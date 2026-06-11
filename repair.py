"""
Repair a mouse-selected chat copy where math was destroyed by markdown:
  [ ... ]      display-math block delimiters (own lines)
  =====        an '=' operator
  -----        a '-' (minus) operator
  ## X         the term X followed by a '-'  (markdown ate a minus)
  (A_i)        inline math that lost its \( \)
Reconstruct into clean markdown with $$...$$ / $...$ for pandoc.
"""
import re

_OP_LINE_EQ = re.compile(r"^=+$")
_OP_LINE_MINUS = re.compile(r"^-+$")
_HEADING_TERM = re.compile(r"^#+\s+(.*)$")
# inline (X) that is clearly math: contains _, \, {, or ^
_INLINE_MATH = re.compile(r"\(([^()\n]*[_\\{^][^()\n]*)\)")


def _rebuild_block(lines):
    tokens = []
    for raw in lines:
        s = raw.strip()
        if not s:
            continue
        if _OP_LINE_EQ.match(s):
            tokens.append("=")
        elif _OP_LINE_MINUS.match(s):
            tokens.append("-")
        else:
            m = _HEADING_TERM.match(s)
            if m:                       # '## term'  ->  term followed by minus
                tokens.append(m.group(1).strip())
                tokens.append("-")
            else:
                tokens.append(s)
    expr = " ".join(tokens)
    expr = re.sub(r"\s+", " ", expr).strip()
    expr = re.sub(r"[=+\-]\s*$", "", expr).strip()   # drop dangling operator
    return expr


def _fix_inline(line: str) -> str:
    # (A_i) -> $A_i$  only when the inner content is clearly math
    return _INLINE_MATH.sub(lambda m: "$" + m.group(1).strip() + "$", line)


def repair(text: str) -> str:
    text = text.replace("\r\n", "\n")
    out, lines, i = [], text.split("\n"), 0
    n = len(lines)
    while i < n:
        if lines[i].strip() == "[":
            j = i + 1
            block = []
            while j < n and lines[j].strip() != "]":
                block.append(lines[j])
                j += 1
            expr = _rebuild_block(block)          # blocks left untouched by inline fix
            out.append("$$\n" + expr + "\n$$\n")
            i = j + 1
        else:
            out.append(_fix_inline(lines[i]))     # inline fix only outside math blocks
            i += 1
    return "\n".join(out)
