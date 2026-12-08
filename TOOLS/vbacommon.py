"""Shared helpers for the VBA build and lint tools.

The tokenizer is intentionally small: it only distinguishes *code*, *string
literal* and *comment* segments of a single (physical) VBA line.  It is not a
VBA parser.
"""
from __future__ import annotations

import re
from typing import List, Tuple

# Segment kinds
CODE, STRING, COMMENT = "code", "string", "comment"

Segment = Tuple[str, str]  # (kind, text)  - for STRING the text excludes quotes

_REM_RE = re.compile(r"^\s*Rem(\s|$)", re.IGNORECASE)


def split_line(line: str) -> List[Segment]:
    """Split one physical VBA line into (kind, text) segments.

    STRING segments hold the *decoded* content (``""`` collapsed to ``"``)
    without the surrounding quotes.  An unterminated string is returned as a
    STRING segment too, with ``unterminated`` signalled by a trailing
    ('string_unterminated', text) kind swap handled by callers via
    :func:`has_unterminated_string`.
    """
    segs: List[Segment] = []
    if _REM_RE.match(line):
        indent = len(line) - len(line.lstrip())
        if indent:
            segs.append((CODE, line[:indent]))
        segs.append((COMMENT, line[indent:]))
        return segs
    buf: List[str] = []
    i, n = 0, len(line)
    while i < n:
        ch = line[i]
        if ch == '"':
            if buf:
                segs.append((CODE, "".join(buf)))
                buf = []
            i += 1
            sbuf: List[str] = []
            while i < n:
                if line[i] == '"':
                    if i + 1 < n and line[i + 1] == '"':
                        sbuf.append('"')
                        i += 2
                        continue
                    break
                sbuf.append(line[i])
                i += 1
            segs.append((STRING, "".join(sbuf)))
            i += 1  # closing quote (or past end if unterminated)
        elif ch == "'":
            if buf:
                segs.append((CODE, "".join(buf)))
                buf = []
            segs.append((COMMENT, line[i:]))
            return segs
        else:
            buf.append(ch)
            i += 1
    if buf:
        segs.append((CODE, "".join(buf)))
    return segs


def has_unterminated_string(line: str) -> bool:
    """True if a string literal in *line* is not closed."""
    in_str = False
    i, n = 0, len(line)
    if _REM_RE.match(line):
        return False
    while i < n:
        ch = line[i]
        if in_str:
            if ch == '"':
                if i + 1 < n and line[i + 1] == '"':
                    i += 2
                    continue
                in_str = False
        else:
            if ch == '"':
                in_str = True
            elif ch == "'":
                return False
        i += 1
    return in_str


def code_only(line: str) -> str:
    """Return the line with strings blanked to "" and comments removed."""
    out = []
    for kind, text in split_line(line):
        if kind == CODE:
            out.append(text)
        elif kind == STRING:
            out.append('""')
    return "".join(out)


def join_continuations(lines: List[str]) -> List[Tuple[int, str]]:
    """Join VBA line continuations (' _').  Returns [(first_line_no, text)]."""
    result: List[Tuple[int, str]] = []
    cur: List[str] = []
    start = 0
    for no, line in enumerate(lines, 1):
        stripped = line.rstrip()
        # a continuation is a trailing " _" outside a comment
        cont = False
        if stripped.endswith(" _") or stripped == "_":
            if "".join(t for k, t in split_line(stripped) if k == COMMENT) == "":
                cont = True
        if not cur:
            start = no
        if cont:
            cur.append(stripped[:-1].rstrip() + " ")
        else:
            cur.append(line)
            result.append((start, "".join(cur)))
            cur = []
    if cur:
        result.append((start, "".join(cur)))
    return result


def count_continuations(lines: List[str]) -> List[Tuple[int, int]]:
    """Return [(first_line_no, number_of_continuation_lines)] per statement."""
    out = []
    run, start = 0, 0
    for no, line in enumerate(lines, 1):
        s = line.rstrip()
        cont = (s.endswith(" _") or s == "_") and not any(
            k == COMMENT for k, _t in split_line(s))
        if run == 0:
            start = no
        if cont:
            run += 1
        else:
            out.append((start, run))
            run = 0
    return out
