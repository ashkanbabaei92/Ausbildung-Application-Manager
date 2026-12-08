#!/usr/bin/env python3
"""Convert UTF-8 VBA sources (SRC/*.bas) into importable ASCII modules (VBA/*.bas).

* String literals containing non-ASCII characters are rewritten as
  ``ChrW(n) & "ascii" & ChrW(m)`` expressions (UTF-16 code units, so Persian
  and German text survives the ANSI-based VBA import).
* Non-ASCII characters in comments are folded to ASCII (ae/oe/ue/ss, accents
  removed, anything else becomes '?').
* Non-ASCII characters in code (outside strings/comments) are errors.
* Non-ASCII strings inside ``Const`` statements are errors (VBA cannot
  evaluate ChrW in a Const) - use a Function instead.
* Output uses CRLF line endings and no BOM.
* Exit status is non-zero if any module fails.

Usage: python3 TOOLS/build_vba.py [--src SRC] [--out VBA] [--check] [files...]
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import unicodedata
from typing import List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from vbacommon import CODE, COMMENT, STRING, has_unterminated_string, split_line  # noqa: E402

MAX_LINE = 1000          # VBE hard limit is 1023 characters per line
_FOLD = {"ä": "ae", "ö": "oe", "ü": "ue", "Ä": "Ae", "Ö": "Oe", "Ü": "Ue",
         "ß": "ss", "–": "-", "—": "-", "‘": "'", "’": "'", "“": '"', "”": '"',
         "…": "...", "€": "EUR", "\u00a0": " ", "\u200c": ""}
_CONST_RE = re.compile(r"^\s*(Public\s+|Private\s+|Global\s+)?Const\s", re.IGNORECASE)


class BuildError(Exception):
    pass


def fold_ascii(text: str) -> str:
    out = []
    for ch in text:
        if ord(ch) < 128:
            out.append(ch)
        elif ch in _FOLD:
            out.append(_FOLD[ch])
        else:
            base = unicodedata.normalize("NFKD", ch)
            base = "".join(c for c in base if ord(c) < 128 and not unicodedata.combining(c))
            out.append(base if base else "?")
    return "".join(out)


def utf16_units(text: str) -> List[int]:
    raw = text.encode("utf-16-le")
    return [int.from_bytes(raw[i:i + 2], "little") for i in range(0, len(raw), 2)]


def string_expr(text: str) -> str:
    """Return a VBA expression for *text* (a plain literal if pure ASCII)."""
    if all(ord(c) < 128 for c in text):
        return '"' + text.replace('"', '""') + '"'
    parts: List[str] = []
    ascii_run: List[str] = []

    def flush() -> None:
        if ascii_run:
            parts.append('"' + "".join(ascii_run).replace('"', '""') + '"')
            ascii_run.clear()

    pending: List[str] = []
    for ch in text:
        if ord(ch) < 128:
            ascii_run.append(ch)
        else:
            flush()
            pending = []
            for u in utf16_units(ch):
                parts.append("ChrW(%d)" % u)
    flush()
    expr = " & ".join(parts)
    return "(" + expr + ")" if len(parts) > 1 else expr


def convert_line(line: str) -> str:
    """Convert one physical line (without EOL) to ASCII VBA."""
    if all(ord(c) < 128 for c in line):
        return line
    out: List[str] = []
    for kind, text in split_line(line):
        if kind == CODE:
            bad = [c for c in text if ord(c) >= 128]
            if bad:
                raise BuildError("non-ASCII character %r outside string/comment" % bad[0])
            out.append(text)
        elif kind == STRING:
            out.append(string_expr(text))
        else:
            out.append(fold_ascii(text))
    result = "".join(out)
    if _CONST_RE.match(line) and "ChrW(" in result:
        raise BuildError("non-ASCII string in a Const statement (use a Function instead)")
    return result


def convert_source(text: str, filename: str) -> Tuple[str, List[str]]:
    """Return (converted text with CRLF, list of error strings)."""
    errors: List[str] = []
    if text.startswith("\ufeff"):
        text = text[1:]
    lines = text.splitlines()
    out: List[str] = []
    for no, line in enumerate(lines, 1):
        if "\x00" in line or any(ord(c) < 32 and c not in "\t" for c in line):
            errors.append("%s:%d: control character in source" % (filename, no))
        if has_unterminated_string(line):
            errors.append("%s:%d: unterminated string literal" % (filename, no))
        try:
            conv = convert_line(line.rstrip())
        except BuildError as exc:
            errors.append("%s:%d: %s" % (filename, no, exc))
            conv = line
        if len(conv) > MAX_LINE:
            errors.append("%s:%d: line too long after conversion (%d > %d); "
                          "split the string or use line continuation"
                          % (filename, no, len(conv), MAX_LINE))
        out.append(conv)
    return "\r\n".join(out) + "\r\n", errors


def check_module_header(text: str, filename: str) -> List[str]:
    errs: List[str] = []
    stem = os.path.splitext(os.path.basename(filename))[0]
    first = text.splitlines()[0] if text.strip() else ""
    m = re.match(r'^Attribute VB_Name = "(\w+)"\s*$', first)
    if not m:
        errs.append('%s:1: first line must be: Attribute VB_Name = "%s"' % (filename, stem))
    elif m.group(1) != stem:
        errs.append('%s:1: VB_Name "%s" does not match file name "%s"'
                    % (filename, m.group(1), stem))
    return errs


def build(src_dir: str, out_dir: str, files: Optional[List[str]] = None,
          check_only: bool = False) -> int:
    if not os.path.isdir(src_dir):
        print("ERROR: source directory not found: %s" % src_dir, file=sys.stderr)
        return 1
    os.makedirs(out_dir, exist_ok=True)
    names = files or sorted(f for f in os.listdir(src_dir)
                            if f.lower().endswith((".bas", ".cls", ".frm")))
    if not names:
        print("ERROR: no modules found in %s" % src_dir, file=sys.stderr)
        return 1
    failed = 0
    for name in names:
        path = name if os.path.isfile(name) else os.path.join(src_dir, name)
        base = os.path.basename(path)
        try:
            with open(path, "r", encoding="utf-8", newline="") as fh:
                text = fh.read()
        except (OSError, UnicodeDecodeError) as exc:
            print("ERROR: %s: cannot read as UTF-8: %s" % (base, exc), file=sys.stderr)
            failed += 1
            continue
        errors = check_module_header(text, base)
        converted, errs2 = convert_source(text, base)
        errors += errs2
        if errors:
            failed += 1
            for e in errors:
                print("ERROR: " + e, file=sys.stderr)
            continue
        assert all(ord(c) < 128 for c in converted)
        if not check_only:
            with open(os.path.join(out_dir, base), "w", encoding="ascii", newline="") as fh:
                fh.write(converted)
        print("OK    %-24s %5d lines%s" % (base, converted.count("\r\n"),
                                           "" if not check_only else " (check only)"))
    if failed:
        print("BUILD FAILED: %d module(s) with errors" % failed, file=sys.stderr)
        return 1
    print("BUILD OK: %d module(s)" % len(names))
    return 0


def main(argv: Optional[List[str]] = None) -> int:
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--src", default=os.path.join(root, "SRC"))
    ap.add_argument("--out", default=os.path.join(root, "VBA"))
    ap.add_argument("--check", action="store_true", help="validate only, write nothing")
    ap.add_argument("files", nargs="*")
    a = ap.parse_args(argv)
    return build(a.src, a.out, a.files or None, a.check)


if __name__ == "__main__":
    sys.exit(main())
