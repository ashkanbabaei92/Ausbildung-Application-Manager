#!/usr/bin/env python3
"""Heuristic structural linter for VBA source files.

This is NOT a VBA compiler.  It catches common mistakes early (before you
import into Excel) but cannot detect type errors, undeclared variables
(beyond Option Explicit presence), wrong argument counts, etc.  The only real
compile check is Debug > Compile VBAProject in the Excel VBA editor.

Checks (per file unless noted):
  E001 missing 'Option Explicit'
  E002 missing/incorrect 'Attribute VB_Name' header
  E003 duplicate procedure name inside one module
  E004 block opened but not closed (Sub/Function/Property/If/For/Do/Select/
       With/Type/Enum) or closed without opening
  E005 non-ASCII characters (checked on SRC with --allow-unicode-strings
       permitting them inside strings/comments; always an error in VBA/)
  E006 unterminated string literal
  E007 physical line longer than 1023 characters (VBE limit)
  E008 more than 24 line continuations in one statement (VBE limit)
  E009 duplicate module name across files (cross-file)
  E010 duplicate Public procedure name across modules (cross-file; ambiguous
       unqualified calls)
  E011 reference to modX.Name where modX has no such Public procedure/variable/constant (cross-file)
  E012 module-level declaration (Dim/Private/Public/Global variable, Const, Type, Enum, Declare, Event,
       Option, Implements) placed AFTER the first Sub/Function/Property: Excel refuses to compile
       ("Only comments may appear after End Sub, End Function, or End Property")
  W001 line longer than 160 characters (readability)
  W002 'On Error Resume Next' without a later 'On Error GoTo 0'/'Exit' in proc
  W003 tab characters in code
  W004 procedure longer than 250 lines
Exit status: 1 if any error (E*), else 0.  Warnings never fail unless --strict.
"""
from __future__ import annotations

import argparse
import os
import re
import sys
from collections import defaultdict
from typing import Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from vbacommon import (CODE, COMMENT, STRING, code_only, count_continuations,  # noqa: E402
                       has_unterminated_string, join_continuations, split_line)

PROC_RE = re.compile(
    r"^\s*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)", re.IGNORECASE)
END_PROC_RE = re.compile(r"^\s*End\s+(Sub|Function|Property)\b", re.IGNORECASE)
# module-level Public/Global variable or constant:  Public [Const] name
DECL_RE = re.compile(r"^\s*(Public|Global)\s+(?:Const\s+)?(\w+)", re.IGNORECASE)
# statements that are only legal in the declarations section (before the first procedure)
MODULE_DECL_RE = re.compile(
    r"^\s*(?:(?:Public|Private|Global|Friend)\s+)?(?:Dim|Const|Type|Enum|Declare|Event|WithEvents)\b"
    r"|^\s*(?:Public|Private|Global)\s+\w+"
    r"|^\s*(?:Option|Implements)\s+\w", re.IGNORECASE)
QUALIFIED_CALL_RE = re.compile(r"\b(mod[A-Z]\w+)\.(\w+)")


class Issue:
    def __init__(self, level: str, code: str, file: str, line: int, msg: str):
        self.level, self.code, self.file, self.line, self.msg = level, code, file, line, msg

    def __str__(self) -> str:
        return "%s %s %s:%d: %s" % (self.level, self.code, self.file, self.line, self.msg)


def _block_events(code: str) -> List[Tuple[str, str]]:
    """Return list of ('open'|'close', kind) for a joined, code-only statement."""
    ev: List[Tuple[str, str]] = []
    # split on ':' statement separators (strings already blanked)
    for stmt in code.split(":"):
        s = stmt.strip()
        if not s:
            continue
        low = s.lower()
        m = re.match(r"^end\s+(if|select|with|type|enum|sub|function|property)\b", low)
        if m:
            ev.append(("close", m.group(1)))
            continue
        if re.match(r"^(public\s+|private\s+|friend\s+)?(static\s+)?sub\s+\w", low) \
                and not low.startswith("exit"):
            ev.append(("open", "sub"))
        elif re.match(r"^(public\s+|private\s+|friend\s+)?(static\s+)?function\s+\w", low):
            ev.append(("open", "function"))
        elif re.match(r"^(public\s+|private\s+|friend\s+)?(static\s+)?property\s+(get|let|set)\s", low):
            ev.append(("open", "property"))
        elif re.match(r"^(public\s+|private\s+)?type\s+\w", low):
            ev.append(("open", "type"))
        elif re.match(r"^(public\s+|private\s+)?enum\s+\w", low):
            ev.append(("open", "enum"))
        elif re.match(r"^select\s+case\b", low):
            ev.append(("open", "select"))
        elif re.match(r"^with\s", low):
            ev.append(("open", "with"))
        elif re.match(r"^for\s", low):
            ev.append(("open", "for"))
        elif re.match(r"^next\b", low):
            ev.append(("close", "for"))
        elif re.match(r"^do\b", low):
            ev.append(("open", "do"))
        elif re.match(r"^loop\b", low):
            ev.append(("close", "do"))
        elif re.match(r"^while\s", low):
            ev.append(("open", "while"))
        elif re.match(r"^wend\b", low):
            ev.append(("close", "while"))
        elif re.match(r"^if\b", low):
            # block If only when 'Then' is the last token
            if re.search(r"\bthen\s*$", low):
                ev.append(("open", "if"))
    return ev


def lint_text(text: str, filename: str, is_generated: bool,
              strict_ascii: bool) -> Tuple[List[Issue], Dict]:
    issues: List[Issue] = []
    info = {"procs": {}, "public_procs": set(), "module": None, "calls": [],
            "members": set()}
    raw_lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if raw_lines and raw_lines[-1] == "":
        raw_lines.pop()

    # header
    m = re.match(r'^Attribute VB_Name = "(\w+)"\s*$', raw_lines[0] if raw_lines else "")
    stem = os.path.splitext(os.path.basename(filename))[0]
    if not m:
        issues.append(Issue("ERROR", "E002", filename, 1, 'first line must be Attribute VB_Name = "%s"' % stem))
    else:
        info["module"] = m.group(1)
        if m.group(1) != stem:
            issues.append(Issue("ERROR", "E002", filename, 1, 'VB_Name "%s" != file name "%s"' % (m.group(1), stem)))
    if not any(re.match(r"^\s*Option\s+Explicit\s*$", l, re.IGNORECASE) for l in raw_lines[:10]):
        issues.append(Issue("ERROR", "E001", filename, 1, "missing 'Option Explicit' near top of module"))

    # per-physical-line checks
    for no, line in enumerate(raw_lines, 1):
        if len(line) > 1023:
            issues.append(Issue("ERROR", "E007", filename, no, "line has %d characters (limit 1023)" % len(line)))
        elif len(line) > 160:
            issues.append(Issue("WARN", "W001", filename, no, "long line (%d characters)" % len(line)))
        if has_unterminated_string(line):
            issues.append(Issue("ERROR", "E006", filename, no, "unterminated string literal"))
        for kind, seg in split_line(line):
            if any(ord(c) > 127 for c in seg):
                if kind == CODE or strict_ascii or is_generated:
                    ch = next(c for c in seg if ord(c) > 127)
                    issues.append(Issue("ERROR", "E005", filename, no,
                                        "non-ASCII character U+%04X in %s" % (ord(ch), kind)))
                    break
        if "\t" in "".join(t for k, t in split_line(line) if k == CODE):
            issues.append(Issue("WARN", "W003", filename, no, "tab character in code"))
    for start, run in count_continuations(raw_lines):
        if run > 24:
            issues.append(Issue("ERROR", "E008", filename, start,
                                "%d line continuations in one statement (limit 24)" % run))

    # block structure
    stack: List[Tuple[str, int]] = []
    cur_proc: Optional[Tuple[str, int, bool]] = None   # name, start line, public
    proc_lines_start = 0
    resume_next_line = 0
    resume_reset = False
    seen_proc = False
    for start, stmt in join_continuations(raw_lines):
        code = code_only(stmt).strip()
        if not code:
            continue
        # E012: a module-level declaration after the first procedure does not compile in Excel
        if seen_proc and cur_proc is None and not PROC_RE.match(code) and MODULE_DECL_RE.match(code):
            issues.append(Issue("ERROR", "E012", filename, start,
                                "module-level declaration after the first procedure: %s" % code[:60]))
        if PROC_RE.match(code) and not re.match(r"^\s*exit\s", code, re.IGNORECASE):
            seen_proc = True
        # declarations at module level like 'Declare Function' do not open blocks
        if re.match(r"^(public\s+|private\s+)?declare\s", code, re.IGNORECASE):
            continue
        dm = DECL_RE.match(code)
        if dm and not PROC_RE.match(code):
            info["members"].add(dm.group(2).lower())
        pm = PROC_RE.match(code)
        if pm and not re.match(r"^\s*exit\s", code, re.IGNORECASE):
            name = pm.group(3)
            kind = re.sub(r"\s+", " ", pm.group(2)).title()
            key = name if not kind.startswith("Property") else "%s(%s)" % (name, kind)
            public = (pm.group(1) or "Public").lower() != "private"
            if key.lower() in {k.lower() for k in info["procs"]}:
                issues.append(Issue("ERROR", "E003", filename, start, "duplicate procedure name '%s'" % key))
            info["procs"][key] = start
            if public and not kind.startswith("Property"):
                info["public_procs"].add(name)
            cur_proc = (key, start, public)
            resume_next_line, resume_reset = 0, False
        if re.search(r"\bOn\s+Error\s+Resume\s+Next\b", code, re.IGNORECASE):
            resume_next_line = start
        if re.search(r"\bOn\s+Error\s+GoTo\s+0\b", code, re.IGNORECASE):
            resume_reset = True
        for ev, kind in _block_events(code):
            if ev == "open":
                stack.append((kind, start))
            else:
                if kind == "for" or kind == "do" or kind == "while":
                    expected = kind
                else:
                    expected = kind
                if not stack:
                    issues.append(Issue("ERROR", "E004", filename, start, "'%s' closed but never opened" % kind))
                elif stack[-1][0] != expected:
                    issues.append(Issue("ERROR", "E004", filename, start,
                                        "block mismatch: closing '%s' but innermost open block is '%s' (line %d)"
                                        % (kind, stack[-1][0], stack[-1][1])))
                    # try to resync
                    for i in range(len(stack) - 1, -1, -1):
                        if stack[i][0] == expected:
                            del stack[i:]
                            break
                else:
                    stack.pop()
                if kind in ("sub", "function", "property") and cur_proc:
                    length = start - cur_proc[1] + 1
                    if length > 250:
                        issues.append(Issue("WARN", "W004", filename, cur_proc[1],
                                            "procedure '%s' has %d lines" % (cur_proc[0], length)))
                    if resume_next_line and not resume_reset:
                        issues.append(Issue("WARN", "W002", filename, resume_next_line,
                                            "'On Error Resume Next' in '%s' never reset with 'On Error GoTo 0'" % cur_proc[0]))
                    cur_proc = None
        for qm in QUALIFIED_CALL_RE.finditer(code):
            info["calls"].append((qm.group(1), qm.group(2), start))
    for kind, line in stack:
        issues.append(Issue("ERROR", "E004", filename, line, "'%s' block opened here is never closed" % kind))
    return issues, info


def lint_dir(directory: str, is_generated: bool, strict_ascii: bool,
             files: Optional[List[str]] = None) -> Tuple[List[Issue], int]:
    issues: List[Issue] = []
    infos: Dict[str, Dict] = {}
    names = files or sorted(f for f in os.listdir(directory) if f.lower().endswith((".bas", ".cls", ".frm")))
    modules: Dict[str, str] = {}
    for fn in names:
        path = fn if os.path.isfile(fn) else os.path.join(directory, fn)
        try:
            with open(path, "r", encoding="utf-8", newline="") as fh:
                text = fh.read()
        except (OSError, UnicodeDecodeError) as exc:
            issues.append(Issue("ERROR", "E005", os.path.basename(path), 0, "cannot read as UTF-8: %s" % exc))
            continue
        if is_generated and "\r\n" not in text:
            issues.append(Issue("ERROR", "E005", os.path.basename(path), 1, "generated file does not use CRLF line endings"))
        if is_generated and re.search(r"(?<!\r)\n", text):
            issues.append(Issue("ERROR", "E005", os.path.basename(path), 1, "generated file has bare LF line endings"))
        iss, info = lint_text(text, os.path.basename(path), is_generated, strict_ascii)
        issues += iss
        if info["module"]:
            if info["module"] in modules:
                issues.append(Issue("ERROR", "E009", os.path.basename(path), 1,
                                    "module name '%s' also used by %s" % (info["module"], modules[info["module"]])))
            modules[info["module"]] = os.path.basename(path)
            infos[info["module"]] = info
    # cross-file: duplicate public procedure names
    owners: Dict[str, List[str]] = defaultdict(list)
    for mod, info in infos.items():
        for p in info["public_procs"]:
            owners[p.lower()].append(mod)
    for p, mods in sorted(owners.items()):
        if len(mods) > 1:
            issues.append(Issue("ERROR", "E010", ",".join(mods), 0,
                                "public procedure '%s' defined in several modules (ambiguous)" % p))
    # cross-file: qualified references must exist (procedure, public variable or constant)
    for mod, info in infos.items():
        for target, member, line in info["calls"]:
            if target in infos and target != mod:
                known = {k.split("(")[0].lower() for k in infos[target]["procs"]} | infos[target]["members"]
                if member.lower() not in known:
                    issues.append(Issue("ERROR", "E011", infos[mod]["module"], line,
                                        "reference to %s.%s: no such public procedure/variable/constant"
                                        % (target, member)))
    return issues, len(names)


def main(argv: Optional[List[str]] = None) -> int:
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    ap = argparse.ArgumentParser(description="Heuristic VBA linter (not a compiler).")
    ap.add_argument("--dir", help="directory to lint (default: SRC and VBA)")
    ap.add_argument("--generated", action="store_true", help="treat --dir as generated ASCII/CRLF output")
    ap.add_argument("--strict", action="store_true", help="warnings also fail")
    ap.add_argument("files", nargs="*")
    a = ap.parse_args(argv)
    targets = [(a.dir, a.generated)] if a.dir else [(os.path.join(root, "SRC"), False),
                                                      (os.path.join(root, "VBA"), True)]
    errors = warns = 0
    for directory, gen in targets:
        if not os.path.isdir(directory):
            print("ERROR: directory not found: %s" % directory, file=sys.stderr)
            return 1
        issues, n = lint_dir(directory, gen, False, a.files or None)
        for i in issues:
            print(i, file=sys.stderr if i.level == "ERROR" else sys.stdout)
        e = sum(1 for i in issues if i.level == "ERROR")
        w = len(issues) - e
        errors += e
        warns += w
        print("lint %-4s %d file(s): %d error(s), %d warning(s)" % (os.path.basename(directory), n, e, w))
    if errors or (a.strict and warns):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
