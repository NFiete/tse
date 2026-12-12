"""Formula autocomplete: what is being typed at the cursor, and what could complete it.

`context` reads a formula that is still being typed (unbalanced brackets, an open string), so it
scans characters itself rather than using the tokenizer.
"""
from __future__ import annotations

from dataclasses import dataclass

from .parser import canonical_func_name
from .signatures import SIGNATURES, Sig

_ID_START = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz_\\")
_ID_CHARS = _ID_START | set("0123456789.")
# what may come just before a name for it to be completed: an operator, an opening bracket or a
# separator (not `:` or `!`, after which a name is part of a reference)
_BEFORE_NAME = set("=(,+-*/^&<>{;%@ \t\r\n")


def _is_id(ch: str) -> bool:
    return ch in _ID_CHARS or ord(ch) > 0x7F


def _is_id_start(ch: str) -> bool:
    return ch in _ID_START or ord(ch) > 0x7F


@dataclass
class Call:
    name: str  # canonical function name (upper case, without _xlfn.)
    start: int  # index of the name in the text
    arg: int  # 0-based argument the cursor is in


@dataclass
class Ctx:
    prefix: str  # the name being typed at the cursor ("" if none)
    prefix_start: int
    call: Call | None  # innermost function call around the cursor


def context(text: str, cursor: int) -> Ctx:
    """What the cursor is in, for a formula `text` (starting with `=`)."""
    stack: list[tuple[str | None, int, int, int]] = []  # (name, name start, arg, brace depth)
    braces = 0
    brackets = 0
    i = 1 if text.startswith("=") else 0
    end = min(cursor, len(text))
    in_str = in_sheet = False
    word_start = -1
    while i < end:
        ch = text[i]
        if in_str:
            if ch == '"':
                if i + 1 < end and text[i + 1] == '"':
                    i += 2
                    continue
                in_str = False
            i += 1
            continue
        if in_sheet:
            if ch == "'":
                if i + 1 < end and text[i + 1] == "'":
                    i += 2
                    continue
                in_sheet = False
            i += 1
            continue
        if brackets:
            if ch == "[":
                brackets += 1
            elif ch == "]":
                brackets -= 1
            i += 1
            continue
        if _is_id(ch):
            if word_start < 0:
                word_start = i
            i += 1
            continue
        word = text[word_start:i] if word_start >= 0 else ""
        ws = word_start
        word_start = -1
        if ch == '"':
            in_str = True
        elif ch == "'":
            in_sheet = True
        elif ch == "[":
            brackets = 1
        elif ch == "{":
            braces += 1
        elif ch == "}":
            braces = max(0, braces - 1)
        elif ch == "(":
            name = canonical_func_name(word) if word and _is_id_start(word[0]) else None
            stack.append((name, ws, 0, braces))
        elif ch == ")":
            if stack:
                stack.pop()
        elif ch == "," and stack and stack[-1][3] == braces:
            name, start, arg, b = stack[-1]
            stack[-1] = (name, start, arg + 1, b)
        i += 1
    call = None
    for name, start, arg, _ in reversed(stack):
        if name is not None:
            call = Call(name, start, arg)
            break
    prefix, pstart = "", end
    if not (in_str or in_sheet or brackets) and word_start >= 0:
        word = text[word_start:end]
        before = text[word_start - 1] if word_start > 0 else "="
        after = text[end] if end < len(text) else ""
        if _is_id_start(word[0]) and before in _BEFORE_NAME and not (after and (_is_id(after) or after in "[!")):
            prefix, pstart = word, word_start
    return Ctx(prefix, pstart, call)


@dataclass
class Candidate:
    name: str  # as shown
    kind: str  # "function" | "name" | "table"
    insert: str  # text that replaces the prefix
    desc: str


_NO_PAREN = {"TRUE", "FALSE"}  # typed as constants


def candidates(book, sheet, prefix: str) -> list[Candidate]:
    """Functions, defined names and tables whose names start with `prefix` (ignoring case)."""
    if not prefix:
        return []
    low = prefix.lower()
    out: list[Candidate] = []
    seen: set[str] = set()
    if book is not None:
        from ..model.names import list_names
        from ..model.tables import tables_of

        for info in list_names(book):
            if info.scope is not None and info.scope is not sheet:
                continue
            key = info.name.lower()
            if not key.startswith(low) or key in seen:
                continue
            seen.add(key)
            is_lambda = info.refers_to.upper().startswith("=LAMBDA(")
            out.append(Candidate(info.name, "name", info.name + ("(" if is_lambda else ""), info.refers_to))
        for hit in tables_of(book):
            tname = hit.table.displayName or hit.table.name or ""
            key = tname.lower()
            if tname and key.startswith(low) and key not in seen:
                seen.add(key)
                out.append(Candidate(tname, "table", tname, f"Table on {hit.sheet.name}"))
    up = prefix.upper()
    for name in sorted(SIGNATURES):
        if name.startswith(up) and name.lower() not in seen:
            sig = SIGNATURES[name]
            out.append(Candidate(name, "function", name if name in _NO_PAREN else name + "(", sig.desc))
    out.sort(key=lambda c: (c.name.upper() != up, c.name.upper()))
    return out


def signature(name: str) -> Sig | None:
    return SIGNATURES.get(name.upper())
