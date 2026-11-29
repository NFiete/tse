"""Tokenizer for VBA source."""
from __future__ import annotations

import re

from .errors import VBASyntaxError


class Tok:
    __slots__ = ("kind", "value", "line", "space", "bol", "suffix")

    def __init__(self, kind, value, line, space=False, bol=False, suffix=""):
        self.kind = kind  # id num str date op nl eof bracket
        self.value = value
        self.line = line
        self.space = space  # whitespace before this token
        self.bol = bol  # first token of a physical line
        self.suffix = suffix  # type-declaration character of an identifier or number

    @property
    def low(self) -> str:
        return self.value.lower() if self.kind == "id" else ""

    def __repr__(self):
        return f"Tok({self.kind},{self.value!r},{self.line})"


_ID_START = re.compile(r"[A-Za-z_À-￿]")
_ID = re.compile(r"[A-Za-z0-9_À-￿]*")
_NUM = re.compile(r"(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?([%&!#@^]?)")
_HEX = re.compile(r"&[Hh]([0-9A-Fa-f]+)([%&^]?)")
_OCT = re.compile(r"&[Oo]?([0-7]+)([%&^]?)")
_DATE_BODY = re.compile(r"#([0-9][0-9/\-., :A-Za-z]*|[A-Za-z]+ [0-9][0-9 ,:A-Za-z]*)#")
_OPS = ("<>", "<=", ">=", ":=", "=<", "=>", "+", "-", "*", "/", "\\", "^", "&", "=", "<", ">", "(", ")", ",",
        ".", "!", ":", ";", "#")
_CONT = re.compile(r"[ \t]_[ \t]*(\r\n|\n|\r)")


def tokenize(src: str) -> list[Tok]:
    toks: list[Tok] = []
    i, n, line = 0, len(src), 1
    space = False
    bol = True
    add = toks.append

    def prev_kind():
        return toks[-1].kind if toks else "nl"

    while i < n:
        ch = src[i]
        if ch in " \t ":
            # line continuation: " _" at the end of a line
            m = _CONT.match(src, i)
            if m:
                i = m.end()
                line += 1
                space = True
                continue
            i += 1
            space = True
            continue
        if ch == "\n" or ch == "\r":
            if ch == "\r" and i + 1 < n and src[i + 1] == "\n":
                i += 1
            i += 1
            if prev_kind() != "nl" or (toks and toks[-1].value == ":"):
                add(Tok("nl", "\n", line))
            line += 1
            space, bol = False, True
            continue
        if ch == "'":
            while i < n and src[i] not in "\r\n":
                i += 1
            continue
        start_bol = bol
        bol = False
        if ch == '"':
            j = i + 1
            buf = []
            while True:
                k = src.find('"', j)
                if k < 0:
                    raise VBASyntaxError("unterminated string", line)
                nl = src.find("\n", j)
                if 0 <= nl < k:
                    raise VBASyntaxError("unterminated string", line)
                buf.append(src[j:k])
                if k + 1 < n and src[k + 1] == '"':
                    buf.append('"')
                    j = k + 2
                    continue
                i = k + 1
                break
            add(Tok("str", "".join(buf), line, space, start_bol))
            space = False
            continue
        if _ID_START.match(ch):
            m = _ID.match(src, i + 1)
            j = m.end()
            word = src[i:j]
            suffix = ""
            if j < n and src[j] in "%&#@$^":
                suffix = src[j]
                j += 1
            elif j < n and src[j] == "!" and not (j + 1 < n and (_ID_START.match(src[j + 1]) or src[j + 1] == "[")):
                suffix = "!"
                j += 1
            low = word.lower()
            if low == "rem" and (prev_kind() == "nl" or start_bol):
                while j < n and src[j] not in "\r\n":
                    j += 1
                i = j
                continue
            add(Tok("id", word, line, space, start_bol, suffix))
            i = j
            space = False
            continue
        if ch.isdigit() or (ch == "." and i + 1 < n and src[i + 1].isdigit() and prev_kind() not in ("id", "bracket")
                            and not (toks and toks[-1].value == ")")):
            m = _NUM.match(src, i)
            text = m.group(1) + (m.group(2) or "").replace("d", "e").replace("D", "e")
            suffix = m.group(3)
            if "." in text or "e" in text.lower() or suffix in ("!", "#", "@"):
                val = float(text)
            else:
                val = int(text)
            add(Tok("num", val, line, space, start_bol, suffix))
            i = m.end()
            space = False
            continue
        if ch == "&":
            m = _HEX.match(src, i)
            if m:
                v = int(m.group(1), 16)
                if m.group(2) != "&" and v <= 0xFFFF and len(m.group(1)) <= 4:
                    v = v - 0x10000 if v >= 0x8000 else v
                elif v <= 0xFFFFFFFF and len(m.group(1)) <= 8:
                    v = v - 0x100000000 if v >= 0x80000000 else v
                add(Tok("num", v, line, space, start_bol))
                i = m.end()
                space = False
                continue
            m = _OCT.match(src, i)
            if m and (src[i + 1] in "Oo" or src[i + 1].isdigit()):
                add(Tok("num", int(m.group(1), 8), line, space, start_bol))
                i = m.end()
                space = False
                continue
        if ch == "#":
            m = _DATE_BODY.match(src, i)
            if m and prev_kind() != "id":
                add(Tok("date", m.group(1).strip(), line, space, start_bol))
                i = m.end()
                space = False
                continue
        if ch == "[":
            k = src.find("]", i)
            if k < 0:
                raise VBASyntaxError("missing ]", line)
            add(Tok("bracket", src[i + 1:k], line, space, start_bol))
            i = k + 1
            space = False
            continue
        for op in _OPS:
            if src.startswith(op, i):
                if op == ":":
                    add(Tok("nl", ":", line, space, start_bol))
                else:
                    add(Tok("op", {"=<": "<=", "=>": ">="}.get(op, op), line, space, start_bol))
                i += len(op)
                break
        else:
            raise VBASyntaxError(f"unexpected character {ch!r}", line)
        space = False
    add(Tok("nl", "\n", line))
    add(Tok("eof", "", line))
    return toks
