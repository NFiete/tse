"""Recursive-descent parser for VBA modules: tokens -> procedure and statement trees."""
from __future__ import annotations

from .errors import VBASyntaxError
from .lexer import Tok, tokenize


class Node:
    __slots__ = ("line",)

    def __repr__(self):
        fields = ", ".join(f"{k}={getattr(self, k)!r}" for k in self.__slots__ if k != "line")
        return f"{type(self).__name__}({fields})"


def _node(name, fields):
    def __init__(self, *args, line=0):
        for k, v in zip(fields, args):
            setattr(self, k, v)
        for k in fields[len(args):]:
            setattr(self, k, None)
        self.line = line

    return type(name, (Node,), {"__slots__": tuple(fields), "__init__": __init__})


# ---------------------------------------------------------------------- expressions
Lit = _node("Lit", ["value"])
Ident = _node("Ident", ["name", "low"])
Member = _node("Member", ["obj", "name", "low"])  # obj None: inside With
Bang = _node("Bang", ["obj", "name"])
Index = _node("Index", ["target", "args"])  # target(args): call, array index or default member
Arg = _node("Arg", ["expr", "name", "byval"])  # expr None: missing argument
BinOp = _node("BinOp", ["op", "left", "right"])
UnOp = _node("UnOp", ["op", "arg"])
New = _node("New", ["cls"])
TypeOfIs = _node("TypeOfIs", ["expr", "type"])
EvalBracket = _node("EvalBracket", ["text"])
DateLit = _node("DateLit", ["text"])
AddressOf = _node("AddressOf", ["name"])

# ---------------------------------------------------------------------- statements
VarDecl = _node("VarDecl", ["name", "dims", "type", "new", "strlen", "withevents"])
Dim = _node("Dim", ["decls", "static"])
ReDim = _node("ReDim", ["preserve", "items"])  # items: [(target expr, dims, type)]
Const = _node("Const", ["items"])  # [(name, type, expr)]
Assign = _node("Assign", ["target", "expr", "set"])
CallStmt = _node("CallStmt", ["expr"])
If = _node("If", ["branches", "else_body"])
Select = _node("Select", ["expr", "cases", "else_body"])
For = _node("For", ["var", "start", "end", "step", "body"])
ForEach = _node("ForEach", ["var", "coll", "body"])
Do = _node("Do", ["pre", "post", "body"])  # pre/post: ("while"|"until", expr) or None
While = _node("While", ["cond", "body"])
Exit = _node("Exit", ["kind"])
GoTo = _node("GoTo", ["label"])
Label = _node("Label", ["name"])
OnError = _node("OnError", ["mode", "label"])  # mode: "goto", "next", "zero", "minus1"
Resume = _node("Resume", ["mode", "label"])  # mode: "retry", "next", "label"
With = _node("With", ["expr", "body"])
Erase = _node("Erase", ["targets"])
DebugPrint = _node("DebugPrint", ["items"])
EndStmt = _node("EndStmt", [])
Unsupported = _node("Unsupported", ["what"])
NoOp = _node("NoOp", [])

# ---------------------------------------------------------------------- module level
Param = _node("Param", ["name", "type", "byval", "optional", "default", "paramarray", "array"])
Proc = _node("Proc", ["name", "kind", "params", "rtype", "body", "private", "static", "labels", "module",
                      "error", "end_line", "volatile"])
TypeDef = _node("TypeDef", ["name", "fields"])  # fields: [VarDecl]
EnumDef = _node("EnumDef", ["name", "members"])  # [(name, expr or None)]
Declare = _node("Declare", ["name", "kind", "lib"])


class Module:
    def __init__(self, name: str, kind: str = "standard"):
        self.name = name
        self.kind = kind
        self.procs: dict[str, list] = {}  # lower name -> [Proc] (Property Get/Let/Set share a name)
        self.vars: list = []  # (VarDecl, private)
        self.consts: list = []  # (name, type, expr, private)
        self.types: dict[str, TypeDef] = {}
        self.enums: list[EnumDef] = []
        self.declares: dict[str, Declare] = {}
        self.option_base = 0
        self.option_compare_text = False
        self.option_explicit = False
        self.option_private = False
        self.errors: list[str] = []
        self.source = ""
        self.attributes: dict = {}  # Attribute lines (VB_Name, Foo.VB_UserMemId...)

    def proc(self, name: str, kind: str | None = None):
        for p in self.procs.get(name.lower(), ()):
            if kind is None or p.kind == kind or (kind == "get" and p.kind in ("function", "get")):
                return p
        return None


_TYPES = {"integer", "long", "longlong", "longptr", "byte", "single", "double", "currency", "decimal", "string",
          "boolean", "date", "variant", "object", "any"}
_SUFFIX_TYPES = {"%": "integer", "&": "long", "^": "longlong", "!": "single", "#": "double", "@": "currency",
                 "$": "string"}
_NOT_MINE = object()
_BLOCK_END = {"end", "else", "elseif", "case", "loop", "next", "wend"}
_UNSUPPORTED_STMTS = {"open", "close", "print", "input", "write", "get", "put", "kill", "mkdir", "rmdir", "chdir",
                      "chdrive", "filecopy", "name", "seek", "lock", "unlock", "reset", "gosub", "return", "lset",
                      "rset", "raiseevent", "load", "unload", "appactivate", "sendkeys", "savesetting",
                      "deletesetting", "date", "time", "width", "setattr", "event", "implements"}


class Parser:
    def __init__(self, toks: list[Tok]):
        self.toks = toks
        self.i = 0
        self.pending_next = 0  # loops still to close after "Next i, j"
        self.inline = 0  # depth of single-line If statements being parsed

    # -------------------------------------------------------------- token helpers
    @property
    def tok(self) -> Tok:
        return self.toks[self.i]

    def peek(self, k: int = 1) -> Tok:
        j = min(self.i + k, len(self.toks) - 1)
        return self.toks[j]

    def next(self) -> Tok:
        t = self.toks[self.i]
        if self.i < len(self.toks) - 1:
            self.i += 1
        return t

    def error(self, msg: str):
        raise VBASyntaxError(msg, self.tok.line)

    def is_kw(self, *words) -> bool:
        t = self.tok
        return t.kind == "id" and t.low in words

    def accept_kw(self, *words) -> str | None:
        if self.is_kw(*words):
            return self.next().low
        return None

    def expect_kw(self, word: str):
        if not self.is_kw(word):
            self.error(f"expected {word}, found {self.tok.value!r}")
        self.next()

    def is_op(self, *ops) -> bool:
        return self.tok.kind == "op" and self.tok.value in ops

    def accept_op(self, op: str) -> bool:
        if self.is_op(op):
            self.next()
            return True
        return False

    def expect_op(self, op: str):
        if not self.accept_op(op):
            self.error(f"expected {op!r}, found {self.tok.value!r}")

    def at_end(self) -> bool:
        """End of statement (newline, ':' or end of file)."""
        return self.tok.kind in ("nl", "eof")

    def at_stmt_end(self) -> bool:
        return self.at_end() or self.is_kw("else")

    def skip_nl(self):
        while self.tok.kind == "nl":
            self.next()

    def end_stmt(self):
        if self.tok.kind == "nl":
            self.next()
        elif self.tok.kind != "eof" and not self.is_kw("else"):
            self.error(f"expected end of statement, found {self.tok.value!r}")

    def ident(self) -> str:
        t = self.tok
        if t.kind == "id":
            self.next()
            return t.value
        if t.kind == "bracket":  # [Some Name] as an identifier
            self.next()
            return t.value
        self.error(f"expected a name, found {t.value!r}")

    def skip_line(self):
        while not self.at_end():
            self.next()
        self.end_stmt()

    # -------------------------------------------------------------- module
    def module(self, mod: Module) -> Module:
        self.skip_nl()
        while self.tok.kind != "eof":
            start = self.i
            try:
                self.module_item(mod)
            except VBASyntaxError as e:
                # skip this item (a whole procedure if one started here) and carry on
                self.i = start
                name = self._recover(mod, e)
                mod.errors.append(f"{name or 'line ' + str(e.line)}: {e.msg} (line {e.line})")
            self.skip_nl()
        return mod

    def _recover(self, mod: Module, err: VBASyntaxError) -> str | None:
        """After a syntax error: if a procedure starts here, skip to its End and register it as
        broken; otherwise skip the line."""
        j = self.i
        toks = self.toks
        while toks[j].kind == "id" and toks[j].low in ("public", "private", "friend", "global", "static"):
            j += 1
        if toks[j].kind == "id" and toks[j].low in ("sub", "function", "property"):
            kind = toks[j].low
            k = j + 1
            if kind == "property":
                kind = toks[k].low if toks[k].kind == "id" else "get"
                k += 1
            name = toks[k].value if toks[k].kind == "id" else "?"
            endword = "property" if toks[j].low == "property" else toks[j].low
            while toks[k].kind != "eof":
                if toks[k].kind == "id" and toks[k].low == "end" and toks[k + 1].kind == "id" and \
                        toks[k + 1].low == endword:
                    k += 2
                    break
                k += 1
            self.i = k
            p = Proc(name, kind, [], None, [], False, False, {}, mod, err.msg + f" (line {err.line})",
                     toks[k - 1].line, False, line=toks[j].line)
            mod.procs.setdefault(name.lower(), []).append(p)
            return name
        self.skip_line()
        return None

    def module_item(self, mod: Module):
        t = self.tok
        low = t.low
        if low == "option":
            self.next()
            what = self.accept_kw("explicit", "base", "compare", "private")
            if what == "base":
                v = self.next().value
                mod.option_base = int(v) if isinstance(v, int) else 0
            elif what == "compare":
                mod.option_compare_text = self.accept_kw("text", "binary", "database") == "text"
            elif what == "explicit":
                mod.option_explicit = True
            elif what == "private":
                self.accept_kw("module")
                mod.option_private = True
            self.end_stmt()
            return
        if low in ("deftype", "defint", "deflng", "deflnglng", "deflngptr", "defbool", "defbyte", "defcur",
                   "defdbl", "defdec", "defdate", "defobj", "defsng", "defstr", "defvar", "implements", "event"):
            self.skip_line()
            return
        private = False
        scope = None
        if low in ("public", "private", "friend", "global"):
            scope = self.next().low
            private = scope == "private"
            low = self.tok.low
        static = False
        if low == "static":
            self.next()
            static = True
            low = self.tok.low
        if low in ("sub", "function", "property"):
            p = self.procedure(mod, private, static)
            mod.procs.setdefault(p.name.lower(), []).append(p)
            return
        if low == "declare":
            self.next()
            self.accept_kw("ptrsafe")
            kind = self.accept_kw("sub", "function")
            name = self.ident()
            lib = ""
            if self.accept_kw("lib"):
                lib = self.next().value
            mod.declares[name.lower()] = Declare(name, kind, lib, line=t.line)
            self.skip_line()
            return
        if low == "type":
            self.next()
            td = self.typedef()
            mod.types[td.name.lower()] = td
            return
        if low == "enum":
            self.next()
            mod.enums.append(self.enumdef())
            return
        if low == "const":
            self.next()
            for name, typ, expr in self.const_items():
                mod.consts.append((name, typ, expr, private))
            self.end_stmt()
            return
        if low in ("dim", "withevents") or scope is not None:
            if low == "dim":
                self.next()
            for d in self.var_decls():
                mod.vars.append((d, scope in (None, "private")))
            self.end_stmt()
            return
        if t.kind == "op" and t.value == "#":
            self.skip_line()
            return
        self.error(f"unexpected {t.value!r} outside a procedure")

    def typedef(self) -> TypeDef:
        line = self.tok.line
        name = self.ident()
        self.end_stmt()
        fields = []
        while True:
            self.skip_nl()
            if self.is_kw("end"):
                self.next()
                self.expect_kw("type")
                self.end_stmt()
                break
            if self.tok.kind == "eof":
                self.error("missing End Type")
            fields.extend(self.var_decls())
            self.end_stmt()
        return TypeDef(name, fields, line=line)

    def enumdef(self) -> EnumDef:
        line = self.tok.line
        name = self.ident()
        self.end_stmt()
        members = []
        while True:
            self.skip_nl()
            if self.is_kw("end"):
                self.next()
                self.expect_kw("enum")
                self.end_stmt()
                break
            if self.tok.kind == "eof":
                self.error("missing End Enum")
            mname = self.ident()
            expr = self.expr() if self.accept_op("=") else None
            members.append((mname, expr))
            self.end_stmt()
        return EnumDef(name, members, line=line)

    def type_name(self) -> str:
        parts = [self.ident()]
        while self.accept_op("."):
            parts.append(self.ident())
        return ".".join(parts).lower()

    def var_decls(self) -> list:
        out = []
        while True:
            line = self.tok.line
            withevents = bool(self.accept_kw("withevents"))
            t = self.tok
            name = self.ident()
            typ = _SUFFIX_TYPES.get(t.suffix)
            dims = None
            if self.accept_op("("):
                dims = []
                if not self.accept_op(")"):
                    dims = self.bounds()
                    self.expect_op(")")
            new = False
            strlen = None
            if self.accept_kw("as"):
                new = bool(self.accept_kw("new"))
                typ = self.type_name()
                if self.accept_op("*"):
                    strlen = self.primary()
            out.append(VarDecl(name, dims, typ, new, strlen, withevents, line=line))
            if not self.accept_op(","):
                return out

    def bounds(self) -> list:
        dims = []
        while True:
            lo = self.expr()
            if self.accept_kw("to"):
                hi = self.expr()
            else:
                lo, hi = None, lo
            dims.append((lo, hi))
            if not self.accept_op(","):
                return dims

    def const_items(self) -> list:
        items = []
        while True:
            t = self.tok
            name = self.ident()
            typ = _SUFFIX_TYPES.get(t.suffix)
            if self.accept_kw("as"):
                typ = self.type_name()
            self.expect_op("=")
            items.append((name, typ, self.expr()))
            if not self.accept_op(","):
                return items

    def procedure(self, mod: Module, private: bool, static: bool) -> Proc:
        line = self.tok.line
        kind = self.next().low
        endword = kind
        if kind == "property":
            kind = self.accept_kw("get", "let", "set")
            if kind is None:
                self.error("expected Get, Let or Set")
        t = self.tok
        name = self.ident()
        rtype = _SUFFIX_TYPES.get(t.suffix)
        params = []
        if self.accept_op("("):
            if not self.accept_op(")"):
                params = self.params()
                self.expect_op(")")
        if self.accept_kw("as"):
            rtype = self.type_name()
            if self.accept_op("("):
                self.expect_op(")")
        self.end_stmt()
        body = self.block(("end",))
        end_line = self.tok.line
        self.expect_kw("end")
        if not self.accept_kw(endword):
            self.error(f"expected End {endword.capitalize()}")
        self.end_stmt()
        p = Proc(name, kind, params, rtype, body, private, static, {}, mod, None, end_line, False, line=line)
        p.volatile = _calls_volatile(body)
        return p

    def params(self) -> list:
        out = []
        while True:
            line = self.tok.line
            optional = bool(self.accept_kw("optional"))
            byval = False
            w = self.accept_kw("byval", "byref")
            if w:
                byval = w == "byval"
            paramarray = bool(self.accept_kw("paramarray"))
            t = self.tok
            name = self.ident()
            typ = _SUFFIX_TYPES.get(t.suffix)
            array = False
            if self.accept_op("("):
                self.expect_op(")")
                array = True
            if self.accept_kw("as"):
                typ = self.type_name()
            default = None
            if self.accept_op("="):
                default = self.expr()
            out.append(Param(name, typ, byval, optional or paramarray, default, paramarray, array, line=line))
            if not self.accept_op(","):
                return out

    # -------------------------------------------------------------- statements
    def block(self, terminators: tuple) -> list:
        """Statements up to (not including) one of the terminator keywords at statement start."""
        body = []
        while True:
            self.skip_nl()
            if self.pending_next and "next" in terminators:
                return body
            t = self.tok
            if t.kind == "eof":
                self.error(f"missing {' / '.join(w.capitalize() for w in terminators)}")
            if t.kind == "id" and t.low in terminators:
                # a bare "End" is the End statement, not the end of the block
                if not (t.low == "end" and self.peek().kind != "id"):
                    return body
            self.statement(body)

    def statement(self, body: list):
        t = self.tok
        # labels: "Name:" or a line number at the start of a line
        if t.bol and t.kind == "id" and self.peek().kind == "nl" and self.peek().value == ":" and \
                t.low not in _BLOCK_END:
            self.next()
            self.next()
            body.append(Label(t.low, line=t.line))
            return
        if t.bol and t.kind == "num" and isinstance(t.value, int):
            self.next()
            if self.tok.kind == "nl" and self.tok.value == ":":
                self.next()
            body.append(Label(str(t.value), line=t.line))
            return
        body.append(self.simple_or_block())

    def simple_or_block(self):
        t = self.tok
        line = t.line
        low = t.low
        if t.kind == "op" and t.value == "#":  # leftover conditional compilation line
            self.skip_line()
            return NoOp(line=line)
        if t.kind == "id":
            m = getattr(self, "s_" + low, None)
            if m is not None:
                r = m()
                if r is not _NOT_MINE:
                    r.line = line
                    return r
            if low in _UNSUPPORTED_STMTS and not (self.peek().kind == "op" and self.peek().value in ("=", ".", "(")):
                self.skip_line()
                return Unsupported(f"The {t.value} statement", line=line)
        # assignment or call
        target = self.postfix(stmt=True)
        if self.accept_op("="):
            expr = self.expr()
            self.end_stmt()
            return Assign(target, expr, False, line=line)
        if self.at_stmt_end():
            self.end_stmt()
            return CallStmt(target, line=line)
        args = self.arglist(())
        self.end_stmt()
        return CallStmt(Index(target, args, line=line), line=line)

    def s_rem(self):
        self.skip_line()
        return NoOp()

    def s_dim(self):
        self.next()
        d = Dim(self.var_decls(), False)
        self.end_stmt()
        return d

    def s_static(self):
        self.next()
        d = Dim(self.var_decls(), True)
        self.end_stmt()
        return d

    def s_redim(self):
        self.next()
        preserve = bool(self.accept_kw("preserve"))
        items = []
        while True:
            target = self.postfix(stmt=False, stop_paren=True)
            self.expect_op("(")
            dims = self.bounds()
            self.expect_op(")")
            typ = None
            if self.accept_kw("as"):
                typ = self.type_name()
            items.append((target, dims, typ))
            if not self.accept_op(","):
                break
        self.end_stmt()
        return ReDim(preserve, items)

    def s_const(self):
        self.next()
        c = Const(self.const_items())
        self.end_stmt()
        return c

    def s_set(self):
        self.next()
        target = self.postfix(stmt=False)
        self.expect_op("=")
        expr = self.expr()
        self.end_stmt()
        return Assign(target, expr, True)

    def s_let(self):
        self.next()
        target = self.postfix(stmt=False)
        self.expect_op("=")
        expr = self.expr()
        self.end_stmt()
        return Assign(target, expr, False)

    def s_call(self):
        self.next()
        target = self.postfix(stmt=False)
        self.end_stmt()
        if not isinstance(target, Index):
            target = Index(target, [])
        return CallStmt(target)

    def s_if(self):
        self.next()
        cond = self.expr()
        self.expect_kw("then")
        if self.tok.kind == "nl" and self.tok.value == "\n" or self.tok.kind == "eof":
            # block If
            branches = []
            body = self.block(("elseif", "else", "end"))
            branches.append((cond, body))
            else_body = None
            while True:
                if self.accept_kw("elseif"):
                    c = self.expr()
                    self.expect_kw("then")
                    branches.append((c, self.block(("elseif", "else", "end"))))
                    continue
                if self.accept_kw("else"):
                    else_body = self.block(("end",))
                    continue
                self.expect_kw("end")
                self.expect_kw("if")
                self.end_stmt()
                return If(branches, else_body)
        # single-line If: statements up to Else / end of the physical line
        then_body = self.line_stmts()
        else_body = None
        if self.accept_kw("else"):
            else_body = self.line_stmts()
        if not self.inline and self.tok.kind == "nl":
            self.next()
        return If([(cond, then_body)], else_body)

    def line_stmts(self) -> list:
        body = []
        while True:
            t = self.tok
            if t.kind == "eof" or (t.kind == "nl" and t.value == "\n") or self.is_kw("else"):
                return body
            if t.kind == "nl":
                self.next()
                continue
            if t.kind == "num" and not body and isinstance(t.value, int):  # If x Then 100  (GoTo line)
                self.next()
                body.append(GoTo(str(t.value), line=t.line))
                continue
            if self.is_kw("end") and self.peek().kind == "id" and self.peek().low == "if":
                # "If x Then y: End If" is invalid VBA, but be lenient
                return body
            body.append(self.single_stmt())

    def single_stmt(self):
        """A statement within a single-line If (ends at ':' / Else / end of line)."""
        save_end = self.end_stmt
        self.end_stmt = self._end_inline
        self.inline += 1
        try:
            return self.simple_or_block()
        finally:
            self.end_stmt = save_end
            self.inline -= 1

    def _end_inline(self):
        if self.tok.kind == "nl" and self.tok.value == ":":
            self.next()
        elif not (self.tok.kind in ("nl", "eof") or self.is_kw("else")):
            self.error(f"expected end of statement, found {self.tok.value!r}")

    def s_select(self):
        self.next()
        self.expect_kw("case")
        expr = self.expr()
        self.end_stmt()
        cases = []
        else_body = None
        self.skip_nl()
        while True:
            self.skip_nl()
            if self.accept_kw("end"):
                self.expect_kw("select")
                self.end_stmt()
                return Select(expr, cases, else_body)
            self.expect_kw("case")
            if self.accept_kw("else"):
                if self.tok.kind == "nl" and self.tok.value == ":":
                    self.next()
                else_body = self.block(("case", "end"))
                continue
            items = []
            while True:
                if self.accept_kw("is"):
                    op = self.next().value
                    items.append(("is", op, self.concat_expr()))
                else:
                    lo = self.expr()
                    if self.accept_kw("to"):
                        items.append(("range", lo, self.expr()))
                    else:
                        items.append(("val", lo))
                if not self.accept_op(","):
                    break
            if self.tok.kind == "nl":
                self.next()
            cases.append((items, self.block(("case", "end"))))

    def s_for(self):
        self.next()
        if self.accept_kw("each"):
            var = self.postfix(stmt=False)
            self.expect_kw("in")
            coll = self.expr()
            self.end_stmt()
            body = self.block(("next",))
            self._next()
            return ForEach(var, coll, body)
        var = self.postfix(stmt=False)
        self.expect_op("=")
        start = self.expr()
        self.expect_kw("to")
        end = self.expr()
        step = self.expr() if self.accept_kw("step") else None
        self.end_stmt()
        body = self.block(("next",))
        self._next()
        return For(var, start, end, step, body)

    def _next(self):
        """Consume 'Next' ('Next i, j' closes several loops: the outer ones see pending_next)."""
        if self.pending_next:
            self.pending_next -= 1
            return
        self.expect_kw("next")
        names = 0
        if not self.at_end():
            while True:
                self.postfix(stmt=False)
                names += 1
                if not self.accept_op(","):
                    break
        self.pending_next = max(0, names - 1)
        self.end_stmt()

    def s_do(self):
        self.next()
        pre = None
        w = self.accept_kw("while", "until")
        if w:
            pre = (w, self.expr())
        self.end_stmt()
        body = self.block(("loop",))
        self.expect_kw("loop")
        post = None
        w = self.accept_kw("while", "until")
        if w:
            post = (w, self.expr())
        self.end_stmt()
        return Do(pre, post, body)

    def s_while(self):
        self.next()
        cond = self.expr()
        self.end_stmt()
        body = self.block(("wend",))
        self.expect_kw("wend")
        self.end_stmt()
        return While(cond, body)

    def s_exit(self):
        self.next()
        kind = self.accept_kw("sub", "function", "property", "for", "do")
        if kind is None:
            self.error("expected Sub, Function, Property, For or Do after Exit")
        self.end_stmt()
        return Exit(kind)

    def s_goto(self):
        self.next()
        t = self.next()
        self.end_stmt()
        return GoTo(str(t.value).lower())

    def s_on(self):
        self.next()
        if self.accept_kw("local"):
            pass
        if not self.accept_kw("error"):
            self.skip_line()  # On x GoTo a, b, c
            return Unsupported("On ... GoTo/GoSub")
        if self.accept_kw("resume"):
            self.expect_kw("next")
            self.end_stmt()
            return OnError("next", None)
        self.expect_kw("goto")
        if self.accept_op("-"):
            self.next()
            self.end_stmt()
            return OnError("minus1", None)
        t = self.next()
        self.end_stmt()
        if t.kind == "num" and t.value == 0:
            return OnError("zero", None)
        return OnError("goto", str(t.value).lower())

    def s_resume(self):
        self.next()
        if self.accept_kw("next"):
            self.end_stmt()
            return Resume("next", None)
        if self.at_stmt_end():
            self.end_stmt()
            return Resume("retry", None)
        t = self.next()
        self.end_stmt()
        if t.kind == "num" and t.value == 0:
            return Resume("retry", None)
        return Resume("label", str(t.value).lower())

    def s_with(self):
        self.next()
        expr = self.expr()
        self.end_stmt()
        body = self.block(("end",))
        self.expect_kw("end")
        self.expect_kw("with")
        self.end_stmt()
        return With(expr, body)

    def s_erase(self):
        self.next()
        targets = [self.postfix(stmt=False)]
        while self.accept_op(","):
            targets.append(self.postfix(stmt=False))
        self.end_stmt()
        return Erase(targets)

    def s_end(self):
        if self.peek().kind == "id" and self.peek().low in ("if", "select", "with", "sub", "function",
                                                            "property", "type", "enum"):
            self.error(f"unexpected End {self.peek().value}")
        self.next()
        self.end_stmt()
        return EndStmt()

    def s_stop(self):
        self.next()
        self.end_stmt()
        return EndStmt()

    def s_debug(self):
        if not (self.peek().kind == "op" and self.peek().value == "."):
            return _NOT_MINE
        save = self.i
        self.next()
        self.next()
        if self.accept_kw("print"):
            items = []
            while not self.at_stmt_end():
                if self.accept_op(";"):
                    items.append(";")
                elif self.accept_op(","):
                    items.append(",")
                else:
                    items.append(self.expr())
            self.end_stmt()
            return DebugPrint(items)
        if self.accept_kw("assert"):
            self.expr()
            self.end_stmt()
            return NoOp()
        self.i = save
        target = self.postfix(stmt=True)
        if self.at_stmt_end():
            self.end_stmt()
            return CallStmt(target)
        args = self.arglist(())
        self.end_stmt()
        return CallStmt(Index(target, args))

    # -------------------------------------------------------------- expressions
    def arglist(self, closers: tuple) -> list:
        """Arguments separated by commas, possibly empty (f(1, , 3)) or named (name:=value)."""
        def done():
            return (closers and self.is_op(*closers)) or self.at_stmt_end()

        if done():
            return []
        args = []
        while True:
            t = self.tok
            if self.is_op(",") or done():
                args.append(Arg(None, None, False, line=t.line))
            else:
                name = None
                if t.kind == "id" and self.peek().kind == "op" and self.peek().value == ":=":
                    name = t.low
                    self.next()
                    self.next()
                byval = bool(self.accept_kw("byval"))
                args.append(Arg(self.expr(), name, byval, line=t.line))
            if not self.accept_op(","):
                return args

    def expr(self):
        return self.imp_expr()

    def _binary(self, sub, ops):
        left = sub()
        while True:
            t = self.tok
            if t.kind == "id" and t.low in ops:
                op = t.low
            elif t.kind == "op" and t.value in ops:
                op = t.value
            else:
                return left
            self.next()
            left = BinOp(op, left, sub(), line=t.line)

    def imp_expr(self):
        return self._binary(self.eqv_expr, ("imp",))

    def eqv_expr(self):
        return self._binary(self.xor_expr, ("eqv",))

    def xor_expr(self):
        return self._binary(self.or_expr, ("xor",))

    def or_expr(self):
        return self._binary(self.and_expr, ("or",))

    def and_expr(self):
        return self._binary(self.not_expr, ("and",))

    def not_expr(self):
        if self.is_kw("not"):
            line = self.next().line
            return UnOp("not", self.not_expr(), line=line)
        return self.cmp_expr()

    def cmp_expr(self):
        return self._binary(self.concat_expr, ("=", "<>", "<", ">", "<=", ">=", "is", "like"))

    def concat_expr(self):
        return self._binary(self.add_expr, ("&",))

    def add_expr(self):
        return self._binary(self.mod_expr, ("+", "-"))

    def mod_expr(self):
        return self._binary(self.idiv_expr, ("mod",))

    def idiv_expr(self):
        return self._binary(self.mul_expr, ("\\",))

    def mul_expr(self):
        return self._binary(self.unary_expr, ("*", "/"))

    def unary_expr(self):
        if self.is_op("-", "+"):
            t = self.next()
            arg = self.unary_expr()
            return arg if t.value == "+" else UnOp("-", arg, line=t.line)
        return self.pow_expr()

    def pow_expr(self):
        left = self.postfix(stmt=False)
        while self.is_op("^"):
            t = self.next()
            if self.is_op("-", "+"):
                s = self.next()
                right = self.postfix(stmt=False)
                if s.value == "-":
                    right = UnOp("-", right, line=s.line)
            else:
                right = self.postfix(stmt=False)
            left = BinOp("^", left, right, line=t.line)
        return left

    def primary(self):
        t = self.tok
        k = t.kind
        if k == "num":
            self.next()
            v = t.value
            if t.suffix in ("!", "#", "@"):
                v = float(v)
            return Lit(v, line=t.line)
        if k == "str":
            self.next()
            return Lit(t.value, line=t.line)
        if k == "date":
            self.next()
            return DateLit(t.value, line=t.line)
        if k == "bracket":
            self.next()
            return EvalBracket(t.value, line=t.line)
        if k == "op":
            if t.value == "(":
                self.next()
                e = self.expr()
                self.expect_op(")")
                return UnOp("paren", e, line=t.line)
            if t.value == ".":  # .Member inside With
                self.next()
                name = self.ident()
                return Member(None, name, name.lower(), line=t.line)
            if t.value == "!":
                self.next()
                return Bang(None, self.ident(), line=t.line)
            if t.value in ("-", "+"):
                return self.unary_expr()
        if k == "id":
            low = t.low
            if low == "new":
                self.next()
                return New(self.type_name(), line=t.line)
            if low == "typeof":
                self.next()
                e = self.postfix(stmt=False)
                self.expect_kw("is")
                return TypeOfIs(e, self.type_name(), line=t.line)
            if low == "addressof":
                self.next()
                return AddressOf(self.ident(), line=t.line)
            if low == "not":
                self.next()
                return UnOp("not", self.cmp_expr(), line=t.line)
            if low in ("true", "false"):
                self.next()
                return Lit(low == "true", line=t.line)
            self.next()
            return Ident(t.value, low, line=t.line)
        self.error(f"unexpected {t.value!r}" if t.kind != "nl" else "unexpected end of statement")

    def postfix(self, stmt: bool, stop_paren: bool = False):
        """A primary with .member, !name and (args) suffixes. At statement level, '(' after a space
        starts the first argument of a call without parentheses: MsgBox ("x"), 2."""
        e = self.primary()
        while True:
            t = self.tok
            if t.kind == "op" and t.value == "." and not t.space:
                self.next()
                name = self.ident()
                e = Member(e, name, name.lower(), line=t.line)
            elif t.kind == "op" and t.value == "!":
                self.next()
                e = Bang(e, self.ident(), line=t.line)
            elif t.kind == "op" and t.value == "(":
                if stop_paren and isinstance(e, (Ident, Member)):
                    return e
                if stmt and t.space and isinstance(e, (Ident, Member)):
                    return e
                self.next()
                args = self.arglist((")",))
                self.expect_op(")")
                e = Index(e, args, line=t.line)
            else:
                return e


def _calls_volatile(body) -> bool:
    """Whether a procedure calls Application.Volatile (without False)."""
    stack = list(body)
    while stack:
        n = stack.pop()
        if isinstance(n, CallStmt):
            e = n.expr
            args = []
            if isinstance(e, Index):
                args = e.args
                e = e.target
            if (isinstance(e, Member) and e.low == "volatile") or (isinstance(e, Ident) and e.low == "volatile"):
                if not args or not (isinstance(args[0].expr, Lit) and args[0].expr.value is False):
                    return True
        for attr in ("body", "else_body"):
            sub = getattr(n, attr, None) if attr in getattr(n, "__slots__", ()) else None
            if sub:
                stack.extend(sub)
        if isinstance(n, If):
            for _, b in n.branches:
                stack.extend(b)
        if isinstance(n, Select):
            for _, b in n.cases:
                stack.extend(b)
    return False


# ---------------------------------------------------------------------- conditional compilation

_CC_CONSTS = {"vba6": True, "vba7": True, "win16": False, "win32": True, "win64": True, "mac": False}


def preprocess(src: str) -> str:
    """Resolve #If/#ElseIf/#Else/#End If and #Const, blanking excluded lines (keeps line numbers)."""
    if "#" not in src:
        return src
    lines = src.split("\n")
    consts = dict(_CC_CONSTS)
    stack: list[list] = []  # [active, taken, parent_active]
    active = True
    out = []
    for line in lines:
        s = line.strip()
        low = s.lower()
        if low.startswith("#"):
            word = low[1:].split(None, 1)[0] if len(low) > 1 else ""
            rest = s[1 + len(word):].strip()
            if word == "if":
                cond = _cc_eval(rest.rsplit(" ", 1)[0] if rest.lower().endswith("then") else rest, consts)
                stack.append([active, bool(cond)])
                active = active and bool(cond)
                out.append("")
                continue
            if word == "elseif" and stack:
                parent, taken = stack[-1]
                cond = not taken and bool(_cc_eval(rest.rsplit(" ", 1)[0] if rest.lower().endswith("then")
                                                   else rest, consts))
                if cond:
                    stack[-1][1] = True
                active = parent and cond
                out.append("")
                continue
            if word == "else" and stack:
                parent, taken = stack[-1]
                active = parent and not taken
                stack[-1][1] = True
                out.append("")
                continue
            if word == "end" and stack:
                active = stack.pop()[0]
                out.append("")
                continue
            if word == "const":
                if active and "=" in rest:
                    name, _, val = rest.partition("=")
                    consts[name.strip().lower()] = _cc_eval(val, consts)
                out.append("")
                continue
        out.append(line if active else "")
    return "\n".join(out)


def _cc_eval(text: str, consts: dict):
    try:
        p = Parser(tokenize(text))
        node = p.expr()
    except VBASyntaxError:
        return False
    return _cc_node(node, consts)


def _cc_node(n, consts):
    if isinstance(n, Lit):
        return n.value
    if isinstance(n, Ident):
        return consts.get(n.low, False)
    if isinstance(n, UnOp):
        v = _cc_node(n.arg, consts)
        if n.op == "not":
            return not v
        if n.op == "-":
            return -v
        return v
    if isinstance(n, BinOp):
        a, b = _cc_node(n.left, consts), _cc_node(n.right, consts)
        ops = {"and": lambda: a and b, "or": lambda: a or b, "xor": lambda: bool(a) != bool(b),
               "=": lambda: a == b, "<>": lambda: a != b, "<": lambda: a < b, ">": lambda: a > b,
               "<=": lambda: a <= b, ">=": lambda: a >= b, "+": lambda: a + b, "-": lambda: a - b}
        f = ops.get(n.op)
        try:
            return f() if f else False
        except TypeError:
            return False
    return False


def parse_module(name: str, src: str, kind: str = "standard") -> Module:
    mod = Module(name, kind)
    mod.source = src
    try:
        toks = tokenize(preprocess(src))
    except VBASyntaxError as e:
        mod.errors.append(str(e))
        return mod
    Parser(toks).module(mod)
    return mod
