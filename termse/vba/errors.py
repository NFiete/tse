"""Errors raised while parsing and running VBA."""
from __future__ import annotations

# Standard VBA run-time error messages.
MESSAGES = {
    3: "Return without GoSub",
    5: "Invalid procedure call or argument",
    6: "Overflow",
    7: "Out of memory",
    9: "Subscript out of range",
    10: "This array is fixed or temporarily locked",
    11: "Division by zero",
    13: "Type mismatch",
    14: "Out of string space",
    17: "Can't perform requested operation",
    20: "Resume without error",
    28: "Out of stack space",
    35: "Sub or Function not defined",
    91: "Object variable or With block variable not set",
    92: "For loop not initialized",
    94: "Invalid use of Null",
    424: "Object required",
    429: "ActiveX component can't create object",
    438: "Object doesn't support this property or method",
    440: "Automation error",
    449: "Argument not optional",
    450: "Wrong number of arguments or invalid property assignment",
    457: "This key is already associated with an element of this collection",
    1004: "Application-defined or object-defined error",
    18: "User interrupt occurred",
}


class VBASyntaxError(Exception):
    def __init__(self, msg: str, line: int = 0):
        super().__init__(f"line {line}: {msg}" if line else msg)
        self.msg, self.line = msg, line


class VBARuntimeError(Exception):
    """A trappable VBA run-time error (what Err.Raise / On Error see)."""

    def __init__(self, number: int, description: str | None = None, source: str = ""):
        self.number = number
        self.description = description if description is not None else MESSAGES.get(
            number, "Application-defined or object-defined error")
        self.source = source
        self.where = None  # (module, procedure, line) where it was raised, filled in by the interpreter
        super().__init__(self.description)


class VBAUnsupported(VBARuntimeError):
    """Something tse's VBA doesn't implement (as opposed to a genuine VBA error). In a UDF it
    keeps the value Excel saved instead of showing an error."""

    def __init__(self, what: str):
        super().__init__(445, f"{what} isn't supported by tse")


class VBAEnd(Exception):
    """The End statement: stop all running VBA code."""


class VBACancelled(Exception):
    """The user stopped a running macro."""


def rt(number: int, description: str | None = None) -> VBARuntimeError:
    return VBARuntimeError(number, description)
