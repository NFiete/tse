"""The popup under the formula bar: completions for the name being typed, or the signature of
the function the cursor is in with the current argument highlighted."""
from __future__ import annotations

from rich.cells import cell_len
from rich.text import Text
from textual import events
from textual.widgets import Static

from ..formula.complete import Candidate
from ..formula.signatures import Sig

ROWS = 8  # completions shown at once
MAX_WIDTH = 76
_KIND_TAG = {"name": "name", "table": "table"}


def _crop(s: str, width: int) -> str:
    if cell_len(s) <= width:
        return s
    out = ""
    for ch in s:
        if cell_len(out + ch) > width - 1:
            break
        out += ch
    return out + "…"


def hint_text(sig: Sig, arg: int | None, width: int = MAX_WIDTH) -> Text:
    """`NAME(a, [b], ...)` with the parameter for argument `arg` in bold and underlined, cut down
    around it to fit `width` cells."""
    cur = sig.param_index(arg) if arg is not None else None
    parts = sig.parts()
    # parts include "..." at ellipsis_at; map parameter index -> part index
    pi = None
    if cur is not None:
        pi = cur + (1 if sig.repeat and cur >= sig.ellipsis_at else 0)
    t = Text()
    t.append(sig.name + "(")
    spans = []
    for k, p in enumerate(parts):
        if k:
            t.append(", ")
        s = len(t.plain)
        t.append(p, style="bold underline" if k == pi else "")
        spans.append((s, len(t.plain)))
    t.append(")")
    if t.cell_len <= width:
        return t
    # too wide: keep the highlighted parameter in view, with … at the cut ends
    lo, hi = spans[pi] if pi is not None else (0, 0)
    start = 0
    if hi > width - 1:
        start = max(0, min(lo - 4, len(t.plain) - (width - 1)))
    end = min(len(t.plain), start + width - (1 if start else 0) - 1)
    out = Text()
    if start:
        out.append("…")
    out.append_text(t[start:end])
    if end < len(t.plain):
        out.append("…")
    return out


class CompletionPopup(Static):
    DEFAULT_CSS = """
    CompletionPopup {
        overlay: screen; position: absolute; display: none;
        width: auto; height: auto; max-width: 76; padding: 0 1;
        background: $panel; color: $text;
    }
    """

    def __init__(self, **kw):
        super().__init__(**kw)
        self.mode: str | None = None  # "list" | "hint" | None (hidden)
        self.items: list[Candidate] = []
        self.index = 0
        self._top = 0

    @property
    def listing(self) -> bool:
        return self.mode == "list"

    def _place(self, x: int, y: int, width: int):
        sw = self.screen.size.width if self.screen is not None else 80
        x = max(0, min(x, sw - width))
        self.styles.offset = (x, y)
        self.display = True

    def hide(self):
        if self.mode is not None:
            self.mode = None
            self.display = False

    def show_list(self, items: list[Candidate], x: int, y: int):
        if self.mode != "list" or [c.name for c in items] != [c.name for c in self.items]:
            self.index = 0
            self._top = 0
        self.items = items
        self.mode = "list"
        self._render_list(x, y)

    def move(self, d: int):
        if self.mode != "list" or not self.items:
            return
        self.index = (self.index + d) % len(self.items)
        self._render_list(None, None)

    @property
    def selected(self) -> Candidate | None:
        return self.items[self.index] if self.mode == "list" and self.items else None

    def _render_list(self, x, y):
        n = len(self.items)
        if self.index < self._top:
            self._top = self.index
        elif self.index >= self._top + ROWS:
            self._top = self.index - ROWS + 1
        shown = self.items[self._top:self._top + ROWS]
        name_w = min(28, max(cell_len(c.name) for c in shown))
        inner = MAX_WIDTH - 2
        t = Text()
        for k, c in enumerate(shown):
            if k:
                t.append("\n")
            line = Text(no_wrap=True)
            line.append(_crop(c.name, name_w).ljust(name_w), style="bold")
            tag = _KIND_TAG.get(c.kind)
            rest = (f"{tag}  " if tag else "") + c.desc
            if rest:
                line.append("  ")
                line.append(_crop(rest, max(1, inner - name_w - 2)), style="dim" if self._top + k != self.index else "")
            if self._top + k == self.index:
                line.stylize("reverse")
            t.append_text(line)
        if n > ROWS:
            t.append("\n")
            t.append(f"{self.index + 1}/{n}  ↑↓ Tab", style="dim")
        self.update(t)
        if x is not None:
            width = min(MAX_WIDTH, max(cell_len(line) for line in t.plain.split("\n")) + 2)
            self._place(x, y, width)

    def show_hint(self, sig: Sig, arg: int | None, x: int, y: int):
        self.mode = "hint"
        self.items = []
        sw = self.screen.size.width if self.screen is not None else 80
        t = hint_text(sig, arg, min(MAX_WIDTH, sw) - 2)
        self.update(t)
        self._place(x, y, t.cell_len + 2)

    def on_click(self, event: events.Click) -> None:
        event.stop()
        if self.mode == "list":
            k = self._top + event.y
            if 0 <= event.y < ROWS and k < len(self.items):
                self.index = k
                self.app.accept_completion()
