"""The trace list: a vim-quickfix-style pane below the grid listing traced precedents/dependents."""
from __future__ import annotations

from rich.text import Text
from textual import on
from textual.app import ComposeResult
from textual.binding import Binding
from textual.containers import Vertical
from textual.widgets import OptionList, Static
from textual.widgets.option_list import Option

from ..format.style import contrast


class TraceList(OptionList):
    BINDINGS = [
        Binding("j", "cursor_down", show=False),
        Binding("k", "cursor_up", show=False),
        Binding("g", "first", show=False),
        Binding("G", "last", show=False),
        Binding("q,escape", "close", show=False),
    ]

    def action_close(self):
        self.app.qf_close()


class QuickfixPane(Vertical):
    DEFAULT_CSS = """
    QuickfixPane { height: auto; max-height: 11; display: none; }
    QuickfixPane.shown { display: block; }
    QuickfixPane #qf-title { height: 1; padding: 0 1; background: $panel; color: $text-muted; }
    QuickfixPane TraceList { height: auto; max-height: 10; border: none; padding: 0; }
    QuickfixPane TraceList:focus { border: none; }
    """

    def __init__(self, **kw):
        super().__init__(**kw)
        self._trace = None
        self._shown_entries = 0  # how many of the trace's entries the list holds

    def compose(self) -> ComposeResult:
        yield Static("", id="qf-title")
        yield TraceList(id="qf-list")

    @property
    def shown(self) -> bool:
        return self.has_class("shown")

    @property
    def options(self) -> TraceList:
        return self.query_one("#qf-list", TraceList)

    def show(self, on: bool):
        self.set_class(on, "shown")

    def set_trace(self, trace, index: int | None):
        """Fill the list from trace (None empties it) and highlight entry index."""
        lst = self.options
        if trace is not self._trace or len(trace.entries if trace else ()) < self._shown_entries:
            lst.clear_options()
            self._shown_entries = 0
        self._trace = trace
        if trace is not None and len(trace.entries) > self._shown_entries:
            new = trace.entries[self._shown_entries:]
            lst.add_options([Option(self._row(e)) for e in new])
            self._shown_entries = len(trace.entries)
        self.query_one("#qf-title", Static).update(self._title(trace))
        self.select(index)

    def select(self, index: int | None):
        lst = self.options
        if index is None and lst.option_count and lst.highlighted is None:
            index = 0
        if index is not None and 0 <= index < lst.option_count:
            lst.highlighted = index
            lst.scroll_to_highlight()

    def _title(self, trace) -> Text:
        if trace is None:
            return Text("No trace  (Alt+P / gd: trace precedents, Alt+D / gr: dependents)")
        what = "Precedents" if trace.kind == "precedents" else "Dependents"
        n, lv = len(trace.entries), len(trace.levels)
        t = Text(f"{what} of {trace.rect.a1()} on {trace.sheet.name}: "
                 f"{n:,} entr{'y' if n == 1 else 'ies'}, {lv} level{'' if lv == 1 else 's'}")
        if trace.notes:
            t.append("  — " + "; ".join(trace.notes), style="italic")
        t.append("    Enter: go to  q: close", style="dim")
        return t

    def _row(self, e) -> Text:
        app = self.app
        colors = app.grid.palette.ref_colors
        color = colors[(e.level - 1) % len(colors)]
        t = Text()
        fg = "000000" if contrast("000000", color) >= contrast("FFFFFF", color) else "FFFFFF"
        t.append(f" L{e.level} ", style=f"bold #{fg} on #{color}")
        t.append(" ")
        deleted = e.sheet not in app.book.sheets
        label = e.label(None if deleted else self._trace.sheet)
        t.append(label.ljust(16), style="bold")
        t.append("  ")
        rect = e.rect
        if deleted:
            t.append("(sheet deleted)", style="dim italic")
        elif rect.rows == 1 and rect.cols == 1:
            text = app._cell_search_text(e.sheet, rect.r1, rect.c1, formulas=True).replace("\n", " ")
            t.append(text[:200] if text else "(empty)", style="" if text else "dim")
        else:
            size = f"{rect.rows:,} cells" if rect.cols == 1 else (
                f"{rect.cols:,} cells" if rect.rows == 1 else f"{rect.rows:,} × {rect.cols:,} cells")
            t.append(size, style="dim")
        return t

    @on(OptionList.OptionSelected, "#qf-list")
    def _picked(self, event: OptionList.OptionSelected):
        event.stop()
        self.app.qf_jump(event.option_index, focus_grid=True)
