"""VBA in the UI: the Macros dialog (Alt+F8), the code viewer (Alt+F11), MsgBox/InputBox dialogs
and the bridge that lets a macro running in a worker thread ask the user things."""
from __future__ import annotations

import threading

from rich.markup import escape
from textual import events, on
from textual.app import ComposeResult
from textual.binding import Binding
from textual.containers import Horizontal, Vertical
from textual.screen import ModalScreen
from textual.widgets import Button, Label, OptionList, Static, TextArea
from textual.widgets.option_list import Option

from .dialogs import DIALOG_CSS, InputDialog

# MsgBox button sets: buttons & 7 -> [(result, label)]
_BUTTONS = {
    0: [(1, "OK")],
    1: [(1, "OK"), (2, "Cancel")],
    2: [(3, "&Abort"), (4, "&Retry"), (5, "&Ignore")],
    3: [(6, "&Yes"), (7, "&No"), (2, "Cancel")],
    4: [(6, "&Yes"), (7, "&No")],
    5: [(4, "&Retry"), (2, "Cancel")],
}
_ICONS = {16: "✖ ", 32: "? ", 48: "⚠ ", 64: "ℹ "}


class MsgBoxDialog(ModalScreen):
    DEFAULT_CSS = DIALOG_CSS + """
    MsgBoxDialog #dialog { max-width: 80; }
    MsgBoxDialog #prompt { height: auto; max-height: 20; }
    """
    BINDINGS = [Binding("escape", "cancel", show=False),
                Binding("left", "app.focus_previous", show=False),
                Binding("right", "app.focus_next", show=False)]

    def __init__(self, prompt: str, buttons: int, title: str):
        super().__init__()
        self._prompt = prompt.replace("\r\n", "\n").replace("\r", "\n")
        self._title = _ICONS.get(buttons & 0x70, "") + title
        self._choices = _BUTTONS.get(buttons & 7, _BUTTONS[0])
        default = (buttons >> 8) & 3
        self._default = self._choices[min(default, len(self._choices) - 1)][0]

    def compose(self) -> ComposeResult:
        with Vertical(id="dialog"):
            yield Label(escape(self._title), classes="title")
            yield Static(self._prompt, id="prompt", markup=False)
            with Horizontal(classes="buttons"):
                for value, label in self._choices:
                    yield Button(label.replace("&", ""), id=f"b{value}",
                                 variant="primary" if value == self._default else "default")

    def on_mount(self):
        self.query_one(f"#b{self._default}", Button).focus()

    def on_key(self, event: events.Key):
        if event.character:
            ch = event.character.lower()
            for value, label in self._choices:
                if "&" in label and label[label.index("&") + 1].lower() == ch:
                    event.stop()
                    self.dismiss(value)
                    return

    @on(Button.Pressed)
    def pressed(self, event: Button.Pressed):
        self.dismiss(int(event.button.id[1:]))

    def action_cancel(self):
        values = [v for v, _ in self._choices]
        if 2 in values:
            self.dismiss(2)
        elif values == [1]:
            self.dismiss(1)


class RunningScreen(ModalScreen):
    """Shown while a macro runs (the grid isn't redrawn until it finishes)."""

    DEFAULT_CSS = """
    RunningScreen { align: center bottom; background: transparent; }
    RunningScreen #run { width: auto; height: 3; border: round $accent; background: $surface; padding: 0 2;
                         margin-bottom: 2; }
    """
    BINDINGS = [Binding("escape,ctrl+c,ctrl+break", "stop", show=False)]

    def __init__(self, name: str, host):
        super().__init__()
        self._name, self._host = name, host

    def compose(self) -> ComposeResult:
        yield Static(f"Running macro {escape(self._name)}…   Esc stops it", id="run")

    def action_stop(self):
        self._host.cancelled = True
        self.query_one("#run", Static).update("Stopping…")


class MacroDialog(ModalScreen):
    """Excel's Macros dialog: pick a macro to run, or look at the code."""

    DEFAULT_CSS = DIALOG_CSS + """
    MacroDialog #dialog { width: 70; }
    MacroDialog OptionList { height: auto; max-height: 20; min-height: 3; }
    """
    BINDINGS = [Binding("escape", "cancel", show=False), Binding("v", "view", show=False)]

    def __init__(self, macros: list, notes: list[str]):
        super().__init__()
        self._macros = macros
        self._notes = notes

    def compose(self) -> ComposeResult:
        with Vertical(id="dialog"):
            yield Label("Macros", classes="title")
            if self._macros:
                yield OptionList(*[Option(escape(m.name), id=str(i)) for i, m in enumerate(self._macros)],
                                 id="list")
            else:
                yield Static("This workbook has no macros that can be run (public Subs without parameters).",
                             classes="msg")
            for n in self._notes:
                yield Static(n, classes="msg", markup=False)
            with Horizontal(classes="buttons"):
                yield Button("View code (v)", id="view")
                yield Button("Cancel", id="cancel")
                if self._macros:
                    yield Button("Run", variant="primary", id="run")

    def on_mount(self):
        if self._macros:
            ol = self.query_one("#list", OptionList)
            ol.highlighted = 0
            ol.focus()

    def _current(self):
        if not self._macros:
            return None
        ol = self.query_one("#list", OptionList)
        i = ol.highlighted
        return self._macros[i] if i is not None and 0 <= i < len(self._macros) else None

    @on(OptionList.OptionSelected)
    def selected(self, event):
        m = self._macros[int(event.option.id)]
        self.dismiss(("run", m.name))

    @on(Button.Pressed, "#run")
    def run(self):
        m = self._current()
        if m is not None:
            self.dismiss(("run", m.name))

    @on(Button.Pressed, "#view")
    def action_view(self):
        m = self._current()
        self.dismiss(("view", (m.module, m.proc.line) if m is not None else None))

    @on(Button.Pressed, "#cancel")
    def action_cancel(self):
        self.dismiss(None)


class CodeViewer(ModalScreen):
    """Read-only view of the workbook's VBA modules."""

    DEFAULT_CSS = """
    CodeViewer { align: center middle; background: $background 60%; }
    CodeViewer #box { width: 95%; height: 90%; border: round $accent; background: $surface; }
    CodeViewer #title { height: 1; padding: 0 1; text-style: bold; }
    CodeViewer #modules { width: 24; height: 1fr; }
    CodeViewer TextArea { width: 1fr; height: 1fr; }
    CodeViewer #help { height: 1; padding: 0 1; color: $text-muted; }
    """
    BINDINGS = [Binding("escape", "close", show=False), Binding("f6", "switch", show=False)]

    def __init__(self, project, module: str | None = None, line: int | None = None):
        super().__init__()
        self._project = project
        self._mods = [s for s in project.sources]
        self._start = module
        self._line = line

    def compose(self) -> ComposeResult:
        with Vertical(id="box"):
            yield Static("VBA code (read-only)", id="title")
            with Horizontal():
                yield OptionList(*[Option(f"{escape(m.name)}  [dim]{m.kind}[/]", id=str(i))
                                   for i, m in enumerate(self._mods)], id="modules")
                yield TextArea("", read_only=True, show_line_numbers=True, soft_wrap=False, id="code")
            yield Static("Tab/F6 switches between the module list and the code · Esc closes", id="help")

    def on_mount(self):
        ol = self.query_one("#modules", OptionList)
        idx = 0
        if self._start is not None:
            for i, m in enumerate(self._mods):
                if m.name.lower() == self._start.lower():
                    idx = i
        if self._mods:
            ol.highlighted = idx
            self._show(idx, self._line)
        ta = self.query_one("#code", TextArea)
        ta.focus()

    def _show(self, i: int, line: int | None = None):
        m = self._mods[i]
        ta = self.query_one("#code", TextArea)
        errors = [e for mod in self._project.modules if mod.name == m.name for e in mod.errors]
        text = m.code
        if errors:
            text = "".join(f"' tse couldn't read: {e}\n" for e in errors) + text
        ta.load_text(text)
        self.query_one("#title", Static).update(f"VBA code (read-only) — {escape(m.name)}")
        if line:
            row = max(0, line - 1 + len(errors))
            ta.move_cursor((row, 0), center=True)
            ta.select_line(row)

    @on(OptionList.OptionHighlighted, "#modules")
    def highlighted(self, event):
        self._show(int(event.option.id))

    def action_switch(self):
        self.focus_next()

    def action_close(self):
        self.dismiss(None)


class UIHost:
    """termse.vba.Host for a macro running in a worker thread: dialogs are shown by the UI thread
    and the macro waits for the answer."""

    def __init__(self, app):
        self.app = app
        self.cancelled = False
        self.debug: list[str] = []

    def _ask(self, screen) -> object:
        done = threading.Event()
        box = {}

        def show():
            def finished(v):
                box["v"] = v
                done.set()

            self.app.push_screen(screen, finished)

        self.app.call_from_thread(show)
        while not done.wait(0.1):
            if self.cancelled:
                self.app.call_from_thread(lambda: screen.dismiss(None) if screen.is_attached else None)
                break
        return box.get("v")

    def msgbox(self, prompt: str, buttons: int, title: str) -> int:
        v = self._ask(MsgBoxDialog(prompt, buttons, title))
        return 2 if v is None else v

    def inputbox(self, prompt: str, title: str, default: str) -> str | None:
        return self._ask(InputDialog(title, escape(prompt), default))

    def debug_print(self, text: str):
        self.debug.append(text)

    def status(self, text: str):
        self.app.call_from_thread(self.app.set_message, text)

    def save(self):
        err = {}

        def do():
            try:
                self.app.save_from_macro()
            except Exception as e:  # noqa: BLE001
                err["e"] = e

        self.app.call_from_thread(do)
        if "e" in err:
            from ..vba.errors import VBARuntimeError

            raise VBARuntimeError(1004, str(err["e"]))
