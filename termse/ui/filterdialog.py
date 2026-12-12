"""The AutoFilter dropdown and its sub-dialogs.

The dialogs don't touch the workbook: each dismisses with a "spec" tuple that `TermSEApp`
turns into openpyxl filter criteria (`model/autofilter.py`):

    ("clear",)                                  remove the column's criteria
    ("checklist", texts, blank, days)           ticked values (lower case), blanks, (y, m, d) dates
    ("custom", [(condition, text)], both)       one or two conditions (names from CONDITIONS)
    ("top10", n, top, percent)
    ("dynamic", kind)                           aboveAverage, thisMonth, Q1, M3, ...
    ("colour", "RRGGBB" | None, fill)           a fill (fill=True) or font colour
"""
from __future__ import annotations

from rich.text import Text
from textual import events, on
from textual.app import ComposeResult
from textual.binding import Binding
from textual.containers import Horizontal, Vertical
from textual.screen import ModalScreen
from textual.widgets import Button, Checkbox, Input, Label, OptionList, RadioButton, RadioSet, Select, Static, Tree
from textual.widgets.option_list import Option

from ..model.autofilter import DYNAMIC_DATES, MONTHS, QUARTERS, ColumnInfo
from .dialogs import DIALOG_CSS

MAX_ITEMS = 10_000  # Excel's list stops at 10,000 items too

ANCHORED_CSS = """
AnchoredDialog { align: left top; background: transparent; }
AnchoredDialog #dialog {
    width: 46; height: auto; border: round $accent; background: $surface; padding: 0 1;
}
#dialog Label.title { text-style: bold; }
#dialog OptionList { height: auto; max-height: 20; border: none; padding: 0; }
AnchoredDialog #dialog Input {
    width: 100%; height: 1 !important; border: none !important; padding: 0 1; margin: 1 0 0 0;
}
AnchoredDialog #dialog Tree { height: auto; max-height: 14; min-height: 3; margin-top: 1; }
#dialog .msg { color: $text-muted; height: auto; }
#dialog .error { color: $error; height: auto; }
#dialog .empty { display: none; }
AnchoredDialog #dialog Horizontal.buttons { height: 1; align: right middle; margin-top: 1; }
AnchoredDialog #dialog Horizontal.buttons Button { margin-left: 1; min-width: 10; height: 1; border: none; }
#dialog #add { display: none; }
#dialog #add.shown { display: block; }
"""


class AnchoredDialog(ModalScreen):
    """A dialog placed just below a point on the screen (the filter button), kept on screen."""

    DEFAULT_CSS = ANCHORED_CSS

    def __init__(self, anchor: tuple[int, int] | None):
        super().__init__()
        self._anchor = anchor

    def on_mount(self):
        box = self.query_one("#dialog")
        w, h = self.app.size
        ax, ay = self._anchor or (max(0, (w - 46) // 2), 2)
        x = max(0, min(ax, w - 47))
        y = max(0, min(ay, h - 12))
        box.styles.offset = (x, y)
        box.styles.max_height = max(8, h - y)


class MenuDialog(AnchoredDialog):
    """A list of choices; dismisses with the chosen key (or None)."""

    BINDINGS = [Binding("escape", "cancel", show=False)]

    def __init__(self, title: str, items: list[tuple[str, str | Text]], anchor=None):
        super().__init__(anchor)
        self._title, self._items = title, items

    def compose(self) -> ComposeResult:
        with Vertical(id="dialog"):
            yield Label(self._title, classes="title")
            yield OptionList(*[Option(label, id=key) if key else None for key, label in self._items], id="menu")

    def on_mount(self):
        super().on_mount()
        self.query_one("#menu").focus()

    @on(OptionList.OptionSelected, "#menu")
    def chosen(self, event: OptionList.OptionSelected):
        self.dismiss(event.option.id)

    def action_cancel(self):
        self.dismiss(None)


# --------------------------------------------------------------------------- the check list


def _mark(state: str) -> str:
    return {"all": "[x]", "none": "[ ]", "some": "[-]"}[state]


class CheckTree(Tree):
    """A tree of items with tick boxes: Space (or a click) ticks, Enter means OK."""

    BINDINGS = [
        Binding("space", "toggle_check", "Tick", show=False),
        Binding("enter", "screen.ok", "OK", show=False),
        Binding("right,l", "expand", show=False),
        Binding("left,h", "collapse", show=False),
        Binding("j", "cursor_down", show=False),
        Binding("k", "cursor_up", show=False),
    ]

    def action_toggle_check(self):
        node = self.cursor_node
        if node is not None:
            self.screen.toggle(node)

    def action_expand(self):
        node = self.cursor_node
        if node is not None and node.allow_expand:
            node.expand()

    def action_collapse(self):
        node = self.cursor_node
        if node is None:
            return
        if node.allow_expand and node.is_expanded:
            node.collapse()
        elif node.parent is not None and node.parent is not self.root:
            self.select_node(node.parent)
            self.move_cursor(node.parent)


def _day_key(y, m, d) -> tuple:
    return ("d", y, m, d)


class FilterDialog(AnchoredDialog):
    """Excel's filter dropdown for one column."""

    BINDINGS = [Binding("escape", "cancel", show=False), Binding("slash", "search", show=False)]

    def __init__(self, header: str, info: ColumnInfo, active: str, editable: bool, anchor=None):
        super().__init__(anchor)
        self._header, self.info, self._active, self._editable = header, info, active, editable
        self.base: dict[tuple, bool] = {}
        for it in info.items[:MAX_ITEMS]:
            self.base[("v", it.text.lower())] = it.checked
        for (y, m, d), ok in info.days.items():
            self.base[_day_key(y, m, d)] = ok
        if info.blanks is not None:
            self.base[("b",)] = info.blanks.checked
        self.view = self.base
        self.query_text = ""
        self.changed = False
        self._tree_nodes: list = []
        self._labels: dict = {}

    # --- layout

    def compose(self) -> ComposeResult:
        kind = {"number": "Number", "date": "Date", "text": "Text"}[self.info.kind]
        items = [("clear", f'Clear Filter From "{self._header}"' if self._active else "Clear Filter"),
                 ("cond", f"{kind} Filters ▸")]
        if len(self.info.fills) > 1 or len(self.info.fonts) > 1:
            items.append(("colour", "Filter by Colour ▸"))
        with Vertical(id="dialog"):
            yield Label(f"Filter: {self._header}", classes="title")
            menu = OptionList(*[Option(label, id=key, disabled=key == "clear" and not self._active)
                                for key, label in items], id="menu")
            yield menu
            yield Input(placeholder="Search", id="search")
            yield Checkbox("Add current selection to filter", id="add")
            tree = CheckTree("items", id="list")
            tree.show_root = False
            tree.auto_expand = False
            yield tree
            msg = f"Now: {self._active}" if self._active else ""
            if not self._editable:
                msg = (msg + "\n" if msg else "") + "This column has an icon filter (kept, not editable here)."
            yield Static(msg, classes="msg" if msg else "msg empty", id="msg")
            yield Static("", classes="error empty", id="error")
            with Horizontal(classes="buttons"):
                yield Button("Cancel", id="cancel")
                yield Button("OK", variant="primary", id="ok")

    def on_mount(self):
        super().on_mount()
        self._build()
        self.query_one("#list").focus()

    def _visible_keys(self) -> list[tuple]:
        q = self.query_text.lower()
        keys = []
        for it in self.info.items[:MAX_ITEMS]:
            if not q or q in it.text.lower():
                keys.append(("v", it.text.lower()))
        for (y, m, d) in self.info.days:
            if not q or q in f"{y}-{m:02}-{d:02} {MONTHS[f'M{m}'].lower()}":
                keys.append(_day_key(y, m, d))
        if self.info.blanks is not None and (not q or q in "(blanks)"):
            keys.append(("b",))
        return keys

    def _build(self):
        tree = self.query_one("#list", CheckTree)
        tree.clear()
        self._tree_nodes = []
        keys = self._visible_keys()
        root = tree.root
        title = "(Select All Search Results)" if self.query_text else "(Select All)"
        self._add(root, title, keys, leaf=True)
        texts = {it.text.lower(): it.text for it in self.info.items}
        years: dict = {}
        for k in keys:
            if k[0] == "d":
                years.setdefault(k[1], {}).setdefault(k[2], []).append(k)
        for k in keys:
            if k[0] == "v":
                self._add(root, texts[k[1]] or " ", [k], leaf=True)
        for y, months in years.items():
            ynode = self._add(root, str(y), [k for ks in months.values() for k in ks], leaf=False)
            for m, ks in months.items():
                mnode = self._add(ynode, MONTHS[f"M{m}"], ks, leaf=False)
                for k in ks:
                    self._add(mnode, f"{k[3]:02}", [k], leaf=True)
            if self.query_text:
                ynode.expand_all()
        if ("b",) in keys:
            self._add(root, "(Blanks)", [("b",)], leaf=True)
        tree.move_cursor(root.children[0] if root.children else None)

    def _add(self, parent, text: str, keys: list, leaf: bool):
        label = self._label(text, keys)
        node = parent.add_leaf(label, data=(text, keys)) if leaf else parent.add(label, data=(text, keys))
        self._tree_nodes.append(node)
        return node

    def _state(self, keys) -> str:
        n = sum(1 for k in keys if self.view.get(k))
        return "all" if keys and n == len(keys) else ("none" if n == 0 else "some")

    def _label(self, text: str, keys) -> Text:
        return Text(f"{_mark(self._state(keys))} {text}")

    def _relabel(self):
        for node in self._tree_nodes:
            text, keys = node.data
            node.set_label(self._label(text, keys))

    def toggle(self, node):
        if node.data is None:
            return
        _, keys = node.data
        on_ = self._state(keys) != "all"
        for k in keys:
            self.view[k] = on_
        self.changed = True
        self._relabel()

    @on(Tree.NodeSelected, "#list")
    def clicked(self, event: Tree.NodeSelected):
        self.toggle(event.node)

    # --- search

    def action_search(self):
        self.query_one("#search").focus()

    @on(Input.Changed, "#search")
    def searched(self, event: Input.Changed):
        self.query_text = event.value.strip()
        if self.query_text:
            self.view = {k: True for k in self._visible_keys()}
            self.changed = True
        else:
            self.view = self.base
        self.query_one("#add").set_class(bool(self.query_text), "shown")
        self._build()

    @on(Input.Submitted, "#search")
    def search_done(self):
        self.action_ok()

    def on_key(self, event: events.Key):
        focused = self.focused
        if isinstance(focused, Input) and event.key == "down":
            event.stop()
            self.query_one("#list").focus()
        elif isinstance(focused, CheckTree) and event.character and event.character.isprintable() \
                and event.character not in " /jkhl" and event.is_printable:
            # typing in the list searches, as in Excel
            event.stop()
            inp = self.query_one("#search", Input)
            inp.focus()
            inp.insert_text_at_cursor(event.character)

    # --- results

    def action_ok(self):
        if not self.changed:
            self.dismiss(None)
            return
        if self.query_text:
            sel = {k for k in self._visible_keys() if self.view.get(k)}
            if self.query_one("#add", Checkbox).value:
                sel |= {k for k, v in self.base.items() if v}
        else:
            sel = {k for k, v in self.base.items() if v}
        if not sel:
            err = self.query_one("#error", Static)
            err.update("Tick at least one item")
            err.remove_class("empty")
            return
        texts = {k[1] for k in sel if k[0] == "v"}
        days = {k[1:] for k in sel if k[0] == "d"}
        self.dismiss(("checklist", texts, ("b",) in sel, days))

    @on(Button.Pressed, "#ok")
    def ok_pressed(self):
        self.action_ok()

    @on(Button.Pressed, "#cancel")
    def action_cancel(self):
        self.dismiss(None)

    @on(OptionList.OptionSelected, "#menu")
    def menu(self, event: OptionList.OptionSelected):
        key = event.option.id
        if key == "clear":
            self.dismiss(("clear",))
        elif key == "cond":
            self.app.push_screen(MenuDialog(f"{self.info.kind.title()} Filters", condition_menu(self.info.kind),
                                            self._anchor), self._condition_chosen)
        elif key == "colour":
            self.app.push_screen(MenuDialog("Filter by Colour", colour_menu(self.info), self._anchor),
                                 self._colour_chosen)

    def _colour_chosen(self, key):
        if key:
            what, _, color = key.partition(":")
            self.dismiss(("colour", color or None, what == "fill"))

    def _condition_chosen(self, key):
        if not key:
            return
        if key == "top10":
            self.app.push_screen(Top10Dialog(), self._sub_done)
        elif key == "periods":
            items = [(k, v) for k, v in {**QUARTERS, **MONTHS}.items()]
            self.app.push_screen(MenuDialog("All Dates in the Period", items, self._anchor),
                                 lambda k: self.dismiss(("dynamic", k)) if k else None)
        elif key in DYNAMIC_DATES or key in ("aboveAverage", "belowAverage"):
            self.dismiss(("dynamic", key))
        else:
            first, second, both = PRESETS.get(key, (key, "", True))
            if key == "custom":
                first = "equals" if self.info.kind != "date" else "is after or equal to"
            date = self.info.kind == "date"
            self.app.push_screen(ConditionDialog(self._header, first, second, both, date), self._sub_done)

    def _sub_done(self, spec):
        if spec is not None:
            self.dismiss(spec)


# condition-menu key -> (first condition, second condition, and)
PRESETS = {
    "between": ("is greater than or equal to", "is less than or equal to", True),
    "datebetween": ("is after or equal to", "is before or equal to", True),
}


def condition_menu(kind: str) -> list[tuple[str, str]]:
    if kind == "number":
        return [("equals", "Equals…"), ("does not equal", "Does Not Equal…"),
                ("is greater than", "Greater Than…"), ("is greater than or equal to", "Greater Than Or Equal To…"),
                ("is less than", "Less Than…"), ("is less than or equal to", "Less Than Or Equal To…"),
                ("between", "Between…"), ("top10", "Top 10…"), ("aboveAverage", "Above Average"),
                ("belowAverage", "Below Average"), ("custom", "Custom Filter…")]
    if kind == "date":
        out = [("equals", "Equals…"), ("is before", "Before…"), ("is after", "After…"),
               ("datebetween", "Between…")]
        out += [(k, v) for k, v in DYNAMIC_DATES.items()]
        out += [("periods", "All Dates in the Period ▸"), ("custom", "Custom Filter…")]
        return out
    return [("equals", "Equals…"), ("does not equal", "Does Not Equal…"), ("begins with", "Begins With…"),
            ("ends with", "Ends With…"), ("contains", "Contains…"), ("does not contain", "Does Not Contain…"),
            ("custom", "Custom Filter…")]


def _swatch(color: str | None, label: str, font: bool = False) -> Text:
    t = Text()
    if color is None:
        t.append("    ", style="on default")
    elif font:
        t.append("Abc ", style=f"bold #{color}")
    else:
        t.append("    ", style=f"on #{color}")
    t.append(" " + label)
    return t


def colour_menu(info: ColumnInfo) -> list[tuple[str, Text]]:
    out = []
    if len(info.fills) > 1:
        for c in info.fills:
            out.append((f"fill:{c or ''}", _swatch(c, "No Fill" if c is None else f"Fill #{c}")))
    if len(info.fonts) > 1:
        for c in info.fonts:
            out.append((f"font:{c}", _swatch(c, f"Font #{c}", font=True)))
    return out


# --------------------------------------------------------------------------- custom conditions

TEXT_OPS = ["equals", "does not equal", "is greater than", "is greater than or equal to", "is less than",
            "is less than or equal to", "begins with", "does not begin with", "ends with", "does not end with",
            "contains", "does not contain"]
DATE_OPS = ["equals", "does not equal", "is after", "is after or equal to", "is before", "is before or equal to"]


class ConditionDialog(ModalScreen):
    """Excel's Custom AutoFilter: two conditions joined by And or Or."""

    DEFAULT_CSS = DIALOG_CSS + """
    ConditionDialog Select { width: 32; }
    ConditionDialog Input { width: 30; }
    ConditionDialog Horizontal.row { height: auto; }
    ConditionDialog RadioSet { layout: horizontal; height: auto; border: none; }
    """
    BINDINGS = [Binding("escape", "cancel", show=False)]

    def __init__(self, header: str, first: str, second: str = "", both: bool = True, date: bool = False,
                 values: tuple[str, str] = ("", "")):
        super().__init__()
        self._header = header
        self._ops = DATE_OPS if date else TEXT_OPS
        self._first = first if first in self._ops else self._ops[0]
        self._second = second if second in self._ops else None
        self._both = both
        self._values = values
        self._date = date

    def compose(self) -> ComposeResult:
        opts = [(o, o) for o in self._ops]
        with Vertical(id="dialog"):
            yield Label(f"Custom AutoFilter: show rows where {self._header}", classes="title")
            with Horizontal(classes="row"):
                yield Select(opts, value=self._first, allow_blank=False, id="op1")
                yield Input(self._values[0], id="v1")
            with RadioSet(id="join"):
                yield RadioButton("And", value=self._both, id="and")
                yield RadioButton("Or", value=not self._both, id="or")
            with Horizontal(classes="row"):
                yield Select(opts, value=self._second or Select.NULL, id="op2")
                yield Input(self._values[1], id="v2")
            help_ = "? stands for any one character, * for any run of characters"
            if self._date:
                help_ = "Type dates as you would in a cell (2026-12-31, 31/12/2026)"
            yield Static(help_, classes="msg")
            yield Static("", classes="error", id="error")
            with Horizontal(classes="buttons"):
                yield Button("Cancel", id="cancel")
                yield Button("OK", variant="primary", id="ok")

    def on_mount(self):
        self.query_one("#v1").focus()

    @on(Input.Submitted)
    @on(Button.Pressed, "#ok")
    def submit(self):
        conds = []
        for i in ("1", "2"):
            op = self.query_one(f"#op{i}", Select).value
            text = self.query_one(f"#v{i}", Input).value
            if op is Select.NULL or op is None or (i == "2" and not text.strip()):
                continue
            conds.append((op, text))
        if not conds:
            self.query_one("#error", Static).update("Choose a condition")
            return
        both = self.query_one("#and", RadioButton).value
        self.dismiss(("custom", conds, both))

    @on(Button.Pressed, "#cancel")
    def action_cancel(self):
        self.dismiss(None)


class Top10Dialog(ModalScreen):
    DEFAULT_CSS = DIALOG_CSS + """
    Top10Dialog Select { width: 16; }
    Top10Dialog Input { width: 10; }
    Top10Dialog Horizontal.row { height: auto; }
    """
    BINDINGS = [Binding("escape", "cancel", show=False)]

    def compose(self) -> ComposeResult:
        with Vertical(id="dialog"):
            yield Label("Top 10 AutoFilter", classes="title")
            with Horizontal(classes="row"):
                yield Select([("Top", "top"), ("Bottom", "bottom")], value="top", allow_blank=False, id="dir")
                yield Input("10", id="n")
                yield Select([("Items", "items"), ("Percent", "percent")], value="items", allow_blank=False,
                             id="unit")
            yield Static("", classes="error", id="error")
            with Horizontal(classes="buttons"):
                yield Button("Cancel", id="cancel")
                yield Button("OK", variant="primary", id="ok")

    def on_mount(self):
        self.query_one("#n").focus()

    @on(Input.Submitted)
    @on(Button.Pressed, "#ok")
    def submit(self):
        try:
            n = float(self.query_one("#n", Input).value)
        except ValueError:
            n = 0
        percent = self.query_one("#unit", Select).value == "percent"
        if not (1 <= n <= (100 if percent else 500)):
            self.query_one("#error", Static).update("Enter 1-500 items or 1-100 percent")
            return
        self.dismiss(("top10", n, self.query_one("#dir", Select).value == "top", percent))

    @on(Button.Pressed, "#cancel")
    def action_cancel(self):
        self.dismiss(None)
