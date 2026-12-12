"""The tse Textual application."""
from __future__ import annotations

import inspect
import os
import re
from dataclasses import dataclass
from functools import partial

from rich.cells import cell_len
from textual import events, on, work
from textual.app import App, ComposeResult, SuspendNotSupported, SystemCommand
from textual.binding import Binding
from textual.containers import Horizontal
from textual.command import CommandPalette
from textual.widgets import DataTable, Footer, Input, ListView, OptionList, Static

from ..format.numfmt import format_value
from ..formula import complete
from ..formula.errors import ExcelError
from ..formula.parser import REFT, SREFT, FormulaSyntaxError, Unsupported, tokenize
from ..formula.registry import wildcard_regex
from .. import settings
from ..io import xlsx
from ..model import audit, autofilter, names, outline, shapes, structure, tables
from ..model.refs import MAX_COL, MAX_ROW, Rect, addr, col_letter, quote_sheet
from .dialogs import (
    ChoiceDialog, FindDialog, HelpScreen, InputDialog, NameEditDialog, NameManagerDialog, TableDialog,
    TextBoxesDialog,
)
from . import keymap, pipe
from .completion import CompletionPopup
from .filterdialog import FilterDialog
from .quickfix import QuickfixPane
from .grid import Grid
from .theme import DARK, LIGHT
from .vi import ViKeys
from .widgets import FormulaHighlighter, FormulaInput, NameBox, SheetTabs, StatusBar, cycle_absolute

_ARROWS = {"up": (-1, 0), "down": (1, 0), "left": (0, -1), "right": (0, 1)}
_POINTABLE_BEFORE = set("=(,+-*/^&<>:;")

NUMBER_FORMATS = [
    ("General", "General"),
    ("Number (1,234.56)", "#,##0.00"),
    ("Integer (1,235)", "#,##0"),
    ("Currency ($1,234.56)", '"$"#,##0.00'),
    ("Accounting", '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'),
    ("Percent (12%)", "0%"),
    ("Percent (12.34%)", "0.00%"),
    ("Scientific (1.23E+04)", "0.00E+00"),
    ("Fraction (1 3/4)", "# ?/?"),
    ("Short date (11/21/2026)", "m/d/yyyy"),
    ("ISO date (2026-11-21)", "yyyy-mm-dd"),
    ("Long date (Saturday, November 21, 2026)", "dddd, mmmm d, yyyy"),
    ("Time (1:30:00 PM)", "h:mm:ss AM/PM"),
    ("Date and time", "m/d/yyyy h:mm"),
    ("Text (@)", "@"),
]

# Alt+F cycles the selection through these; "format_cycle" in settings.json replaces the list.
FORMAT_CYCLE = ["#,##0", "#,##0,", "#,##0,,"]  # dollars, thousands, millions

COLORS = {
    "none": None, "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "00B050",
    "blue": "0070C0", "yellow": "FFFF00", "orange": "FFC000", "purple": "7030A0", "gray": "808080",
    "light gray": "D9D9D9", "light blue": "DDEBF7", "light green": "E2EFDA", "light yellow": "FFF2CC",
    "light red": "FCE4D6", "dark blue": "1F4E78", "dark green": "375623",
}


@dataclass
class EditState:
    sheet: object
    r: int
    c: int
    mode: str  # 'enter' | 'edit' | 'point'
    original: str
    discard_on_escape: bool = False  # vi keys: Esc confirms unless that already failed


class TermSEApp(App):
    TITLE = "tse"
    CSS = """
    Screen { layout: vertical; }
    #bar { height: 1; width: 1fr; }
    NameBox { width: 16; height: 1; border: none; padding: 0 1; background: $panel; color: $text;
              text-style: bold; }
    NameBox:focus { border: none; background: $boost; }
    #fx { width: 4; height: 1; color: $text-muted; padding: 0 1; }
    FormulaInput { height: 1; border: none; padding: 0 1; width: 1fr; background: $surface; }
    FormulaInput:focus { border: none; background: $boost; }
    Footer { height: 1; }
    """
    ENABLE_COMMAND_PALETTE = True

    BINDINGS = [
        Binding("f1", "help", "Help"),
        Binding("ctrl+s", "save", "Save"),
        Binding("f12", "save_as", "Save as", show=False),
        Binding("ctrl+o", "open", "Open"),
        Binding("ctrl+n", "new", "New", show=False),
        Binding("ctrl+z", "undo", "Undo"),
        Binding("ctrl+y", "redo", "Redo", show=False),
        Binding("alt+z", "undo_tree", "Undo history", show=False),
        Binding("ctrl+c", "copy", "Copy", show=False),
        Binding("ctrl+x", "cut", "Cut", show=False),
        Binding("ctrl+v", "paste", "Paste", show=False),
        Binding("ctrl+b,alt+b", "font('bold')", "Bold", show=False),
        Binding("ctrl+i,alt+i", "font('italic')", "Italic", show=False),
        Binding("ctrl+u,alt+u", "font('underline')", "Underline", show=False),
        Binding("ctrl+d", "fill('down')", "Fill down", show=False),
        Binding("ctrl+r", "fill('right')", "Fill right", show=False),
        Binding("ctrl+f", "find", "Find"),
        Binding("slash", "vi_search", "Find", key_display="/"),
        Binding("colon", "vi_command", "Command", key_display=":"),
        Binding("ctrl+h", "replace", "Replace", show=False),
        Binding("ctrl+g", "goto", "Go to"),
        Binding("ctrl+pageup", "sheet(-1)", show=False),
        Binding("ctrl+pagedown", "sheet(1)", show=False),
        Binding("f9", "recalc", show=False),
        Binding("ctrl+f3", "name_manager", "Names", show=False),
        Binding("alt+f10", "text_boxes", "Text boxes", show=False),
        Binding("ctrl+t", "table", "Table", show=False),
        Binding("alt+p", "trace('precedents')", "Precedents", show=False),
        Binding("alt+d", "trace('dependents')", "Dependents", show=False),
        Binding("alt+shift+p", "trace('precedents', True)", show=False),
        Binding("alt+shift+d", "trace('dependents', True)", show=False),
        Binding("f8", "qf_step(1)", show=False),
        Binding("shift+f8", "qf_step(-1)", show=False),
        Binding("alt+q", "qf_toggle", show=False),
        Binding("alt+equals_sign,alt+plus,ctrl+plus,ctrl+equals_sign", "insert", "Insert", show=False),
        Binding("alt+minus,ctrl+minus", "delete", "Delete", show=False),
        Binding("alt+left", "col_width(-1)", show=False),
        Binding("alt+right", "col_width(1)", show=False),
        Binding("alt+shift+right", "group", show=False),
        Binding("alt+shift+left", "ungroup", show=False),
        Binding("alt+shift+up", "outline(True)", show=False),
        Binding("alt+shift+down", "outline(False)", show=False),
        Binding("alt+f", "cycle_format(1)", show=False),
        Binding("alt+down", "filter_menu", show=False),
        Binding("ctrl+shift+l,alt+l", "toggle_filter", show=False),
        Binding("ctrl+alt+l", "reapply_filter", show=False),
        Binding("alt+shift+f", "cycle_format(-1)", show=False),
        Binding("escape", "escape", show=False),
        Binding("ctrl+q", "quit_app", "Quit", priority=True),
        # Emacs/vi-style movement in the command palette and list menus; check_action turns these
        # off elsewhere so the keys keep their usual meaning (ctrl+p still opens the palette).
        Binding("ctrl+j,ctrl+n", "menu_move(1)", show=False, priority=True),
        Binding("ctrl+k,ctrl+p", "menu_move(-1)", show=False, priority=True),
    ]

    def __init__(self, path: str | None = None, sheet: str | None = None, vi: bool | None = None):
        """vi: use vi-style keys; None means the saved preference."""
        super().__init__()
        prefs = settings.load()
        if vi is None:
            vi = prefs.get("keys") == "vi"
        self.keymap = keymap.Keymap.from_settings(prefs)
        self.vi: ViKeys | None = ViKeys(self) if vi else None
        self.path_arg = path
        self.sheet_arg = sheet
        self.book = None
        self.editing: EditState | None = None
        self.point: dict | None = None
        self.clip: dict | None = None
        self.clip_cut = False
        self.clip_text: str | None = None
        self.message = ""
        self.ack_warnings: set = set()
        self._find_state = None
        self.tracing: audit.Trace | None = None  # traced precedents/dependents (the trace list)
        self.qf_index = -1  # trace entry last jumped to
        self._completion_dismissed = -1  # start of the word whose completion list Esc closed

    # ------------------------------------------------------------------ layout

    def compose(self) -> ComposeResult:
        with Horizontal(id="bar"):
            yield NameBox(value="A1", id="namebox", select_on_focus=True)
            yield Static("fx", id="fx")
            yield FormulaInput(id="formula", highlighter=FormulaHighlighter(self), select_on_focus=False)
        yield Grid(id="grid")
        yield QuickfixPane(id="quickfix")
        yield SheetTabs(id="tabs")
        yield StatusBar(id="status")
        yield Footer(compact=True, show_command_palette=True)
        yield CompletionPopup(id="completion")

    @property
    def grid(self) -> Grid:
        return self.query_one("#grid", Grid)

    @property
    def formula(self) -> FormulaInput:
        return self.query_one("#formula", FormulaInput)

    @property
    def popup(self) -> CompletionPopup:
        return self.query_one("#completion", CompletionPopup)

    def on_mount(self):
        self.theme = "textual-dark"
        self.watch(self.formula, "cursor_position", lambda _: self._update_completion(), init=False)
        self._keymap_errors()
        path = self.path_arg
        if path and os.path.exists(path):
            self.message = f"Opening {os.path.basename(path)}…"
            self._set_book(xlsx.new_workbook(), quiet=True)
            self.load_file(path)
        else:
            book = xlsx.new_workbook()
            if path:
                book.path = os.path.abspath(path)
                self.message = f"New file — Ctrl+S will create {os.path.basename(path)}"
            self._set_book(book)

    @work(thread=True, exclusive=True)
    def load_file(self, path: str):
        try:
            book = xlsx.load(path)
        except Exception as e:  # noqa: BLE001
            self.call_from_thread(self._load_failed, path, e)
            return
        self.call_from_thread(self._loaded, book)

    def _load_failed(self, path, e):
        self.message = f"Could not open {path}"
        self.notify(f"Could not open {path}:\n{e}", severity="error", timeout=10)
        self.refresh_status()

    def _loaded(self, book):
        sheet = None
        if self.sheet_arg:
            sheet = book.sheet_by_name(self.sheet_arg)
        if sheet is None:
            try:
                active_ws = book.wb.active
                sheet = next((s for s in book.sheets if s.ws is active_ws), None)
            except Exception:
                sheet = None
        self._set_book(book, sheet)
        n = sum(len(s.formulas) for s in book.sheets)
        self.message = f"Opened {os.path.basename(book.path)}" + (f" — {n:,} formulas" if n else "")
        unsupported = sorted({name for s in book.sheets for f in s.formulas.values() for name in f.unsupported})
        if unsupported:
            self.notify("Not supported, so their cells keep the values saved by Excel: "
                        + ", ".join(unsupported[:12]) + ("…" if len(unsupported) > 12 else ""),
                        severity="warning", timeout=8)
        if book.warnings:
            self.notify("This file contains things tse can't save back: " + "; ".join(book.warnings)
                        + ".\nYou'll be asked before overwriting it.", severity="warning", timeout=10)
        self.refresh_status()

    def _set_book(self, book, sheet=None, quiet=False):
        self.book = book
        self.clip = None
        self.grid.clip_rect = None
        self.tracing = None
        self.qf_index = -1
        self.grid.audit = None
        self.qf.set_trace(None, None)
        self.grid.set_book(book, sheet)
        self.query_one("#tabs", SheetTabs).refresh()
        self.grid.focus()
        self.grid_changed()
        name = os.path.basename(book.path) if book.path else "untitled"
        self.sub_title = name

    # ------------------------------------------------------------------ status

    def grid_changed(self):
        if self.book is None:
            return
        g = self.grid
        sel = g.selection
        nb = self.query_one("#namebox", NameBox)
        if not nb.has_focus:
            if sel.rows * sel.cols > 1 and g._dragging:
                label = f"{min(sel.rows, MAX_ROW)}R × {sel.cols}C"
            else:
                label = self._name_for_selection() or addr(*g.active)
            with nb.prevent(Input.Changed):
                nb.value = label
                nb.cursor_position = 0
        if self.editing is None:
            inp = self.formula
            text = g.sheet.input_text(*g.active)
            with inp.prevent(Input.Changed):
                inp.value = text
                inp.cursor_position = 0
        self.refresh_status()

    def _selection_stats(self) -> str:
        g = self.grid
        sel = g.selection
        if sel.rows * sel.cols <= 1:
            return ""
        sheet = g.sheet
        book = self.book
        rect = book.clip(sheet, sel)
        cells = sheet.ws._cells
        if rect.rows * rect.cols > len(cells):
            keys = [k for k in cells if rect.contains(*k)]
            keys += [(r, c) for r, c, _ in sheet.spill.cells_in(rect.r1, rect.c1, rect.r2, rect.c2)]
        else:
            keys = list(rect.cells())
        if len(keys) > 500_000:
            return "Large selection"
        nums = []
        count = 0
        fmt = None
        for r, c in keys:
            v = book.get_value(sheet, r, c)
            if v is None or v == "":
                continue
            count += 1
            if type(v) in (int, float):
                nums.append(v)
                if fmt is None:
                    fmt = sheet.number_format(r, c)
        if count == 0:
            return ""
        parts = []
        if nums:
            fmt = fmt if fmt and fmt != "General" and "%" not in fmt else "General"

            def f(x):
                return format_value(x, fmt, book.epoch1904)[0].strip() if fmt != "General" else \
                    format_value(round(x, 10) if isinstance(x, float) else x, "General")[0]

            parts.append(f"Average: {f(sum(nums) / len(nums))}")
        parts.append(f"Count: {count}")
        if nums:
            parts.append(f"Sum: {f(sum(nums))}")
        return "  ".join(parts)

    def refresh_status(self):
        if self.book is None:
            return
        g = self.grid
        mode = "READY" if self.vi is None else self.vi.mode_label
        if self.editing is not None:
            mode = "POINT" if self.point else self.editing.mode.upper()
        msg = self.message
        if self.editing is None and not msg:
            r, c = g.active
            sheet = g.sheet
            f = sheet.formulas.get((r, c))
            cell = sheet.ws._cells.get((r, c))
            spill_from = sheet.spill_anchor(r, c)
            if (r, c) in sheet.stale and f is not None:
                what = ", ".join(f.unsupported) if f.unsupported else "this formula"
                msg = f"Showing the value saved by Excel ({what} not supported here)"
            elif f is not None and (r, c) in sheet.spill.blocked:
                nr, nc = sheet.spill.blocked[(r, c)]
                where = Rect(r, c, r + nr - 1, c + nc - 1)
                msg = (f"Can't spill: the result ({nr}×{nc}) would go past the edge of the sheet"
                       if where.r2 > MAX_ROW or where.c2 > MAX_COL else
                       f"Can't spill: {where.a1()} isn't empty")
            elif spill_from is not None:
                anchor = sheet.formulas.get(spill_from)
                msg = f"Spilled from {addr(*spill_from)}: {anchor.text if anchor else ''}"
            elif f is not None and f.error:
                msg = f"Formula problem: {f.error}"
            elif cell is not None and cell.comment is not None:
                msg = "Note: " + cell.comment.text.replace("\n", " ")[:200]
            elif cell is not None and cell.hyperlink is not None:
                msg = "Link: " + (cell.hyperlink.target or cell.hyperlink.location or "")
            elif (r, c) in sheet.shape_anchors:
                boxes = shapes.at(sheet, r, c)
                text = " | ".join(b.text.replace("\n", " / ") for b in boxes)
                msg = ("Text box: " if len(boxes) == 1 else f"{len(boxes)} text boxes: ") + text[:200] + \
                      "  (Alt+F10: all text boxes)"
            elif (r, c) in autofilter.marks(self.book, sheet).buttons:
                f = autofilter.filter_at(self.book, sheet, r, c)
                desc = autofilter.describe(f.column(c - f.c1)) if f is not None else ""
                msg = (f"Filter: {desc}" if desc else "Filter button") + "  (Alt+Down: open filter)"
            else:
                hit = tables.table_at(self.book, sheet, r, c)
                if hit is not None:
                    names_ = hit.col_names()
                    i = c - hit.g.c1
                    part = ("header" if hit.g.hdr and r == hit.g.r1 else
                            "totals row" if hit.g.tot and r == hit.g.r2 else "")
                    msg = f"Table {hit.name}, column {names_[i] if i < len(names_) else '?'}" + \
                          (f" ({part})" if part else "") + "  (Ctrl+T: table settings)"
        book = self.book
        name = os.path.basename(book.path) if book.path else "untitled"
        label = ("● " if book.modified else "") + name
        keys = self.vi.showcmd if self.vi is not None and self.editing is None else ""
        self.query_one("#status", StatusBar).show(mode, msg, self._selection_stats(), label, keys)

    def set_message(self, msg: str):
        self.message = msg
        self.refresh_status()

    def after_change(self, layout: bool = False):
        g = self.grid
        if layout:
            g.invalidate()
        g.refresh()
        self.query_one("#tabs", SheetTabs).refresh()
        self.grid_changed()

    # ------------------------------------------------------------------ editing

    def start_edit(self, initial: str | None = None, mode: str = "enter", focus: bool = True):
        if self.editing is not None or self.book is None:
            return
        g = self.grid
        sheet = g.sheet
        r, c = g.active
        original = sheet.input_text(r, c)
        text = original if initial is None else initial
        self.editing = EditState(sheet, r, c, mode, original)
        self.point = None
        self.message = ""
        inp = self.formula
        with inp.prevent(Input.Changed):
            inp.value = text
        inp.cursor_position = len(text)
        g.edit_cell = (sheet, r, c)
        g.edit_text = text
        self._update_ref_highlights(text)
        if focus:
            inp.focus()
        g.refresh()
        self.refresh_status()

    @on(Input.Changed, "#formula")
    def _formula_changed(self, event: Input.Changed):
        if self.editing is None:
            return
        g = self.grid
        g.edit_text = event.value
        self._update_ref_highlights(event.value)
        self._update_completion()
        g.refresh()

    # ------------------------------------------------------------------ autocomplete

    def _formula_x(self, index: int) -> int:
        """Screen x of character `index` of the formula bar text."""
        inp = self.formula
        x = inp.region.x + inp.styles.padding.left + inp._position_to_cell(index) - int(inp.scroll_offset.x)
        return max(inp.region.x, x)

    def _update_completion(self):
        """Show completions for the name at the cursor, else the hint for the function the cursor
        is in, else nothing."""
        pop = self.popup
        e = self.editing
        inp = self.formula
        text = inp.value
        if e is None or not text.startswith("=") or self.book is None:
            self._completion_dismissed = -1
            pop.hide()
            return
        ctx = complete.context(text, inp.cursor_position)
        y = inp.region.y + inp.region.height
        if not ctx.prefix or ctx.prefix_start != self._completion_dismissed:
            self._completion_dismissed = -1
        if ctx.prefix and self.point is None and self._completion_dismissed < 0:
            items = complete.candidates(self.book, e.sheet, ctx.prefix)
            if items:
                pop.show_list(items, self._formula_x(ctx.prefix_start), y)
                return
        if ctx.call is not None:
            sig = complete.signature(ctx.call.name)
            if sig is not None:
                pop.show_hint(sig, ctx.call.arg, self._formula_x(ctx.call.start), y)
                return
        pop.hide()

    def accept_completion(self) -> bool:
        """Replace the name at the cursor with the highlighted completion."""
        c = self.popup.selected
        if c is None or self.editing is None:
            return False
        inp = self.formula
        text, pos = inp.value, inp.cursor_position
        ctx = complete.context(text, pos)
        start = ctx.prefix_start if ctx.prefix else pos
        ins = c.insert
        if ins.endswith("(") and text.startswith("(", pos):
            ins = ins[:-1]
            new_pos = start + len(ins) + 1
        else:
            new_pos = start + len(ins)
        self.end_point()
        if not ins.endswith("("):
            self._completion_dismissed = start  # the name is complete: don't offer it again
        inp.value = text[:start] + ins + text[pos:]
        inp.cursor_position = new_pos
        inp.focus()
        self._update_completion()
        return True

    def _completion_key(self, key: str) -> bool:
        """Keys for the open completion list."""
        pop = self.popup
        if not pop.listing:
            return False
        if key in ("down", "up"):
            pop.move(1 if key == "down" else -1)
            return True
        if key == "tab":
            return self.accept_completion()
        if key == "escape" and self.vi is None:
            ctx = complete.context(self.formula.value, self.formula.cursor_position)
            self._completion_dismissed = ctx.prefix_start
            self._update_completion()
            return True
        return False

    def _update_ref_highlights(self, text: str):
        g = self.grid
        hl = []
        if text.startswith("=") and self.editing is not None:
            try:
                toks = tokenize(text[1:])
            except (FormulaSyntaxError, Unsupported):
                toks = []
            colors = g.palette.ref_colors
            i = 0
            e = self.editing
            for t in toks:
                if t.kind == REFT:
                    info = t.ref
                    s = e.sheet if info.sheet is None else self.book.sheet_by_name(info.sheet)
                    if s is not None:
                        r2 = min(info.r2, MAX_ROW)
                        hl.append((s, Rect.of(info.r1, info.c1, r2, info.c2), colors[i % len(colors)]))
                    i += 1
                elif t.kind == SREFT:
                    res = tables.resolve(self.book, t.value, e.sheet, e.r, e.c)
                    if isinstance(res, tuple):
                        s, r1, c1, r2, c2 = res
                        hl.append((s, Rect.of(r1, c1, r2, c2), colors[i % len(colors)]))
                    i += 1
        g.ref_highlights = hl

    def can_point(self) -> bool:
        e = self.editing
        if e is None:
            return False
        inp = self.formula
        text = inp.value
        if not text.startswith("="):
            return False
        if self.point is not None:
            return True
        if e.mode == "edit":
            return False
        before = text[:inp.cursor_position].rstrip()
        return bool(before) and before[-1] in _POINTABLE_BEFORE

    def end_point(self):
        if self.point is not None:
            self.point = None
            self.refresh_status()

    def _apply_point(self):
        p = self.point
        inp = self.formula
        e = self.editing
        rect = Rect.of(*p["anchor"], *p["corner"])
        ref = rect.a1()
        if p["sheet"] is not e.sheet:
            ref = quote_sheet(p["sheet"].name) + "!" + ref
        text = inp.value
        new = text[:p["start"]] + ref + text[p["end"]:]
        p["end"] = p["start"] + len(ref)
        inp.value = new
        inp.cursor_position = p["end"]
        g = self.grid
        g.ensure_visible(*p["corner"])
        g.refresh()
        self.refresh_status()

    def _start_point(self, base):
        inp = self.formula
        pos = inp.cursor_position
        self.point = {"start": pos, "end": pos, "anchor": base, "corner": base, "sheet": self.grid.sheet}

    def point_move(self, dr: int, dc: int, extend: bool):
        e = self.editing
        g = self.grid
        if self.point is None:
            base = (e.r, e.c) if g.sheet is e.sheet else g.active
            self._start_point(base)
            if not extend:
                self.point["anchor"] = self.point["corner"] = g._step(*base, dr, dc)
            else:
                self.point["corner"] = g._step(*base, dr, dc)
        else:
            p = self.point
            if extend:
                p["corner"] = g._step(*p["corner"], dr, dc)
            else:
                p["anchor"] = p["corner"] = g._step(*p["corner"], dr, dc)
        self._apply_point()

    def point_at(self, r: int, c: int, extend: bool = False):
        if self.point is None:
            self._start_point((r, c))
        p = self.point
        p["sheet"] = self.grid.sheet
        if extend:
            p["corner"] = (r, c)
        else:
            p["anchor"] = p["corner"] = (r, c)
        self._apply_point()
        self.formula.focus()

    def edit_key(self, event: events.Key) -> bool:
        """Handle a key while editing. Returns True if consumed."""
        e = self.editing
        if e is None:
            return False
        key = event.key
        if self._completion_key(key):
            return True
        if key in ("enter", "ctrl+j", "ctrl+m"):
            self.commit_edit((1, 0))
            return True
        if key == "shift+enter":
            self.commit_edit((-1, 0))
            return True
        if key == "tab":
            self.commit_edit((0, 1))
            return True
        if key == "shift+tab":
            self.commit_edit((0, -1))
            return True
        if key == "escape":
            if self.vi is not None and not e.discard_on_escape:
                # vi: Esc leaves "insert mode" keeping what was typed (u undoes it)
                if not self.commit_edit(move=None):
                    e.discard_on_escape = True
                    self.notify("Fix the formula, or press Esc again to discard the edit.", timeout=6)
                return True
            self.cancel_edit()
            return True
        if key == "f2":
            e.mode = "edit" if e.mode != "edit" else "enter"
            self.point = None
            self.refresh_status()
            return True
        if key == "ctrl+g":
            self.edit_in_editor()
            return True
        if key == "f4":
            inp = self.formula
            text, pos = cycle_absolute(inp.value, inp.cursor_position)
            inp.value = text
            inp.cursor_position = pos
            return True
        if key in ("ctrl+pageup", "ctrl+pagedown") and inp_is_formula(self.formula.value):
            d = -1 if key == "ctrl+pageup" else 1
            self._switch_sheet_relative(d)
            if self.point is not None:
                self.point["sheet"] = self.grid.sheet
            return True
        base = key.replace("shift+", "")
        if base in _ARROWS:
            dr, dc = _ARROWS[base]
            extend = key.startswith("shift+")
            if self.can_point():
                self.point_move(dr, dc, extend)
                return True
            if e.mode == "enter":
                self.commit_edit((dr, dc), arrow=True)
                return True
            if base in ("up", "down"):
                return True
        return False

    def edit_in_editor(self):
        """Ctrl+G while editing: continue the edit in $VISUAL / $EDITOR, in a pane on the left (or
        full-screen without pyte). Quitting the editor puts the text back in the formula bar."""
        from . import editorpane

        e = self.editing
        if e is None:
            return
        inp = self.formula
        self.end_point()
        self.popup.hide()

        def put(text: str):
            if self.editing is not e:
                return
            e.mode = "edit"  # arrows move in the text rather than confirming
            inp.value = text
            inp.cursor_position = len(text)

        if editorpane.pyte is None:
            try:
                text = editorpane.edit_fullscreen(self, inp.value)
            except SuspendNotSupported:
                self.notify("Can't run an editor here", severity="error")
                return
            self.refresh()
            if text is not None:
                put(text)
            return

        def done(text):
            if text is not None:
                put(text)
            if self.editing is e:
                inp.focus()
            self.refresh_status()

        cell = addr(e.r, e.c) if e.sheet is self.grid.sheet else quote_sheet(e.sheet.name) + "!" + addr(e.r, e.c)
        title = f"{cell} in {os.path.basename(editorpane.editor_command().split()[0])} — quit to return"
        self.push_screen(editorpane.EditorPane(inp.value, title, on_save=put), done)

    def commit_edit(self, move=(1, 0), arrow: bool = False) -> bool:
        e = self.editing
        if e is None:
            return True
        text = self.formula.value
        if text.startswith("="):
            text = _autoclose(text)
        g = self.grid
        if text != e.original:
            try:
                self.book.set_input(e.sheet, e.r, e.c, text)
            except FormulaSyntaxError as err:
                self.notify(f"There's a problem with this formula: {err}", severity="error", timeout=6,
                            markup=False)
                return False
            except ValueError as err:
                self.notify(str(err), severity="error", timeout=6, markup=False)
                return False
        self._end_edit()
        if g.sheet is not e.sheet:
            g.show_sheet(e.sheet)
        g.active = g.anchor = g.corner = (e.r, e.c)
        mr = e.sheet.merged_at(e.r, e.c)
        if mr is not None:
            g.corner = (mr.max_row, mr.max_col)
        if move:
            dr, dc = move
            if arrow:
                g.action_move(dr, dc)
            elif dr:
                g.action_enter_move(dr)
            else:
                g.action_tab_move(dc)
        self.after_change()
        return True

    def cancel_edit(self):
        e = self.editing
        if e is None:
            return
        self._end_edit()
        g = self.grid
        if g.sheet is not e.sheet:
            g.show_sheet(e.sheet)
        self.after_change()

    def _end_edit(self):
        g = self.grid
        self.editing = None
        self.point = None
        self.popup.hide()
        g.edit_cell = None
        g.ref_highlights = []
        g.focus()

    # ------------------------------------------------------------------ actions: clipboard

    def _need_grid(self) -> bool:
        """Actions that operate on cells are ignored while typing in the editor."""
        return self.editing is None and self.book is not None

    def action_copy(self, cut: bool = False):
        if self.editing is not None:
            self.formula.action_copy() if not cut else self.formula.action_cut()
            return
        g = self.grid
        sel = g.selection
        self.clip = self.book.capture(g.sheet, sel)
        self.clip_cut = cut
        g.clip_rect = (g.sheet, self.clip["rect"])
        rect = self.clip["rect"]
        if rect.rows * rect.cols <= 200_000:
            self.clip_text = self.book.text_of(g.sheet, rect)
            try:
                self.copy_to_clipboard(self.clip_text)
            except Exception:
                pass
        n = rect.rows * rect.cols
        self.set_message(f"{'Cut' if cut else 'Copied'} {rect.a1()} ({n} cell{'s' if n != 1 else ''}) — "
                         f"select a destination and press Ctrl+V")
        g.refresh()

    def action_cut(self):
        self.action_copy(cut=True)

    def action_paste(self):
        if self.editing is not None:
            self.formula.action_paste()
            return
        g = self.grid
        if self.clip is None:
            self.notify("Nothing copied yet. To paste text from other programs use your terminal's paste "
                        "(often Ctrl+Shift+V).", timeout=6)
            return
        if self.clip_cut and self.clip["sheet"].book is not self.book:
            self.clip = None
            return
        r, c = g.selection.r1, g.selection.c1
        try:
            dest = self.book.paste(self.clip, g.sheet, r, c, cut=self.clip_cut, tile_to=g.selection)
        except ValueError as e:
            self.notify(str(e), severity="error")
            return
        if self.clip_cut:
            self.clip = None
            g.clip_rect = None
        self._select(dest)
        self.set_message(f"Pasted into {dest.a1()}")
        self.after_change()

    def on_paste(self, event: events.Paste):
        """Text pasted by the terminal (e.g. Ctrl+Shift+V) while the grid has focus."""
        if self.editing is not None or self.book is None:
            return
        text = event.text
        if not text:
            return
        if self.clip is not None and self.clip_text is not None and text.strip("\n") == self.clip_text.strip("\n"):
            self.action_paste()
            return
        g = self.grid
        dest = self.book.paste_text(g.sheet, *g.active, text)
        self._select(dest)
        self.set_message(f"Pasted text into {dest.a1()}")
        self.after_change()

    def _select(self, rect: Rect):
        g = self.grid
        g.active = (rect.r1, rect.c1)
        g.anchor = (rect.r1, rect.c1)
        g.corner = (rect.r2, rect.c2)
        g.ensure_visible(rect.r1, rect.c1)

    def action_escape(self):
        if self.editing is not None:
            self.cancel_edit()
            return
        if self.clip is not None or self.grid.clip_rect is not None:
            self.clip = None
            self.grid.clip_rect = None
            self.grid.refresh()
        elif self.tracing is not None:
            self.clear_trace()
            return
        self.set_message("")

    # ------------------------------------------------------------------ actions: editing

    def action_clear(self):
        if not self._need_grid():
            return
        g = self.grid
        self.book.clear(g.sheet, g.selection)
        self.after_change()

    def action_undo(self):
        if self.editing is not None:
            return
        e = self.book.do_undo()
        if e is None:
            self.set_message("Nothing to undo")
            return
        self._goto_where(e.where)
        self.set_message(f"Undid: {e.label}")
        self.after_change(layout=True)

    def action_redo(self):
        if self.editing is not None:
            return
        e = self.book.do_redo()
        if e is None:
            self.set_message("Nothing to redo")
            return
        self._goto_where(e.where)
        self.set_message(f"Redid: {e.label}")
        self.after_change(layout=True)

    def undo_jump(self, node, announce: bool = False) -> bool:
        """Move the workbook to any state in the undo tree."""
        done = self.book.undo_goto(node)
        if not done:
            return False
        self._goto_where(done[-1].where)
        if announce:
            self.set_message(f"Undo state {node.seq}: {node.label}" if node.parent else "Undo state 0: original")
        self.after_change(layout=True)
        return True

    def action_undo_tree(self):
        """Open the undo history panel."""
        if self.editing is not None or not self._need_grid():
            return
        from .undotree import UndoTreeScreen

        tree = self.book.undo
        if not tree.count:
            self.set_message("No undo history yet")
            return
        start = tree.current
        redo = {n: n.redo_child for n in tree.nodes()}
        g = self.grid
        view = (g.sheet.name, g.active, g.anchor, g.corner, g.top, g.left)

        def done(keep):
            if keep:
                node = tree.current
                if node is not start:
                    self.set_message(f"Undo state {node.seq}: {node.label}" if node.parent
                                     else "Undo state 0: original")
                return
            self.undo_jump(start)
            for n, r in redo.items():  # browsing changed which branches redo follows
                n.redo_child = r
            name, active, anchor, corner, top, left = view
            s = self.book.sheet_by_name(name)
            if s is not None:
                if s is not g.sheet:
                    g.show_sheet(s)
                g.active, g.anchor, g.corner, g.top, g.left = active, anchor, corner, top, left
            self.after_change(layout=True)

        self.push_screen(UndoTreeScreen(self), done)

    def _goto_where(self, where):
        if not where:
            return
        name, rect = where
        s = self.book.sheet_by_name(name)
        g = self.grid
        if s is not None and s is not g.sheet:
            g.show_sheet(s)
        if s is not None:
            r2 = rect.r2 if rect.r2 < MAX_ROW else MAX_ROW
            self._select(Rect(rect.r1, rect.c1, r2, rect.c2))

    def action_font(self, attr: str):
        if not self._need_grid():
            return
        g = self.grid
        self.book.toggle_font(g.sheet, g.selection, attr)
        self.grid.resolver.invalidate()
        self.after_change()

    def action_fill(self, direction: str):
        if not self._need_grid():
            return
        g = self.grid
        self.book.fill(g.sheet, g.selection, direction)
        self.after_change()

    def action_recalc(self):
        if not self._need_grid():
            return
        self.book.recalc_all()
        self.set_message("Recalculated all formulas")
        self.after_change()

    def action_col_width(self, delta: int):
        if not self._need_grid():
            return
        g = self.grid
        sel = g.selection
        for c in range(sel.c1, min(sel.c2, sel.c1 + 200) + 1):
            w, _ = g.sheet.col_width(c)
            self.book.set_col_width(g.sheet, c, max(1.0, round(w) + delta))
        self.after_change(layout=True)

    def set_width_dialog(self):
        g = self.grid
        w, _ = g.sheet.col_width(g.active[1])

        def done(v):
            if v is None:
                return
            sel = g.selection
            cols = range(sel.c1, min(sel.c2, sel.c1 + 500) + 1)
            self.book.set_col_widths(g.sheet, {c: float(v) for c in cols})
            self.after_change(layout=True)

        self.push_screen(InputDialog("Column width", "Width in characters:", f"{w:g}",
                                     validate=_validate_float(0, 255)), done)

    def _size_cells(self):
        """The selection's cells for dumping/setting sizes, with the axis they describe: a
        one-row selection holds the widths of its columns, a one-column one the heights of its
        rows. Returns (axis, [(index, (r, c))]) or None after telling the user."""
        g = self.grid
        sel = self.book.clip(g.sheet, g.selection)
        if sel.r1 == sel.r2:
            return "col", [(c, (sel.r1, c)) for c in range(sel.c1, sel.c2 + 1)]
        if sel.c1 == sel.c2:
            return "row", [(r, (r, sel.c1)) for r in range(sel.r1, sel.r2 + 1)]
        self.set_message("Select a single row (column widths) or a single column (row heights)")
        return None

    def dump_sizes(self):
        """Write the column widths (characters) or row heights (points) into the selection."""
        if not self._need_grid() or (found := self._size_cells()) is None:
            return
        axis, cells = found
        g = self.grid
        sheet = g.sheet
        size = sheet.row_height if axis == "row" else (lambda c: sheet.col_width(c)[0])
        what = "row heights" if axis == "row" else "column widths"
        with self.book.transaction(f"Dump {what}", (sheet.name, g.selection)):
            for i, (r, c) in cells:
                self.book.set_raw(sheet, r, c, size(i))
        self.set_message(f"Wrote {len(cells)} {what}")
        self.after_change()

    def set_sizes(self):
        """Set column widths (characters) or row heights (points) from the selected cells."""
        if not self._need_grid() or (found := self._size_cells()) is None:
            return
        axis, cells = found
        sheet = self.grid.sheet
        top = 409 if axis == "row" else 255
        sizes = {}
        for i, (r, c) in cells:
            v = self.book.get_value(sheet, r, c)
            if isinstance(v, (int, float)) and not isinstance(v, bool) and 0 <= v <= top:
                sizes[i] = float(v)
        if axis == "row":
            self.book.set_row_heights(sheet, sizes)
        else:
            self.book.set_col_widths(sheet, sizes)
        what = "row heights" if axis == "row" else "column widths"
        skipped = len(cells) - len(sizes)
        self.set_message(f"Set {len(sizes)} {what}"
                         + (f" (skipped {skipped} cells without a size 0–{top})" if skipped else ""))
        self.after_change(layout=True)

    def autofit(self):
        g = self.grid
        sheet = g.sheet
        sel = g.selection
        for c in range(sel.c1, min(sel.c2, sel.c1 + 200) + 1):
            best = 0
            for (r, cc), cell in sheet.ws._cells.items():
                if cc != c or cell._value is None:
                    continue
                v = self.book.get_value(sheet, r, c)
                txt = format_value(v, cell.number_format, self.book.epoch1904)[0]
                best = max(best, cell_len(txt))
            self.book.set_col_width(sheet, c, float(min(max(best + 1, 3), 80)))
        self.after_change(layout=True)

    def hide(self, axis: str, hidden: bool):
        g = self.grid
        sheet = g.sheet
        sel = g.selection
        if axis == "col":
            for c in range(sel.c1, min(sel.c2, sel.c1 + 500) + 1):
                self.book.set_col_width(sheet, c, None, hidden=hidden)
        else:
            from ..model.undo import UndoEntry

            rows = list(range(sel.r1, min(sel.r2, sel.r1 + 5000) + 1))
            prev = {r: sheet.row_hidden(r) for r in rows}

            def apply(state):
                for r, h in state.items():
                    sheet.ws.row_dimensions[r].hidden = h
                self.book.modified = True
                self.book.visibility_changed()

            new = {r: hidden for r in rows}
            apply(new)
            self.book.undo.push(UndoEntry("Hide rows" if hidden else "Unhide rows",
                                          lambda: apply(prev), lambda: apply(new), (sheet.name, sel)))
        if hidden:
            # move off hidden cells
            if axis == "col":
                g.action_move(0, 1)
            else:
                g.action_move(1, 0)
        self.after_change(layout=True)

    # ------------------------------------------------------------------ outlines (grouped rows/columns)

    def _selection_axis(self) -> str | None:
        """'row' or 'col' when whole rows or whole columns are selected, else None."""
        sel = self.grid.selection
        full_rows = sel.c1 == 1 and sel.c2 >= MAX_COL
        full_cols = sel.r1 == 1 and sel.r2 >= MAX_ROW
        if full_rows != full_cols:
            return "row" if full_rows else "col"
        return None

    def _with_axis(self, title: str, then):
        axis = self._selection_axis()
        if axis is not None:
            then(axis)
            return
        self.push_screen(ChoiceDialog(title, f"{title} rows or columns?",
                                      [("row", "&Rows"), ("col", "&Columns"), ("cancel", "Cancel")], default="row"),
                         lambda v: then(v) if v in ("row", "col") else None)

    def group_selection(self, axis: str, ungroup: bool = False):
        if self.editing is not None and not self.commit_edit(move=None):
            return
        g = self.grid
        sel = g.selection
        a, b = (sel.r1, sel.r2) if axis == "row" else (sel.c1, sel.c2)
        what = "rows" if axis == "row" else "columns"
        try:
            fn = outline.ungroup if ungroup else outline.group
            changed = fn(self.book, g.sheet, axis, a, b)
        except ValueError as e:
            self.notify(str(e), severity="error")
            return
        if ungroup and not changed:
            self.set_message(f"Those {what} aren't grouped")
        else:
            self.set_message(f"{'Ungrouped' if ungroup else 'Grouped'} {what}")
        self.after_change(layout=True)

    def action_group(self):
        if self._need_grid():
            self._with_axis("Group", lambda axis: self.group_selection(axis))

    def action_ungroup(self):
        if self._need_grid():
            self._with_axis("Ungroup", lambda axis: self.group_selection(axis, ungroup=True))

    def _cursor_to_visible(self):
        """After hiding rows/columns, move the cursor to the nearest cell still showing."""
        g = self.grid
        r, c = g.active

        def nearest(i, hidden, limit):
            for d in range(0, limit):
                for j in (i + d, i - d):
                    if 1 <= j <= limit and not hidden(j):
                        return j
                if i + d > limit and i - d < 1:
                    break
            return i

        nr = nearest(r, g.sheet.row_hidden, MAX_ROW) if g.sheet.row_hidden(r) else r
        nc = nearest(c, lambda j: g.col_px(j) == 0, MAX_COL) if g.col_px(c) == 0 else c
        if (nr, nc) != (r, c):
            g.set_cursor(nr, nc)

    def set_group_collapsed(self, grp, collapse: bool):
        g = self.grid
        outline.set_collapsed(self.book, g.sheet, grp, collapse)
        g.invalidate()
        if collapse:
            self._cursor_to_visible()
        n = grp.end - grp.start + 1
        what = ("row" if grp.axis == "row" else "column") + ("s" if n != 1 else "")
        self.set_message(f"{'Collapsed' if collapse else 'Expanded'} {n} {what}")
        self.after_change(layout=True)

    def toggle_group(self, grp):
        self.set_group_collapsed(grp, not outline.is_collapsed(self.grid.sheet, grp))

    def _outline_target(self, collapse: bool):
        """The group the cursor is in (or on the button of) for collapse/expand from the keyboard:
        the innermost expanded group to collapse, or the outermost collapsed one to expand."""
        g = self.grid
        sheet = g.sheet
        r, c = g.active
        axis = self._selection_axis()
        for ax in ([axis] if axis else ["row", "col"]):
            i = r if ax == "row" else c
            groups = outline.groups_at(sheet, ax, i)
            if collapse:
                cands = [x for x in groups if not outline.is_collapsed(sheet, x)]
                if cands:
                    return cands[-1]
            else:
                cands = [x for x in groups if x.summary == i and outline.is_collapsed(sheet, x)]
                if cands:
                    return cands[0]
        return None

    def action_outline(self, collapse: bool):
        if not self._need_grid():
            return
        if self.editing is not None and not self.commit_edit(move=None):
            return
        grp = self._outline_target(collapse)
        if grp is None:
            self.set_message("No group to collapse here" if collapse else
                             "No collapsed group here — put the cursor on the row or column with the [+]")
            return
        self.set_group_collapsed(grp, collapse)

    def show_outline_level(self, axis: str, n: int):
        g = self.grid
        if outline.show_level(self.book, g.sheet, axis, n):
            g.invalidate()
            self._cursor_to_visible()
        what = "rows" if axis == "row" else "columns"
        self.set_message(f"Showing outline level {n} of the {what}")
        self.after_change(layout=True)

    def outline_all(self, collapse: bool):
        g = self.grid
        changed = False
        for axis in ("row", "col"):
            top = outline.max_level(g.sheet, axis)
            if top:
                changed |= outline.show_level(self.book, g.sheet, axis, 1 if collapse else top + 1)
        if not outline.max_level(g.sheet, "row") and not outline.max_level(g.sheet, "col"):
            self.set_message("This sheet has no grouped rows or columns")
            return
        g.invalidate()
        if collapse:
            self._cursor_to_visible()
        self.set_message(("Collapsed" if collapse else "Expanded") + " all groups" + ("" if changed else " (no change)"))
        self.after_change(layout=True)

    def toggle_outline_symbols(self):
        from openpyxl.worksheet.properties import Outline

        ws = self.grid.sheet.ws
        pr = ws.sheet_properties.outlinePr
        if pr is None:
            pr = ws.sheet_properties.outlinePr = Outline(summaryBelow=True, summaryRight=True)
        pr.showOutlineSymbols = not outline.symbols_shown(self.grid.sheet)
        self.book.modified = True
        self.after_change(layout=True)

    def number_format_dialog(self):
        g = self.grid
        cur = g.sheet.number_format(*g.active)
        presets = "\n".join(f"  {i + 1:>2}. {name}" for i, (name, _) in enumerate(NUMBER_FORMATS))

        def done(v):
            if v is None or v == "":
                return
            v = v.strip()
            if v.isdigit() and 1 <= int(v) <= len(NUMBER_FORMATS):
                v = NUMBER_FORMATS[int(v) - 1][1]
            self.book.set_number_format(g.sheet, g.selection, v)
            self.after_change()

        self.push_screen(InputDialog("Number format", "Pick a number from the list or type an Excel format code:",
                                     cur, help_text=presets), done)

    def apply_number_format(self, fmt: str):
        g = self.grid
        self.book.set_number_format(g.sheet, g.selection, fmt)
        self.after_change()

    def format_cycle(self) -> list[str]:
        """The format codes Alt+F cycles through: settings "format_cycle", else FORMAT_CYCLE."""
        spec = settings.load().get("format_cycle")
        codes = [c for c in spec if isinstance(c, str)] if isinstance(spec, list) else []
        return codes or FORMAT_CYCLE

    def action_cycle_format(self, d: int = 1):
        """Apply the next (d=1) or previous (d=-1) format of the cycle after the active cell's."""
        g = self.grid
        codes = self.format_cycle()
        cur = g.sheet.number_format(*g.active)
        if cur in codes:
            i = (codes.index(cur) + d) % len(codes)
        else:
            i = 0 if d > 0 else len(codes) - 1
        self.book.set_number_format(g.sheet, g.selection, codes[i])
        self.after_change()

    def change_decimals(self, delta: int):
        g = self.grid
        cur = g.sheet.number_format(*g.active)
        self.book.set_number_format(g.sheet, g.selection, _adjust_decimals(cur, delta, self.book.get_value(
            g.sheet, *g.active)))
        self.after_change()

    def color_dialog(self, which: str):
        g = self.grid
        names = ", ".join(COLORS)

        def done(v):
            if v is None:
                return
            key = v.strip().lower().lstrip("#")
            rgb = COLORS.get(key, key.upper() if re.fullmatch(r"[0-9a-fA-F]{6}", key) else "INVALID")
            if rgb == "INVALID":
                self.notify("Unknown color", severity="error")
                return
            self.book.set_color(g.sheet, g.selection, which, rgb)
            g.resolver.invalidate()
            self.after_change()

        self.push_screen(InputDialog("Fill color" if which == "fill" else "Font color",
                                     "Color name or hex code (e.g. FFC000):", "",
                                     help_text=names), done)

    def align(self, how: str | None):
        g = self.grid
        self.book.set_alignment(g.sheet, g.selection, how)
        g.resolver.invalidate()
        self.after_change()

    def clear_formats(self):
        g = self.grid
        self.book.clear(g.sheet, g.selection, formats=True)
        g.resolver.invalidate()
        self.after_change()

    def freeze(self, how: str):
        g = self.grid
        ws = g.sheet.ws
        old = ws.freeze_panes
        if how == "cursor":
            r, c = g.active
            new = addr(r, c) if (r, c) != (1, 1) else None
        elif how == "row":
            new = "A2"
        elif how == "col":
            new = "B1"
        else:
            new = None
        from ..model.undo import UndoEntry

        def apply(v):
            ws.freeze_panes = v
            self.book.modified = True

        apply(new)
        self.book.undo.push(UndoEntry("Freeze panes", lambda: apply(old), lambda: apply(new)))
        fr, fc = g.frozen()
        g.top = max(g.top, fr + 1)
        g.left = max(g.left, fc + 1)
        self.after_change(layout=True)

    def sort_selection(self, descending: bool):
        g = self.grid
        sheet = g.sheet
        sel = self.book.clip(sheet, g.selection)
        if sel.rows * sel.cols == 1:
            sel = self._current_region(*g.active)
        key_col = g.active[1] if sel.c1 <= g.active[1] <= sel.c2 else sel.c1
        header = False
        first = [self.book.get_value(sheet, sel.r1, c) for c in range(sel.c1, sel.c2 + 1)]
        second = self.book.get_value(sheet, sel.r1 + 1, key_col) if sel.rows > 1 else None
        if sel.rows > 1 and all(isinstance(v, str) for v in first if v is not None) and any(first) and \
                not isinstance(second, str):
            header = True
        body = Rect(sel.r1 + (1 if header else 0), sel.c1, sel.r2, sel.c2)
        if body.rows < 2:
            return
        from ..model.workbook import _formula_text
        from ..formula.parser import translate
        from ..formula.values import compare

        rows = []
        for r in range(body.r1, body.r2 + 1):
            k = self.book.get_value(sheet, r, key_col)
            snaps = []
            for c in range(body.c1, body.c2 + 1):
                cell = sheet.ws._cells.get((r, c))
                snaps.append(None if cell is None else (cell._value, cell.data_type, cell._style))
            rows.append((k, r, snaps))
        import functools

        def cmp(a, b):
            ka, kb = a[0], b[0]
            if ka is None or ka == "":
                return 0 if (kb is None or kb == "") else 1
            if kb is None or kb == "":
                return -1
            if isinstance(ka, ExcelError) or isinstance(kb, ExcelError):
                return (isinstance(ka, ExcelError)) - (isinstance(kb, ExcelError))
            c = compare(ka, kb)
            return -c if descending else c

        ordered = sorted(rows, key=functools.cmp_to_key(cmp))
        from copy import copy

        with self.book.transaction("Sort", (sheet.name, sel)):
            for i, (_, src_r, snaps) in enumerate(ordered):
                r = body.r1 + i
                for j, snap in enumerate(snaps):
                    c = body.c1 + j
                    if snap is None:
                        self.book.set_raw(sheet, r, c, None)
                        continue
                    value, dtype, style = snap
                    if dtype == "f" and value is not None:
                        value = translate(_formula_text(value), r - src_r, 0)
                        self.book.set_raw(sheet, r, c, value)
                    else:
                        self.book.set_raw(sheet, r, c, value, dtype if dtype in ("s", "e") else None)
                    self.book.set_style(sheet, r, c, _style=copy(style))
        self._select(sel)
        self.set_message(f"Sorted {body.a1()} by column {col_letter(key_col)}"
                         + (" (kept header row)" if header else ""))
        self.after_change()

    def _current_region(self, r: int, c: int) -> Rect:
        """The contiguous block of non-empty cells around (r, c) (like Excel's Ctrl+A first press)."""
        sheet = self.grid.sheet
        book = self.book

        def filled(rr, cc):
            if rr < 1 or cc < 1:
                return False
            v = book.get_value(sheet, rr, cc)
            return v is not None and v != ""

        r1 = r2 = r
        c1 = c2 = c
        changed = True
        while changed:
            changed = False
            if r1 > 1 and any(filled(r1 - 1, cc) for cc in range(c1 - 1, c2 + 2)):
                r1 -= 1
                changed = True
            if r2 < sheet.max_row and any(filled(r2 + 1, cc) for cc in range(c1 - 1, c2 + 2)):
                r2 += 1
                changed = True
            if c1 > 1 and any(filled(rr, c1 - 1) for rr in range(r1 - 1, r2 + 2)):
                c1 -= 1
                changed = True
            if c2 < sheet.max_col and any(filled(rr, c2 + 1) for rr in range(r1 - 1, r2 + 2)):
                c2 += 1
                changed = True
        return Rect(r1, c1, r2, c2)

    # ------------------------------------------------------------------ rows / columns

    def action_insert(self):
        if not self._need_grid():
            return
        self._row_col_op("insert")

    def action_delete(self):
        if not self._need_grid():
            return
        self._row_col_op("delete")

    def _row_col_op(self, op: str):
        g = self.grid
        sel = g.selection
        if sel.c1 == 1 and sel.c2 == MAX_COL:
            self._do_row_col(op, "row")
        elif sel.r1 == 1 and sel.r2 == MAX_ROW:
            self._do_row_col(op, "col")
        else:
            def done(choice):
                if choice in ("row", "col"):
                    self._do_row_col(op, choice)

            n_r, n_c = sel.rows, sel.cols
            self.push_screen(ChoiceDialog(
                "Insert" if op == "insert" else "Delete",
                f"{op.capitalize()} entire rows or columns?",
                [("row", f"&Rows ({n_r})"), ("col", f"&Columns ({n_c})"), ("cancel", "Cancel")],
                default="row"), done)

    def _do_row_col(self, op: str, axis: str):
        g = self.grid
        sel = g.selection
        idx = sel.r1 if axis == "row" else sel.c1
        n = (sel.rows if axis == "row" else sel.cols)
        if (axis == "row" and sel.r2 == MAX_ROW) or (axis == "col" and sel.c2 == MAX_COL):
            n = 1
        try:
            if op == "insert":
                structure.insert(self.book, g.sheet, axis, idx, n)
            else:
                structure.delete(self.book, g.sheet, axis, idx, n)
        except ValueError as e:
            self.notify(str(e), severity="error")
            return
        what = "row" if axis == "row" else "column"
        self.set_message(f"{'Inserted' if op == 'insert' else 'Deleted'} {n} {what}{'s' if n != 1 else ''}")
        self.after_change(layout=True)

    # ------------------------------------------------------------------ sheets

    def switch_sheet(self, idx: int):
        if self.editing is not None and not inp_is_formula(self.formula.value):
            if not self.commit_edit(move=None):
                return
        s = self.book.sheets[idx]
        self.grid.show_sheet(s)
        self.after_change(layout=True)

    def _switch_sheet_relative(self, d: int):
        sheets = [s for s in self.book.sheets if s.ws.sheet_state == "visible"] or self.book.sheets
        cur = self.grid.sheet
        i = sheets.index(cur) if cur in sheets else 0
        nxt = sheets[(i + d) % len(sheets)]
        self.grid.show_sheet(nxt)
        self.after_change(layout=True)

    def action_sheet(self, d: int):
        if self.editing is not None:
            if not self.commit_edit(move=None):
                return
        self._switch_sheet_relative(d)

    def action_add_sheet(self):
        if self.editing is not None and not self.commit_edit(move=None):
            return
        idx = self.book.sheets.index(self.grid.sheet) + 1
        s = structure.add_sheet(self.book, None, idx)
        self.grid.show_sheet(s)
        self.after_change(layout=True)

    def action_rename_sheet(self):
        g = self.grid
        sheet = g.sheet

        def done(v):
            if v is None:
                return
            try:
                structure.rename_sheet(self.book, sheet, v.strip())
            except ValueError as e:
                self.notify(str(e), severity="error")
                return
            self.after_change()

        self.push_screen(InputDialog("Rename sheet", "New name:", sheet.name,
                                     validate=lambda v: structure.validate_sheet_name(self.book, v, exclude=sheet)),
                         done)

    def action_delete_sheet(self):
        g = self.grid
        sheet = g.sheet
        if len(self.book.sheets) == 1:
            self.notify("A workbook needs at least one sheet", severity="error")
            return

        def done(choice):
            if choice != "delete":
                return
            idx = self.book.sheets.index(sheet)
            structure.remove_sheet(self.book, sheet)
            g.show_sheet(self.book.sheets[max(0, idx - 1)])
            self.set_message(f"Deleted sheet {sheet.name} (this can't be undone)")
            self.after_change(layout=True)

        self.push_screen(ChoiceDialog("Delete sheet", f"Delete '{sheet.name}'? This can't be undone, and "
                                                      "formulas that refer to it will show #REF!.",
                                      [("delete", "&Delete"), ("cancel", "Cancel")], default="cancel"), done)

    def move_sheet(self, d: int):
        g = self.grid
        wb = self.book.wb
        ws = g.sheet.ws
        i = wb._sheets.index(ws)
        j = i + d
        if not (0 <= j < len(wb._sheets)):
            return
        wb._sheets[i], wb._sheets[j] = wb._sheets[j], wb._sheets[i]
        self.book.sheets.sort(key=lambda s: wb.worksheets.index(s.ws))
        self.book.modified = True
        self.after_change()

    def goto_sheet(self):
        """Show a searchable list of every sheet; picking one switches to it (hidden ones are unhidden)."""
        def pick(idx: int):
            def run():
                s = self.book.sheets[idx]
                if s.ws.sheet_state != "visible":
                    s.ws.sheet_state = "visible"
                    self.book.modified = True
                    self.set_message(f"Unhid sheet '{s.name}'")
                self.switch_sheet(idx)
            return run

        cur = self.grid.sheet
        cmds = []
        for i, s in enumerate(self.book.sheets):
            notes = [f"sheet {i + 1} of {len(self.book.sheets)}"]
            if s is cur:
                notes.append("current")
            if s.ws.sheet_state != "visible":
                notes.append("hidden — will be unhidden")
            cmds.append((s.name, pick(i), ", ".join(notes)))
        self.search_commands(cmds, placeholder="Go to sheet…")

    def unhide_sheets(self):
        n = 0
        for s in self.book.sheets:
            if s.ws.sheet_state != "visible":
                s.ws.sheet_state = "visible"
                n += 1
        self.book.modified = self.book.modified or n > 0
        self.set_message(f"Unhid {n} sheet{'s' if n != 1 else ''}")
        self.after_change()

    def hide_sheet(self):
        g = self.grid
        visible = [s for s in self.book.sheets if s.ws.sheet_state == "visible"]
        if len(visible) <= 1:
            self.notify("At least one sheet must stay visible", severity="error")
            return
        g.sheet.ws.sheet_state = "hidden"
        self.book.modified = True
        self._switch_sheet_relative(1)

    # ------------------------------------------------------------------ named ranges

    def _name_for_selection(self) -> str | None:
        """Excel shows a range's name in the address box when the selection matches it."""
        g = self.grid
        sel = g.selection
        if sel.rows * sel.cols == 1 and not g.sheet.merged_at(*g.active):
            return None
        for info in names.list_names(self.book):
            if info.scope is not None and info.scope is not g.sheet:
                continue
            target = names.resolve_rect(self.book, info.name, g.sheet)
            if target is not None and target[0] is g.sheet and target[1] == sel:
                return info.name
        for hit in self.book.table_index().by_sheet.get(g.sheet, ()):
            if sel == hit.g.data_rect or sel == hit.g.rect:
                return hit.name
        return None

    @on(Input.Submitted, "#namebox")
    def _namebox_submitted(self, event: Input.Submitted):
        text = event.value.strip()
        if not text:
            self.namebox_done()
            return
        target = self._resolve_goto(text)
        if target is not None:
            sheet, rect = target
            g = self.grid
            if sheet is not g.sheet:
                g.show_sheet(sheet)
            self._select(rect)
            self.namebox_done()
            self.after_change(layout=True)
            return
        g = self.grid
        if self.book.resolve_name(text, g.sheet) is not None:
            self.notify(f"'{text}' isn't a range (see Name Manager, Ctrl+F3)", severity="warning")
            self.namebox_done()
            return
        try:
            names.set_name(self.book, text, names.selection_ref(g.sheet, self.book.clip(g.sheet, g.selection)),
                           None, g.sheet)
        except ValueError as e:
            self.notify(str(e), severity="error")
            return
        self.set_message(f"Defined name {text} = {names.selection_ref(g.sheet, self.book.clip(g.sheet, g.selection))}")
        self.namebox_done()
        self.after_change()

    def namebox_done(self):
        self.grid.focus()
        self.grid_changed()

    def name_list(self):
        """[(NameInfo, current value as text)] for the Name Manager."""
        from ..formula.evaluator import Ctx, evaluate
        from ..formula.values import Array, RefValue

        out = []
        g = self.grid
        for info in names.list_names(self.book):
            sheet = info.scope or g.sheet
            value = ""
            ast = self.book.resolve_name(info.name, sheet, info.scope.name if info.scope else None) \
                if info.scope else self.book.names.get(info.name.lower())
            if ast is not None:
                try:
                    v = evaluate(ast, Ctx(self.book, sheet, 1, 1))
                    if isinstance(v, RefValue):
                        v = self.book.get_value(v.sheet, v.r1, v.c1) if v.is_cell else f"{{{v.nrows}×{v.ncols} range}}"
                    elif isinstance(v, Array):
                        v = f"{{{v.nrows}×{v.ncols} array}}"
                    value = v if isinstance(v, str) else format_value(v, "General")[0]
                except Exception:  # noqa: BLE001
                    value = "?"
            out.append((info, value))
        return out

    def action_name_manager(self):
        if self.editing is not None or self.book is None:
            return
        self.push_screen(NameManagerDialog(self))

    # ------------------------------------------------------------------ tracing precedents/dependents

    @property
    def qf(self) -> QuickfixPane:
        return self.query_one("#quickfix", QuickfixPane)

    def _qf_keys(self, what: str) -> str:
        if what == "next":
            return "]q / :cn" if self.vi is not None else "F8"
        if what == "list":
            return ":copen" if self.vi is not None else "Alt+Q"
        return ("gd" if what == audit.PRECEDENTS else "gr") if self.vi is not None else (
            "Alt+P" if what == audit.PRECEDENTS else "Alt+D")

    def action_trace(self, kind: str, all_levels: bool = False):
        """Trace the selection's precedents or dependents. Tracing the same selection again adds
        the next level; all_levels traces every level at once."""
        if self.editing is not None or not self._need_grid():
            return
        g = self.grid
        sheet = g.sheet
        rect = self.book.clip(sheet, g.selection)
        where = rect.a1()
        t = self.tracing
        if t is not None and not all_levels and t.book is self.book and t.same_origin(kind, sheet, rect):
            n = t.extend()
            if not n:
                note = f" ({'; '.join(t.notes)})" if t.notes else ""
                self.set_message(f"No more {kind} of {where}{note}")
                return
            msg = f"{kind.capitalize()} of {where}: level {len(t.levels)} added ({n:,})"
        else:
            t = audit.Trace(self.book, kind, sheet, rect)
            if kind == audit.PRECEDENTS and not t.origin_keys:
                self.set_message(f"{where} has no formula" if rect.rows * rect.cols == 1
                                 else f"No formulas in {where}")
                return
            n = t.extend_all() if all_levels else t.extend()
            if not n:
                note = f" ({'; '.join(t.notes)})" if t.notes else ""
                self.set_message(f"No {kind} of {where}{note}")
                return
            self.tracing = t
            self.qf_index = -1
            lv = len(t.levels)
            msg = f"{kind.capitalize()} of {where}: {n:,}" + (f" in {lv} levels" if lv > 1 else "")
        msg += f" — {self._qf_keys('next')}: next, {self._qf_keys(kind)} again: next level, " \
               f"{self._qf_keys('list')}: list"
        if t.notes:
            msg += f" ({'; '.join(t.notes)})"
        g.set_audit(t, g.audit.current if g.audit is not None and g.audit.trace is t else None)
        if self.qf.shown:
            self.qf.set_trace(t, self.qf_index if self.qf_index >= 0 else None)
        self.set_message(msg)

    def qf_jump(self, i: int, focus_grid: bool = False) -> bool:
        """Go to entry i (0-based) of the trace list."""
        t = self.tracing
        if t is None or not t.entries:
            self.set_message(f"No trace ({self._qf_keys(audit.PRECEDENTS)}: trace precedents, "
                             f"{self._qf_keys(audit.DEPENDENTS)}: dependents)")
            return False
        i = max(0, min(i, len(t.entries) - 1))
        e = t.entries[i]
        self.qf_index = i
        self.qf.select(i)
        g = self.grid
        if focus_grid:
            g.focus()
        label = e.label(t.sheet)
        if e.sheet not in self.book.sheets:
            self.set_message(f"{label}: that sheet was deleted")
            return False
        if self.editing is not None:
            return False
        if e.sheet.ws.sheet_state != "visible":
            e.sheet.ws.sheet_state = "visible"
            self.book.modified = True
        if self.vi is not None:
            self.vi.visual = None
        if e.sheet is not g.sheet:
            g.show_sheet(e.sheet)
        self._select(e.rect)
        if g.audit is not None:
            g.audit.current = (e.sheet, e.rect)
        self.after_change(layout=True)
        kind = "Precedent" if t.kind == audit.PRECEDENTS else "Dependent"
        self.set_message(f"{kind} {i + 1} of {len(t.entries):,} (level {e.level}): {label}")
        return True

    def action_qf_step(self, d: int, n: int = 1):
        """Next (d=1) or previous (d=-1) trace entry, n times. Stops at the ends, like :cnext."""
        t = self.tracing
        if t is None or not t.entries:
            self.qf_jump(0)
            return
        last = len(t.entries) - 1
        if self.qf_index < 0:
            i = n - 1 if d > 0 else last - (n - 1)
        else:
            i = self.qf_index + d * n
        if (d > 0 and self.qf_index >= last) or (d < 0 and self.qf_index == 0):
            self.set_message("Already at the last traced cell" if d > 0 else "Already at the first traced cell")
            return
        self.qf_jump(max(0, min(last, i)))

    def qf_open(self, focus: bool = True):
        pane = self.qf
        pane.set_trace(self.tracing, self.qf_index if self.qf_index >= 0 else None)
        pane.show(True)
        if focus:
            pane.options.focus()
        g = self.grid
        self.call_after_refresh(lambda: g.ensure_visible(*g.active))

    def qf_close(self):
        self.qf.show(False)
        self.grid.focus()

    def action_qf_toggle(self):
        """Alt+Q: open the trace list, move into it, or close it if it's focused."""
        pane = self.qf
        if pane.shown and pane.options.has_focus:
            self.qf_close()
        else:
            self.qf_open()

    def clear_trace(self, quiet: bool = False):
        self.tracing = None
        self.qf_index = -1
        self.grid.set_audit(None)
        self.qf.set_trace(None, None)
        if self.qf.shown:
            self.qf_close()
        if not quiet:
            self.set_message("Trace cleared")

    # ------------------------------------------------------------------ text boxes (read-only)

    def action_text_boxes(self):
        if self.editing is not None or self.book is None:
            return
        self.push_screen(TextBoxesDialog(self))

    def goto_shape(self, sheet, shape):
        """Show sheet (unhiding it if needed) with the cursor on shape's anchor cell."""
        if sheet.ws.sheet_state != "visible":
            sheet.ws.sheet_state = "visible"
            self.book.modified = True
        g = self.grid
        if sheet is not g.sheet:
            g.show_sheet(sheet)
        self._select(Rect(shape.r1, shape.c1, shape.r1, shape.c1))
        self.after_change(layout=True)

    def action_define_name(self):
        if self.editing is not None or self.book is None:
            return
        self.open_name_editor(None)

    def open_name_editor(self, info, done=None):
        g = self.grid
        book = self.book
        if info is None:
            refers = "=" + names.selection_ref(g.sheet, book.clip(g.sheet, g.selection))
            old = None
            dlg_args = dict(name="", refers_to=refers, scope=None, editing=False)
        else:
            old = (info.name, info.scope)
            dlg_args = dict(name=info.name, refers_to=info.refers_to, scope=info.scope, editing=True)

        def submit(name, refers, scope):
            try:
                names.set_name(book, name, refers, scope, g.sheet, old=old)
            except ValueError as e:
                return str(e)
            self.after_change()
            return None

        def closed(name):
            if name:
                self.set_message(("Updated" if old else "Defined") + f" name {name}")
            if done is not None:
                done(name)

        self.push_screen(NameEditDialog(submit, list(book.sheets), **dlg_args), closed)

    def remove_name(self, info):
        names.delete_name(self.book, info.name, info.scope)
        self.set_message(f"Deleted name {info.name}")
        self.after_change()

    def fit_name_command(self):
        """Fit the named range at the cursor to its data, or pick which name to fit."""
        if not self._need_grid():
            return
        g = self.grid
        r, c = g.active
        ranged, here = [], []
        for info in names.list_names(self.book):
            if info.scope is not None and info.scope is not g.sheet:
                continue
            target = names.resolve_rect(self.book, info.name, g.sheet)
            if target is None:
                continue
            ranged.append((info, target))
            s, rect = target
            if s is g.sheet and rect.r1 <= r <= rect.r2 and rect.c1 <= c <= rect.c2:
                here.append((info, target))
        if len(here) == 1:
            self.fit_name(here[0][0])
            return
        choices = here or ranged
        if not choices:
            self.notify("There are no named ranges to fit (Ctrl+F3 opens the Name Manager)", severity="warning")
            return
        self.search_commands(
            [(info.name, lambda info=info: self.fit_name(info), f"{info.refers_to[1:]} ({info.scope_label})")
             for info, _ in choices],
            placeholder="Fit which named range to its data?")

    def fit_name(self, info) -> bool:
        try:
            new, old = names.fit_to_data(self.book, info.name, info.scope, self.grid.sheet)
        except ValueError as e:
            self.notify(str(e), severity="warning", markup=False)
            return False
        self.set_message(f"{new.name} now refers to {new.refers_to[1:]} (was {old[1:]})")
        self.after_change()
        return True

    def goto_name(self, info) -> bool:
        target = names.resolve_rect(self.book, info.name, info.scope or self.grid.sheet)
        if target is None:
            self.notify(f"{info.name} doesn't refer to a range", severity="warning")
            return False
        sheet, rect = target
        g = self.grid
        if sheet is not g.sheet:
            g.show_sheet(sheet)
        self._select(rect)
        self.after_change(layout=True)
        return True

    # ------------------------------------------------------------------ AutoFilter

    def _filter_here(self):
        g = self.grid
        return autofilter.filter_at(self.book, g.sheet, *g.active)

    def _need_filter(self):
        if not self._need_grid():
            return None
        f = self._filter_here() or autofilter.sheet_filter(self.book, self.grid.sheet)
        if f is None:
            self.set_message("No filter here (Alt+L or Ctrl+Shift+L adds filter buttons)")
        return f

    def action_filter_menu(self):
        """Alt+Down: open the filter dropdown of the column at the cursor."""
        if not self._need_grid():
            return
        f = self._filter_here()
        if f is None:
            self.set_message("No filter here (Alt+L or Ctrl+Shift+L adds filter buttons)")
            return
        self.filter_menu(f.r1, self.grid.active[1])

    def filter_menu(self, r: int, c: int):
        book, sheet = self.book, self.grid.sheet
        f = autofilter.filter_at(book, sheet, r, c)
        if f is None:
            return
        idx = c - f.c1
        fc = f.column(idx)
        info = autofilter.column_info(book, f, idx)
        header = tables._header_text(book, sheet, f.r1, c) or f"Column {col_letter(c)}"
        editable = fc is None or fc.iconFilter is None
        anchor = self.grid.cell_screen_pos(f.r1, c)
        self.push_screen(FilterDialog(header, info, autofilter.describe(fc), editable, anchor),
                         lambda spec: self._apply_filter_spec(f, idx, info, spec))

    def _filter_value(self, name: str, text: str):
        """A condition's value: a number (dates as serials) unless it's a text pattern."""
        from ..model.inputparse import parse_input

        if autofilter.CONDITIONS[name][1] != "{}":
            return text
        p = parse_input(text.strip(), self.book.epoch1904)
        return p.value if p.kind == "number" else text.strip()

    def _apply_filter_spec(self, f, idx: int, info, spec):
        if spec is None or self.book is None:
            return
        book = self.book
        kind = spec[0]
        if kind == "clear":
            fc = None
        elif kind == "checklist":
            fc = autofilter.checklist_filter(info, spec[1], spec[2], spec[3])
        elif kind == "custom":
            conds = [autofilter.condition(name, self._filter_value(name, text)) for name, text in spec[1]]
            fc = autofilter.custom_filter(conds, spec[2])
        elif kind == "top10":
            fc = autofilter.top10_filter(spec[1], spec[2], spec[3])
        elif kind == "dynamic":
            fc = autofilter.dynamic_filter(spec[1])
        elif kind == "colour":
            fc = autofilter.color_filter(book, spec[1], spec[2])
        else:
            return
        self._after_filter(autofilter.set_column(book, f, idx, fc, "Clear filter" if fc is None else "Filter"))

    def _after_filter(self, counts):
        self.grid.invalidate()
        self._cursor_to_visible()
        self.after_change(layout=True)
        if counts is not None:
            shown, total = counts
            self.set_message(f"{shown} of {total} records found")

    def action_toggle_filter(self):
        """Alt+L / Ctrl+Shift+L: add filter buttons to the current region (or table), or remove them."""
        if not self._need_grid():
            return
        g = self.grid
        book, sheet = self.book, g.sheet
        r, c = g.active
        hit = tables.table_at(book, sheet, r, c)
        if hit is not None:
            if not hit.g.hdr:
                self.set_message("Filter buttons need a header row: turn on the table's header row first")
                return
            if hit.table.autoFilter is not None:
                f = next(x for x in autofilter.filters_of(book, sheet) if x.table == hit.table.name)
                autofilter.remove(book, f)
                msg = f"Removed the filter buttons from table {hit.name}"
            else:
                autofilter.create(book, sheet, hit.g.rect, table=hit.table.name)
                msg = f"Added filter buttons to table {hit.name}"
        else:
            f = autofilter.sheet_filter(book, sheet)
            if f is not None:
                autofilter.remove(book, f)
                msg = "Removed the filter"
            else:
                sel = book.clip(sheet, g.selection)
                rect = sel if sel.rows * sel.cols > 1 else self._current_region(r, c)
                if rect.rows * rect.cols == 1 and book.get_value(sheet, r, c) in (None, ""):
                    self.set_message("Select a range with a header row, or a cell in one, to filter it")
                    return
                for t in tables.tables_of(book):
                    if t.sheet is sheet and not (t.g.r2 < rect.r1 or t.g.r1 > rect.r2 or t.g.c2 < rect.c1
                                                 or t.g.c1 > rect.c2):
                        self.set_message(f"That range overlaps table {t.name}, which has its own filter")
                        return
                autofilter.create(book, sheet, rect)
                msg = f"Added filter buttons to {rect.a1()} (Alt+Down on a header opens its filter)"
        self._after_filter(None)
        self.set_message(msg)

    def action_reapply_filter(self):
        f = self._need_filter()
        if f is not None:
            self._after_filter(autofilter.reapply(self.book, f))

    def clear_filters(self):
        f = self._need_filter()
        if f is not None:
            self._after_filter(autofilter.clear_all(self.book, f))

    def clear_column_filter(self):
        f = self._need_filter()
        if f is None:
            return
        c = self.grid.active[1]
        if not f.c1 <= c <= f.c2:
            self.set_message("The cursor isn't in a filtered column")
            return
        self._after_filter(autofilter.set_column(self.book, f, c - f.c1, None, "Clear filter"))

    def filter_by_value(self):
        """Keep only the rows whose value in this column matches the cell at the cursor."""
        if not self._need_grid():
            return
        g = self.grid
        book, sheet = self.book, g.sheet
        r, c = g.active
        f = self._filter_here()
        if f is None and autofilter.sheet_filter(book, sheet) is None and tables.table_at(book, sheet, r, c) is None:
            region = self._current_region(r, c)
            if region.rows < 2:
                self.set_message("No data to filter here")
                return
            f = autofilter.create(book, sheet, region)
        if f is None or not f.contains(r, c) or r == f.r1:
            self.set_message("Put the cursor on a value in a filtered list")
            return
        fc = autofilter.value_filter(book, sheet, r, c)
        self._after_filter(autofilter.set_column(book, f, c - f.c1, fc, "Filter by value"))

    # ------------------------------------------------------------------ tables

    def _table_here(self):
        g = self.grid
        return tables.table_at(self.book, g.sheet, *g.active)

    def action_table(self):
        """Ctrl+T: edit the table at the cursor, or make the selection (or current region) a table."""
        if not self._need_grid():
            return
        if self._table_here() is not None:
            self.edit_table_dialog()
        else:
            self.create_table_dialog()

    def _table_range(self, text: str):
        target = self._resolve_goto(text.strip())
        if target is None:
            return None, "Enter a range such as A1:D20"
        sheet, rect = target
        if sheet is not self.grid.sheet:
            return None, "The range has to be on this sheet"
        return self.book.clip(sheet, rect), None

    def create_table_dialog(self):
        if not self._need_grid():
            return
        g = self.grid
        sel = self.book.clip(g.sheet, g.selection)
        if sel.rows * sel.cols == 1:
            sel = self._current_region(*g.active)
        name = tables.default_name(self.book)

        def submit(name, ref, headers, totals):
            rect, err = self._table_range(ref)
            if err:
                return err
            try:
                t = tables.create(self.book, g.sheet, rect, headers, name)
            except ValueError as e:
                return str(e)
            self._select(tables.geom(t).rect)
            self.set_message(f"Created table {t.displayName} ({t.ref}). Use it in formulas as "
                             f"{t.displayName}[{t.tableColumns[0].name}]")
            self.after_change()
            return None

        self.push_screen(TableDialog(submit, name, sel.a1()))

    def edit_table_dialog(self):
        if not self._need_grid():
            return
        hit = self._table_here()
        if hit is None:
            self.notify("The cursor isn't in a table (Ctrl+T on a range creates one)", severity="warning")
            return
        name = hit.name

        def submit(new_name, ref, headers, totals):
            cur = tables.find_table(self.book, name)
            if cur is None:
                return "The table no longer exists"
            rect, err = self._table_range(ref)
            if err:
                return err
            u = self.book.undo
            top = u.current
            try:
                with self.book.transaction("Table settings", (cur.sheet.name, cur.g.rect)):
                    if new_name != cur.name:
                        tables.rename(self.book, cur, new_name)
                        cur = tables.find_table(self.book, new_name)
                    if rect != cur.g.rect:
                        tables.resize(self.book, cur, rect)
                        cur = tables.find_table(self.book, cur.name)
                    if totals != bool(cur.g.tot):
                        tables.set_totals(self.book, cur, totals)
            except ValueError as e:
                if u.current is not top:  # roll back the part that was done
                    failed = u.current
                    self.book.do_undo()
                    u.forget(failed)
                self.after_change()
                return str(e)
            self.set_message(f"Updated table {new_name}")
            self.after_change()
            return None

        def done(result):
            cur = tables.find_table(self.book, name)
            if result == "convert" and cur is not None:
                tables.convert_to_range(self.book, cur)
                self.set_message(f"Converted table {name} to a normal range (Ctrl+Z undoes this)")
                self.after_change()
            elif result == "delete" and cur is not None:
                tables.delete_table(self.book, cur)
                self.set_message(f"Deleted table {name} and its contents (Ctrl+Z undoes this)")
                self.after_change()

        self.push_screen(TableDialog(submit, name, hit.g.rect.a1(), editing=True, totals=bool(hit.g.tot)), done)

    def _table_above(self):
        """A table that expanding down would grow over the cursor (the cursor is in data below it)."""
        g = self.grid
        r, c = g.active
        for hit in self.book.table_index().by_sheet.get(g.sheet, ()):
            tg = hit.g
            if not tg.tot and tg.c1 <= c <= tg.c2 and r > tg.r2 and \
                    self.book.data_end(g.sheet, Rect(tg.r2, tg.c1, tg.r2, tg.c2)) >= r:
                return hit
        return None

    def table_command(self, what: str):
        if not self._need_grid():
            return
        hit = self._table_here()
        if hit is None and what == "expand":
            hit = self._table_above()
        if hit is None:
            self.notify("The cursor isn't in a table", severity="warning")
            return
        try:
            if what == "totals":
                tables.set_totals(self.book, hit, not hit.g.tot)
                self.set_message(f"{'Removed' if hit.g.tot else 'Added'} the totals row of {hit.name}")
            elif what == "convert":
                tables.convert_to_range(self.book, hit)
                self.set_message(f"Converted table {hit.name} to a normal range")
            elif what == "delete":
                tables.delete_table(self.book, hit)
                self.set_message(f"Deleted table {hit.name}")
            elif what == "expand":
                n = tables.expand_down(self.book, hit)
                hit = tables.find_table(self.book, hit.name)
                self.set_message(f"Expanded {hit.name} by {n} row{'s' if n != 1 else ''} to {hit.table.ref}")
            elif what == "select":
                self._select(hit.g.data_rect)
            elif what == "column":
                c = self.grid.active[1]
                self._select(Rect(hit.g.data_r1, c, hit.g.data_r2, c))
        except ValueError as e:
            self.notify(str(e), severity="error")
            return
        self.after_change()

    # ------------------------------------------------------------------ navigation dialogs

    def action_goto(self):
        if self.editing is not None:
            return

        def done(v):
            if not v:
                return
            target = self._resolve_goto(v.strip())
            if target is None:
                self.notify(f"Can't find {v}", severity="error", markup=False)
                return
            sheet, rect = target
            g = self.grid
            if sheet is not g.sheet:
                g.show_sheet(sheet)
            self._select(rect)
            self.after_change(layout=True)

        self.push_screen(InputDialog("Go to", "Cell, range or name (e.g. B12, Sheet2!A1:C9):", ""), done)

    def _resolve_goto(self, text: str):
        sheet = self.grid.sheet
        if "!" in text:
            name, _, ref = text.rpartition("!")
            name = name.strip("'").replace("''", "'")
            sheet = self.book.sheet_by_name(name)
            if sheet is None:
                return None
            text = ref
        from ..model.refs import parse_range

        rect = parse_range(text.replace("$", ""))
        if rect is not None:
            return sheet, rect
        ast = self.book.resolve_name(text, sheet)
        from ..formula.parser import RefNode, StructRefNode, parse

        if ast is None and "[" in text:
            try:
                ast = parse("=" + text)
            except (FormulaSyntaxError, Unsupported):
                ast = None
        if isinstance(ast, RefNode):
            s = sheet if ast.sheet is None else self.book.sheet_by_name(ast.sheet)
            if s is not None:
                return s, Rect(ast.r1, ast.c1, min(ast.r2, MAX_ROW), ast.c2)
        if isinstance(ast, StructRefNode):
            r, c = self.grid.active
            res = tables.resolve(self.book, ast.ref, sheet, r, c)
            if isinstance(res, tuple):
                s, r1, c1, r2, c2 = res
                return s, Rect(r1, c1, r2, c2)
        return None

    def action_find(self, replace: bool = False):
        if self.editing is not None:
            return
        self._find_state = None
        self.push_screen(FindDialog(replace=replace))

    def action_replace(self):
        self.action_find(replace=True)

    def _cell_search_text(self, sheet, r, c, formulas: bool) -> str:
        if formulas:
            t = sheet.input_text(r, c)
            if t:
                return t
        v = self.book.get_value(sheet, r, c)
        if v is None:
            return ""
        return format_value(v, sheet.number_format(r, c), self.book.epoch1904)[0]

    def _matcher(self, text: str, case: bool, whole: bool):
        if any(ch in text for ch in "*?~"):
            rx = wildcard_regex(text)
            if case:
                rx = re.compile(rx.pattern, re.S)
            return (lambda s: rx.fullmatch(s) is not None) if whole else (lambda s: rx.search(s) is not None)
        if not case:
            low = text.lower()
            return (lambda s: s.lower() == low) if whole else (lambda s: low in s.lower())
        return (lambda s: s == text) if whole else (lambda s: text in s)

    def find_next(self, text: str, case: bool, whole: bool, formulas: bool, direction: int = 1):
        g = self.grid
        sheet = g.sheet
        match = self._matcher(text, case, whole)
        keys = sorted(k for k, cell in sheet.ws._cells.items() if cell._value is not None)
        if not keys:
            return None
        cur = g.active
        order = keys if direction > 0 else list(reversed(keys))
        after = [k for k in order if (k > cur if direction > 0 else k < cur)]
        before = [k for k in order if (k <= cur if direction > 0 else k >= cur)]
        for r, c in after + before:
            if match(self._cell_search_text(sheet, r, c, formulas)):
                g.set_cursor(r, c)
                return f"Found in {addr(r, c)}"
        return None

    def replace_current(self, replacement: str, text: str, case: bool, whole: bool, formulas: bool) -> str:
        g = self.grid
        sheet = g.sheet
        r, c = g.active
        src = sheet.input_text(r, c)
        match = self._matcher(text, case, whole)
        if src and match(src if formulas or not sheet.is_formula(r, c) else ""):
            new = _replace_text(src, text, replacement, case, whole)
            try:
                self.book.set_input(sheet, r, c, new)
            except FormulaSyntaxError as e:
                return f"Can't replace in {addr(r, c)}: {e}"
            self.after_change()
        found = self.find_next(text, case, whole, formulas)
        return found or "No more matches"

    def replace_all(self, replacement: str, text: str, case: bool, whole: bool, formulas: bool) -> int:
        g = self.grid
        sheet = g.sheet
        sel = g.selection
        limit = sel if sel.rows * sel.cols > 1 else None
        match = self._matcher(text, case, whole)
        count = 0
        with self.book.transaction("Replace all", (sheet.name, sel)):
            for (r, c), cell in sorted(sheet.ws._cells.items()):
                if cell._value is None or (limit is not None and not limit.contains(r, c)):
                    continue
                if sheet.is_formula(r, c) and not formulas:
                    continue
                src = sheet.input_text(r, c)
                if src and match(src):
                    try:
                        self.book.set_input(sheet, r, c, _replace_text(src, text, replacement, case, whole))
                        count += 1
                    except FormulaSyntaxError:
                        pass
        self.after_change()
        return count

    # ------------------------------------------------------------------ pipe to a command

    def pipe_dialog(self, value: str = ""):
        if not self._need_grid():
            return
        self.push_screen(InputDialog("Pipe to command", "Shell command (its stdin gets the selection, or the "
                                     "file path if nothing is selected):", value,
                                     placeholder="e.g. less,  -x xlsx2csv - | less,  -r sort -n",
                                     help_text=pipe.USAGE),
                         lambda v: self.pipe(v) if v and v.strip() else None)

    def pipe(self, text: str):
        """Send the selection (or the workbook) to a shell command; see termse/ui/pipe.py."""
        if self.editing is not None and not self.commit_edit(move=None):
            return
        if self.book is None:
            return
        try:
            opts = pipe.parse(text)
        except ValueError as e:
            self.notify(str(e), severity="error", markup=False)
            return
        book, g = self.book, self.grid
        sheet, sel = g.sheet, g.selection
        rect = book.clip(sheet, sel) if pipe.has_selection(sheet, sel) else None
        try:
            data, fmt = pipe.payload(book, sheet, rect, opts, cursor=g.active)
        except ValueError as e:
            self.notify(str(e), severity="error", markup=False)
            return
        except Exception as e:  # noqa: BLE001 - e.g. writing the xlsx failed
            self.notify(f"pipe: couldn't prepare the data: {e}", severity="error", markup=False)
            return
        env = pipe.environment(book, sheet, rect, fmt)
        note = " (unsaved changes aren't in the file)" if fmt == "path" and book.modified else ""
        if not (opts.background or opts.replace):
            try:
                with self.suspend():
                    rc = pipe.run_in_terminal(opts.command, data, env, wait=not opts.silent)
            except SuspendNotSupported:
                pass  # no terminal to hand over (e.g. tests): run it in the background instead
            except OSError as e:
                self.notify(f"pipe: {e}", severity="error", markup=False)
                return
            else:
                self.refresh()
                self.set_message(f"{opts.command}: exit {rc}{note}")
                return
        self.set_message(f"Running {opts.command}…{note}")
        target = (book, sheet, rect if rect is not None else Rect(*g.active, *g.active))
        self.run_worker(partial(self._pipe_worker, opts, data, env, target), thread=True, group="pipe",
                        exit_on_error=False)

    def _pipe_worker(self, opts, data, env, target, reading=False):
        try:
            result = pipe.run_captured(opts.command, data, env)
        except OSError as e:
            result = (-1, "", str(e))
        self.call_from_thread(self._pipe_done, opts, result, target, reading)

    def shell(self, cmd: str):
        """Run a shell command in the terminal (vi's :!cmd), with the TSE_* variables set."""
        if self.editing is not None and not self.commit_edit(move=None):
            return
        cmd = cmd.strip()
        if not cmd:
            self.notify("!: no command given", severity="error", markup=False)
            return
        env = self._shell_env()
        try:
            with self.suspend():
                rc = pipe.run_in_terminal(cmd, None, env)
        except SuspendNotSupported:  # no terminal to hand over (e.g. tests): run it in the background
            self.set_message(f"Running {cmd}…")
            self.run_worker(partial(self._pipe_worker, pipe.PipeOptions(cmd), b"", env, None), thread=True,
                            group="pipe", exit_on_error=False)
        except OSError as e:
            self.notify(f"!: {e}", severity="error", markup=False)
        else:
            self.refresh()
            self.set_message(f"{cmd}: exit {rc}")

    def read_command(self, cmd: str):
        """Write a shell command's output (tab separated) into the sheet at the cursor (vi's :r! cmd)."""
        if self.editing is not None and not self.commit_edit(move=None):
            return
        if self.book is None:
            return
        cmd = cmd.strip()
        if not cmd:
            self.notify("r!: no command given", severity="error", markup=False)
            return
        g = self.grid
        self.set_message(f"Running {cmd}…")
        target = (self.book, g.sheet, Rect(*g.active, *g.active))
        self.run_worker(partial(self._pipe_worker, pipe.PipeOptions(cmd, replace=True), b"", self._shell_env(),
                                target, True), thread=True, group="pipe", exit_on_error=False)

    def _shell_env(self) -> dict[str, str]:
        book, g = self.book, self.grid
        if book is None:
            return dict(os.environ)
        sel = g.selection
        rect = book.clip(g.sheet, sel) if pipe.has_selection(g.sheet, sel) else None
        return pipe.environment(book, g.sheet, rect, "")

    def _pipe_done(self, opts, result, target, reading=False):
        rc, out, err = result
        cmd = opts.command
        if rc != 0:
            msg = f"{cmd}: exit {rc}"
            if err.strip():
                msg += "\n" + "\n".join(err.strip().splitlines()[-8:])
            self.notify(msg, severity="error", timeout=10, markup=False)
            self.set_message(f"{cmd}: exit {rc}" + ("; nothing changed" if opts.replace else ""))
            return
        if not opts.replace:
            self.set_message(f"{cmd}: {pipe.summary(rc, out, err)}")
            return
        book, sheet, rect = target
        if self.book is not book or sheet not in book.sheets:
            self.notify(f"{cmd}: the workbook changed while it ran; output not written", severity="warning",
                        markup=False)
            return
        rows = pipe.parse_output(out, csv_mode=opts.fmt == "csv")
        if reading and not rows:
            self.set_message(f"{cmd} printed nothing")
            return
        label = f"Read from {cmd}" if reading else f"Pipe through {cmd}"
        with book.transaction(label, (sheet.name, rect)):
            if rect.rows * rect.cols > 1:
                book.clear(sheet, rect)
            dest = book.paste_rows(sheet, rect.r1, rect.c1, rows, label) if rows else rect
        if self.grid.sheet is not sheet:
            self.grid.show_sheet(sheet)
        if self.vi is not None:
            self.vi.visual = None
        self._select(dest)
        if reading:
            self.set_message(f"Read {dest.a1()} from {cmd}")
        else:
            self.set_message(f"Replaced {rect.a1()} with the output of {cmd}" if rows
                             else f"{cmd} printed nothing; cleared {rect.a1()}")
        self.after_change()

    # ------------------------------------------------------------------ files

    def action_save(self):
        if self.editing is not None and not self.commit_edit(move=None):
            return
        book = self.book
        if book.path is None:
            self.action_save_as()
            return
        self._save_to(book.path)

    def _save_to(self, path: str, confirmed: bool = False, then=None):
        """Save to path, asking first when that loses something; then() runs after a successful save."""
        book = self.book
        ext = os.path.splitext(path)[1].lower()
        same_file = book.path is not None and os.path.abspath(path) == os.path.abspath(book.path)
        if not confirmed and same_file and book.warnings and path not in self.ack_warnings and os.path.exists(path):
            def done(choice):
                if choice == "overwrite":
                    self.ack_warnings.add(path)
                    self._save_to(path, confirmed=True, then=then)
                elif choice == "copy":
                    base, e = os.path.splitext(path)
                    self.action_save_as(default=base + " (tse)" + (e if e in xlsx.EXCEL_EXTS else ".xlsx"))

            self.push_screen(ChoiceDialog(
                "Save", "This file contains things tse can't write back:\n  • " + "\n  • ".join(book.warnings)
                + "\n\nOverwriting will remove them. Save a copy instead?",
                [("copy", "Save &copy…"), ("overwrite", "&Overwrite"), ("cancel", "Cancel")], default="copy"), done)
            return
        if not confirmed and ext in xlsx.TEXT_EXTS and (len(book.sheets) > 1 or any(s.formulas for s in book.sheets)):
            def done(choice):
                if choice == "ok":
                    self._save_to(path, confirmed=True, then=then)

            self.push_screen(ChoiceDialog(
                "Save as CSV", "CSV keeps only the current sheet's displayed values — formulas, formatting and "
                               "other sheets are not saved. Continue?",
                [("ok", "&Save CSV"), ("cancel", "Cancel")], default="ok"), done)
            return
        try:
            xlsx.save(book, path, active_sheet=self.grid.sheet, cursor=self.grid.active)
        except Exception as e:  # noqa: BLE001
            self.notify(f"Save failed: {e}", severity="error", timeout=10)
            return
        if ext in xlsx.TEXT_EXTS:
            book.path = path
        self.sub_title = os.path.basename(path)
        self.set_message(f"Saved {path}")
        self.after_change()
        if then is not None:
            then()

    def action_save_as(self, default: str | None = None):
        if self.editing is not None and not self.commit_edit(move=None):
            return
        book = self.book
        if default is None:
            default = book.path or os.path.join(os.getcwd(), "Book1.xlsx")

        def done(v):
            if not v:
                return
            path = os.path.abspath(os.path.expanduser(v.strip()))
            if not os.path.splitext(path)[1]:
                path += ".xlsx"
            if os.path.isdir(path):
                self.notify("That's a folder", severity="error")
                return
            original = book.path

            def saved():
                if path != original:
                    book.warnings = []  # they were about the file we loaded, which is untouched

            if os.path.exists(path) and path != book.path:
                def ok(choice):
                    if choice == "yes":
                        self._save_to(path, then=saved)

                self.push_screen(ChoiceDialog("Replace file?", f"{path} already exists. Replace it?",
                                              [("yes", "&Replace"), ("no", "Cancel")], default="no"), ok)
                return
            self._save_to(path, then=saved)

        self.push_screen(InputDialog("Save as", "File name (.xlsx, .xlsm or .csv) — Tab completes paths:",
                                     default, path=True), done)

    def _confirm_discard(self, then):
        if self.book is None or not self.book.modified:
            then()
            return

        def done(choice):
            if choice == "save":
                self.action_save()
                if not self.book.modified:
                    then()
            elif choice == "discard":
                then()

        name = os.path.basename(self.book.path) if self.book.path else "this workbook"
        self.push_screen(ChoiceDialog("Unsaved changes", f"Save changes to {name}?",
                                      [("save", "&Save"), ("discard", "&Don't save"), ("cancel", "Cancel")],
                                      default="save"), done)

    def action_open(self):
        if self.editing is not None:
            return

        def open_path(v):
            if not v:
                return
            path = os.path.abspath(os.path.expanduser(v.strip()))
            if not os.path.exists(path):
                self.notify(f"No such file: {path}", severity="error")
                return
            self._confirm_discard(lambda: self._open(path))

        start = os.path.dirname(self.book.path) + os.sep if self.book and self.book.path else os.getcwd() + os.sep
        self.push_screen(InputDialog("Open", "File (.xlsx, .xlsm, .csv) — Tab completes paths:", start, path=True),
                         open_path)

    def _open(self, path: str):
        self.set_message(f"Opening {os.path.basename(path)}…")
        self.load_file(path)

    def action_new(self):
        if self.editing is not None:
            return
        self._confirm_discard(lambda: (self._set_book(xlsx.new_workbook()), self.set_message("New workbook")))

    def action_quit_app(self):
        if self.editing is not None:
            self.cancel_edit()
        self._confirm_discard(self.exit)

    def action_help(self):
        self.push_screen(HelpScreen(vi=self.vi is not None, extra=self.keymap.help_text(self.vi is not None)))

    # ------------------------------------------------------------------ user key mappings

    def _keymap_errors(self):
        if self.keymap.errors:
            self.notify("Problems in the key mappings (" + settings.path() + "):\n"
                        + "\n".join(self.keymap.errors), severity="warning", timeout=10, markup=False)

    def reload_keymap(self):
        self.keymap = keymap.Keymap.from_settings(settings.load())
        if self.vi is not None:
            self.vi.mbuf.clear()
        self._keymap_errors()
        n = len(self.keymap)
        self.set_message(f"Loaded {n} key mapping{'s' if n != 1 else ''}")

    def run_mapped(self, spec: str):
        """Run what a user key mapping names: a command palette entry by title, or a : command."""
        if spec.startswith(":"):
            if self.vi is None:
                self.notify(f"{spec}: : commands need vi keys", severity="error", markup=False)
            else:
                self.vi.ex(spec[1:])
            return
        want = keymap.normalize_title(spec)
        for cmd in self.get_system_commands(self.screen):
            if keymap.normalize_title(cmd.title) == want:
                result = cmd.callback()
                if inspect.isawaitable(result):
                    self.run_worker(result)
                return
        self.notify(f"No command \"{spec}\" here (key mappings name command palette entries)",
                    severity="warning", markup=False)

    # ------------------------------------------------------------------ vi keys

    def set_vi(self, on: bool, save: bool = True):
        """Switch between vi-style and Excel-style keys (and remember the choice)."""
        if on and self.vi is None:
            self.vi = ViKeys(self)
        elif not on and self.vi is not None:
            self.vi.exit_visual(collapse=False)
            self.vi = None
        if save:
            settings.update(keys="vi" if on else "excel")
        self.refresh_bindings()
        self.set_message("Vi keys on — press F1 for the list, :set novi to turn them off" if on
                         else "Excel keys on")

    def check_action(self, action: str, parameters) -> bool | None:
        if action in ("quit_app", "command_palette") and type(self.focused).__name__ == "TermView":
            return False  # Ctrl+Q / Ctrl+P belong to the editor running in the pane
        if action == "menu_move":
            return self._menu() is not None
        if action in ("vi_search", "vi_command"):
            return self.vi is not None
        if action == "find" and self.vi is not None:
            return False  # Ctrl+F pages down in vi mode; the footer shows / instead
        return True

    def _menu(self):
        """The open command palette, or the focused list widget, that ctrl+j/k/n/p should move in."""
        if CommandPalette.is_open(self):
            return self.screen
        if self.editing is not None and self.popup.listing:
            return self.popup
        w = self.focused
        return w if isinstance(w, (OptionList, DataTable, ListView)) else None

    async def action_menu_move(self, d: int):
        m = self._menu()
        if isinstance(m, CommandPalette):  # what its own down/up bindings run
            await self.run_action("cursor_down" if d > 0 else "command_list('cursor_up')", m)
        elif isinstance(m, CompletionPopup):
            m.move(d)
        elif m is not None:
            m.action_cursor_down() if d > 0 else m.action_cursor_up()

    def action_vi_search(self):
        if self.vi is not None and self._need_grid():
            self.vi.search_prompt(1)

    def action_vi_command(self):
        if self.vi is not None and self._need_grid():
            self.vi.command_prompt()

    def action_toggle_paper(self):
        g = self.grid
        g.set_palette(LIGHT if g.palette is DARK else DARK)

    # ------------------------------------------------------------------ command palette

    def get_system_commands(self, screen):
        if self.book is None or self.editing is not None:
            yield from super().get_system_commands(screen)
            return
        C = SystemCommand
        yield C("Save", "Save the workbook (Ctrl+S)", self.action_save)
        yield C("Save as…", "Save under a new name or format (F12)", self.action_save_as)
        yield C("Open…", "Open a workbook (Ctrl+O)", self.action_open)
        yield C("New workbook", "Start a blank workbook (Ctrl+N)", self.action_new)
        yield C("Insert rows", "Insert rows above the selection", lambda: self._do_row_col("insert", "row"))
        yield C("Insert columns", "Insert columns left of the selection", lambda: self._do_row_col("insert", "col"))
        yield C("Delete rows", "Delete the selected rows", lambda: self._do_row_col("delete", "row"))
        yield C("Delete columns", "Delete the selected columns", lambda: self._do_row_col("delete", "col"))
        yield C("Column width…", "Set the width of the selected columns", self.set_width_dialog)
        yield C("Autofit column width", "Fit selected columns to their contents", self.autofit)
        yield C("Dump sizes into cells",
                "Write column widths (one-row selection) or row heights (one-column selection) "
                "into the selected cells", self.dump_sizes)
        yield C("Set sizes from cells",
                "Set column widths (one-row selection) or row heights (one-column selection) "
                "from the numbers in the selected cells", self.set_sizes)
        yield C("Hide columns", "Hide the selected columns", lambda: self.hide("col", True))
        yield C("Unhide columns", "Unhide columns within the selection", lambda: self.hide("col", False))
        yield C("Hide rows", "Hide the selected rows", lambda: self.hide("row", True))
        yield C("Unhide rows", "Unhide rows within the selection", lambda: self.hide("row", False))
        yield C("Group rows", "Group the selected rows so they can be collapsed (Alt+Shift+Right)",
                lambda: self.group_selection("row"))
        yield C("Group columns", "Group the selected columns so they can be collapsed (Alt+Shift+Right)",
                lambda: self.group_selection("col"))
        yield C("Ungroup rows", "Remove the selected rows from their group (Alt+Shift+Left)",
                lambda: self.group_selection("row", ungroup=True))
        yield C("Ungroup columns", "Remove the selected columns from their group (Alt+Shift+Left)",
                lambda: self.group_selection("col", ungroup=True))
        yield C("Collapse group", "Hide the detail of the group at the cursor (Alt+Shift+Up)",
                lambda: self.action_outline(True))
        yield C("Expand group", "Show the detail of the collapsed group at the cursor (Alt+Shift+Down)",
                lambda: self.action_outline(False))
        yield C("Collapse all groups", "Collapse every grouped row and column on this sheet",
                lambda: self.outline_all(True))
        yield C("Expand all groups", "Expand every grouped row and column on this sheet",
                lambda: self.outline_all(False))
        yield C("Show or hide outline symbols", "Toggle the group bars and [+]/[-] buttons",
                self.toggle_outline_symbols)
        yield C("Number format…", "Choose or type a number format", self.number_format_dialog)
        for name, fmt in NUMBER_FORMATS:
            yield C(f"Format as {name}", fmt, lambda f=fmt: self.apply_number_format(f))
        yield C("Cycle number format", "Next format in the cycle: dollars, thousands, millions (Alt+F)",
                lambda: self.action_cycle_format(1))
        yield C("Cycle number format backward", "Previous format in the cycle (Alt+Shift+F)",
                lambda: self.action_cycle_format(-1))
        yield C("Increase decimals", "Show one more decimal place", lambda: self.change_decimals(1))
        yield C("Decrease decimals", "Show one less decimal place", lambda: self.change_decimals(-1))
        yield C("Bold", "Toggle bold (Ctrl+B)", lambda: self.action_font("bold"))
        yield C("Italic", "Toggle italic (Ctrl+I / Alt+I)", lambda: self.action_font("italic"))
        yield C("Underline", "Toggle underline (Ctrl+U)", lambda: self.action_font("underline"))
        yield C("Strikethrough", "Toggle strikethrough", lambda: self.action_font("strike"))
        yield C("Align left", "Left-align cells", lambda: self.align("left"))
        yield C("Align center", "Center cells", lambda: self.align("center"))
        yield C("Align right", "Right-align cells", lambda: self.align("right"))
        yield C("Align general", "Default alignment (numbers right, text left)", lambda: self.align(None))
        yield C("Fill color…", "Background color of the selected cells", lambda: self.color_dialog("fill"))
        yield C("Font color…", "Text color of the selected cells", lambda: self.color_dialog("font"))
        yield C("Clear formats", "Remove formatting and contents of the selection", self.clear_formats)
        yield C("Sort ascending", "Sort the selection (or current region) by the active column, A→Z",
                lambda: self.sort_selection(False))
        yield C("Sort descending", "Sort the selection (or current region) by the active column, Z→A",
                lambda: self.sort_selection(True))
        yield C("Filter: toggle filter buttons", "Add filter buttons to the current region or table, or remove "
                "them (Alt+L / Ctrl+Shift+L)", self.action_toggle_filter)
        yield C("Filter: filter by selected cell's value", "Show only rows with the same value in this column",
                self.filter_by_value)
        if self._filter_here() is not None or autofilter.sheet_filter(self.book, self.grid.sheet) is not None:
            yield C("Filter: open column filter", "The filter dropdown of the column at the cursor (Alt+Down)",
                    self.action_filter_menu)
            yield C("Filter: clear filter from column", "Remove this column's criteria", self.clear_column_filter)
            yield C("Filter: clear all filters", "Show every row of the filtered list", self.clear_filters)
            yield C("Filter: reapply", "Filter again after editing the data (Ctrl+Alt+L)",
                    self.action_reapply_filter)
        yield C("Freeze panes at cursor", "Keep rows above and columns left of the cursor visible",
                lambda: self.freeze("cursor"))
        yield C("Freeze top row", "Keep row 1 visible", lambda: self.freeze("row"))
        yield C("Freeze first column", "Keep column A visible", lambda: self.freeze("col"))
        yield C("Unfreeze panes", "Remove frozen panes", lambda: self.freeze(None))
        yield C("Go to sheet…", "Pick a sheet from a list of all sheets", self.goto_sheet)
        yield C("Add sheet", "Insert a new sheet after this one", self.action_add_sheet)
        yield C("Rename sheet…", "Rename the current sheet", self.action_rename_sheet)
        yield C("Delete sheet", "Delete the current sheet", self.action_delete_sheet)
        yield C("Move sheet left", "Move the current sheet one place left", lambda: self.move_sheet(-1))
        yield C("Move sheet right", "Move the current sheet one place right", lambda: self.move_sheet(1))
        yield C("Hide sheet", "Hide the current sheet", self.hide_sheet)
        yield C("Unhide all sheets", "Show hidden sheets", self.unhide_sheets)
        yield C("Recalculate all", "Recompute every formula (F9)", self.action_recalc)
        yield C("Name manager…", "List, create, edit and delete named ranges (Ctrl+F3)", self.action_name_manager)
        yield C("Text boxes…", "List the text boxes in this file and show their text (Alt+F10)",
                self.action_text_boxes)
        yield C("Define name…", "Name the current selection (or type a name in the address box)",
                self.action_define_name)
        yield C("Fit named range to data", "Grow or shrink the named range at the cursor (or one you pick) "
                "to end where its data does", self.fit_name_command)
        yield C("Create table…", "Make the selection (or the data around the cursor) a table (Ctrl+T)",
                self.create_table_dialog)
        here = self._table_here()
        if here is not None or self._table_above() is not None:
            yield C("Table: expand down to data", "Grow the table over the filled rows just below it",
                    lambda: self.table_command("expand"))
        if here is not None:
            yield C("Table settings…", "Rename or resize the table at the cursor, totals row (Ctrl+T)",
                    self.edit_table_dialog)
            yield C("Table: toggle totals row", "Show or hide the totals row below the table",
                    lambda: self.table_command("totals"))
            yield C("Table: select data", "Select the data rows of the table at the cursor",
                    lambda: self.table_command("select"))
            yield C("Table: select column", "Select the data of the table column at the cursor",
                    lambda: self.table_command("column"))
            yield C("Table: convert to range", "Remove the table but keep its cells; table references "
                    "in formulas become normal references", lambda: self.table_command("convert"))
            yield C("Table: delete", "Delete the table at the cursor and its contents",
                    lambda: self.table_command("delete"))
        yield C("Undo history…", "Browse the undo tree and go back to any earlier state, including "
                "edits that were undone and then replaced (Alt+Z)", self.action_undo_tree)
        yield C("Trace precedents", "Highlight and list the cells the selection's formulas use; "
                "again: the next level (Alt+P)", lambda: self.action_trace(audit.PRECEDENTS))
        yield C("Trace dependents", "Highlight and list the formulas that use the selection; "
                "again: the next level (Alt+D)", lambda: self.action_trace(audit.DEPENDENTS))
        yield C("Trace all precedents", "Trace precedents through every level (Alt+Shift+P)",
                lambda: self.action_trace(audit.PRECEDENTS, True))
        yield C("Trace all dependents", "Trace dependents through every level (Alt+Shift+D)",
                lambda: self.action_trace(audit.DEPENDENTS, True))
        yield C("Next traced cell", "Go to the next entry of the trace list (F8)", lambda: self.action_qf_step(1))
        yield C("Previous traced cell", "Go to the previous entry of the trace list (Shift+F8)",
                lambda: self.action_qf_step(-1))
        yield C("Show trace list", "Open the list of traced cells below the grid (Alt+Q)", self.qf_open)
        yield C("Hide trace list", "Close the list of traced cells (the highlighting stays)", self.qf_close)
        yield C("Clear trace", "Remove the trace highlighting and list (Esc)", self.clear_trace)
        yield C("Go to…", "Jump to a cell, range or name (Ctrl+G)", self.action_goto)
        yield C("Find…", "Find text (Ctrl+F)", self.action_find)
        yield C("Replace…", "Find and replace (Ctrl+H)", self.action_replace)
        yield C("Pipe to command…", "Send the selection, or the workbook's file path, to a shell command "
                "(:pipe; -x sends the workbook, -r puts the output back)", self.pipe_dialog)
        yield C("Toggle light or dark grid", "Switch between a dark grid and a white paper-like grid",
                self.action_toggle_paper)
        if self.vi is None:
            yield C("Use vi keys", "hjkl to move, i to edit, : commands, / to search (remembered)",
                    lambda: self.set_vi(True))
        else:
            yield C("Use Excel keys", "Typing replaces the cell, arrows move (remembered)",
                    lambda: self.set_vi(False))
        yield C("Keyboard help", "Show keyboard shortcuts (F1)", self.action_help)
        yield C("Reload key mappings", f"Re-read \"keymap\" from {settings.path()}", self.reload_keymap)
        yield from super().get_system_commands(screen)


# ---------------------------------------------------------------------- helpers


def inp_is_formula(text: str) -> bool:
    return text.startswith("=")


def _autoclose(text: str) -> str:
    depth = 0
    in_str = False
    for ch in text:
        if ch == '"':
            in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
    if in_str:
        text += '"'
    if depth > 0:
        text += ")" * depth
    return text


def _replace_text(src: str, find: str, repl: str, case: bool, whole: bool) -> str:
    if whole:
        return repl
    if any(ch in find for ch in "*?~"):
        rx = wildcard_regex(find)
        if case:
            rx = re.compile(rx.pattern, re.S)
        return rx.sub(lambda m: repl, src)
    flags = 0 if case else re.I
    return re.sub(re.escape(find), lambda m: repl, src, flags=flags)


def _validate_float(lo: float, hi: float):
    def v(text):
        try:
            x = float(text)
        except ValueError:
            return "Enter a number"
        if not lo <= x <= hi:
            return f"Enter a number between {lo:g} and {hi:g}"
        return None

    return v


def _adjust_decimals(fmt: str, delta: int, value) -> str:
    if fmt in ("General", "", None):
        if isinstance(value, float) and not value.is_integer():
            s = f"{value:.10g}"
            cur = len(s.split(".")[1]) if "." in s else 0
        else:
            cur = 0
        n = max(0, cur + delta)
        return "0" + ("." + "0" * n if n else "")
    sections = fmt.split(";")
    out = []
    for sec in sections:
        m = re.search(r"0(\.0*)?(?=[^0]*$)|0(\.0+)?", sec)
        if "." in sec:
            i = sec.index(".")
            j = i + 1
            while j < len(sec) and sec[j] == "0":
                j += 1
            n = (j - i - 1) + delta
            sec = sec[:i] + ("." + "0" * n if n > 0 else "") + sec[j:]
        elif delta > 0 and m:
            k = sec.rfind("0")
            sec = sec[:k + 1] + "." + "0" * delta + sec[k + 1:]
        out.append(sec)
    return ";".join(out)
