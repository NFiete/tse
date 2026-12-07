"""Tracing formula precedents and dependents (formula auditing).

A Trace starts from a selection and grows one level at a time: level 1 holds what the
selection's formulas refer to (precedents) or the formulas that refer to the selection
(dependents), level 2 does the same for the formulas found at level 1, and so on. Entries are a
snapshot; editing the workbook doesn't update them.
"""
from __future__ import annotations

from dataclasses import dataclass

from ..formula import evaluator as ev
from .refs import MAX_ROW, Rect, quote_sheet

PRECEDENTS = "precedents"
DEPENDENTS = "dependents"

MAX_LEVELS = 100
MAX_ENTRIES = 10_000
_DYNAMIC_FUNCS = {"INDIRECT", "OFFSET"}


@dataclass(frozen=True)
class Entry:
    sheet: object
    rect: Rect
    level: int

    def label(self, home=None) -> str:
        """The entry's address, with its sheet unless that is `home`."""
        a = self.rect.a1()
        return a if self.sheet is home else f"{quote_sheet(self.sheet.name)}!{a}"


class Trace:
    def __init__(self, book, kind: str, sheet, rect: Rect):
        self.book = book
        self.kind = kind
        self.sheet = sheet
        self.rect = rect
        self.levels: list[list[Entry]] = []
        self.entries: list[Entry] = []
        self.notes: list[str] = []
        self._listed: set = set()  # (sheet, Rect) already in the list
        self._expanded: set = set()  # formula keys whose precedents/dependents were taken
        self._dynamic: list[str] = []
        self.capped = False
        # Formulas in the origin selection (precedents traces only)
        self.origin_keys: list[tuple] = self._formulas_in(sheet, rect) if kind == PRECEDENTS else []
        self._frontier: list = list(self.origin_keys) if kind == PRECEDENTS else [(sheet, rect)]

    # ------------------------------------------------------------------ queries

    def same_origin(self, kind: str, sheet, rect: Rect) -> bool:
        return kind == self.kind and sheet is self.sheet and rect == self.rect

    # ------------------------------------------------------------------ growing

    def extend(self) -> int:
        """Add the next level. Returns the number of entries added (0: nothing more to trace)."""
        if not self._frontier or len(self.levels) >= MAX_LEVELS:
            return 0
        level = len(self.levels) + 1
        if self.kind == PRECEDENTS:
            found = self._precedents_of(self._frontier)
        else:
            found = self._dependents_of(self._frontier)
        room = MAX_ENTRIES - len(self.entries)
        if len(found) > room:
            found = found[:room]
            self.capped = True
        order = {id(s): i for i, s in enumerate(self.book.sheets)}
        found.sort(key=lambda e: (order.get(id(e[0]), 1 << 30), e[1].r1, e[1].c1, e[1].r2, e[1].c2))
        entries = [Entry(s, rect, level) for s, rect in found]
        if not entries:
            self._frontier = []
            return 0
        self.levels.append(entries)
        self.entries.extend(entries)
        if self.capped:
            self._frontier = []
        elif self.kind == PRECEDENTS:
            nxt = []
            for e in entries:
                nxt.extend(self._formulas_in(e.sheet, e.rect))
            self._frontier = nxt
        else:
            self._frontier = [(e.sheet, e.rect) for e in entries]
        self._update_notes()
        return len(entries)

    def extend_all(self) -> int:
        """Add every remaining level. Returns the number of entries added."""
        total = 0
        while True:
            n = self.extend()
            if not n:
                break
            total += n
        if self._frontier and len(self.levels) >= MAX_LEVELS:
            self.capped = True
            self._update_notes()
        return total

    def _update_notes(self):
        notes = []
        if self._dynamic:
            cells = ", ".join(self._dynamic[:3]) + ("…" if len(self._dynamic) > 3 else "")
            notes.append(f"references made by INDIRECT/OFFSET aren't traced ({cells})")
        if self.capped:
            notes.append(f"stopped after {len(self.entries):,} entries" if len(self.entries) >= MAX_ENTRIES
                         else f"stopped after {MAX_LEVELS} levels")
        self.notes = notes

    # ------------------------------------------------------------------ precedents

    def _formulas_in(self, sheet, rect: Rect) -> list[tuple]:
        """Formula keys (sheet, r, c) inside rect, counting a spilled cell through its anchor."""
        if sheet not in self.book.sheets:
            return []
        out = []
        formulas = sheet.formulas
        if rect.rows * rect.cols <= len(formulas):
            for r, c in rect.cells():
                if (r, c) in formulas:
                    out.append((sheet, r, c))
        else:
            for r, c in formulas:
                if rect.contains(r, c):
                    out.append((sheet, r, c))
        sp = sheet.spill
        if sp.anchors:
            inside = set(out)
            for anchor in sp.anchors:
                a1, b1, a2, b2 = sp.rect(anchor)
                key = (sheet, *anchor)
                if key not in inside and a1 <= rect.r2 and a2 >= rect.r1 and b1 <= rect.c2 and b2 >= rect.c1:
                    out.append(key)
        return out

    def _precedents_of(self, keys) -> list[tuple]:
        precs = self.book.graph.precedents
        found = []
        for key in keys:
            if key in self._expanded:
                continue
            self._expanded.add(key)
            sheet, r, c = key
            self._check_dynamic(sheet, r, c)
            for s, r1, c1, r2, c2 in precs.get(key, ()):
                rect = Rect.of(r1, c1, min(r2, MAX_ROW), c2)
                k = (s, rect)
                if k not in self._listed:
                    self._listed.add(k)
                    found.append(k)
        return found

    def _check_dynamic(self, sheet, r, c):
        f = sheet.formulas.get((r, c))
        if f is None or f.ast is None:
            return
        _refs, _names, funcs, dyn, _srefs = ev.analyze(f.ast)
        if dyn or funcs & _DYNAMIC_FUNCS:
            label = Entry(sheet, Rect(r, c, r, c), 0).label(self.sheet)
            self._dynamic.append(label)

    # ------------------------------------------------------------------ dependents

    def _dependents_of(self, areas) -> list[tuple]:
        graph = self.book.graph
        keys: set = set()
        for sheet, rect in areas:
            if sheet not in self.book.sheets:
                continue
            if rect.rows == 1 and rect.cols == 1:
                cell = (sheet, rect.r1, rect.c1)
                if cell in self._expanded:
                    continue
                self._expanded.add(cell)
            keys |= graph.dependents_rect(sheet, rect.r1, rect.c1, rect.r2, rect.c2)
        found = []
        for s, r, c in keys:
            k = (s, Rect(r, c, r, c))
            if k not in self._listed:
                self._listed.add(k)
                found.append(k)
        return found
