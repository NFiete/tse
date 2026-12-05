"""Shared by the table2* scripts: reading a piped table (TSV or CSV) with its marker column,
choosing column alignment, and copying to the clipboard.

Marker column
-------------
If every non-empty cell of the first column is one of the words below, that column is read as markers
saying what each row is, and isn't drawn. Leave the marker empty for an ordinary row.

    title      the table's title (the row's cells are joined with spaces)
    subtitle   a smaller line under the title
    group      labels over groups of columns: a label covers the empty cells after it, and
               neighbouring cells with the same label merge; "-" ends a group. Several group rows
               stack, the first on top.
    header     column headings (without one, the first ordinary row is the header)
    section    a heading inside the body, spanning the table
    total      a totals row: bold, with a rule above it
    bold       an emphasised row
    note       a line under the table (also: source, footnote)
    align      per-column alignment: l, c or r (left/center/right); empty keeps the automatic choice
    skip       a row that isn't drawn (also: hide, #)

Columns that are mostly numbers are right-aligned and use tabular figures.
"""
from __future__ import annotations

import csv
import io
import os
import re
import shutil
import subprocess
import sys

MARKER_HELP = __doc__.split("Marker column", 1)[1].join(["Marker column", ""])

MARKERS = {
    "title": "title", "subtitle": "subtitle", "subhead": "subtitle",
    "group": "group", "groups": "group",
    "header": "header", "headers": "header", "head": "header",
    "section": "section",
    "total": "total", "totals": "total",
    "bold": "bold", "highlight": "bold",
    "note": "note", "notes": "note", "source": "note", "footnote": "note",
    "align": "align",
    "skip": "skip", "hide": "skip", "#": "skip",
    "body": "body", "row": "body",
}

NUM_RE = re.compile(r"""^[(\-−+]?\s*[$€£¥]?\s*[-−+]?
                        (\d{1,3}(,\d{3})+|\d+)?(\.\d+)?([eE][-+]?\d+)?
                        \s*[%‰]?\s*[kKmMbB]?\)?$""", re.X)
NEUTRAL = {"", "-", "–", "—", "n/a", "na", "#n/a", "…"}


def is_number(s: str) -> bool:
    return bool(re.search(r"\d", s)) and bool(NUM_RE.match(s.strip()))


# ---------------------------------------------------------------------------------------------- input

def read_rows(text: str, fmt: str | None) -> list[list[str]]:
    text = text.replace("\r\n", "\n").replace("\r", "\n").lstrip("﻿")
    if fmt is None:
        fmt = "tsv" if "\t" in text else "csv"
    if fmt == "tsv":
        lines = text.split("\n")
        while lines and lines[-1] == "":
            lines.pop()
        return [ln.split("\t") for ln in lines]
    return [row for row in csv.reader(io.StringIO(text))]


class Table:
    def __init__(self):
        self.title: list[str] = []
        self.subtitle: list[str] = []
        self.notes: list[str] = []
        self.groups: list[list[str]] = []
        self.header: list[list[str]] = []
        self.body: list[tuple[str, list[str]]] = []  # (kind: body|bold|total|section, cells)
        self.align: list[str] = []
        self.ncols = 0


def build_table(rows: list[list[str]], markers: bool | None, header: bool) -> Table:
    rows = [[c.strip() for c in r] for r in rows]
    if markers is None:
        firsts = [r[0].lower() for r in rows if r and r[0]]
        markers = bool(firsts) and all(f in MARKERS for f in firsts)
    t = Table()
    classified = []
    for r in rows:
        if markers:
            kind = MARKERS.get(r[0].lower(), "body") if r else "body"
            r = r[1:]
        else:
            kind = "body"
        if kind != "skip":
            classified.append((kind, r))
    grid = [r for k, r in classified if k in ("group", "header", "body", "bold", "total", "section", "align")]
    t.ncols = max((max((i + 1 for i, c in enumerate(r) if c), default=0) for r in grid), default=0)

    def pad(r):
        return (r + [""] * t.ncols)[:t.ncols]

    for kind, r in classified:
        joined = " ".join(c for c in r if c)
        if kind == "title":
            t.title.append(joined)
        elif kind == "subtitle":
            t.subtitle.append(joined)
        elif kind == "note":
            t.notes.append(joined)
        elif kind == "group":
            t.groups.append(pad(r))
        elif kind == "header":
            t.header.append(pad(r))
        elif kind == "align":
            t.align = pad(r)
        elif kind == "section":
            t.body.append(("section", [joined]))
        elif kind == "body" and not any(r):
            continue  # blank lines
        else:
            t.body.append((kind, pad(r)))
    if header and not t.header:
        i = next((i for i, (k, _) in enumerate(t.body) if k == "body"), None)
        if i is not None and i == 0:
            t.header.append(t.body.pop(0)[1])
    return t


def group_spans(row: list[str]) -> list[tuple[int, int, str]]:
    """[(first col, last col, label)] for a group row."""
    spans: list[list] = []
    for i, c in enumerate(row):
        if c == "-":
            continue
        if c == "":
            if spans and spans[-1][1] == i - 1 and row[i - 1] != "-":
                spans[-1][1] = i
            continue
        if spans and spans[-1][2] == c and spans[-1][1] == i - 1:
            spans[-1][1] = i
        else:
            spans.append([i, i, c])
    return [tuple(s) for s in spans]


# ---------------------------------------------------------------------------------------------- render


def column_aligns(t: Table) -> list[str]:
    """"l", "c" or "r" per column: mostly-numeric columns right, others left; the align row overrides."""
    aligns = []
    for c in range(t.ncols):
        vals = [r[c] for k, r in t.body if k != "section" and r[c].lower() not in NEUTRAL]
        num = sum(is_number(v) for v in vals)
        aligns.append("r" if vals and num >= 0.6 * len(vals) else "l")
        a = (t.align[c][:1].lower() if c < len(t.align) else "")
        if a in "lcr" and a:
            aligns[c] = a
    return aligns


# ---------------------------------------------------------------------------------------------- command line

def add_input_args(ap):
    """The options every table2* script takes for reading the table."""
    ap.add_argument("file", nargs="?", help="read the table from this file instead of stdin")
    fm = ap.add_mutually_exclusive_group()
    fm.add_argument("--tsv", dest="fmt", action="store_const", const="tsv", help="input is tab separated")
    fm.add_argument("--csv", dest="fmt", action="store_const", const="csv", help="input is comma separated")
    mk = ap.add_mutually_exclusive_group()
    mk.add_argument("--markers", dest="markers", action="store_const", const=True,
                    help="the first column is always the marker column")
    mk.add_argument("--no-markers", dest="markers", action="store_const", const=False,
                    help="the first column is never the marker column")
    ap.add_argument("--no-header", action="store_true", help="don't treat the first row as the header")
    ap.add_argument("-t", "--title", action="append", default=[], help="add a title line")
    ap.add_argument("-s", "--subtitle", action="append", default=[], help="add a subtitle line")
    ap.add_argument("--note", action="append", default=[], help="add a note under the table")


def read_table(o, ap, prog: str) -> Table:
    """The table from o.file or stdin, with the --title/--subtitle/--note lines added."""
    if o.file:
        with open(o.file, encoding="utf-8-sig", newline="") as fh:
            text = fh.read()
    else:
        if sys.stdin.isatty():
            ap.error("pipe a table in, or name a file")
        text = sys.stdin.buffer.read().decode("utf-8", errors="replace")
    table = build_table(read_rows(text, o.fmt), o.markers, not o.no_header)
    table.title[:0] = o.title
    table.subtitle[:0] = o.subtitle
    table.notes += o.note
    if not table.ncols:
        sys.exit(f"{prog}: the table is empty")
    return table


def copy_to_clipboard(data: bytes, mime: str | None):
    """Put data on the clipboard as mime; None means plain (UTF-8) text, offered under every text type."""
    if os.environ.get("WAYLAND_DISPLAY") and shutil.which("wl-copy"):
        cmd = ["wl-copy"] + (["--type", mime] if mime else [])
    elif os.environ.get("DISPLAY") and shutil.which("xclip"):
        cmd = ["xclip", "-selection", "clipboard"] + (["-t", mime] if mime else []) + ["-i"]
    elif sys.platform == "darwin" and mime == "image/png" and shutil.which("osascript"):
        import tempfile
        fd, path = tempfile.mkstemp(suffix=".png")
        os.write(fd, data)
        os.close(fd)
        cmd = ["osascript", "-e", f'set the clipboard to (read (POSIX file "{path}") as «class PNGf»)']
        data = b""
    else:
        raise RuntimeError("no clipboard tool found (install wl-clipboard or xclip), or use -o")
    # the clipboard tool stays running to serve the data: don't let it hold our stdout/stderr open,
    # or a caller capturing them (tse's :pipe -r/-b) would wait for it
    p = subprocess.run(cmd, input=data, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    if p.returncode:
        raise RuntimeError(f"{cmd[0]} failed (exit {p.returncode})")
