"""Piping the workbook or the selection to a shell command (`:pipe`, modelled on aerc's).

    :pipe [-bsr] [-p|-x|-c|-t|-a] <command>

With nothing selected the command reads the workbook's file path; with a range selected, the range's
displayed values as TSV. -p/-x/-c/-t/-a pick the path, the workbook as xlsx bytes, CSV, TSV or every
sheet as text instead. By default the command runs in the terminal (tse steps aside) and waits for
Enter afterwards; -s returns at once, -b runs it in the background, -r writes its output back into
the selection.
"""
from __future__ import annotations

import csv
import io
import os
import signal
import subprocess
from dataclasses import dataclass

from ..model.refs import Rect

# payload flag -> format name
FORMATS = {"p": "path", "x": "xlsx", "c": "csv", "t": "tsv", "a": "sheets"}
MODES = set("bsr")

USAGE = ("-b background  -s don't wait for Enter  -r replace the selection with the output  |  "
         "send: -p file path  -x xlsx  -c CSV  -t TSV  -a all sheets")


@dataclass
class PipeOptions:
    command: str
    fmt: str | None = None  # None: the path, or the selection as TSV
    background: bool = False
    silent: bool = False
    replace: bool = False


def parse(text: str) -> PipeOptions:
    """Split the leading flags from the command, which is kept exactly as typed."""
    opts = PipeOptions("")
    rest = text.strip()
    while rest.startswith("-"):
        tok, _, after = rest.partition(" ")
        rest = after.lstrip()
        if tok == "--":
            break
        if len(tok) == 1:
            raise ValueError("pipe: lone '-' (use -- to end the flags)")
        for ch in tok[1:]:
            if ch in FORMATS:
                if opts.fmt is not None and opts.fmt != FORMATS[ch]:
                    raise ValueError("pipe: use only one of -p -x -c -t -a")
                opts.fmt = FORMATS[ch]
            elif ch == "b":
                opts.background = True
            elif ch == "s":
                opts.silent = True
            elif ch == "r":
                opts.replace = True
            else:
                raise ValueError(f"pipe: unknown flag -{ch}  ({USAGE})")
    if not rest:
        raise ValueError("pipe: no command given")
    opts.command = rest
    return opts


def has_selection(sheet, rect: Rect) -> bool:
    """Whether more than a single cell (or a single merged cell) is selected."""
    if rect.rows * rect.cols == 1:
        return False
    mr = sheet.merged_at(rect.r1, rect.c1)
    return not (mr is not None and (mr.min_row, mr.min_col, mr.max_row, mr.max_col) == (rect.r1, rect.c1, rect.r2, rect.c2))


def payload(book, sheet, rect: Rect | None, opts: PipeOptions, cursor=None) -> tuple[bytes, str]:
    """(the bytes to send, the format name). rect is the selection, None if nothing is selected.

    Raises ValueError when there's nothing to send (the path of a workbook never saved)."""
    from ..io import csv_io, xlsx

    fmt = opts.fmt or ("tsv" if rect is not None else "path")
    if fmt == "path":
        if not book.path:
            raise ValueError("pipe: this workbook hasn't been saved; save it first, or send its "
                             "contents with -x, -c or -t")
        return (book.path + "\n").encode(), fmt
    if fmt == "xlsx":
        return xlsx.to_bytes(book, active_sheet=sheet, cursor=cursor), fmt
    if fmt == "sheets":
        parts = [f"==> {s.name} <==\n" + _tsv(book, s, _used(s)) for s in book.sheets]
        return "\n".join(parts).encode(), fmt
    area = rect if rect is not None else _used(sheet)
    text = csv_io.csv_text(book, sheet, area) if fmt == "csv" else _tsv(book, sheet, area)
    return text.encode(), fmt


def _used(sheet) -> Rect:
    return Rect(1, 1, max(sheet.max_row, 1), max(sheet.max_col, 1))


def _tsv(book, sheet, rect: Rect) -> str:
    text = book.text_of(sheet, rect)
    return text + "\n" if text else text


def environment(book, sheet, rect: Rect | None, fmt: str) -> dict[str, str]:
    env = dict(os.environ)
    env.update(TSE_FILE=book.path or "", TSE_SHEET=sheet.name, TSE_RANGE=rect.a1() if rect is not None else "",
               TSE_FORMAT=fmt)
    return env


def run_captured(cmd: str, data: bytes, env: dict) -> tuple[int, str, str]:
    """Run cmd with data on stdin, away from the terminal; (exit code, stdout, stderr)."""
    p = subprocess.run(cmd, shell=True, input=data, capture_output=True, env=env, start_new_session=True)
    return p.returncode, p.stdout.decode(errors="replace"), p.stderr.decode(errors="replace")


def run_in_terminal(cmd: str, data: bytes | None, env: dict, wait: bool = True) -> int:
    """Run cmd in the terminal (the app must be suspended) with data on stdin; data None leaves
    stdin on the terminal."""
    proc = subprocess.Popen(cmd, shell=True, stdin=None if data is None else subprocess.PIPE, env=env)
    old = signal.signal(signal.SIGINT, signal.SIG_IGN)  # Ctrl+C is for the command, not tse
    try:
        proc.communicate(data)
    finally:
        signal.signal(signal.SIGINT, old)
    rc = proc.returncode
    if wait:
        print(f"\n[{cmd}: exit {rc}] Press Enter to return to tse", end="", flush=True)
        try:
            with open("/dev/tty") as tty:
                tty.readline()
        except OSError:
            pass
    return rc


def parse_output(text: str, csv_mode: bool) -> list[list[str]]:
    """A command's output as rows of cell text (CSV, or tab separated)."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    if csv_mode:
        return [row for row in csv.reader(io.StringIO(text))]
    lines = text.split("\n")
    if lines and lines[-1] == "":
        lines.pop()
    return [ln.split("\t") for ln in lines]


def summary(rc: int, out: str, err: str) -> str:
    """One line about a finished command: its exit code and last line of output."""
    last = next((ln for ln in reversed((out or err).splitlines()) if ln.strip()), "")
    return f"exit {rc}" + (f": {last.strip()}" if last else "")
