"""Editing the cell being edited in $VISUAL / $EDITOR (Ctrl+G while editing).

With pyte installed the editor runs in a terminal pane on the left of the grid, so the references
the formula highlights stay visible; each :w updates the formula bar. Without pyte, tse steps aside
and runs the editor full-screen. Either way, quitting the editor puts the text back in the formula
bar (still editing: Enter confirms); quitting with an error (vim's :cq) keeps the old text.
"""
from __future__ import annotations

import asyncio
import fcntl
import os
import re
import shlex
import signal
import struct
import subprocess
import tempfile
import termios

from rich.segment import Segment
from rich.style import Style
from textual import events
from textual.app import ComposeResult
from textual.containers import Vertical
from textual.screen import ModalScreen
from textual.strip import Strip
from textual.widget import Widget
from textual.widgets import Label

from .dialogs import DIALOG_CSS

try:
    import pyte
except ImportError:  # optional: without it the editor runs full-screen
    pyte = None


def editor_command() -> str:
    return os.environ.get("VISUAL") or os.environ.get("EDITOR") or "vi"


def write_temp(text: str) -> str:
    fd, path = tempfile.mkstemp(prefix="tse-", suffix=".txt")
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        f.write(text + "\n")
    return path


def read_temp(path: str) -> str | None:
    try:
        with open(path, encoding="utf-8") as f:
            return f.read().rstrip("\r\n")
    except (OSError, UnicodeDecodeError):
        return None


def argv_for(path: str) -> list[str]:
    """The editor command line; $EDITOR may carry arguments (`code -w`), so it goes through sh."""
    return ["/bin/sh", "-c", f"{editor_command()} {shlex.quote(path)}"]


# ------------------------------------------------------------------ keys -> bytes

_CSI_LETTER = {"up": "A", "down": "B", "right": "C", "left": "D", "home": "H", "end": "F"}
_CSI_TILDE = {"insert": 2, "delete": 3, "pageup": 5, "pagedown": 6,
              "f5": 15, "f6": 17, "f7": 18, "f8": 19, "f9": 20, "f10": 21, "f11": 23, "f12": 24}
_SS3 = {"f1": "P", "f2": "Q", "f3": "R", "f4": "S"}
_PLAIN = {"enter": "\r", "tab": "\t", "backspace": "\x7f", "escape": "\x1b", "space": " ",
          "ctrl+at": "\x00", "ctrl+space": "\x00"}
_MOD_BITS = {"shift": 1, "alt": 2, "ctrl": 4}


def key_bytes(key: str, character: str | None, app_cursor: bool = False) -> bytes | None:
    """What an xterm sends for a Textual key."""
    if key == "shift+tab":
        return b"\x1b[Z"
    if key in _PLAIN:
        return _PLAIN[key].encode()
    *mods, base = key.split("+") if key != "plus" else ["plus"]
    if not mods and character and character.isprintable():
        return character.encode()
    mod = 1 + sum(_MOD_BITS.get(m, 0) for m in mods)
    if base in _CSI_LETTER:
        if mod > 1:
            return f"\x1b[1;{mod}{_CSI_LETTER[base]}".encode()
        intro = "\x1bO" if app_cursor and base in ("up", "down", "right", "left") else "\x1b["
        return (intro + _CSI_LETTER[base]).encode()
    if base in _CSI_TILDE:
        n = _CSI_TILDE[base]
        return (f"\x1b[{n};{mod}~" if mod > 1 else f"\x1b[{n}~").encode()
    if base in _SS3:
        return (f"\x1b[1;{mod}{_SS3[base]}" if mod > 1 else f"\x1bO{_SS3[base]}").encode()
    if mods == ["alt"]:
        inner = key_bytes(base, character if character and character != base else None, app_cursor)
        if inner is None and len(base) == 1:
            inner = base.encode()
        return b"\x1b" + inner if inner else None
    if character:
        return character.encode()
    if mods == ["ctrl"] and len(base) == 1 and base.isalpha():
        return bytes([ord(base.lower()) & 0x1F])
    return None


# ------------------------------------------------------------------ output pyte can't parse

# DCS/APC/PM/SOS strings (XTGETTCAP, kitty graphics queries), which pyte would print
_STRING = rb"\x1b[P_^X](?:[^\x1b\x07]|\x1b(?!\\))*(?:\x1b\\|\x07)"
_CSI = rb"\x1b\[([<=>?]?)([0-9;:]*)([\x20-\x2f]*)([\x40-\x7e])"
_SEQ = re.compile(_STRING + b"|" + _CSI)
# an unfinished sequence at the end of a read, kept for the next one
_PARTIAL = re.compile(rb"\x1b(?:\[[<=>?]?[0-9;:]*[\x20-\x2f]*|[P_^X](?:[^\x1b\x07]|\x1b(?!\\))*)?\Z")


def _sgr(params: bytes) -> bytes | None:
    """SGR parameters pyte understands: colon sub-parameters (`4:3` undercurl, `38:2::r:g:b`) become
    plain ones and underline colors (58) go, since pyte would read their numbers as attributes."""
    parts = params.split(b";")
    out: list[bytes] = []
    i = 0
    while i < len(parts):
        p = parts[i]
        if b":" in p:
            sub = p.split(b":")
            head = sub[0]
            if head in (b"38", b"48"):
                if sub[1:2] == [b"5"] and len(sub) >= 3:
                    out += [head, b"5", sub[2] or b"0"]
                elif sub[1:2] == [b"2"] and len(sub) >= 5:
                    out += [head, b"2"] + [s or b"0" for s in sub[-3:]]
            elif head == b"4":
                out.append(b"24" if sub[1:2] == [b"0"] else b"4")
            elif head != b"58":
                out.append(head)
            i += 1
        elif p in (b"38", b"48", b"58"):
            kind = parts[i + 1] if i + 1 < len(parts) else b""
            n = 3 if kind == b"5" else 5 if kind == b"2" else 1
            if p != b"58":
                out += parts[i:i + n]
            i += n
        else:
            out.append(p)
            i += 1
    return b";".join(out) if out else None


def _clean(m: re.Match) -> bytes:
    if m.group(4) is None:  # a DCS/APC/... string
        return b""
    marker, params, inter, final = m.groups()
    if marker in (b"<", b"=", b">"):  # xterm/kitty extensions pyte misreads as SGR etc.
        return b""
    if final == b"m" and not marker and not inter and params:
        params = _sgr(params)
        return b"" if params is None else b"\x1b[" + params + b"m"
    if b":" in params:
        return b""
    return m.group(0)


class OutputFilter:
    def __init__(self):
        self.carry = b""

    def feed(self, data: bytes) -> bytes:
        data = self.carry + data
        m = _PARTIAL.search(data)
        if m and len(data) - m.start() < 4096:
            data, self.carry = data[:m.start()], data[m.start():]
        else:
            self.carry = b""
        return _SEQ.sub(_clean, data)


# ------------------------------------------------------------------ colors

_NAMES = {"brown": "yellow", "default": None}


def _color(c: str):
    if c in _NAMES:
        return _NAMES[c]
    if len(c) == 6 and all(ch in "0123456789abcdefABCDEF" for ch in c):
        return "#" + c
    if c.startswith("bright"):
        base = c[6:].lstrip("_")
        return "bright_" + _NAMES.get(base, base) if base else None
    return c


class TermView(Widget, can_focus=True):
    """A terminal running one command, drawn from a pyte screen."""

    DEFAULT_CSS = "TermView { width: 1fr; height: 1fr; background: $background; }"

    def __init__(self, argv: list[str], on_exit, **kw):
        super().__init__(**kw)
        self.argv = argv
        self.on_exit = on_exit
        self.proc: subprocess.Popen | None = None
        self.fd: int | None = None
        self.screen_ = None
        self.stream = None
        self.filter = OutputFilter()
        self._styles: dict = {}
        self._done = False

    # -------------------------------------------------------------- process

    def on_mount(self):
        self.call_after_refresh(self._start)

    def _start(self):
        w, h = max(self.size.width, 10), max(self.size.height, 3)
        view = self

        class _Screen(pyte.Screen):
            def write_process_input(self, data: str):  # answers to the program's queries
                view.send(data.encode())

        self.screen_ = _Screen(w, h)
        self.stream = pyte.ByteStream(self.screen_)
        master, slave = os.openpty()
        self._set_size(master, w, h)
        env = dict(os.environ, TERM="xterm-256color", COLORTERM="truecolor")
        env.pop("COLUMNS", None)
        env.pop("LINES", None)

        def child_setup():
            os.setsid()
            fcntl.ioctl(0, termios.TIOCSCTTY, 0)
            signal.signal(signal.SIGINT, signal.SIG_DFL)

        try:
            self.proc = subprocess.Popen(self.argv, stdin=slave, stdout=slave, stderr=slave, env=env,
                                         preexec_fn=child_setup, close_fds=True)
        except OSError as e:
            os.close(master)
            os.close(slave)
            self._finish(None, str(e))
            return
        os.close(slave)
        self.fd = master
        os.set_blocking(master, False)
        asyncio.get_running_loop().add_reader(master, self._readable)
        self.set_interval(0.2, self._poll)
        self.focus()

    @staticmethod
    def _set_size(fd: int, w: int, h: int):
        fcntl.ioctl(fd, termios.TIOCSWINSZ, struct.pack("HHHH", h, w, 0, 0))

    def _readable(self):
        try:
            data = os.read(self.fd, 65536)
        except BlockingIOError:
            return
        except OSError:  # EIO: the program and everything it started have closed the terminal
            data = b""
        if not data:
            self._close_fd()
            self._poll()
            return
        self.stream.feed(self.filter.feed(data))
        self.refresh()

    def _close_fd(self):
        if self.fd is not None:
            try:
                asyncio.get_running_loop().remove_reader(self.fd)
            except RuntimeError:
                pass
            os.close(self.fd)
            self.fd = None

    def _poll(self):
        if self._done or self.proc is None:
            return
        rc = self.proc.poll()
        if rc is not None:
            self._finish(rc)

    def _finish(self, rc, error: str | None = None):
        if self._done:
            return
        self._done = True
        self._close_fd()
        self.on_exit(rc, error)

    def send(self, data: bytes):
        if self.fd is None:
            return
        try:
            while data:
                try:
                    n = os.write(self.fd, data)
                except BlockingIOError:
                    os.set_blocking(self.fd, True)  # the program isn't keeping up: wait for it
                    try:
                        n = os.write(self.fd, data)
                    finally:
                        os.set_blocking(self.fd, False)
                data = data[n:]
        except OSError:
            pass

    def kill(self):
        if self.proc is not None and self.proc.poll() is None:
            try:
                os.killpg(self.proc.pid, signal.SIGHUP)
            except OSError:
                pass
        self._done = True
        self._close_fd()

    def on_unmount(self):
        self.kill()

    def on_resize(self, event: events.Resize):
        if self.screen_ is None:
            return
        w, h = max(event.size.width, 10), max(event.size.height, 3)
        self.screen_.resize(h, w)
        if self.fd is not None:
            self._set_size(self.fd, w, h)  # the kernel sends the program SIGWINCH
        self.refresh()

    # -------------------------------------------------------------- input

    def on_key(self, event: events.Key):
        event.stop()
        event.prevent_default()
        app_cursor = self.screen_ is not None and (1 << 5) in self.screen_.mode  # DECCKM
        data = key_bytes(event.key, event.character, app_cursor)
        if data:
            self.send(data)

    def on_paste(self, event: events.Paste):
        event.stop()
        event.prevent_default()
        text = event.text.replace("\r\n", "\r").replace("\n", "\r")
        if self.screen_ is not None and (2004 << 5) in self.screen_.mode:
            text = "\x1b[200~" + text + "\x1b[201~"
        self.send(text.encode())

    # -------------------------------------------------------------- drawing

    def _style(self, ch, cursor: bool) -> Style:
        key = (ch.fg, ch.bg, ch.bold, ch.italics, ch.underscore, ch.strikethrough, ch.reverse != cursor)
        st = self._styles.get(key)
        if st is None:
            fg, bg = _color(ch.fg), _color(ch.bg)
            try:
                extra = Style(color=fg, bgcolor=bg)
            except Exception:  # noqa: BLE001 - a color rich doesn't know
                extra = Style()
            st = self.rich_style + extra + Style(bold=ch.bold or None, italic=ch.italics or None,
                                                  underline=ch.underscore or None,
                                                  strike=ch.strikethrough or None, reverse=key[-1] or None)
            self._styles[key] = st
        return st

    def notify_style_update(self):
        self._styles.clear()
        super().notify_style_update()

    def render_line(self, y: int) -> Strip:
        width = self.size.width
        scr = self.screen_
        if scr is None or y >= scr.lines:
            return Strip.blank(width, self.rich_style)
        row = scr.buffer[y]
        cur = scr.cursor
        cx = cur.x if (y == cur.y and not cur.hidden and self.has_focus) else -1
        segs: list[Segment] = []
        text, style = [], None
        for x in range(min(scr.columns, width)):
            ch = row[x]
            if ch.data == "":  # the right half of a wide character
                continue
            st = self._style(ch, x == cx)
            if st is not style and text:
                segs.append(Segment("".join(text), style))
                text = []
            style = st
            text.append(ch.data)
        if text:
            segs.append(Segment("".join(text), style))
        return Strip(segs).adjust_cell_length(width, self.rich_style)


class EditorPane(ModalScreen):
    """The editor in a terminal on the left; the grid stays visible on the right. Dismisses with the
    edited text, or None if the editor failed or was quit with an error."""

    DEFAULT_CSS = DIALOG_CSS + """
    EditorPane { align: left top; background: $background 0%; }
    EditorPane #dialog { width: 50%; min-width: 44; max-width: 100%; height: 100%; max-height: 100%;
                         padding: 0; }
    EditorPane #dialog Label.title { margin: 0 1; }
    """

    def __init__(self, text: str, title: str, on_save=None):
        super().__init__()
        self.path = write_temp(text)
        self._title = title
        self._on_save = on_save
        self._mtime = os.stat(self.path).st_mtime_ns

    def compose(self) -> ComposeResult:
        with Vertical(id="dialog"):
            yield Label(self._title, classes="title")
            yield TermView(argv_for(self.path), self._exited)

    def on_mount(self):
        self.set_interval(0.2, self._check_saved)

    def _check_saved(self):
        """Each write shows in the formula bar (and its references in the grid) straight away."""
        try:
            m = os.stat(self.path).st_mtime_ns
        except OSError:
            return
        if m != self._mtime:
            self._mtime = m
            text = read_temp(self.path)
            if text is not None and self._on_save is not None:
                self._on_save(text)

    def _exited(self, rc, error):
        text = read_temp(self.path) if rc == 0 else None
        _remove(self.path)
        if error:
            self.app.notify(f"Couldn't run {editor_command()}: {error}", severity="error", markup=False)
        elif rc:
            self.app.notify(f"{editor_command()} exited with status {rc}: the edit was kept as it was",
                            markup=False)
        self.dismiss(text)

    def on_unmount(self):
        _remove(self.path)


def _remove(path: str):
    try:
        os.unlink(path)
    except OSError:
        pass


def edit_fullscreen(app, text: str) -> str | None:
    """Without pyte: suspend tse and run the editor in the terminal. Raises SuspendNotSupported."""
    path = write_temp(text)
    try:
        with app.suspend():
            rc = subprocess.call(argv_for(path))
        if rc:
            app.notify(f"{editor_command()} exited with status {rc}: the edit was kept as it was",
                       markup=False)
            return None
        return read_temp(path)
    finally:
        _remove(path)
