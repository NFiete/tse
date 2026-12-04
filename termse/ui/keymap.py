"""User key mappings from the settings file.

    "keymap": {
      "leader": "<space>",
      "normal": {"<leader>ff": "Go to sheet", "<space>w": ":w"},
      "visual": {"<space>b": "Bold"},
      "excel":  {"ctrl+alt+g": "Go to sheet"}
    }

"normal"/"visual" hold vi key sequences in Vim notation; "excel" holds single keys (plain letters
type into cells there), written `<C-g>` or as a Textual key name (`ctrl+alt+g`). A value is a
command palette title (any case, the trailing "…" optional) or, in the vi tables, a `:` command.

Vi sequences are kept as tuples of the tokens `ViKeys` works with: the character for a plain
printable key, otherwise the Textual key name (`"ctrl+g"`, `"enter"`, `"alt+x"`).
"""
from __future__ import annotations

import re

from textual.keys import KEY_NAME_REPLACEMENTS, REPLACED_KEYS, Keys, _character_to_key, key_to_character

MODES = ("normal", "visual")
_MOD_NAMES = {"c": "ctrl", "ctrl": "ctrl", "a": "alt", "alt": "alt", "m": "alt", "meta": "alt",
              "s": "shift", "shift": "shift", "d": "super", "super": "super"}
_MODS = ("alt", "ctrl", "hyper", "meta", "shift", "super")
_MOD_SHORT = {"ctrl": "C", "alt": "A", "shift": "S", "super": "D", "meta": "M", "hyper": "H"}
# Vim's names for keys inside <...>: a character, or a Textual key name.
_CHARS = {"space": " ", "lt": "<", "gt": ">", "bar": "|", "bslash": "\\", "minus": "-"}
_NAMED = {"cr": "enter", "enter": "enter", "return": "enter", "tab": "tab", "bs": "backspace",
          "backspace": "backspace", "del": "delete", "delete": "delete", "ins": "insert",
          "insert": "insert", "up": "up", "down": "down", "left": "left", "right": "right",
          "home": "home", "end": "end", "pageup": "pageup", "pagedown": "pagedown"}
_NAMED.update({f"f{i}": f"f{i}" for i in range(1, 25)})
_KEY_NAMES = {k.value.split("+")[-1] for k in Keys} | set(_NAMED.values())


def _char_key(ch: str) -> str:
    """The Textual key name of a character (`/` -> `slash`)."""
    if ch == " ":
        return "space"
    if ch.isalnum():
        return ch
    name = _character_to_key(ch)
    return KEY_NAME_REPLACEMENTS.get(name, name)


def _key_char(name: str) -> str | None:
    """The printable character a Textual key name stands for (`slash` -> `/`), else None."""
    ch = key_to_character(REPLACED_KEYS.get(name, name))
    return ch if ch and len(ch) == 1 and ch.isprintable() else None


def _split(key: str) -> tuple[set[str], str]:
    """`ctrl+shift+x` -> ({"ctrl", "shift"}, "x"); copes with the `+` key itself."""
    if key.endswith("++") or key == "+":
        return {m for m in key[:-2].split("+") if m}, "+"
    *mods, last = key.split("+")
    return {m.lower() for m in mods if m}, last


def _with_mods(mods: set[str], key: str) -> str:
    return "+".join(sorted(mods) + [key])


def _bracket(inner: str) -> str:
    """One `<...>` key (without the brackets) -> token."""
    low = inner.lower()
    if low in _CHARS:
        return _CHARS[low]
    if low in _NAMED:
        return _NAMED[low]
    if low in ("esc", "escape"):
        raise ValueError("<Esc> can't be mapped (it cancels)")
    parts = inner.split("-")
    if inner.endswith("--"):  # <C-->
        parts = parts[:-2] + ["-"]
    if len(parts) < 2 or not parts[-1]:
        raise ValueError(f"unknown key <{inner}>")
    mods = set()
    for p in parts[:-1]:
        m = _MOD_NAMES.get(p.lower())
        if m is None:
            raise ValueError(f"unknown modifier {p!r} in <{inner}>")
        mods.add(m)
    last = parts[-1]
    if len(last) == 1:
        ch = last
    elif last.lower() in _CHARS:
        ch = _CHARS[last.lower()]
    elif last.lower() in _NAMED:
        return _with_mods(mods, _NAMED[last.lower()])
    else:
        raise ValueError(f"unknown key <{inner}>")
    if mods == {"shift"} and ch.isalpha():
        return ch.upper()
    if not mods - {"shift"}:
        if ch.isalpha() or "shift" not in mods:
            return ch
        return _with_mods(mods, _char_key(ch))
    if ch.isalpha():
        if ch.isupper() and "ctrl" not in mods:  # <A-X> is Alt+Shift+x; <C-X> is <C-x> as in Vim
            mods.add("shift")
        ch = ch.lower()
    return _with_mods(mods, _char_key(ch))


def parse_seq(text: str, leader: tuple[str, ...] | None = ("\\",)) -> tuple[str, ...]:
    """Vim key notation -> tokens: `<space>ff` -> (" ", "f", "f"), `<C-g>` -> ("ctrl+g",)."""
    out: list[str] = []
    i = 0
    while i < len(text):
        ch = text[i]
        j = text.find(">", i + 1) if ch == "<" else -1
        if j > i + 1 and not any(c in text[i + 1:j] for c in "< "):
            inner = text[i + 1:j]
            if inner.lower() == "leader":
                if leader is None:
                    raise ValueError("<leader> can't be used here")
                out.extend(leader)
            else:
                out.append(_bracket(inner))
            i = j + 1
        else:
            out.append(ch)
            i += 1
    if not out:
        raise ValueError("empty key sequence")
    return tuple(out)


def norm_key(key: str) -> str:
    """A Textual key name with its modifiers in Textual's (sorted) order."""
    mods, last = _split(key)
    if len(last) == 1:
        if last.isalpha() and last.isupper() and mods:
            mods.add("shift")
            last = last.lower()
        if mods or not last.isalnum():
            last = _char_key(last)
    else:
        last = last.lower()
    return _with_mods(mods, last)


def parse_key(text: str) -> str:
    """One Excel-mode key (`<C-g>` or `ctrl+g`) -> its Textual key name."""
    text = text.strip()
    if text.startswith("<") and text.endswith(">") and len(text) > 2:
        seq = parse_seq(text, None)
        if len(seq) != 1:
            raise ValueError("Excel-mode mappings are single keys")
        tok = seq[0]
        key = _char_key(tok) if len(tok) == 1 else tok
    else:
        key = norm_key(text)
        if not key:
            raise ValueError("empty key")
    mods, last = _split(key)
    if not (len(last) == 1 or _key_char(last) or last in _KEY_NAMES) or mods - set(_MODS):
        raise ValueError(f"unknown key {text!r}")
    if not mods - {"shift"} and _key_char(last) is not None:
        raise ValueError("plain keys type into cells; use Ctrl/Alt or a function key")
    return key


def describe(tokens) -> str:
    """Tokens -> Vim notation, for the status bar and help."""
    out = []
    for tok in tokens:
        if tok == " ":
            out.append("<space>")
        elif tok == "<":
            out.append("<lt>")
        elif len(tok) == 1:
            out.append(tok)
        else:
            mods, last = _split(tok)
            name = {" ": "space", "<": "lt"}.get(_key_char(last) or "", _key_char(last) or last)
            out.append("<" + "".join(_MOD_SHORT.get(m, m) + "-" for m in sorted(mods)) + name + ">")
    return "".join(out)


def normalize_title(title: str) -> str:
    t = title.strip().lower()
    t = re.sub(r"(…|\.\.\.)$", "", t).strip()
    return re.sub(r"\s+", " ", t)


class Keymap:
    def __init__(self):
        self.vi: dict[str, dict[tuple[str, ...], str]] = {m: {} for m in MODES}
        self.excel: dict[str, str] = {}
        self.errors: list[str] = []
        self._prefixes: dict[str, set[tuple[str, ...]]] = {m: set() for m in MODES}
        self._first: dict[str, set[str]] = {m: set() for m in MODES}

    def __len__(self):
        return sum(len(t) for t in self.vi.values()) + len(self.excel)

    @classmethod
    def from_settings(cls, data: dict) -> "Keymap":
        km = cls()
        conf = data.get("keymap")
        if conf is None:
            return km
        if not isinstance(conf, dict):
            km.errors.append('"keymap" should be an object')
            return km
        leader: tuple[str, ...] = ("\\",)
        if "leader" in conf:
            try:
                if not isinstance(conf["leader"], str):
                    raise ValueError("should be a string")
                leader = parse_seq(conf["leader"], None)
            except ValueError as e:
                km.errors.append(f"leader: {e}")
        for section, table in conf.items():
            if section == "leader":
                continue
            if section not in (*MODES, "excel"):
                km.errors.append(f'unknown section "{section}" (use normal, visual or excel)')
                continue
            if not isinstance(table, dict):
                km.errors.append(f"{section}: should be an object of key: command")
                continue
            for keys, cmd in table.items():
                try:
                    if not isinstance(cmd, str) or not cmd.strip():
                        raise ValueError("the command should be a palette command name or :command")
                    cmd = cmd.strip()
                    if section == "excel":
                        if cmd.startswith(":"):
                            raise ValueError(": commands need vi keys")
                        km.excel[parse_key(keys)] = cmd
                    else:
                        km.add(section, parse_seq(keys, leader), cmd)
                except ValueError as e:
                    km.errors.append(f"{section} {keys}: {e}")
        return km

    def add(self, mode: str, seq: tuple[str, ...], cmd: str):
        self.vi[mode][seq] = cmd
        self._first[mode].add(seq[0])
        for n in range(1, len(seq)):
            self._prefixes[mode].add(seq[:n])

    def starts(self, mode: str, tok: str) -> bool:
        return tok in self._first[mode]

    def match(self, mode: str, seq: tuple[str, ...]) -> tuple[str | None, bool]:
        """(the command mapped to exactly seq, whether a longer mapping starts with seq)."""
        return self.vi[mode].get(seq), seq in self._prefixes[mode]

    def help_text(self, vi: bool) -> str:
        """The "Your key mappings" help section ("" if there are none)."""
        rows = []
        if vi:
            for mode in MODES:
                for seq, cmd in self.vi[mode].items():
                    rows.append((describe(seq) + ("  (visual)" if mode == "visual" else ""), cmd))
        else:
            rows = [(k, cmd) for k, cmd in self.excel.items()]
        if not rows:
            return ""
        w = max(29, *(len(k) + 1 for k, _ in rows))
        lines = ["[b]Your key mappings[/b]  (\"keymap\" in the settings file)"]
        lines += [f"  {_esc(k.ljust(w))} {_esc(c)}" for k, c in rows]
        return "\n".join(lines) + "\n\n"


def _esc(s: str) -> str:
    return s.replace("[", "\\[")
