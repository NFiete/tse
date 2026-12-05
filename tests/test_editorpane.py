"""Ctrl+G while editing: the edit continues in $EDITOR, in a terminal pane (termse/ui/editorpane.py)."""
import pytest

from termse.ui import editorpane
from termse.ui.app import TermSEApp

from tests.test_ui import _ready, type_text, val

pytestmark = pytest.mark.skipif(editorpane.pyte is None, reason="pyte not installed")


def _editor(tmp_path, monkeypatch, body: str):
    script = tmp_path / "fake-editor"
    script.write_text("#!/bin/sh\n" + body + "\n")
    script.chmod(0o755)
    monkeypatch.delenv("VISUAL", raising=False)
    monkeypatch.setenv("EDITOR", str(script))


async def _wait(pilot, cond, tries=150):
    for _ in range(tries):
        if cond():
            return True
        await pilot.pause(0.02)
    return cond()


def _pane(app):
    return app.screen if isinstance(app.screen, editorpane.EditorPane) else None


@pytest.mark.asyncio
async def test_ctrl_g_edits_in_pane(tmp_path, monkeypatch):
    # an "editor" that shows the text, reads a line typed into its terminal and saves it
    _editor(tmp_path, monkeypatch, 'printf "was: %s\\n" "$(cat "$1")"; read line; printf "%s\\n" "$line" > "$1"')
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=1+")
        await pilot.press("ctrl+g")
        assert await _wait(pilot, lambda: _pane(app) is not None)
        term = app.screen.query_one(editorpane.TermView)
        assert await _wait(pilot, lambda: "was: =1+" in term.render_line(0).text)
        assert app.focused is term
        await type_text(pilot, "=6*7")
        await pilot.press("ctrl+p")  # goes to the editor (^P), not the command palette
        await pilot.press("ctrl+q")  # nor does this quit tse (the terminal takes it as XON)
        await pilot.press("enter")
        assert await _wait(pilot, lambda: _pane(app) is None)
        assert app.editing is not None and app.formula.value == "=6*7\x10"
        assert app.focused is app.formula
        await pilot.press("backspace", "enter")
        assert val(app, "A1") == 42


@pytest.mark.asyncio
async def test_saves_update_formula_bar(tmp_path, monkeypatch):
    _editor(tmp_path, monkeypatch, 'printf "=A2*2\\n" > "$1"; read line')
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=")
        await pilot.press("ctrl+g")
        assert await _wait(pilot, lambda: app.formula.value == "=A2*2")
        assert _pane(app) is not None
        assert await _wait(pilot, lambda: app.grid.ref_highlights)  # A2 is outlined while the editor is open
        await pilot.press("enter")
        assert await _wait(pilot, lambda: _pane(app) is None)
        assert app.formula.value == "=A2*2"


@pytest.mark.asyncio
async def test_editor_error_keeps_text(tmp_path, monkeypatch):
    _editor(tmp_path, monkeypatch, 'printf "junk\\n" > "$1"; exit 1')
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await type_text(pilot, "=1+2")
        await pilot.press("ctrl+g")
        assert await _wait(pilot, lambda: _pane(app) is None and app.formula.has_focus)
        assert app.formula.value == "=1+2"
        await pilot.press("enter")
        assert val(app, "A1") == 3


@pytest.mark.asyncio
async def test_multiline_formula(tmp_path, monkeypatch):
    _editor(tmp_path, monkeypatch, 'printf "=SUM(\\n  1,\\n  2)\\n\\n" > "$1"')
    app = TermSEApp()
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await pilot.press("f2")
        await pilot.press("ctrl+g")
        assert await _wait(pilot, lambda: _pane(app) is None and app.formula.value.startswith("=SUM"))
        await pilot.press("enter")
        assert val(app, "A1") == 3
        assert app.grid.sheet.input_text(1, 1) == "=SUM(\n  1,\n  2)"


def test_output_filter():
    import pyte

    def show(*chunks):
        s = pyte.Screen(20, 1)
        st = pyte.ByteStream(s)
        f = editorpane.OutputFilter()
        for c in chunks:
            st.feed(f.feed(c))
        return "".join(ch.data for ch in s.buffer[0].values()), s.buffer[0][0]

    assert show(b"\x1bP+q544e\x1b\\X")[0] == "X"
    assert show(b"\x1bP+q5", b"44e\x1b", b"\\X")[0] == "X"
    assert show(b"\x1b[>4;2m\x1b[=5u\x1b[?uX") == ("X", show(b"X")[1])
    text, ch = show(b"\x1b[38:2::255:0:0;4:3mX")
    assert text == "X" and ch.fg == "ff0000" and ch.underscore
    text, ch = show(b"\x1b[1;58;2;1;4;1;3mX")
    assert text == "X" and ch.bold and ch.italics and not ch.underscore


def test_key_bytes():
    kb = editorpane.key_bytes
    assert kb("a", "a") == b"a"
    assert kb("ctrl+a", "\x01") == b"\x01"
    assert kb("alt+x", None) == b"\x1bx"
    assert kb("up", None) == b"\x1b[A"
    assert kb("up", None, app_cursor=True) == b"\x1bOA"
    assert kb("ctrl+left", None) == b"\x1b[1;5D"
    assert kb("shift+tab", None) == b"\x1b[Z"
    assert kb("f5", None) == b"\x1b[15~"
    assert kb("escape", "\x1b") == b"\x1b"
    assert kb("backspace", "\x08") == b"\x7f"
