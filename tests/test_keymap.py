"""User key mappings ("keymap" in the settings file)."""
import pytest
from textual.command import CommandPalette

from termse import settings
from termse.ui import keymap
from termse.ui.app import TermSEApp
from tests.test_ui import _many_sheets_file, _ready, type_text, val
from tests.test_vi import put


def notes(app):
    return [str(n.message) for n in app._notifications]


# ---------------------------------------------------------------------- parsing


def test_parse_seq():
    assert keymap.parse_seq("<space>ff") == (" ", "f", "f")
    assert keymap.parse_seq("<Space>F") == (" ", "F")
    assert keymap.parse_seq("<C-g>x") == ("ctrl+g", "x")
    assert keymap.parse_seq("<C-G>") == ("ctrl+g",)
    assert keymap.parse_seq("<A-X>") == ("alt+shift+x",)
    assert keymap.parse_seq("<C-S-x><S-Tab><CR><F5>") == ("ctrl+shift+x", "shift+tab", "enter", "f5")
    assert keymap.parse_seq("<S-a><lt><bar><bslash>") == ("A", "<", "|", "\\")
    assert keymap.parse_seq("<C-/>") == ("ctrl+slash",)
    assert keymap.parse_seq("a<b") == ("a", "<", "b")
    assert keymap.parse_seq("<leader>w") == ("\\", "w")
    assert keymap.parse_seq("<Leader>w", (" ",)) == (" ", "w")
    for bad in ("<spcae>", "<Esc>", "<X-a>", ""):
        with pytest.raises(ValueError):
            keymap.parse_seq(bad)
    with pytest.raises(ValueError):
        keymap.parse_seq("<leader>", None)


def test_parse_key_and_describe():
    assert keymap.parse_key("ctrl+alt+g") == keymap.parse_key("<C-A-g>") == "alt+ctrl+g"
    assert keymap.parse_key("alt+G") == "alt+shift+g"
    assert keymap.parse_key("F5") == keymap.parse_key("<F5>") == "f5"
    assert keymap.parse_key("ctrl+/") == "ctrl+slash"
    for bad in ("x", "<space>", "shift+x", "<foo>", "ab"):
        with pytest.raises(ValueError):
            keymap.parse_key(bad)
    assert keymap.describe((" ", "f", "ctrl+g", "<", "alt+shift+x", "enter")) == "<space>f<C-g><lt><A-S-x><enter>"
    assert keymap.normalize_title(" Go to  Sheet… ") == keymap.normalize_title("go to sheet...") == "go to sheet"


def test_from_settings_reports_bad_entries():
    km = keymap.Keymap.from_settings({"keymap": {
        "leader": "<space>",
        "normal": {"<leader>ff": "Go to sheet", "<spcae>": "Bold", "x": 3},
        "visual": {"<space>b": "Bold"},
        "excel": {"ctrl+alt+g": "Go to sheet", "q": "Bold", "<C-k>": ":w"},
        "insert": {},
    }})
    assert km.match("normal", (" ", "f", "f")) == ("Go to sheet", False)
    assert km.match("normal", (" ", "f")) == (None, True)
    assert km.match("visual", (" ", "b")) == ("Bold", False)
    assert km.excel == {"alt+ctrl+g": "Go to sheet"}
    assert len(km.errors) == 5
    assert len(km) == 3
    assert keymap.Keymap.from_settings({}).errors == []
    assert keymap.Keymap.from_settings({"keymap": []}).errors


# ---------------------------------------------------------------------- vi mode


@pytest.mark.asyncio
async def test_leader_mapping_opens_sheet_picker(tmp_path):
    settings.update(keymap={"leader": "<space>", "normal": {"<leader>ff": "Go to sheet"}})
    app = TermSEApp(_many_sheets_file(tmp_path, n=5), vi=True)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await pilot.press("space")
        assert app.vi.showcmd == "<space>"
        assert "<space>" in str(app.query_one("#status").render())
        await pilot.press("f", "f")
        await pilot.pause(0.1)
        assert isinstance(app.screen, CommandPalette)
        await type_text(pilot, "Sheet04")
        await pilot.pause(0.3)
        await pilot.press("down", "enter")
        await pilot.pause(0.1)
        assert app.grid.sheet.name == "Sheet04"
        assert app.vi.showcmd == ""


@pytest.mark.asyncio
async def test_unmapped_continuation_replays_keys():
    settings.update(keymap={"normal": {"<space>ff": "Bold", "<space>f": "Italic", "gx": "Strikethrough"}})
    app = TermSEApp(vi=True)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        # space then j: space keeps its meaning (move right), then j moves down
        await pilot.press("space", "j")
        assert app.grid.active == (2, 2) and app.vi.mbuf == []
        # a count still applies to replayed keys
        await pilot.press("3", "space", "j")
        assert app.grid.active == (3, 5)
        # <space>f is mapped, <space>ff too: <space>f then j runs the short one, then moves down
        put(app, "E3", "x")
        await pilot.press("space", "f", "j")
        assert app.grid.active == (4, 5)
        assert app.grid.sheet.ws["E3"].font.i and not app.grid.sheet.ws["E3"].font.b
        await pilot.press("k", "space", "f", "f")
        assert app.grid.sheet.ws["E3"].font.b
        # g is a vi prefix and a mapping prefix: gg still works, gx runs the mapping
        await pilot.press("g", "g")
        assert app.grid.active == (1, 5)
        await pilot.press("g", "x")
        assert app.grid.sheet.ws["E1"].font.strike
        # Esc drops a half-typed mapping
        await pilot.press("space", "escape", "j")
        assert app.grid.active == (2, 5) and app.vi.showcmd == ""


@pytest.mark.asyncio
async def test_replay_into_edit_and_prefix():
    settings.update(keymap={"normal": {"ab": "Bold", "dq": "Bold"}})
    app = TermSEApp(vi=True)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        # a starts editing, so the keys after it are typed
        await pilot.press("a", "x")
        assert app.editing is not None and app.formula.value == "x"
        await pilot.press("escape")
        assert val(app, "A1") == "x"
        # d is a vi prefix; dd still deletes
        await pilot.press("d", "d")
        assert val(app, "A1") is None


@pytest.mark.asyncio
async def test_ex_and_visual_mappings_and_unknown_command():
    settings.update(keymap={
        "normal": {"<space>t": ":10", "<C-k>": "No such thing", "<A-b>": "Bold"},
        "visual": {"<space>b": "Bold"},
    })
    app = TermSEApp(vi=True)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await pilot.press("space", "t")
        assert app.grid.active == (10, 1)
        await pilot.press("v", "j", "l", "space", "b")
        ws = app.grid.sheet.ws
        assert ws["A10"].font.b and ws["B11"].font.b and not ws["C11"].font.b
        assert app.vi.visual is None
        await pilot.press("ctrl+k")
        await pilot.pause(0.05)
        assert any("No such thing" in n for n in notes(app))
        await pilot.press("j", "j", "alt+b")
        assert ws["A12"].font.b


@pytest.mark.asyncio
async def test_bad_config_warns_and_rest_works():
    settings.update(keymap={"normal": {"<nope>": "Bold", "<space>b": "Bold"}})
    app = TermSEApp(vi=True)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        assert any("<nope>" in n for n in notes(app))
        await pilot.press("space", "b")
        assert app.grid.sheet.ws["A1"].font.b
        # reloading picks up changes to the file
        settings.update(keymap={"normal": {"<space>i": "Italic"}})
        app.reload_keymap()
        await pilot.press("space", "i")
        assert app.grid.sheet.ws["A1"].font.i


# ---------------------------------------------------------------------- Excel mode


@pytest.mark.asyncio
async def test_excel_mappings_override_bindings(tmp_path):
    settings.update(keymap={"excel": {"ctrl+g": "Go to sheet", "<A-s>": "Sort descending"}})
    app = TermSEApp(_many_sheets_file(tmp_path, n=3), vi=False)
    async with app.run_test(size=(100, 30)) as pilot:
        await _ready(app, pilot)
        await pilot.press("ctrl+g")
        await pilot.pause(0.1)
        assert isinstance(app.screen, CommandPalette)
        await pilot.press("escape")
        await pilot.pause(0.1)
        for i, v in enumerate((1, 3, 2), 1):
            put(app, f"A{i}", str(v))
        await pilot.press("alt+s")
        assert [val(app, f"A{i}") for i in (1, 2, 3)] == [3, 2, 1]
        # typing still edits cells
        await pilot.press("x")
        assert app.editing is not None
