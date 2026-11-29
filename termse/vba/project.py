"""Extract VBA module source code from vbaProject.bin ([MS-OVBA])."""
from __future__ import annotations

import re
import struct
from dataclasses import dataclass, field

from .ole import OleError, OleFile


class VBAProjectError(ValueError):
    pass


@dataclass
class ModuleSource:
    name: str
    kind: str  # "standard", "class", "document" (ThisWorkbook, Sheet1...) or "form"
    code: str  # source with the Attribute lines removed
    attributes: dict = field(default_factory=dict)  # VB_Name, VB_PredeclaredId, ...


def decompress(data: bytes, pos: int = 0) -> bytes:
    """MS-OVBA 2.4.1 decompression of a CompressedContainer starting at pos."""
    if pos >= len(data) or data[pos] != 1:
        raise VBAProjectError("bad compressed container signature")
    out = bytearray()
    pos += 1
    n = len(data)
    while pos + 2 <= n:
        header = data[pos] | (data[pos + 1] << 8)
        size = (header & 0x0FFF) + 3
        compressed = header & 0x8000
        chunk_end = min(n, pos + size)
        pos += 2
        start = len(out)
        if not compressed:
            out += data[pos:pos + 4096]
            pos += 4096
            continue
        while pos < chunk_end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= chunk_end:
                    break
                if not flags & (1 << bit):
                    out.append(data[pos])
                    pos += 1
                    continue
                if pos + 2 > chunk_end:
                    pos = chunk_end
                    break
                token = data[pos] | (data[pos + 1] << 8)
                pos += 2
                diff = len(out) - start
                bits = max((diff - 1).bit_length(), 4)
                length_mask = 0xFFFF >> bits
                length = (token & length_mask) + 3
                offset = (token >> (16 - bits)) + 1
                src = len(out) - offset
                if src < 0:
                    raise VBAProjectError("bad copy token")
                for i in range(length):
                    out.append(out[src + i])
        pos = chunk_end
    return bytes(out)


def _codec(cp: int) -> str:
    if cp in (65001,):
        return "utf-8"
    if cp == 1200:
        return "utf-16-le"
    if cp in (10000,):
        return "mac_roman"
    return f"cp{cp}"


def _parse_dir(data: bytes) -> tuple[int, list[dict]]:
    """-> (code page, [{name, stream, offset, type}])"""
    pos, n = 0, len(data)
    codepage = 1252
    modules: list[dict] = []
    cur: dict | None = None
    while pos + 6 <= n:
        rid, size = struct.unpack_from("<HI", data, pos)
        pos += 6
        if rid == 0x0009:  # PROJECTVERSION: Reserved(4) is the "size", then 6 bytes of version
            pos += 6
            continue
        body = data[pos:pos + size]
        pos += size
        if rid == 0x0003 and size >= 2:
            codepage = struct.unpack_from("<H", body)[0]
        elif rid == 0x0019:  # MODULENAME
            cur = {"name": body, "stream": None, "uname": None, "offset": 0, "type": "standard"}
            modules.append(cur)
        elif cur is None:
            continue
        elif rid == 0x0047:  # MODULENAMEUNICODE
            cur["uname"] = body.decode("utf-16-le", "replace")
        elif rid == 0x001A:  # MODULESTREAMNAME, followed by its unicode form (0x0032)
            cur["stream"] = body
        elif rid == 0x0032:
            cur["ustream"] = body.decode("utf-16-le", "replace")
        elif rid == 0x0031 and size >= 4:
            cur["offset"] = struct.unpack_from("<I", body)[0]
        elif rid == 0x0022:
            cur["type"] = "other"
        elif rid == 0x0010:  # end of dir
            break
    enc = _codec(codepage)
    for m in modules:
        m["name"] = m.pop("uname") or m["name"].decode(enc, "replace")
        raw = m["stream"]
        m["stream"] = m.pop("ustream", None) or (raw.decode(enc, "replace") if raw else m["name"])
    return codepage, modules


_ATTR_RE = re.compile(r'^\s*Attribute\s+([\w.]+)\s*=\s*(.*?)\s*$', re.I)


def _strip_attributes(code: str) -> tuple[str, dict]:
    """Remove the Attribute lines Excel stores in the source (keeping line count stable for the
    module header is not needed; procedure attributes are replaced by blank lines)."""
    attrs: dict = {}
    lines = code.split("\n")
    out = []
    header = True
    for line in lines:
        m = _ATTR_RE.match(line)
        if m:
            val = m.group(2)
            if val.startswith('"') and val.endswith('"'):
                val = val[1:-1]
            attrs[m.group(1)] = val
            if not header:
                out.append("")
            continue
        if header and line.strip() and not line.lstrip().upper().startswith(("VERSION ", "BEGIN", "END",
                                                                               "MULTIUSE")):
            header = False
        if header and line.strip():
            continue
        out.append(line)
    return "\n".join(out), attrs


def _project_kinds(text: str) -> dict:
    """The PROJECT stream lists modules as Module=, Class=, Document=Name/&H..., BaseClass=."""
    kinds = {}
    for line in text.splitlines():
        if "=" not in line:
            continue
        key, _, val = line.partition("=")
        key = key.strip().lower()
        val = val.strip().split("/")[0].strip('"')
        if key == "module":
            kinds[val.lower()] = "standard"
        elif key == "class":
            kinds[val.lower()] = "class"
        elif key == "document":
            kinds[val.lower()] = "document"
        elif key == "baseclass":
            kinds[val.lower()] = "form"
    return kinds


def read_project(data: bytes) -> list[ModuleSource]:
    """Decode a vbaProject.bin into its modules."""
    try:
        ole = OleFile(data)
        root = "VBA"
        if not ole.exists("VBA/dir"):
            # some producers nest the project one storage deeper
            for name in ole.listdir():
                if ole.exists(f"{name}/VBA/dir"):
                    root = f"{name}/VBA"
                    break
        codepage, mods = _parse_dir(decompress(ole.read(f"{root}/dir")))
        enc = _codec(codepage)
        kinds = {}
        proj_path = root[:-3] + "PROJECT" if root != "VBA" else "PROJECT"
        if ole.exists(proj_path):
            kinds = _project_kinds(ole.read(proj_path).decode(enc, "replace"))
        out = []
        for m in mods:
            raw = ole.read(f"{root}/{m['stream']}")
            try:
                code = decompress(raw, m["offset"]).decode(enc, "replace")
            except VBAProjectError:
                code = ""
            code = code.replace("\r\n", "\n").replace("\r", "\n")
            code, attrs = _strip_attributes(code)
            kind = kinds.get(m["name"].lower())
            if kind is None:
                kind = "standard" if m["type"] == "standard" else "class"
            out.append(ModuleSource(m["name"], kind, code, attrs))
        return out
    except (OleError, struct.error, LookupError, IndexError) as e:
        raise VBAProjectError(f"can't read the VBA project: {e}") from e
