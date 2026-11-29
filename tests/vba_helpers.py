"""Build .xlsm files with VBA code for tests: an OLE compound-file writer and an MS-OVBA
compressor (the inverse of termse/vba/ole.py and project.py)."""
from __future__ import annotations

import struct
import zipfile

import openpyxl

_FREE, _END, _FATSECT, _NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF


def compress(data: bytes) -> bytes:
    """MS-OVBA 2.4.1 compression (greedy matching), so decompression is tested with copy tokens."""
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body = bytearray()
        heads: dict = {}  # 3-byte prefix -> positions in the chunk
        i = 0
        indexed = 0
        while i < len(chunk):
            flag_pos = len(body)
            body.append(0)
            flags = 0
            for bit in range(8):
                if i >= len(chunk):
                    break
                bits = max((i - 1).bit_length(), 4) if i > 0 else 4
                max_len = (0xFFFF >> bits) + 3
                max_off = 1 << (16 - bits)
                best_len, best_off = 0, 0
                lo = max(0, i - max_off)
                while indexed < i:
                    heads.setdefault(bytes(chunk[indexed:indexed + 3]), []).append(indexed)
                    indexed += 1
                for j in reversed(heads.get(bytes(chunk[i:i + 3]), [])[-64:]):
                    if j < lo:
                        break
                    n = 0
                    while n < max_len and i + n < len(chunk) and chunk[j + n] == chunk[i + n]:
                        n += 1
                    if n > best_len:
                        best_len, best_off = n, i - j
                        if n == max_len:
                            break
                if best_len >= 3 and i > 0:
                    token = ((best_off - 1) << (16 - bits)) | (best_len - 3)
                    body += struct.pack("<H", token)
                    flags |= 1 << bit
                    i += best_len
                else:
                    body.append(chunk[i])
                    i += 1
            body[flag_pos] = flags
        if len(body) > 4096 and len(chunk) == 4096:
            out += struct.pack("<H", 0x3000 | 4095) + chunk  # stored uncompressed
        else:
            assert len(body) <= 4096, "incompressible partial chunk"
            out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3)) + body
    return bytes(out)


def write_cfb(streams: dict[str, bytes]) -> bytes:
    """Write an OLE compound file holding streams given by path ("VBA/dir")."""
    ss, ms = 512, 64
    # directory tree
    entries = [{"name": "Root Entry", "type": 5, "children": [], "data": b""}]
    storages = {"": 0}
    for path in streams:
        parts = path.split("/")
        parent = ""
        for k, part in enumerate(parts):
            key = "/".join(parts[:k + 1])
            if k < len(parts) - 1:
                if key not in storages:
                    storages[key] = len(entries)
                    entries.append({"name": part, "type": 1, "children": [], "data": b""})
                    entries[storages[parent]]["children"].append(storages[key])
                parent = key
            else:
                idx = len(entries)
                entries.append({"name": part, "type": 2, "children": [], "data": streams[path]})
                entries[storages[parent]]["children"].append(idx)
    # mini stream for small streams
    mini = bytearray()
    minifat: list[int] = []
    for e in entries:
        if e["type"] == 2 and len(e["data"]) < 4096:
            d = e["data"]
            n = max(1, -(-len(d) // ms))
            e["start"] = len(minifat)
            for k in range(n):
                minifat.append(len(minifat) + 1 if k < n - 1 else _END)
            mini += d + b"\0" * (n * ms - len(d))
            if not d:
                e["start"] = _END
    # regular sectors: directory, minifat, mini stream, big streams, then the FAT
    sectors: list[bytes] = []
    fat: list[int] = []

    def alloc(data: bytes) -> int:
        n = max(1, -(-len(data) // ss))
        first = len(sectors)
        for k in range(n):
            sectors.append(data[k * ss:(k + 1) * ss].ljust(ss, b"\0"))
            fat.append(first + k + 1 if k < n - 1 else _END)
        return first

    n_dir = -(-len(entries) // 4)
    dir_first = len(sectors)
    for k in range(n_dir):
        sectors.append(b"")
        fat.append(dir_first + k + 1 if k < n_dir - 1 else _END)
    mf_first = alloc(b"".join(struct.pack("<I", x) for x in minifat)) if minifat else _END
    root_start = alloc(bytes(mini)) if mini else _END
    for e in entries:
        if e["type"] == 2 and len(e["data"]) >= 4096:
            e["start"] = alloc(e["data"])
    n_fat = 1
    while (len(sectors) + n_fat) > n_fat * (ss // 4):
        n_fat += 1
    fat_first = len(sectors)
    for _ in range(n_fat):
        fat.append(_FATSECT)
    fat += [_FREE] * (n_fat * (ss // 4) - len(fat))
    fat_bytes = b"".join(struct.pack("<I", x) for x in fat)
    for k in range(n_fat):
        sectors.append(fat_bytes[k * ss:(k + 1) * ss])
    # directory entries: children chained through right siblings, sorted as CFB requires
    for e in entries:
        kids = sorted(e["children"], key=lambda i: (len(entries[i]["name"]), entries[i]["name"].upper()))
        e["child"] = kids[0] if kids else _NOSTREAM
        for a, b in zip(kids, kids[1:] + [None]):
            entries[a]["right"] = b if b is not None else _NOSTREAM
    raw = bytearray()
    for i, e in enumerate(entries):
        name = e["name"].encode("utf-16-le") + b"\0\0"
        start = root_start if i == 0 else e.get("start", _END if e["type"] == 2 else 0)
        size = len(mini) if i == 0 else len(e["data"])
        raw += name.ljust(64, b"\0")
        raw += struct.pack("<HBB", len(name), e["type"], 1)
        raw += struct.pack("<III", _NOSTREAM, e.get("right", _NOSTREAM), e.get("child", _NOSTREAM))
        raw += b"\0" * 16 + b"\0" * 4 + b"\0" * 16
        raw += struct.pack("<IQ", start if e["type"] != 1 else 0, size)
    raw = bytes(raw).ljust(n_dir * ss, b"\0")
    # unused directory slots must be empty entries with no siblings
    for k in range(n_dir):
        sectors[dir_first + k] = raw[k * ss:(k + 1) * ss]
    header = bytearray(512)
    header[0:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    struct.pack_into("<HHHHH", header, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<IIII", header, 40, 0, n_fat, dir_first, 0)
    struct.pack_into("<IIIII", header, 56, 4096, mf_first, -(-len(minifat) * 4 // 512), _END, 0)
    difat = [fat_first + k for k in range(n_fat)] + [_FREE] * (109 - n_fat)
    struct.pack_into("<109I", header, 76, *difat)
    return bytes(header) + b"".join(sectors)


def _rec(rid: int, data: bytes) -> bytes:
    return struct.pack("<HI", rid, len(data)) + data


_SHEET_BASE = "0{00020820-0000-0000-C000-000000000046}"
_BOOK_BASE = "0{00020819-0000-0000-C000-000000000046}"


def vba_project(modules: list[tuple[str, str, str]]) -> bytes:
    """modules: (name, kind, code) with kind 'standard', 'class', 'sheet' or 'workbook'."""
    streams = {}
    cp = 1252
    d = bytearray()
    d += _rec(0x0001, struct.pack("<I", 3)) + _rec(0x0002, struct.pack("<I", 0x409))
    d += _rec(0x0014, struct.pack("<I", 0x409)) + _rec(0x0003, struct.pack("<H", cp))
    d += _rec(0x0004, b"VBAProject") + _rec(0x0005, b"") + _rec(0x0040, b"") + _rec(0x0006, b"")
    d += _rec(0x003D, b"") + _rec(0x0007, struct.pack("<I", 0)) + _rec(0x0008, struct.pack("<I", 0))
    d += struct.pack("<HIIH", 0x0009, 4, 1, 0)
    d += _rec(0x000C, b"") + _rec(0x003C, b"")
    d += _rec(0x000F, struct.pack("<H", len(modules))) + _rec(0x0013, struct.pack("<H", 0xFFFF))
    project_lines = ['ID="{00000000-0000-0000-0000-000000000000}"']
    for name, kind, code in modules:
        nb = name.encode("cp1252")
        d += _rec(0x0019, nb) + _rec(0x0047, name.encode("utf-16-le"))
        d += _rec(0x001A, nb) + _rec(0x0032, name.encode("utf-16-le"))
        d += _rec(0x001C, b"") + _rec(0x0048, b"") + _rec(0x0031, struct.pack("<I", 0))
        d += _rec(0x001E, struct.pack("<I", 0)) + _rec(0x002C, struct.pack("<H", 0xFFFF))
        d += _rec(0x0021 if kind == "standard" else 0x0022, b"") + _rec(0x002B, b"")
        if kind == "standard":
            head = f'Attribute VB_Name = "{name}"\r\n'
            project_lines.append(f"Module={name}")
        elif kind == "class":
            head = ('VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  \'True\r\nEND\r\n'
                    f'Attribute VB_Name = "{name}"\r\nAttribute VB_GlobalNameSpace = False\r\n'
                    'Attribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\n'
                    'Attribute VB_Exposed = False\r\n')
            project_lines.append(f"Class={name}")
        else:
            base = _BOOK_BASE if kind == "workbook" else _SHEET_BASE
            head = (f'Attribute VB_Name = "{name}"\r\nAttribute VB_Base = "{base}"\r\n'
                    'Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n'
                    'Attribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n')
            project_lines.append(f"Document={name}/&H00000000")
        src = head + code.replace("\r\n", "\n").replace("\n", "\r\n")
        streams[f"VBA/{name}"] = compress(src.encode("cp1252"))
    d += _rec(0x0010, b"")
    streams["VBA/dir"] = compress(bytes(d))
    streams["VBA/_VBA_PROJECT"] = b"\xcc\x61\xff\xff\x00\x00\x00"
    project_lines.append('Name="VBAProject"')
    streams["PROJECT"] = ("\r\n".join(project_lines) + "\r\n").encode("cp1252")
    return write_cfb(streams)


def make_xlsm(path, modules: list[tuple[str, str, str]] | str, setup=None):
    """Write an .xlsm whose VBA project has the given modules (or one standard module's code).
    setup(wb) can fill in cells first. Sheets get code names Sheet1, Sheet2..."""
    if isinstance(modules, str):
        modules = [("Module1", "standard", modules)]
    wb = openpyxl.Workbook()
    if setup is not None:
        setup(wb)
    for i, ws in enumerate(wb.worksheets, 1):
        if not ws.sheet_properties.codeName:
            ws.sheet_properties.codeName = f"Sheet{i}"
    tmp = str(path) + ".tmp.xlsx"
    wb.save(tmp)
    bin_data = vba_project(modules)
    with zipfile.ZipFile(tmp) as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                                    b"application/vnd.ms-excel.sheet.macroEnabled.main+xml")
                data = data.replace(b"</Types>", b'<Default Extension="bin" '
                                    b'ContentType="application/vnd.ms-office.vbaProject"/></Types>')
            elif item.filename == "xl/_rels/workbook.xml.rels":
                data = data.replace(b"</Relationships>", b'<Relationship Id="rIdVBA" Type="http://schemas.'
                                    b'microsoft.com/office/2006/relationships/vbaProject" '
                                    b'Target="vbaProject.bin"/></Relationships>')
            zout.writestr(item, data)
        zout.writestr("xl/vbaProject.bin", bin_data)
    import os

    os.remove(tmp)
    return path
