"""A minimal reader for OLE compound files ([MS-CFB]), the container format of vbaProject.bin."""
from __future__ import annotations

import struct

_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_FREE, _END = 0xFFFFFFFF, 0xFFFFFFFE
_NOSTREAM = 0xFFFFFFFF


class OleError(ValueError):
    pass


class _Entry:
    __slots__ = ("name", "kind", "left", "right", "child", "start", "size", "children")

    def __init__(self, name, kind, left, right, child, start, size):
        self.name, self.kind = name, kind
        self.left, self.right, self.child = left, right, child
        self.start, self.size = start, size
        self.children: dict[str, _Entry] = {}


class OleFile:
    """Read streams by path, e.g. ole.read("VBA/dir"). Names are case-insensitive."""

    def __init__(self, data: bytes):
        if len(data) < 512 or data[:8] != _MAGIC:
            raise OleError("not an OLE compound file")
        self.data = data
        (sector_shift, mini_shift) = struct.unpack_from("<HH", data, 30)
        if sector_shift not in (9, 12) or mini_shift != 6:
            raise OleError("unsupported sector size")
        self.ssize = 1 << sector_shift
        self.msize = 1 << mini_shift
        n_fat, first_dir = struct.unpack_from("<II", data, 44)
        self.cutoff, first_minifat, n_minifat, first_difat, n_difat = struct.unpack_from("<IIIII", data, 56)
        # The FAT's own sectors are listed in the header (first 109) and then in DIFAT sectors.
        fat_sectors = [s for s in struct.unpack_from("<109I", data, 76) if s not in (_FREE, _END)]
        per = self.ssize // 4 - 1
        s, seen = first_difat, 0
        while s not in (_FREE, _END) and seen <= n_difat:
            ids = struct.unpack_from(f"<{per + 1}I", self._sector(s))
            fat_sectors += [x for x in ids[:per] if x not in (_FREE, _END)]
            s = ids[per]
            seen += 1
        fat: list[int] = []
        for fs in fat_sectors[:max(n_fat, len(fat_sectors))]:
            fat.extend(struct.unpack_from(f"<{self.ssize // 4}I", self._sector(fs)))
        self.fat = fat
        dir_data = self._chain_bytes(first_dir)
        entries = []
        for off in range(0, len(dir_data) - 127, 128):
            raw = dir_data[off:off + 128]
            nlen = struct.unpack_from("<H", raw, 64)[0]
            name = raw[:max(0, nlen - 2)].decode("utf-16-le", "replace")
            kind = raw[66]
            left, right, child = struct.unpack_from("<III", raw, 68)
            start, size = struct.unpack_from("<IQ", raw, 116)
            if self.ssize == 512:
                size &= 0xFFFFFFFF
            entries.append(_Entry(name, kind, left, right, child, start, size))
        if not entries or entries[0].kind != 5:
            raise OleError("missing root entry")
        self.entries = entries
        root = entries[0]
        self.ministream = self._chain_bytes(root.start)[:root.size] if root.start not in (_FREE, _END) else b""
        self.minifat: list[int] = []
        if n_minifat and first_minifat not in (_FREE, _END):
            mf = self._chain_bytes(first_minifat)
            self.minifat = list(struct.unpack_from(f"<{len(mf) // 4}I", mf))
        self._link(root, set())

    def _sector(self, s: int) -> bytes:
        off = (s + 1) * self.ssize
        if off >= len(self.data):
            raise OleError(f"sector {s} out of range")
        return self.data[off:off + self.ssize]

    def _chain(self, start: int, table: list[int]) -> list[int]:
        out, s = [], start
        while s not in (_FREE, _END):
            if s >= len(table) or len(out) > len(table):
                raise OleError("broken sector chain")
            out.append(s)
            s = table[s]
        return out

    def _chain_bytes(self, start: int) -> bytes:
        return b"".join(self._sector(s) for s in self._chain(start, self.fat))

    def _link(self, storage: _Entry, seen: set):
        """Collect a storage's children (a red-black tree threaded through left/right siblings)."""
        stack = [storage.child]
        while stack:
            i = stack.pop()
            if i == _NOSTREAM or i >= len(self.entries) or i in seen:
                continue
            seen.add(i)
            e = self.entries[i]
            storage.children[e.name.lower()] = e
            stack += [e.left, e.right]
            if e.kind in (1, 5):
                self._link(e, seen)

    def _find(self, path: str) -> _Entry | None:
        e = self.entries[0]
        for part in path.strip("/").split("/"):
            e = e.children.get(part.lower())
            if e is None:
                return None
        return e

    def exists(self, path: str) -> bool:
        return self._find(path) is not None

    def listdir(self, path: str = "") -> list[str]:
        e = self._find(path) if path else self.entries[0]
        return [c.name for c in e.children.values()] if e is not None else []

    def read(self, path: str) -> bytes:
        e = self._find(path)
        if e is None or e.kind != 2:
            raise OleError(f"no stream {path}")
        if e.size < self.cutoff:
            ms = self.msize
            parts = []
            for s in self._chain(e.start, self.minifat):
                parts.append(self.ministream[s * ms:(s + 1) * ms])
            return b"".join(parts)[:e.size]
        return self._chain_bytes(e.start)[:e.size]
