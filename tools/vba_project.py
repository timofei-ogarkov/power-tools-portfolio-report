"""Build a vbaProject.bin (MS-OVBA) from plain .bas source files.

XlsxWriter can embed a VBA project into an .xlsm, but only an existing
vbaProject.bin. This module writes one from source text, so the whole workbook
is reproducible from the repository without clicking through the VBA editor.

What is written:
  * a Compound File (MS-CFB, version 3, 512-byte sectors, mini stream);
  * the VBA storage: _VBA_PROJECT (no performance cache, so Excel compiles
    the source on first open), dir (compressed project information),
    one stream per module with compressed source;
  * PROJECT and PROJECTwm streams.

Excel rewrites the project in its own format the first time it saves the
workbook, so this file only has to be valid, not identical to Excel's output.
"""
from __future__ import annotations

import struct
import uuid

# --------------------------------------------------------------------------
# MS-OVBA 2.4.1: compression
# --------------------------------------------------------------------------
CHUNK = 4096


def _compress_chunk(data: bytes) -> bytes:
    out = bytearray()
    d = 0
    n = len(data)
    while d < n:
        flag_pos = len(out)
        out.append(0)
        flags = 0
        for bit in range(8):
            if d >= n:
                break
            bit_count = max((d - 1).bit_length(), 4) if d > 0 else 4
            max_len = (0xFFFF >> bit_count) + 3
            best_len, best_off = 0, 0
            c = d - 1
            while c >= 0:
                length = 0
                while d + length < n and length < max_len and data[c + length] == data[d + length]:
                    length += 1
                if length > best_len:
                    best_len, best_off = length, d - c
                    if length == max_len:
                        break
                c -= 1
            if best_len >= 3:
                token = ((best_off - 1) << (16 - bit_count)) | (best_len - 3)
                out += struct.pack("<H", token)
                flags |= 1 << bit
                d += best_len
            else:
                out.append(data[d])
                d += 1
        out[flag_pos] = flags
    return bytes(out)


def compress(data: bytes) -> bytes:
    out = bytearray([0x01])
    for start in range(0, len(data), CHUNK):
        chunk = data[start:start + CHUNK]
        comp = _compress_chunk(chunk)
        if len(comp) <= CHUNK:
            header = (len(comp) + 2 - 3) | (0b011 << 12) | (1 << 15)
            out += struct.pack("<H", header) + comp
        else:  # raw chunk, only legal for a full 4096-byte chunk
            assert len(chunk) == CHUNK, "incompressible short chunk"
            out += struct.pack("<H", 0x3FFF) + chunk
    return bytes(out)


def decompress(data: bytes) -> bytes:
    assert data[0] == 1
    out = bytearray()
    pos = 1
    while pos < len(data):
        header = struct.unpack_from("<H", data, pos)[0]
        size = (header & 0x0FFF) + 3
        compressed = header >> 15
        end = pos + size
        pos += 2
        start = len(out)
        if not compressed:
            out += data[pos:pos + CHUNK]
            pos = end
            continue
        while pos < end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= end:
                    break
                if flags >> bit & 1:
                    token = struct.unpack_from("<H", data, pos)[0]
                    pos += 2
                    diff = len(out) - start
                    bit_count = max((diff - 1).bit_length(), 4)
                    length = (token & (0xFFFF >> bit_count)) + 3
                    offset = (token >> (16 - bit_count)) + 1
                    for _ in range(length):
                        out.append(out[-offset])
                else:
                    out.append(data[pos])
                    pos += 1
    return bytes(out)


# --------------------------------------------------------------------------
# MS-CFB: compound file writer
# --------------------------------------------------------------------------
SECTOR = 512
MINI = 64
CUTOFF = 4096
FREESECT, ENDOFCHAIN, FATSECT, NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF


def _cfb_key(name: str):
    return (len(name), name.upper())


def write_cfb(tree: dict) -> bytes:
    """tree: {name: bytes | dict}. Dicts are storages, bytes are streams."""
    entries = [{"name": "Root Entry", "type": 5, "data": None, "children": tree}]

    def add(children: dict) -> list[int]:
        ids = []
        for name in sorted(children, key=_cfb_key):
            value = children[name]
            entry = {"name": name, "type": 1 if isinstance(value, dict) else 2,
                     "data": None if isinstance(value, dict) else value,
                     "children": value if isinstance(value, dict) else None}
            entries.append(entry)
            ids.append(len(entries) - 1)
        for i in ids:
            if entries[i]["type"] == 1:
                entries[i]["kids"] = add(entries[i]["children"])
        return ids

    entries[0]["kids"] = add(tree)
    for e in entries:
        e.update(left=NOSTREAM, right=NOSTREAM, child=NOSTREAM, color=1)

    def build_tree(ids: list[int], depth: int, leaves_depth: list) -> int:
        if not ids:
            return NOSTREAM
        mid = len(ids) // 2
        node = ids[mid]
        entries[node]["depth"] = depth
        leaves_depth.append(depth)
        entries[node]["left"] = build_tree(ids[:mid], depth + 1, leaves_depth)
        entries[node]["right"] = build_tree(ids[mid + 1:], depth + 1, leaves_depth)
        return node

    for e in entries:
        if "kids" in e:
            depths: list[int] = []
            e["child"] = build_tree(e["kids"], 0, depths)
            max_d = max(depths) if depths else 0
            full = all(sum(1 for d in depths if d == k) == 2 ** k for k in range(max_d + 1))
            if not full:  # deepest level red keeps every black height equal
                for k in e["kids"]:
                    if entries[k]["depth"] == max_d:
                        entries[k]["color"] = 0

    # mini stream for small streams
    mini = bytearray()
    minifat: list[int] = []
    big: list[tuple[int, bytes]] = []
    for idx, e in enumerate(entries):
        if e["type"] != 2:
            continue
        data = e["data"]
        if len(data) < CUTOFF:
            start = len(mini) // MINI
            count = max(1, -(-len(data) // MINI))
            mini += data + b"\0" * (count * MINI - len(data))
            minifat += [start + i + 1 for i in range(count - 1)] + [ENDOFCHAIN]
            e["start"] = start
        else:
            big.append((idx, data))
        e["size"] = len(data)

    n_dir = -(-len(entries) // 4)
    n_minifat = -(-len(minifat) * 4 // SECTOR) if minifat else 0
    n_mini = -(-len(mini) // SECTOR)
    n_big = [-(-len(d) // SECTOR) for _, d in big]
    body = n_dir + n_minifat + n_mini + sum(n_big)
    n_fat = 1
    while n_fat * 128 < body + n_fat:
        n_fat += 1
    assert n_fat <= 109

    fat: list[int] = [FATSECT] * n_fat
    sectors: list[bytes] = []

    def chain(count: int) -> int:
        first = len(fat)
        for i in range(count):
            fat.append(first + i + 1 if i < count - 1 else ENDOFCHAIN)
        return first

    dir_start = chain(n_dir)
    minifat_start = chain(n_minifat) if n_minifat else ENDOFCHAIN
    mini_start = chain(n_mini) if n_mini else ENDOFCHAIN
    for (idx, data), cnt in zip(big, n_big):
        entries[idx]["start"] = chain(cnt)
    entries[0]["start"] = mini_start
    entries[0]["size"] = len(mini)

    def dir_entry(e) -> bytes:
        name = e["name"].encode("utf-16-le") + b"\0\0"
        return struct.pack(
            "<64sHBBIII16sIQQIQ",
            name, len(name), e["type"], e["color"], e["left"], e["right"], e["child"],
            b"\0" * 16, 0, 0, 0, e.get("start", ENDOFCHAIN if e["type"] != 5 else 0), e.get("size", 0))

    empty = struct.pack("<64sHBBIII16sIQQIQ", b"", 0, 0, 0, NOSTREAM, NOSTREAM, NOSTREAM,
                        b"\0" * 16, 0, 0, 0, 0, 0)
    directory = b"".join(dir_entry(e) for e in entries)
    directory += empty * (n_dir * 4 - len(entries))

    fat_bytes = b"".join(struct.pack("<I", x) for x in fat)
    fat_bytes += struct.pack("<I", FREESECT) * (n_fat * 128 - len(fat))
    minifat_bytes = b"".join(struct.pack("<I", x) for x in minifat)
    minifat_bytes += struct.pack("<I", FREESECT) * (n_minifat * 128 - len(minifat))

    def pad(b: bytes) -> bytes:
        return b + b"\0" * (-len(b) % SECTOR)

    payload = fat_bytes + directory + minifat_bytes + pad(bytes(mini))
    for _, data in big:
        payload += pad(data)

    difat = [i for i in range(n_fat)] + [FREESECT] * (109 - n_fat)
    header = struct.pack(
        "<8s16sHHHHH6sIIIIIIIII",
        bytes.fromhex("D0CF11E0A1B11AE1"), b"\0" * 16, 0x3E, 3, 0xFFFE, 9, 6, b"\0" * 6,
        0, n_fat, dir_start, 0, CUTOFF, minifat_start, n_minifat, ENDOFCHAIN, 0,
    ) + b"".join(struct.pack("<I", x) for x in difat)
    assert len(header) == 512
    return header + payload


# --------------------------------------------------------------------------
# MS-OVBA: project streams
# --------------------------------------------------------------------------
REFERENCES = [
    ("VBA", r"*\G{000204EF-0000-0000-C000-000000000046}#4.2#9#"
            r"C:\Program Files\Common Files\Microsoft Shared\VBA\VBA7.1\VBE7.DLL#"
            r"Visual Basic For Applications"),
    ("Excel", r"*\G{00020813-0000-0000-C000-000000000046}#1.9#0#"
              r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE#"
              r"Microsoft Excel 16.0 Object Library"),
    ("stdole", r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#"
               r"C:\Windows\System32\stdole2.tlb#OLE Automation"),
    ("Office", r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.8#0#"
               r"C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL#"
               r"Microsoft Office 16.0 Object Library"),
]

DOC_HEADER = (
    'Attribute VB_Name = "{name}"\r\n'
    'Attribute VB_Base = "0{{{base}}}"\r\n'
    "Attribute VB_GlobalNameSpace = False\r\n"
    "Attribute VB_Creatable = False\r\n"
    "Attribute VB_PredeclaredId = True\r\n"
    "Attribute VB_Exposed = True\r\n"
    "Attribute VB_TemplateDerived = False\r\n"
    "Attribute VB_Customizable = True\r\n"
)
WORKBOOK_BASE = "00020819-0000-0000-C000-000000000046"
SHEET_BASE = "00020820-0000-0000-C000-000000000046"


def _rec(rid: int, payload: bytes) -> bytes:
    return struct.pack("<HI", rid, len(payload)) + payload


def _encrypt(data: bytes, project_id: str, seed: int = 0x5A) -> str:
    """MS-OVBA 2.4.3.2 data encryption (used for CMG, DPB and GC)."""
    version = 2
    proj_key = sum(project_id.encode("ascii")) & 0xFF
    out = bytearray([seed, seed ^ version, seed ^ proj_key])
    unenc1, enc1, enc2 = proj_key, seed ^ proj_key, seed ^ version
    payload = bytes([0] * ((seed & 6) // 2)) + struct.pack("<I", len(data)) + data
    for i, byte in enumerate(payload):
        enc = byte ^ ((enc2 + unenc1) & 0xFF)
        out.append(enc)
        enc2, enc1, unenc1 = enc1, enc, byte
    return out.hex().upper()


def _dir_stream(modules: list[tuple[str, bool]]) -> bytes:
    cp = "cp1252"
    out = bytearray()
    out += _rec(0x0001, struct.pack("<I", 1))           # SysKind: Win32
    out += _rec(0x0002, struct.pack("<I", 0x0409))      # LCID
    out += _rec(0x0014, struct.pack("<I", 0x0409))      # LCID invoke
    out += _rec(0x0003, struct.pack("<H", 1252))        # code page
    out += _rec(0x0004, b"VBAProject")
    out += _rec(0x0005, b"") + _rec(0x0040, b"")        # doc string
    out += _rec(0x0006, b"") + _rec(0x003D, b"")        # help file
    out += _rec(0x0007, struct.pack("<I", 0))           # help context
    out += _rec(0x0008, struct.pack("<I", 0))           # lib flags
    out += struct.pack("<HIIH", 0x0009, 4, 1, 0)        # version (reserved size = 4)
    out += _rec(0x000C, b"") + _rec(0x003C, b"")        # constants
    for name, libid in REFERENCES:
        out += _rec(0x0016, name.encode(cp)) + _rec(0x003E, name.encode("utf-16-le"))
        lib = libid.encode(cp)
        out += _rec(0x000D, struct.pack("<I", len(lib)) + lib + struct.pack("<IH", 0, 0))
    out += _rec(0x000F, struct.pack("<H", len(modules)))
    out += _rec(0x0013, struct.pack("<H", 0xFFFF))
    for name, is_doc in modules:
        out += _rec(0x0019, name.encode(cp))
        out += _rec(0x0047, name.encode("utf-16-le"))
        out += _rec(0x001A, name.encode(cp)) + _rec(0x0032, name.encode("utf-16-le"))
        out += _rec(0x001C, b"") + _rec(0x0048, b"")
        out += _rec(0x0031, struct.pack("<I", 0))       # source starts at offset 0
        out += _rec(0x001E, struct.pack("<I", 0))
        out += _rec(0x002C, struct.pack("<H", 0xFFFF))
        out += struct.pack("<HI", 0x0022 if is_doc else 0x0021, 0)
        out += struct.pack("<HI", 0x002B, 0)
    out += struct.pack("<HI", 0x0010, 0)
    return bytes(out)


def build_vba_project(standard_modules: dict[str, str], sheet_codenames: list[str],
                      project_guid: str | None = None) -> bytes:
    """standard_modules: {module name: source without the VB_Name line}."""
    project_id = "{" + (project_guid or str(uuid.UUID(int=0x5EED))).upper() + "}"
    docs = [("ThisWorkbook", WORKBOOK_BASE)] + [(s, SHEET_BASE) for s in sheet_codenames]
    sources: dict[str, str] = {}
    for name, base in docs:
        sources[name] = DOC_HEADER.format(name=name, base=base)
    for name, src in standard_modules.items():
        body = "\r\n".join(src.replace("\r\n", "\n").split("\n"))
        sources[name] = f'Attribute VB_Name = "{name}"\r\n' + body

    modules = [(n, True) for n, _ in docs] + [(n, False) for n in standard_modules]

    lines = [f'ID="{project_id}"']
    lines += [f"Document={n}/&H00000000" for n, _ in docs]
    lines += [f"Module={n}" for n in standard_modules]
    lines += [
        'Name="VBAProject"',
        'HelpContextID="0"',
        'VersionCompatible32="393222000"',
        f'CMG="{_encrypt(struct.pack("<I", 0), project_id)}"',
        f'DPB="{_encrypt(bytes([0]), project_id, seed=0x3C)}"',
        f'GC="{_encrypt(bytes([0xFF]), project_id, seed=0x7E)}"',
        "",
        "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "",
        "[Workspace]",
    ]
    lines += [f"{n}=0, 0, 0, 0, C" for n, _ in modules]
    project = ("\r\n".join(lines) + "\r\n").encode("cp1252")

    projectwm = b"".join(n.encode("cp1252") + b"\0" + n.encode("utf-16-le") + b"\0\0"
                         for n, _ in modules) + b"\0\0"

    vba = {
        "_VBA_PROJECT": bytes([0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x03, 0x00]),
        "dir": compress(_dir_stream(modules)),
    }
    for name, src in sources.items():
        vba[name] = compress(src.encode("cp1252"))
    return write_cfb({"VBA": vba, "PROJECT": project, "PROJECTwm": projectwm})
