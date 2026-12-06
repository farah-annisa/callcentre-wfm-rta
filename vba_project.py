"""Build a vbaProject.bin (the VBA part of an .xlsm) from plain-text .bas modules.

Excel normally has to be running to create macro-enabled workbooks. This module
writes the binary directly, following Microsoft's published specs, so the
workbook can be rebuilt on any OS from the version-controlled VBA source:

* [MS-OVBA] source-only project: the _VBA_PROJECT stream carries version 0xFFFF
  and every module starts at offset 0 with no compiled p-code, which is what the
  spec requires of third-party writers. Excel compiles the source on first open.
* [MS-OVBA] 2.4.1 compression for module source and the `dir` stream.
* [MS-OVBA] 2.4.3 data encryption for the PROJECT stream's CMG / DPB / GC values
  (unprotected, no password, project visible).
* [MS-CFB] a minimal version-3 compound file with a valid red-black directory tree.

The record layout of the `dir` stream mirrors a project written by Excel itself.
"""
from __future__ import annotations

import hashlib
import math
import struct
import uuid

# --------------------------------------------------------------------------- #
# MS-OVBA 2.4.1: compression
# --------------------------------------------------------------------------- #
CHUNK = 4096


def _bit_count(difference: int) -> int:
    """Bits used for the offset part of a CopyToken (MS-OVBA 2.4.1.3.19.1)."""
    return max((difference - 1).bit_length(), 4)


def compress(data: bytes) -> bytes:
    out = bytearray(b"\x01")
    pos = 0
    while pos < len(data):
        chunk_start = pos
        chunk_end = min(pos + CHUNK, len(data))
        body = bytearray()
        chains: dict[bytes, list[int]] = {}
        while pos < chunk_end:
            flag_at = len(body)
            body.append(0)
            flags = 0
            for bit in range(8):
                if pos >= chunk_end:
                    break
                best_len, best_off = 0, 0
                difference = pos - chunk_start
                if difference > 0 and pos + 3 <= chunk_end:
                    max_len = min((0xFFFF >> _bit_count(difference)) + 3, chunk_end - pos)
                    for cand in reversed(chains.get(bytes(data[pos:pos + 3]), [])[-256:]):
                        length = 0
                        while length < max_len and data[cand + length] == data[pos + length]:
                            length += 1
                        if length > best_len:
                            best_len, best_off = length, pos - cand
                            if length == max_len:
                                break
                step = best_len if best_len >= 3 else 1
                if best_len >= 3:
                    bc = _bit_count(difference)
                    body += struct.pack("<H", ((best_off - 1) << (16 - bc)) | (best_len - 3))
                    flags |= 1 << bit
                else:
                    body.append(data[pos])
                for p in range(pos, pos + step):
                    if p + 3 <= chunk_end:
                        chains.setdefault(bytes(data[p:p + 3]), []).append(p)
                pos += step
            body[flag_at] = flags
        if len(body) <= CHUNK - 2:
            out += struct.pack("<H", (len(body) + 2 - 3) | (0b011 << 12) | 0x8000) + body
        elif chunk_end - chunk_start == CHUNK:
            out += struct.pack("<H", (CHUNK + 2 - 3) | (0b011 << 12)) + data[chunk_start:chunk_end]
        else:
            raise ValueError("final chunk does not compress; source text expected")
    return bytes(out)


def decompress(data: bytes) -> bytes:
    if not data or data[0] != 0x01:
        raise ValueError("not an MS-OVBA compressed container")
    out = bytearray()
    pos = 1
    while pos < len(data):
        header = struct.unpack_from("<H", data, pos)[0]
        chunk_end = pos + (header & 0x0FFF) + 3
        pos += 2
        chunk_start = len(out)
        if not header & 0x8000:
            out += data[pos:pos + CHUNK]
            pos += CHUNK
            continue
        while pos < chunk_end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= chunk_end:
                    break
                if flags >> bit & 1:
                    token = struct.unpack_from("<H", data, pos)[0]
                    pos += 2
                    bc = _bit_count(len(out) - chunk_start)
                    length = (token & (0xFFFF >> bc)) + 3
                    offset = (token >> (16 - bc)) + 1
                    for _ in range(length):
                        out.append(out[-offset])
                else:
                    out.append(data[pos])
                    pos += 1
    return bytes(out)


# --------------------------------------------------------------------------- #
# MS-OVBA 2.4.3: data encryption for CMG, DPB and GC
# --------------------------------------------------------------------------- #
def _project_key(project_id: str) -> int:
    return sum(project_id.encode("ascii")) & 0xFF


def encrypt(project_id: str, data: bytes, seed: int) -> str:
    key = _project_key(project_id)
    out = bytearray([seed, seed ^ 2, seed ^ key])
    state = {"unenc1": key, "enc1": seed ^ key, "enc2": seed ^ 2}

    def push(byte: int) -> None:
        enc = byte ^ ((state["enc2"] + state["unenc1"]) & 0xFF)
        out.append(enc)
        state.update(enc2=state["enc1"], enc1=enc, unenc1=byte)

    for _ in range((seed & 6) // 2):
        push(0x07)  # ignored filler bytes: any value is allowed
    for byte in struct.pack("<I", len(data)) + data:
        push(byte)
    return out.hex().upper()


def decrypt(hex_text: str, project_id: str | None = None) -> bytes:
    raw = bytes.fromhex(hex_text)
    seed, version_enc, key_enc = raw[0], raw[1], raw[2]
    if seed ^ version_enc != 2:
        raise ValueError("unsupported encryption version")
    key = seed ^ key_enc
    if project_id is not None and key != _project_key(project_id):
        raise ValueError("project key does not match the project ID")
    state = {"unenc1": key, "enc1": key_enc, "enc2": version_enc, "pos": 3}

    def pull() -> int:
        enc = raw[state["pos"]]
        state["pos"] += 1
        byte = enc ^ ((state["enc2"] + state["unenc1"]) & 0xFF)
        state.update(enc2=state["enc1"], enc1=enc, unenc1=byte)
        return byte

    for _ in range((seed & 6) // 2):
        pull()
    length = struct.unpack("<I", bytes(pull() for _ in range(4)))[0]
    return bytes(pull() for _ in range(length))


# --------------------------------------------------------------------------- #
# MS-CFB: compound file writer (version 3, 512-byte sectors)
# --------------------------------------------------------------------------- #
FREESECT, ENDOFCHAIN, FATSECT, NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
SECTOR, MINI_SECTOR, MINI_CUTOFF = 512, 64, 4096


class _Entry:
    def __init__(self, name: str, kind: int, data: bytes = b""):
        if len(name) > 31:
            raise ValueError(f"CFB names are limited to 31 characters: {name}")
        self.name, self.kind, self.data = name, kind, data  # kind: 1 storage, 2 stream, 5 root
        self.children: list[_Entry] = []
        self.left = self.right = self.child = NOSTREAM
        self.color = 1  # black
        self.start, self.size = ENDOFCHAIN, 0


def _cfb_key(entry: _Entry):
    """Sibling order required by MS-CFB: shorter names first, then upper-case code points."""
    return (len(entry.name), entry.name.upper())


def _link_tree(children: list[_Entry], ids: dict[int, int]) -> int:
    """Balanced binary search tree over siblings, coloured as a valid red-black tree."""
    ordered = sorted(children, key=_cfb_key)
    if not ordered:
        return NOSTREAM
    depth_full = int(math.log2(len(ordered) + 1))  # levels 0..depth_full-1 are complete

    def build(lo: int, hi: int, depth: int) -> int:
        if lo > hi:
            return NOSTREAM
        mid = (lo + hi) // 2
        node = ordered[mid]
        node.left = build(lo, mid - 1, depth + 1)
        node.right = build(mid + 1, hi, depth + 1)
        node.color = 0 if depth >= depth_full else 1  # bottom, incomplete level is red
        return ids[id(node)]

    return build(0, len(ordered) - 1, 0)


def write_cfb(root: _Entry) -> bytes:
    entries: list[_Entry] = []

    def walk(entry: _Entry) -> None:
        entries.append(entry)
        for child in entry.children:
            walk(child)

    walk(root)
    ids = {id(e): i for i, e in enumerate(entries)}
    for entry in entries:
        if entry.kind in (1, 5):
            entry.child = _link_tree(entry.children, ids)
    root.color = 1

    streams = [e for e in entries if e.kind == 2]
    big = [e for e in streams if len(e.data) >= MINI_CUTOFF]
    small = [e for e in streams if len(e.data) < MINI_CUTOFF]

    # Mini stream (small streams packed in 64-byte mini sectors)
    mini_stream, mini_fat = bytearray(), []
    for entry in small:
        entry.size = len(entry.data)
        if not entry.data:
            entry.start = ENDOFCHAIN
            continue
        first = len(mini_stream) // MINI_SECTOR
        count = math.ceil(len(entry.data) / MINI_SECTOR)
        entry.start = first
        mini_fat += [first + i + 1 for i in range(count - 1)] + [ENDOFCHAIN]
        mini_stream += entry.data.ljust(count * MINI_SECTOR, b"\x00")

    sectors: list[bytes] = []
    fat: list[int] = []

    def allocate(blob: bytes) -> int:
        if not blob:
            return ENDOFCHAIN
        first = len(sectors)
        count = math.ceil(len(blob) / SECTOR)
        for i in range(count):
            sectors.append(blob[i * SECTOR:(i + 1) * SECTOR].ljust(SECTOR, b"\x00"))
        fat.extend([first + i + 1 for i in range(count - 1)] + [ENDOFCHAIN])
        return first

    for entry in big:
        entry.size = len(entry.data)
        entry.start = allocate(entry.data)
    root.start = allocate(bytes(mini_stream))
    root.size = len(mini_stream)
    mini_fat_blob = b"".join(struct.pack("<I", v) for v in mini_fat)
    if mini_fat_blob:
        mini_fat_blob = mini_fat_blob.ljust(math.ceil(len(mini_fat_blob) / SECTOR) * SECTOR, b"\xff")
    first_mini_fat = allocate(mini_fat_blob)
    n_mini_fat = len(mini_fat_blob) // SECTOR

    directory = bytearray()
    for entry in entries:
        name = entry.name.encode("utf-16-le")
        directory += name.ljust(64, b"\x00")
        directory += struct.pack("<HBB", len(name) + 2, entry.kind, entry.color)
        directory += struct.pack("<III", entry.left, entry.right, entry.child)
        directory += b"\x00" * 16 + struct.pack("<I", 0) + b"\x00" * 16
        directory += struct.pack("<IQ", entry.start if entry.kind != 1 else 0, entry.size)
    unused = b"\x00" * 64 + struct.pack("<HBB", 0, 0, 0) + struct.pack("<III", NOSTREAM, NOSTREAM, NOSTREAM)
    unused += b"\x00" * (128 - len(unused))
    while len(directory) % SECTOR:
        directory += unused
    first_dir = allocate(bytes(directory))

    n_fat = 1
    while n_fat * (SECTOR // 4) < len(sectors) + n_fat:
        n_fat += 1
    if n_fat > 109:
        raise ValueError("file too large for a header-only DIFAT")
    fat_start = len(sectors)
    fat.extend([FATSECT] * n_fat)
    fat.extend([FREESECT] * (n_fat * (SECTOR // 4) - len(fat)))
    fat_blob = b"".join(struct.pack("<I", v) for v in fat)
    for i in range(n_fat):
        sectors.append(fat_blob[i * SECTOR:(i + 1) * SECTOR])

    header = bytearray()
    header += bytes.fromhex("D0CF11E0A1B11AE1") + b"\x00" * 16
    header += struct.pack("<HHHHH", 0x003E, 0x0003, 0xFFFE, 9, 6) + b"\x00" * 6
    header += struct.pack("<IIIIIIIII", 0, n_fat, first_dir, 0, MINI_CUTOFF,
                          first_mini_fat if n_mini_fat else ENDOFCHAIN, n_mini_fat, ENDOFCHAIN, 0)
    difat = [fat_start + i for i in range(n_fat)] + [FREESECT] * (109 - n_fat)
    header += b"".join(struct.pack("<I", v) for v in difat)
    assert len(header) == SECTOR
    return bytes(header) + b"".join(sectors)


# --------------------------------------------------------------------------- #
# MS-OVBA: project streams
# --------------------------------------------------------------------------- #
DOC_ATTRIBUTES = (
    'Attribute VB_Name = "{name}"\r\n'
    'Attribute VB_Base = "0{{{clsid}}}"\r\n'
    "Attribute VB_GlobalNameSpace = False\r\n"
    "Attribute VB_Creatable = False\r\n"
    "Attribute VB_PredeclaredId = True\r\n"
    "Attribute VB_Exposed = True\r\n"
    "Attribute VB_TemplateDerived = False\r\n"
    "Attribute VB_Customizable = True\r\n"
)
WORKBOOK_CLSID = "00020819-0000-0000-C000-000000000046"
WORKSHEET_CLSID = "00020820-0000-0000-C000-000000000046"
STDOLE_LIBID = "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\WINDOWS\\system32\\stdole2.tlb#OLE Automation"


def _rec(rid: int, payload: bytes = b"") -> bytes:
    return struct.pack("<HI", rid, len(payload)) + payload


def _dir_stream(modules: list[tuple[str, bool]], project_name: str) -> bytes:
    mbcs = lambda s: s.encode("cp1252")
    u16 = lambda s: s.encode("utf-16-le")
    d = bytearray()
    d += _rec(0x0001, struct.pack("<I", 1))          # PROJECTSYSKIND: 32-bit Windows
    d += _rec(0x0002, struct.pack("<I", 0x0409))     # PROJECTLCID
    d += _rec(0x0014, struct.pack("<I", 0x0409))     # PROJECTLCIDINVOKE
    d += _rec(0x0003, struct.pack("<H", 1252))       # PROJECTCODEPAGE
    d += _rec(0x0004, mbcs(project_name))            # PROJECTNAME
    d += _rec(0x0005) + _rec(0x0040)                 # PROJECTDOCSTRING (+ Unicode)
    d += _rec(0x0006) + _rec(0x003D)                 # PROJECTHELPFILEPATH 1 and 2
    d += _rec(0x0007, struct.pack("<I", 0))          # PROJECTHELPCONTEXT
    d += _rec(0x0008, struct.pack("<I", 0))          # PROJECTLIBFLAGS
    d += struct.pack("<HIIH", 0x0009, 4, 0x52671F51, 0x0020)  # PROJECTVERSION
    d += _rec(0x000C) + _rec(0x003C)                 # PROJECTCONSTANTS (+ Unicode)
    libid = mbcs(STDOLE_LIBID)                       # reference: OLE Automation (stdole)
    d += _rec(0x0016, mbcs("stdole")) + _rec(0x003E, u16("stdole"))
    d += _rec(0x000D, struct.pack("<I", len(libid)) + libid + struct.pack("<IH", 0, 0))
    d += _rec(0x000F, struct.pack("<H", len(modules)))  # PROJECTMODULES
    d += _rec(0x0013, struct.pack("<H", 0xFFFF))         # PROJECTCOOKIE
    for name, is_document in modules:
        d += _rec(0x0019, mbcs(name)) + _rec(0x0047, u16(name))   # MODULENAME (+ Unicode)
        d += _rec(0x001A, mbcs(name)) + _rec(0x0032, u16(name))   # MODULESTREAMNAME (+ Unicode)
        d += _rec(0x001C) + _rec(0x0048)                          # MODULEDOCSTRING (+ Unicode)
        d += _rec(0x0031, struct.pack("<I", 0))                   # MODULEOFFSET: source only
        d += _rec(0x001E, struct.pack("<I", 0))                   # MODULEHELPCONTEXT
        d += _rec(0x002C, struct.pack("<H", 0xFFFF))              # MODULECOOKIE
        d += _rec(0x0022 if is_document else 0x0021)              # MODULETYPE
        d += _rec(0x002B)                                         # module terminator
    d += _rec(0x0010)                                             # dir terminator
    return bytes(d)


def _project_stream(project_id: str, modules: list[tuple[str, bool]], project_name: str) -> bytes:
    seed = lambda tag: hashlib.sha256((project_id + tag).encode()).digest()[0]
    lines = [f'ID="{project_id}"']
    for name, is_document in modules:
        lines.append(f"Document={name}/&H00000000" if is_document else f"Module={name}")
    lines += [
        f'Name="{project_name}"',
        'HelpContextID="0"',
        'VersionCompatible32="393222000"',
        f'CMG="{encrypt(project_id, bytes(4), seed("CMG"))}"',     # protection state: none
        f'DPB="{encrypt(project_id, bytes(1), seed("DPB"))}"',     # password: none
        f'GC="{encrypt(project_id, bytes([0xFF]), seed("GC"))}"',  # visibility: visible
        "",
        "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "",
        "[Workspace]",
    ]
    lines += [f"{name}=0, 0, 0, 0, C" for name, _ in modules]
    return ("\r\n".join(lines) + "\r\n").encode("cp1252")


def _projectwm_stream(modules: list[tuple[str, bool]]) -> bytes:
    out = bytearray()
    for name, _ in modules:
        out += name.encode("cp1252") + b"\x00" + name.encode("utf-16-le") + b"\x00\x00"
    return bytes(out + b"\x00\x00")


def normalise_source(text: str) -> str:
    """VBA source is stored with CRLF line endings and a trailing newline."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n").split("\n")
    return "\r\n".join(lines) + "\r\n"


def document_module(name: str, workbook: bool = False, code: str = "") -> str:
    clsid = WORKBOOK_CLSID if workbook else WORKSHEET_CLSID
    source = DOC_ATTRIBUTES.format(name=name, clsid=clsid)
    return source + (normalise_source(code) if code else "")


def build_vba_project(
    standard_modules: dict[str, str],
    sheet_codenames: list[str],
    workbook_code: str = "",
    project_name: str = "VBAProject",
) -> bytes:
    """Return vbaProject.bin bytes. `standard_modules` maps module name -> .bas text
    (which must start with its Attribute VB_Name line, as VBE exports it)."""
    sources: dict[str, tuple[str, bool]] = {
        "ThisWorkbook": (document_module("ThisWorkbook", workbook=True, code=workbook_code), True)
    }
    for codename in sheet_codenames:
        sources[codename] = (document_module(codename), True)
    for name, text in standard_modules.items():
        source = normalise_source(text)
        if not source.startswith(f'Attribute VB_Name = "{name}"'):
            raise ValueError(f"{name}.bas must start with: Attribute VB_Name = \"{name}\"")
        sources[name] = (source, False)

    modules = [(name, is_doc) for name, (_, is_doc) in sources.items()]
    project_id = "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, "callcentre-wfm-rta/" + project_name)).upper() + "}"

    root = _Entry("Root Entry", 5)
    vba = _Entry("VBA", 1)
    root.children = [
        _Entry("PROJECT", 2, _project_stream(project_id, modules, project_name)),
        _Entry("PROJECTwm", 2, _projectwm_stream(modules)),
        vba,
    ]
    vba.children = [
        _Entry("_VBA_PROJECT", 2, bytes([0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00])),
        _Entry("dir", 2, compress(_dir_stream(modules, project_name))),
    ] + [_Entry(name, 2, compress(src.encode("cp1252"))) for name, (src, _) in sources.items()]
    return write_cfb(root)
