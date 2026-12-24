"""
Purpose: Build an Office add-in (.xlam, .dotm, .ppam) from VBA source files - no Office needed.
Usage:
    python vbabuild.py <src_dir> <shell> [out]
    - <shell> gives everything but the code (sheets, styles, references); it is overwritten
      unless [out] is given.
    - Every *.bas / *.cls / *.frm in <src_dir> (not its subfolders) becomes a VBA module; document
      modules (ThisWorkbook, Sheet1, ThisDocument) come first.
    - A *.frm gives an empty form with the caption and size of its header; its code adds the
      controls. A project with a form needs the Microsoft Forms reference in its shell.
    - The single *.xml in <src_dir> replaces customUI/customUI14.xml. The build stops when a
      ribbon control points to a macro that is not in the source.
Note: Writes a source-only VBA project (no compiled p-code). Office recompiles the
      source on first open, as it does for files saved by LibreOffice. Used by build.sh
"""

import io
import os
import re
import struct
import sys
import zipfile
from collections import namedtuple

import olefile
from oletools.olevba import decompress_stream

CODEPAGE = "cp1252"

# ═════════════════════════════════════════════════════════════════════════════
# MS-OVBA compression (2.4.1)


def compress(data: bytes) -> bytes:
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body = bytearray()
        pos = 0
        while pos < len(chunk):
            flags, tokens = 0, bytearray()
            for bit in range(8):
                if pos >= len(chunk):
                    break
                # Bit widths for copy tokens depend on position within the chunk
                bits = max((pos - 1).bit_length(), 4) if pos > 0 else 4
                max_len = (0xFFFF >> bits) + 3
                max_off = 1 << bits
                best_len, best_off = 0, 0
                for cand in range(max(0, pos - max_off), pos):
                    ln = 0
                    while (ln < max_len and pos + ln < len(chunk)
                           and chunk[cand + ln] == chunk[pos + ln]):
                        ln += 1
                    if ln > best_len:
                        best_len, best_off = ln, pos - cand
                if best_len >= 3:
                    token = ((best_off - 1) << (16 - bits)) | (best_len - 3)
                    tokens += struct.pack("<H", token)
                    flags |= 1 << bit
                    pos += best_len
                else:
                    tokens.append(chunk[pos])
                    pos += 1
            body.append(flags)
            body += tokens
        if len(body) < 4096:
            out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3))
            out += body
        else:  # Incompressible: raw chunk (must be exactly 4096 bytes)
            out += struct.pack("<H", 0x3000 | (4096 + 2 - 3))
            out += chunk.ljust(4096, b"\x00")
    return bytes(out)


# ═════════════════════════════════════════════════════════════════════════════
# Minimal Compound File (CFB v3) writer


class _Entry:
    def __init__(self, name, kind, data=b""):
        self.name, self.kind, self.data = name, kind, data  # kind: 1 storage, 2 stream, 5 root
        self.children = []
        self.left = self.right = self.child = 0xFFFFFFFF
        self.start, self.size = 0xFFFFFFFE, len(data)


def _key(e):
    return (len(e.name), e.name.upper())


def write_cfb(streams: dict) -> bytes:
    """streams: {'PROJECT': bytes, 'VBA/dir': bytes, ...} -> CFB file bytes."""
    root = _Entry("Root Entry", 5)
    storages = {"": root}
    for path, data in streams.items():
        parts = path.split("/")
        parent = root
        for i, p in enumerate(parts[:-1]):
            key = "/".join(parts[:i + 1])
            if key not in storages:
                storages[key] = _Entry(p, 1)
                parent.children.append(storages[key])
            parent = storages[key]
        parent.children.append(_Entry(parts[-1], 2, data))

    entries = []

    def flatten(e):
        entries.append(e)
        for c in e.children:
            flatten(c)
    flatten(root)
    idx = {id(e): i for i, e in enumerate(entries)}

    def tree(items):  # Balanced BST of siblings (all nodes black)
        if not items:
            return 0xFFFFFFFF
        mid = len(items) // 2
        node = items[mid]
        node.left, node.right = tree(items[:mid]), tree(items[mid + 1:])
        return idx[id(node)]
    for e in entries:
        e.child = tree(sorted(e.children, key=_key))

    # Mini stream for small streams
    mini = bytearray()
    for e in entries:
        if e.kind == 2 and e.size < 4096:
            e.start = len(mini) // 64
            mini += e.data + b"\x00" * (-len(e.data) % 64)
    minifat = []
    for e in entries:
        if e.kind == 2 and e.size < 4096:
            n = (e.size + 63) // 64
            minifat += [e.start + i + 1 for i in range(n - 1)] + [0xFFFFFFFE] if n else []
    root.data, root.size = bytes(mini), len(mini)

    sectors, fat = [], []

    def alloc(data):
        if not data:
            return 0xFFFFFFFE
        start = len(sectors)
        n = (len(data) + 511) // 512
        for i in range(n):
            sectors.append(data[i * 512:(i + 1) * 512].ljust(512, b"\x00"))
            fat.append(start + i + 1 if i < n - 1 else 0xFFFFFFFE)
        return start

    for e in entries:
        if e.kind == 2 and e.size >= 4096:
            e.start = alloc(e.data)
    root.start = alloc(root.data)
    minifat += [0xFFFFFFFF] * (-len(minifat) % 128)
    minifat_bytes = b"".join(struct.pack("<I", x) for x in minifat)
    minifat_start = alloc(minifat_bytes)

    direc = bytearray()
    for e in entries:
        name = e.name.encode("utf-16-le") + b"\x00\x00"
        d = name.ljust(64, b"\x00") + struct.pack("<HBB", len(name), e.kind, 1)
        d += struct.pack("<III", e.left, e.right, e.child)
        d += b"\x00" * 16 + b"\x00" * 4 + b"\x00" * 16
        d += struct.pack("<IQ", e.start if (e.kind == 2 or e.kind == 5) else 0, e.size if e.kind != 1 else 0)
        direc += d
    direc += b"\x00" * (-len(direc) % 512)
    dir_start = alloc(bytes(direc))

    # FAT sectors (each covers 128 entries, including themselves)
    nfat = 1
    while (len(sectors) + nfat) > nfat * 128:
        nfat += 1
    fat_start = len(sectors)
    fat += [0xFFFFFFFD] * nfat
    fat += [0xFFFFFFFF] * (-len(fat) % 128)
    if nfat > 109:
        raise ValueError("File too large for this writer")
    for i in range(nfat):
        sectors.append(b"".join(struct.pack("<I", x) for x in fat[i * 128:(i + 1) * 128]))

    hdr = bytes.fromhex("D0CF11E0A1B11AE1") + b"\x00" * 16
    hdr += struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\x00" * 6
    hdr += struct.pack("<IIIIIIIII", 0, nfat, dir_start, 0, 4096,
                       minifat_start, (len(minifat_bytes) + 511) // 512 if minifat else 0,
                       0xFFFFFFFE, 0)
    difat = [fat_start + i for i in range(nfat)] + [0xFFFFFFFF] * (109 - nfat)
    hdr += b"".join(struct.pack("<I", x) for x in difat)
    return hdr + b"".join(sectors)


# ═════════════════════════════════════════════════════════════════════════════
# VBA project


def _rec(rid, body: bytes) -> bytes:
    return struct.pack("<HI", rid, len(body)) + body


# kind: "doc" (ThisDocument, Sheet1), "class", "form" or "std"; header: the lines of a form before its code
Module = namedtuple("Module", "name kind text header")

CLASS_BASE = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"      # what Office stores for every class module


def load_modules(src_dir):
    mods = []
    for fn in sorted(os.listdir(src_dir)):
        base, ext = os.path.splitext(fn)
        if ext.lower() not in (".bas", ".cls", ".frm"):
            continue
        with open(os.path.join(src_dir, fn), "rb") as f:
            raw = f.read()
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode(CODEPAGE)
        text = text.replace("\r\n", "\n").replace("\n", "\r\n")
        try:
            text.encode(CODEPAGE)
        except UnicodeEncodeError as e:
            sys.exit(f"{fn}: character {text[e.start]!r} cannot be stored in a VBA module (Windows-1252 only)")
        header = ""
        if ext.lower() == ".frm":
            start = text.find("Attribute VB_Name")
            if start < 0 or "Attribute VB_Base" not in text:
                sys.exit(f"{fn}: a form needs its Attribute VB_Name and VB_Base lines")
            header, text = text[:start], text[start:]
        m = re.search(r'^Attribute VB_Name = "([^"]+)"', text, re.M)
        name = m.group(1) if m else re.sub(r"\W", "", base)
        if not m:
            text = f'Attribute VB_Name = "{name}"\r\n' + text
        kind = {".bas": "std", ".frm": "form"}.get(ext.lower(), "doc" if "Attribute VB_Base" in text else "class")
        if kind == "class":
            text = text.replace("\r\n", f'\r\nAttribute VB_Base = "{CLASS_BASE}"\r\n', 1)
        mods.append(Module(name, kind, text, header))
    names = [m.name.lower() for m in mods]
    dup = sorted({n for n in names if names.count(n) > 1})
    if dup:
        sys.exit(f"{src_dir}: two source files give the same module name: {', '.join(dup)}")
    # Document modules first, the workbook / document itself on top
    mods.sort(key=lambda m: (m.kind != "doc", m.name not in ("ThisWorkbook", "ThisDocument")))
    return mods


def check_ribbon(xml_path, mods):
    """Stop when a ribbon callback (onAction, getLabel, onLoad, ...) names a macro that is not in the source."""
    import xml.etree.ElementTree as ET
    root = ET.parse(xml_path).getroot()
    subs = set()
    for m in mods:
        subs.update(x.lower() for x in re.findall(
            r"(?im)^[ \t]*(?:Public[ \t]+|Private[ \t]+|Friend[ \t]+)?(?:Static[ \t]+)?(?:Sub|Function)[ \t]+(\w+)", m.text))
    missing = []
    for el in root.iter():
        for attr, value in el.attrib.items():
            if not re.match(r"(on|get)[A-Z]", attr):
                continue
            target = (el.get("tag") or el.get("id") or "") if value == "RunByName" else value
            for needed in {value, target}:
                if needed and needed.lower() not in subs:
                    missing.append(f'{el.tag.split("}")[-1]} {attr}="{value}" -> {needed}')
    if missing:
        sys.exit(f"{xml_path}: ribbon controls point to macros that are not in the source:\n  " + "\n  ".join(sorted(set(missing))))


def template_dir_head(dir_bytes: bytes) -> bytes:
    """Return PROJECTINFORMATION + PROJECTREFERENCES records (everything before modules)."""
    i = 0
    while i < len(dir_bytes):
        rid, sz = struct.unpack_from("<HI", dir_bytes, i)
        if rid == 0x0F:
            return dir_bytes[:i]
        i += 6 + (6 if rid == 0x09 else sz)
    raise ValueError("PROJECTMODULES record not found in template")


# Libraries no module uses. VBScript is being taken out of Windows, and with a library missing on the PC
# the whole project no longer compiles
DROP_REFERENCES = (b"{3F4DACA7-160D-11D2-A8E9-00104B365C9F}",   # VBScript Regular Expressions
                   b"{0002E157-0000-0000-C000-000000000046}")   # VBA Extensibility


def drop_references(head: bytes) -> bytes:
    """Remove the DROP_REFERENCES entries. An entry is a name record (0x16) and what follows, up to the next name."""
    parts, i, start = [], 0, 0
    while i < len(head):
        rid, sz = struct.unpack_from("<HI", head, i)
        if rid == 0x16:
            parts.append(head[start:i])
            start = i
        i += 6 + (6 if rid == 0x09 else sz)
    parts.append(head[start:])
    return b"".join(p for n, p in enumerate(parts) if n == 0 or not any(g in p.upper() for g in DROP_REFERENCES))


def form_streams(name, header) -> dict:
    """The storage of an empty form: what Word writes for a form without controls (MS-OFORMS 2.1.2, 2.2.10)."""
    def prop(key):
        m = re.search(rf'^\s*{key}\s*=\s*"?([^"\r]*?)"?\s*(?:\'.*)?\r?$', header, re.M)
        if not m:
            sys.exit(f"{name}.frm: no {key} in its header")
        return m.group(1)

    width, height = (round(int(prop(k)) * 2540 / 1440) for k in ("ClientWidth", "ClientHeight"))   # twips to 0.01 mm
    # DrawBuffer, DisplayedSize and LogicalSize are given, everything else is the default
    body = struct.pack("<IIiiii", 0x08000C00, 32000, width, height, 0, 0)
    form = struct.pack("<BBH", 0, 4, len(body)) + body
    form += struct.pack("<HII", 0, 0, 0)        # no class table, no controls
    comp_obj = bytes.fromhex("0100FEFF030A0000FFFFFFFF") + b"\x00" * 16
    for s in (b"Microsoft Forms 2.0 Form\x00", b"Embedded Object\x00"):
        comp_obj += struct.pack("<I", len(s)) + s
    comp_obj += struct.pack("<II", 0, 0x71B239F4) + b"\x00" * 12
    return {f"{name}/\x01CompObj": comp_obj, f"{name}/\x03VBFrame": header.replace(f"}} {name}\r\n", f"}} {name} \r\n").encode(CODEPAGE),
            f"{name}/f": form, f"{name}/o": b""}


def build_vba(template_bin: bytes, mods) -> bytes:
    ole = olefile.OleFileIO(template_bin)
    dir_head = template_dir_head(bytes(decompress_stream(bytearray(ole.openstream("VBA/dir").read()))))
    project_txt = ole.openstream("PROJECT").read().decode(CODEPAGE)
    ole.close()

    if any(m.kind == "form" for m in mods) and b"{0D452EE1-E08F-101A-852E-02608C4D0BB4}" not in dir_head.upper():
        sys.exit("The shell has no reference to Microsoft Forms 2.0, which a form needs")
    d = bytearray(drop_references(dir_head))
    d += _rec(0x0F, struct.pack("<H", len(mods)))
    d += _rec(0x13, struct.pack("<H", 0xFFFF))
    streams = {}
    for name, kind, text, header in mods:
        a, u = name.encode(CODEPAGE), name.encode("utf-16-le")
        d += _rec(0x19, a) + _rec(0x47, u) + _rec(0x1A, a) + _rec(0x32, u)
        d += _rec(0x1C, b"") + _rec(0x48, b"")
        d += _rec(0x31, struct.pack("<I", 0))
        d += _rec(0x1E, struct.pack("<I", 0))
        d += _rec(0x2C, struct.pack("<H", 0xFFFF))
        d += _rec(0x21 if kind == "std" else 0x22, b"")
        if kind in ("class", "form") or re.search(r"^Option Private Module", text, re.M | re.I):
            d += _rec(0x28, b"")
        d += _rec(0x2B, b"")
        streams["VBA/" + name] = compress(text.encode(CODEPAGE))
        if kind == "form":
            streams.update(form_streams(name, header))
    d += struct.pack("<HI", 0x10, 0)

    # PROJECT stream: keep ID/protection/host lines from template, regenerate module lines
    keep = [ln for ln in project_txt.split("\r\n")
            if ln and not re.match(r"^(Document|Module|Class|BaseClass|Package)=", ln)]
    if "[Workspace]" in keep:
        keep = keep[:keep.index("[Workspace]")]
    lines = [ln for ln in keep if ln.startswith("ID=")]
    for m in mods:
        lines.append({"doc": f"Document={m.name}/&H00000000", "class": f"Class={m.name}",
                      "form": f"BaseClass={m.name}", "std": f"Module={m.name}"}[m.kind])
    for ln in keep:
        if not ln.startswith("ID="):
            lines += ["", ln] if ln.startswith("[") else [ln]
    lines += ["", "[Workspace]"] + [f"{m.name}=0, 0, 0, 0, C" + (", 0, 0, 0, 0, C" if m.kind == "form" else "") for m in mods]
    project = "\r\n".join(lines) + "\r\n"

    wm = b"".join(m.name.encode(CODEPAGE) + b"\x00" + m.name.encode("utf-16-le") + b"\x00\x00"
                  for m in mods) + b"\x00\x00"

    streams.update({
        "PROJECT": project.encode(CODEPAGE),
        "PROJECTwm": wm,
        "VBA/_VBA_PROJECT": bytes.fromhex("CC61FFFF000300"),
        "VBA/dir": compress(bytes(d)),
    })
    return write_cfb(streams)


# ═════════════════════════════════════════════════════════════════════════════


VBA_PARTS = ("xl/vbaProject.bin", "word/vbaProject.bin", "ppt/vbaProject.bin")
RIBBON_PART = "customUI/customUI14.xml"


def main():
    if len(sys.argv) not in (3, 4):
        print(__doc__)
        sys.exit(1)
    src_dir, shell = sys.argv[1], sys.argv[2]
    out_path = sys.argv[3] if len(sys.argv) == 4 else shell
    mods = load_modules(src_dir)
    if not mods:
        sys.exit(f"No .bas/.cls/.frm files in {src_dir}")
    xmls = [f for f in os.listdir(src_dir) if f.lower().endswith(".xml")]
    if len(xmls) != 1:
        sys.exit(f"Expected exactly one .xml (the ribbon) in {src_dir}, found {len(xmls)}")
    xml_path = os.path.join(src_dir, xmls[0])
    check_ribbon(xml_path, mods)

    with zipfile.ZipFile(shell) as zin:
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    names = [i.filename for i, _ in items]
    if not any(n in VBA_PARTS for n in names):
        sys.exit(f"{shell} has no VBA project to rebuild")
    if RIBBON_PART not in names:
        sys.exit(f"{shell} has no {RIBBON_PART} part to replace")
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            if info.filename in VBA_PARTS:
                data = build_vba(data, mods)
            elif info.filename == RIBBON_PART:
                with open(xml_path, "rb") as f:
                    data = f.read()
            zout.writestr(info, data)
    with open(out_path, "wb") as f:
        f.write(out.getvalue())
    print(f"Built {out_path}: " + ", ".join(m.name for m in mods))


if __name__ == "__main__":
    main()
