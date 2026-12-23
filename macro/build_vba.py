"""Compiles integration_macro.bas into vbaProject.bin, the form Excel stores macros in.

Run this after every edit to the .bas file:  python macro/build_vba.py
Excel is not needed. The project holds source only; Excel compiles it on first open.
"""
import struct
from pathlib import Path

HERE = Path(__file__).parent
MODULE = "IntegrationTool"
N_SHEETS = 5                 # must equal the number of sheets integration.py creates

DOC = ('Attribute VB_Name = "{name}"\r\nAttribute VB_Base = "0{{{guid}}}"\r\n'
       'Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n'
       'Attribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n'
       'Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n')
G_BOOK = "00020819-0000-0000-C000-000000000046"
G_SHEET = "00020820-0000-0000-C000-000000000046"
REFS = [("stdole", r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32"
                   r"\stdole2.tlb#OLE Automation"),
        ("Office", r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\Program Files"
                   r"\Common Files\Microsoft Shared\OFFICE16\MSO.DLL"
                   r"#Microsoft Office 16.0 Object Library")]


def compress(data):
    """MS-OVBA 2.4.1 compression."""
    out = bytearray([1])
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body, pos = bytearray(), 0
        while pos < len(chunk):
            flag_at = len(body)
            body.append(0)
            for bit in range(8):
                if pos >= len(chunk):
                    break
                bits = 4
                while (1 << bits) < pos:
                    bits += 1
                max_len = min((0xFFFF >> bits) + 3, len(chunk) - pos)
                best_len = best_off = 0
                for cand in range(pos - 1, -1, -1):
                    n = 0
                    while n < max_len and chunk[cand + n] == chunk[pos + n]:
                        n += 1
                    if n > best_len:
                        best_len, best_off = n, pos - cand
                        if n == max_len:
                            break
                if best_len >= 3:
                    body[flag_at] |= 1 << bit
                    body += struct.pack("<H", ((best_off - 1) << (16 - bits)) | (best_len - 3))
                    pos += best_len
                else:
                    body.append(chunk[pos])
                    pos += 1
        if len(body) > 4096 or (len(body) >= 4096 and len(chunk) == 4096):
            out += struct.pack("<H", 0x3FFF) + chunk.ljust(4096, b"\0")
        else:
            out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3)) + body
    return bytes(out)


def rec(rid, payload=b""):
    return struct.pack("<HI", rid, len(payload)) + payload


def dir_stream(modules):
    u = lambda s: s.encode("utf-16-le")
    a = lambda s: s.encode("cp1252")
    d = (rec(1, struct.pack("<I", 1)) + rec(2, struct.pack("<I", 0x409))
         + rec(0x14, struct.pack("<I", 0x409)) + rec(3, struct.pack("<H", 1252))
         + rec(4, b"VBAProject") + rec(5) + rec(0x40) + rec(6) + rec(0x3D)
         + rec(7, struct.pack("<I", 0)) + rec(8, struct.pack("<I", 0))
         + struct.pack("<HIIH", 9, 4, 1, 1) + rec(0x0C) + rec(0x3C))
    for name, lib in REFS:
        d += rec(0x16, a(name)) + rec(0x3E, u(name))
        d += rec(0x0D, struct.pack("<I", len(lib)) + a(lib) + struct.pack("<IH", 0, 0))
    d += rec(0x0F, struct.pack("<H", len(modules))) + rec(0x13, b"\xff\xff")
    for name, is_doc, _ in modules:
        d += (rec(0x19, a(name)) + rec(0x47, u(name)) + rec(0x1A, a(name)) + rec(0x32, u(name))
              + rec(0x1C) + rec(0x48) + rec(0x31, struct.pack("<I", 0))
              + rec(0x1E, struct.pack("<I", 0)) + rec(0x2C, b"\xff\xff")
              + rec(0x22 if is_doc else 0x21) + rec(0x2B))
    return d + rec(0x10)


def project_stream(modules):
    # The ID / CMG / DPB / GC set is the standard "not locked, no password" one.
    lines = ['ID="{8D807122-0657-42C8-BC6F-4B5FD08031C9}"']
    lines += [f"Document={n}/&H00000000" if doc else f"Module={n}" for n, doc, _ in modules]
    lines += ['Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              'CMG="DBD966ECE4F0E4F0E4F0E4F0"', 'DPB="5557E86E18E919E919E9"',
              'GC="CFCD72F0961011111111EE"', "", "[Host Extender Info]",
              "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000", "",
              "[Workspace]"]
    lines += [f"{n}=0, 0, 0, 0, C" for n, _, _ in modules]
    return ("\r\n".join(lines) + "\r\n").encode("cp1252")


def ole_file(root_streams, storage, storage_streams):
    """A minimal compound file: some streams in the root plus one storage of streams."""
    FREE, END, FATSECT, NONE = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
    entries = [["Root Entry", 5, b"", NONE, NONE, NONE, 0]]
    order = lambda n: (len(n), n.upper())

    def tree(ids):
        """Balanced binary tree of siblings; the deepest, partial level is coloured red."""
        ids = sorted(ids, key=lambda i: order(entries[i][0]))
        full = (len(ids) + 1).bit_length() - 1

        def build(lo, hi, depth):
            if lo >= hi:
                return NONE
            mid = (lo + hi) // 2
            e = entries[ids[mid]]
            e[3], e[4] = build(lo, mid, depth + 1), build(mid + 1, hi, depth + 1)
            e[6] = 0 if depth >= full else 1
            return ids[mid]
        return build(0, len(ids), 0)

    entries.append([storage, 1, b"", NONE, NONE, NONE, 1])
    top, inner = [1], []
    for n, data in root_streams:
        top.append(len(entries)); entries.append([n, 2, data, NONE, NONE, NONE, 1])
    for n, data in storage_streams:
        inner.append(len(entries)); entries.append([n, 2, data, NONE, NONE, NONE, 1])
    entries[0][5], entries[1][5] = tree(top), tree(inner)
    entries[0][6] = 1

    mini, minifat, big, start = bytearray(), [], [], {}
    for i, e in enumerate(entries):
        if e[1] != 2:
            continue
        if not e[2]:
            start[i] = END
        elif len(e[2]) < 4096:
            n = (len(e[2]) + 63) // 64
            start[i] = len(minifat)
            minifat += [len(minifat) + k + 1 for k in range(n - 1)] + [END]
            mini += e[2].ljust(n * 64, b"\0")
        else:
            big.append(i)

    sectors, fat = [], []

    def put(data):
        n = (len(data) + 511) // 512
        if not n:
            return END
        first = len(sectors)
        for k in range(n):
            sectors.append(data[k * 512:(k + 1) * 512].ljust(512, b"\0"))
            fat.append(first + k + 1 if k < n - 1 else END)
        return first

    for i in big:
        start[i] = put(entries[i][2])
    mini_start = put(bytes(mini))
    mf = struct.pack(f"<{len(minifat)}I", *minifat)
    mf = mf.ljust((len(mf) + 511) // 512 * 512, b"\xff")
    mf_start = put(mf)
    entry_bytes = b""
    for i, (n, kind, data, left, right, child, colour) in enumerate(entries):
        nm = n.encode("utf-16-le") + b"\0\0"
        first = mini_start if i == 0 else start.get(i, 0)
        size = len(mini) if i == 0 else len(data)
        entry_bytes += (nm.ljust(64, b"\0") + struct.pack("<HBBIII", len(nm), kind, colour,
                        left, right, child) + b"\0" * 36 + struct.pack("<IQ", first, size))
    while len(entry_bytes) % 512:
        entry_bytes += b"\0" * 68 + struct.pack("<III", NONE, NONE, NONE) + b"\0" * 48
    dir_start = put(entry_bytes)
    n_fat = 1
    while (len(sectors) + n_fat) > n_fat * 128:
        n_fat += 1
    fat_at = len(sectors)
    fat += [FATSECT] * n_fat
    fat += [FREE] * (n_fat * 128 - len(fat))
    head = (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 16
            + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\0" * 6
            + struct.pack("<IIIIIIIII", 0, n_fat, dir_start, 0, 4096, mf_start,
                          len(mf) // 512, END, 0)
            + struct.pack("<109I", *([fat_at + k for k in range(n_fat)]
                                     + [FREE] * (109 - n_fat))))
    return head + b"".join(sectors) + struct.pack(f"<{len(fat)}I", *fat)


def build():
    source = (HERE / "integration_macro.bas").read_text(encoding="ascii")
    source = "\r\n".join(source.splitlines()) + "\r\n"
    modules = [("ThisWorkbook", True, DOC.format(name="ThisWorkbook", guid=G_BOOK))]
    modules += [(f"Sheet{i}", True, DOC.format(name=f"Sheet{i}", guid=G_SHEET))
                for i in range(1, N_SHEETS + 1)]
    modules.append((MODULE, False, source))
    wm = b"".join(n.encode("cp1252") + b"\0" + n.encode("utf-16-le") + b"\0\0"
                  for n, _, _ in modules) + b"\0\0"
    vba = [("dir", compress(dir_stream(modules))),
           ("_VBA_PROJECT", bytes.fromhex("cc61ffff000000"))]
    vba += [(n, compress(src.encode("cp1252"))) for n, _, src in modules]
    return ole_file([("PROJECT", project_stream(modules)), ("PROJECTwm", wm)], "VBA", vba)


if __name__ == "__main__":
    out = HERE / "vbaProject.bin"
    out.write_bytes(build())
    print(f"Wrote {out} ({out.stat().st_size:,} bytes)")
