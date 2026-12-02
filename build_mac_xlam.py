"""Rebuild abs_xlsx_turbo as a Mac Excel .xlam.

The legacy add-in is saved as an Open XML add-in. This script strips the
Windows p-code cache so Excel recompiles the edited source, keeps the
UserForms, and adds a ribbon tab. The worksheet menu bar is not shown on
current Mac Excel, and a failure there used to abort Workbook_Open before the
shortcuts were registered.
"""

from __future__ import annotations

import math
import shutil
import struct
import zipfile
from pathlib import Path

import olefile
from oletools.olevba import VBA_Project, copytoken_help, decompress_stream

ROOT = Path(__file__).resolve().parent
UNPACKED = ROOT / "package" / "workbook"
SOURCE_BIN = UNPACKED / "xl" / "vbaProject.bin"
OUT_XLAM = ROOT / "abs_xlsx_turbo.xlam"

ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
FREESECT = 0xFFFFFFFF
NOSTREAM = 0xFFFFFFFF
MINI_CUTOFF = 4096
SECTOR = 512
MINI = 64

THISWORKBOOK_TAIL = """Private Sub Workbook_Open()
    ' The worksheet menu bar is not shown on current Mac Excel. Building it
    ' there errors, and that error used to skip the shortcut keys.
    If Not RunningOnMac() Then
        On Error Resume Next
        Create_Menu_Bar
        Create_Menu_Items
        About_Menu_Item
        On Error GoTo 0
    End If
    Shortcut_Keys
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    If Not RunningOnMac() Then
        Delete_Menu
    End If
    Reset_Keys
End Sub

Private Function RunningOnMac() As Boolean
    RunningOnMac = (InStr(1, Application.OperatingSystem, "Mac", vbTextCompare) > 0)
End Function
"""

RIBBON_CALLBACKS = """
' Ribbon callbacks for the add-in tab.
Public Sub Ribbon_Font_Color_Toggle(control As IRibbonControl)
    Font_Color_Toggle
End Sub

Public Sub Ribbon_Fill_Toggle(control As IRibbonControl)
    Fill_Toggle
End Sub

Public Sub Ribbon_Border_Toggle(control As IRibbonControl)
    Border_Toggle
End Sub

Public Sub Ribbon_Number_Toggle(control As IRibbonControl)
    Currency_Formatting_Toggle
End Sub

Public Sub Ribbon_Alignment_Toggle(control As IRibbonControl)
    Center_Across_Selection
End Sub

Public Sub Ribbon_Increase_Decimal(control As IRibbonControl)
    Increase_Decimal
End Sub

Public Sub Ribbon_Decrease_Decimal(control As IRibbonControl)
    Decrease_Decimal
End Sub

Public Sub Ribbon_View_Increase(control As IRibbonControl)
    View_Increase
End Sub

Public Sub Ribbon_View_Decrease(control As IRibbonControl)
    View_Decrease
End Sub

Public Sub Ribbon_About(control As IRibbonControl)
    AbsForm3.Show
End Sub
"""

CUSTOM_UI = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabABS" label="ABS">
        <group id="grpFormat" label="Format">
          <button id="btnColor" label="Color" screentip="Color Toggle" supertip="Ctrl+Shift+C" onAction="Ribbon_Font_Color_Toggle" imageMso="FontColorPicker"/>
          <button id="btnFill" label="Fill" screentip="Fill Toggle" supertip="Ctrl+Shift+V" onAction="Ribbon_Fill_Toggle" imageMso="ShapeFillColorPicker"/>
          <button id="btnBorder" label="Border" screentip="Border Toggle" supertip="Ctrl+Shift+B" onAction="Ribbon_Border_Toggle" imageMso="BordersAll"/>
          <button id="btnNumber" label="Number" screentip="Number Toggle" supertip="Ctrl+Shift+N" onAction="Ribbon_Number_Toggle" imageMso="NumberFormatGallery"/>
          <button id="btnAlign" label="Align" screentip="Alignment Toggle" supertip="Ctrl+Shift+M" onAction="Ribbon_Alignment_Toggle" imageMso="AlignCenter"/>
        </group>
        <group id="grpDecimal" label="Decimals">
          <button id="btnIncDec" label="Increase Decimal" screentip="Increase Decimal" supertip="Ctrl+Shift+Comma" onAction="Ribbon_Increase_Decimal" imageMso="DecimalsIncrease"/>
          <button id="btnDecDec" label="Decrease Decimal" screentip="Decrease Decimal" supertip="Ctrl+Shift+Period" onAction="Ribbon_Decrease_Decimal" imageMso="DecimalsDecrease"/>
        </group>
        <group id="grpZoom" label="Zoom">
          <button id="btnZoomIn" label="Zoom In" screentip="Increase Zoom" supertip="Ctrl+Shift+K" onAction="Ribbon_View_Increase" imageMso="ZoomIn"/>
          <button id="btnZoomOut" label="Zoom Out" screentip="Decrease Zoom" supertip="Ctrl+Shift+L" onAction="Ribbon_View_Decrease" imageMso="ZoomOut"/>
        </group>
        <group id="grpAbout" label="About">
          <button id="btnAbout" label="About" onAction="Ribbon_About" imageMso="Info"/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""


def compress_chunk(chunk: bytes) -> bytes:
    tokens: list[tuple] = []
    pos = 0
    while pos < len(chunk):
        difference = pos
        match: tuple[int, int] | None = None
        if difference > 0:
            _, _, _, maximum_length = copytoken_help(difference, 0)
            limit = min(len(chunk) - pos, maximum_length)
            best_len = 2
            best_offset = 0
            window_end = pos
            for start in range(0, window_end):
                length = 0
                while (
                    length < limit
                    and chunk[pos + length] == chunk[start + length]
                ):
                    length += 1
                if length > best_len:
                    best_len = length
                    best_offset = pos - start
                    if best_len == limit:
                        break
            if best_len >= 3:
                match = (best_offset, best_len)
        if match is None:
            tokens.append(("lit", chunk[pos]))
            pos += 1
        else:
            tokens.append(("copy", match[0], match[1]))
            pos += match[1]

    out = bytearray()
    index = 0
    while index < len(tokens):
        flag_at = len(out)
        out.append(0)
        flag = 0
        for bit in range(8):
            if index >= len(tokens):
                break
            kind = tokens[index]
            if kind[0] == "lit":
                out.append(kind[1])
            else:
                _, offset, length = kind
                consumed = sum(
                    1 if tokens[j][0] == "lit" else tokens[j][2]
                    for j in range(index)
                )
                _, _, bit_count, maximum_length = copytoken_help(consumed, 0)
                if length > maximum_length or offset > (1 << bit_count):
                    raise RuntimeError("copy token does not fit")
                token = ((offset - 1) << (16 - bit_count)) | (length - 3)
                out += struct.pack("<H", token & 0xFFFF)
                flag |= 1 << bit
            index += 1
        out[flag_at] = flag
    return bytes(out)


def compress_vba(data: bytes) -> bytes:
    out = bytearray(b"\x01")
    pos = 0
    if not data:
        header = (1 << 15) | (0b011 << 12) | 0
        out += struct.pack("<H", header)
        out.append(0)
        return bytes(out)
    while pos < len(data):
        chunk = data[pos : pos + 4096]
        pos += len(chunk)
        packed = compress_chunk(chunk)
        if len(chunk) == 4096 and len(packed) >= 4096:
            header = (0b011 << 12) | 4095
            out += struct.pack("<H", header)
            out += chunk
            continue
        if len(packed) > 4096:
            raise RuntimeError(f"compressed chunk is {len(packed)} bytes")
        size_field = len(packed) - 1
        header = (1 << 15) | (0b011 << 12) | size_field
        out += struct.pack("<H", header)
        out += packed
    return bytes(out)


def guid_to_bytes(text: str) -> bytes:
    if not text:
        return b"\x00" * 16
    parts = text.strip("{}").split("-")
    return struct.pack("<IHH", int(parts[0], 16), int(parts[1], 16), int(parts[2], 16)) + bytes.fromhex(
        parts[3] + parts[4]
    )


def pack_direntry(entry, start: int, size: int) -> bytes:
    name = entry.name_utf16
    if not name.endswith(b"\x00\x00"):
        name = name + b"\x00\x00"
    name_len = len(entry.name_utf16) + 2
    blob = bytearray(128)
    blob[: len(name)] = name[:64]
    struct.pack_into("<H", blob, 64, name_len)
    blob[66] = entry.entry_type
    blob[67] = entry.color
    struct.pack_into("<III", blob, 68, entry.sid_left, entry.sid_right, entry.sid_child)
    blob[80:96] = guid_to_bytes(entry.clsid or "")
    struct.pack_into("<I", blob, 96, entry.dwUserFlags)
    struct.pack_into("<QQ", blob, 100, entry.createTime, entry.modifyTime)
    struct.pack_into("<IQ", blob, 116, start & 0xFFFFFFFF, size)
    return bytes(blob)


def children(entries, sid: int) -> list[int]:
    child = entries[sid].sid_child
    if child == NOSTREAM:
        return []
    found = []
    stack = [child]
    while stack:
        current = stack.pop()
        if current == NOSTREAM:
            continue
        found.append(current)
        node = entries[current]
        if node.sid_left != NOSTREAM:
            stack.append(node.sid_left)
        if node.sid_right != NOSTREAM:
            stack.append(node.sid_right)
    return found


def collect_streams(ole) -> dict[int, bytes]:
    entries = ole.direntries
    streams: dict[int, bytes] = {}

    def walk(sid: int, path: list[str]) -> None:
        entry = entries[sid]
        if entry.entry_type == 2:
            streams[sid] = b"" if entry.size == 0 else ole.openstream(path).read()
        for child in children(entries, sid):
            walk(child, path + [entries[child].name])

    for top in children(entries, 0):
        walk(top, [entries[top].name])
    return streams


def load_modules(ole):
    project = VBA_Project(ole, "", "PROJECT", "VBA/dir", relaxed=False)
    project.parse_project_stream()
    list(project.parse_modules())
    return project


def edit_source(name: str, raw: bytes) -> bytes:
    text = raw.decode("mac-roman")
    if name == "ThisWorkbook":
        marker = "Private Sub Workbook_Open()"
        head, _, _ = text.partition(marker)
        text = head + THISWORKBOOK_TAIL
        if not text.endswith("\n"):
            text += "\n"
    elif name == "Module1" and "Public Sub Ribbon_Font_Color_Toggle(" not in text:
        if not text.endswith("\n"):
            text += "\n"
        text += RIBBON_CALLBACKS
        if not text.endswith("\n"):
            text += "\n"
    return text.encode("mac-roman")


def relink_directories(entries) -> None:
    """Directory siblings are a tree sorted by name. Renames have to be re-linked.

    Olefile compares directory entries by name, and a form storage shares its
    name with the form's VBA stream. Look up each storage by its own index.
    """

    def rebuild(sids: list[int]) -> int:
        ordered = sorted(sids, key=lambda sid: entries[sid].name.upper())

        def place(items: list[int]) -> int:
            if not items:
                return NOSTREAM
            mid = len(items) // 2
            sid = items[mid]
            entries[sid].sid_left = place(items[:mid])
            entries[sid].sid_right = place(items[mid + 1 :])
            entries[sid].color = 1
            return sid

        return place(ordered)

    groups = [
        (sid, children(entries, sid))
        for sid, entry in enumerate(entries)
        if entry is not None and entry.entry_type in (1, 5)
    ]
    for sid, sids in groups:
        entries[sid].sid_child = rebuild(sids)


def zero_module_offsets(dir_plain: bytes, expected: list[int]) -> bytes:
    marker = b"\x31\x00\x04\x00\x00\x00"
    found = []
    start = 0
    data = bytearray(dir_plain)
    while True:
        at = data.find(marker, start)
        if at < 0:
            break
        offset = struct.unpack_from("<I", data, at + len(marker))[0]
        found.append(offset)
        struct.pack_into("<I", data, at + len(marker), 0)
        start = at + len(marker) + 4
    if found != expected:
        raise SystemExit(f"module offsets {found} != {expected}")
    return bytes(data)


def build_cfb(entries, streams: dict[int, bytes]) -> bytes:
    small: list[tuple[int, bytes]] = []
    large: list[tuple[int, bytes]] = []
    for sid, entry in enumerate(entries):
        if entry is None or entry.entry_type != 2:
            continue
        payload = streams.get(sid, b"")
        if entry.entry_type == 2 and len(payload) == 0:
            continue
        if len(payload) < MINI_CUTOFF:
            small.append((sid, payload))
        else:
            large.append((sid, payload))

    mini_map: dict[int, tuple[int, int]] = {}
    mini_blob = bytearray()
    for sid, payload in small:
        start = len(mini_blob) // MINI
        mini_blob += payload
        pad = (-len(payload)) % MINI
        mini_blob += b"\x00" * pad
        mini_map[sid] = (start, len(payload))
    mini_count = len(mini_blob) // MINI

    dir_count = sum(1 for entry in entries if entry is not None)
    dir_sectors = math.ceil(dir_count * 128 / SECTOR)
    mini_fat_sectors = max(1, math.ceil(mini_count / 128))
    mini_stream_sectors = math.ceil(len(mini_blob) / SECTOR) if mini_blob else 0
    large_sectors = sum(math.ceil(len(payload) / SECTOR) for _, payload in large)

    fat_sectors = 1
    while True:
        total = fat_sectors + dir_sectors + mini_fat_sectors + mini_stream_sectors + large_sectors
        needed = max(1, math.ceil(total / 128))
        if needed == fat_sectors:
            break
        fat_sectors = needed

    cursor = 0

    def take(count: int) -> list[int]:
        nonlocal cursor
        block = list(range(cursor, cursor + count))
        cursor += count
        return block

    fat_chain = take(fat_sectors)
    dir_chain = take(dir_sectors)
    minifat_chain = take(mini_fat_sectors)
    ministream_chain = take(mini_stream_sectors)
    large_chains: dict[int, list[int]] = {}
    for sid, payload in large:
        large_chains[sid] = take(math.ceil(len(payload) / SECTOR))

    total_sectors = cursor
    fat = [FREESECT] * (fat_sectors * 128)
    for index, sector in enumerate(fat_chain):
        fat[sector] = FATSECT
    for chain in (dir_chain, minifat_chain, ministream_chain, *large_chains.values()):
        for index, sector in enumerate(chain):
            fat[sector] = chain[index + 1] if index + 1 < len(chain) else ENDOFCHAIN

    mini_fat = [FREESECT] * (mini_fat_sectors * 128)
    for start, payload_len in mini_map.values():
        count = math.ceil(payload_len / MINI) if payload_len else 0
        for step in range(count):
            mini_at = start + step
            mini_fat[mini_at] = mini_at + 1 if step + 1 < count else ENDOFCHAIN

    packed_entries = bytearray()
    for sid, entry in enumerate(entries):
        if entry is None:
            continue
        if entry.entry_type == 5:
            start = ministream_chain[0] if ministream_chain else ENDOFCHAIN
            size = len(mini_blob)
        elif entry.entry_type == 2 and sid in mini_map:
            start, size = mini_map[sid]
        elif entry.entry_type == 2 and sid in large_chains:
            start = large_chains[sid][0]
            size = len(streams[sid])
        elif entry.entry_type == 2:
            start = ENDOFCHAIN
            size = 0
        else:
            start = 0
            size = 0
        packed_entries += pack_direntry(entry, start, size)
    packed_entries += b"\x00" * ((-len(packed_entries)) % SECTOR)

    sectors = [bytearray(SECTOR) for _ in range(total_sectors)]
    for index, sector in enumerate(fat_chain):
        chunk = fat[index * 128 : (index + 1) * 128]
        sectors[sector][:] = struct.pack("<128I", *chunk)
    for index, sector in enumerate(minifat_chain):
        chunk = mini_fat[index * 128 : (index + 1) * 128]
        sectors[sector][:] = struct.pack("<128I", *chunk)
    for index, sector in enumerate(dir_chain):
        sectors[sector][:] = packed_entries[index * SECTOR : (index + 1) * SECTOR]
    padded_mini = mini_blob + b"\x00" * ((-len(mini_blob)) % SECTOR)
    for index, sector in enumerate(ministream_chain):
        sectors[sector][:] = padded_mini[index * SECTOR : (index + 1) * SECTOR]
    for sid, chain in large_chains.items():
        payload = streams[sid] + b"\x00" * ((-len(streams[sid])) % SECTOR)
        for index, sector in enumerate(chain):
            sectors[sector][:] = payload[index * SECTOR : (index + 1) * SECTOR]

    header = bytearray(SECTOR)
    header[0:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    struct.pack_into("<HH", header, 0x18, 0x003E, 0x0003)
    struct.pack_into("<H", header, 0x1C, 0xFFFE)
    struct.pack_into("<HH", header, 0x1E, 9, 6)
    struct.pack_into("<III", header, 0x28, 0, fat_sectors, dir_chain[0])
    struct.pack_into("<I", header, 0x38, MINI_CUTOFF)
    struct.pack_into("<II", header, 0x3C, minifat_chain[0], mini_fat_sectors)
    struct.pack_into("<II", header, 0x44, ENDOFCHAIN, 0)
    for index, sector in enumerate(fat_chain):
        struct.pack_into("<I", header, 0x4C + index * 4, sector)
    for index in range(len(fat_chain), 109):
        struct.pack_into("<I", header, 0x4C + index * 4, FREESECT)
    return bytes(header) + b"".join(sectors)


def patch_vba_project() -> bytes:
    ole = olefile.OleFileIO(str(SOURCE_BIN))
    entries = ole.direntries
    streams = collect_streams(ole)
    project = load_modules(ole)
    by_stream = {module.streamname: module for module in project.modules}

    for sid, entry in enumerate(entries):
        if entry is None or entry.entry_type != 2:
            continue
        if entry.name not in by_stream:
            continue
        module = by_stream[entry.name]
        parent_is_vba = any(
            entries[parent].name == "VBA" and sid in children(entries, parent)
            for parent, parent_entry in enumerate(entries)
            if parent_entry is not None and parent_entry.entry_type == 1 and parent_entry.name == "VBA"
        )
        if not parent_is_vba:
            continue
        edited = edit_source(module.name_str, module.code_raw)
        streams[sid] = compress_vba(edited)
        if decompress_stream(streams[sid]) != edited:
            raise SystemExit(f"round-trip failed for {module.name_str}")

    dir_sid = next(
        sid
        for sid, entry in enumerate(entries)
        if entry is not None and entry.name == "dir" and entry.entry_type == 2
    )
    plain = decompress_stream(streams[dir_sid])
    expected = [module.textoffset for module in project.modules]
    plain = zero_module_offsets(plain, expected)
    streams[dir_sid] = compress_vba(plain)
    if decompress_stream(streams[dir_sid]) != plain:
        raise SystemExit("dir stream round-trip failed")
    # Drop the compiled cache. Excel recompiles when this stream is only the
    # version header and the module streams contain source.
    project_sid = next(
        sid
        for sid, entry in enumerate(entries)
        if entry is not None and entry.name == "_VBA_PROJECT" and entry.entry_type == 2
    )
    streams[project_sid] = b"\xcc\x61\xff\xff\x00\x00\x00"
    # The project was locked for viewing. Excel will not recompile a locked
    # project after the performance cache is removed, so the lock has to go.
    project_stream_sid = next(
        sid
        for sid, entry in enumerate(entries)
        if entry is not None and entry.name == "PROJECT" and entry.entry_type == 2
    )
    unlocked = []
    for line in streams[project_stream_sid].splitlines(keepends=True):
        if line.startswith((b"CMG=", b"DPB=", b"GC=", b"HelpFile=")):
            continue
        unlocked.append(line)
    streams[project_stream_sid] = b"".join(unlocked)
    relink_directories(entries)
    return build_cfb(entries, streams)


def write_xlam(vba_project: bytes) -> None:
    staging = Path("/tmp/abs-xlsx-turbo-staging")
    if staging.exists():
        shutil.rmtree(staging)
    shutil.copytree(UNPACKED, staging)
    (staging / "xl" / "vbaProject.bin").write_bytes(vba_project)
    core_path = staging / "docProps" / "core.xml"
    core = core_path.read_text(encoding="utf-8")
    if "<dc:title>" not in core:
        core = core.replace(
            "<dc:creator>",
            "<dc:title>abs_xlsx_turbo</dc:title><dc:creator>",
            1,
        )
        core_path.write_text(core, encoding="utf-8")
    custom = staging / "customUI"
    custom.mkdir()
    (custom / "customUI14.xml").write_text(CUSTOM_UI, encoding="utf-8")
    rels = staging / "_rels" / ".rels"
    text = rels.read_text(encoding="utf-8")
    needle = "</Relationships>"
    insertion = (
        '<Relationship Id="rId4" '
        'Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" '
        'Target="customUI/customUI14.xml"/>'
    )
    if needle not in text:
        raise SystemExit("workbook relationships were not where we expected")
    rels.write_text(text.replace(needle, insertion + needle), encoding="utf-8")

    if OUT_XLAM.exists():
        OUT_XLAM.unlink()
    with zipfile.ZipFile(OUT_XLAM, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path in sorted(staging.rglob("*")):
            if path.is_file():
                archive.write(path, path.relative_to(staging).as_posix())


def main() -> None:
    for sample in (b"hello", b"a" * 5000, b"\x00\x01abc" * 300):
        if decompress_stream(compress_vba(sample)) != sample:
            raise SystemExit("compressor self-test failed")
    vba_project = patch_vba_project()
    probe = Path("/tmp/abs-xlsx-turbo-vba.bin")
    probe.write_bytes(vba_project)
    olefile.OleFileIO(str(probe))
    project = load_modules(olefile.OleFileIO(str(probe)))
    names = {module.name_str for module in project.modules}
    ready = [module for module in project.modules if module.name_str == "Module1"][0]
    if b"Ribbon_Font_Color_Toggle" not in ready.code_raw or b"Ribbon_About" not in ready.code_raw:
        raise SystemExit("edited module did not reload")
    if "AbsForm3" not in names or "AbsOptions" not in names:
        raise SystemExit(f"forms were not renamed: {sorted(names)}")
    if any(module.textoffset != 0 for module in project.modules):
        raise SystemExit("performance cache was not removed")
    write_xlam(vba_project)
    leftover = [
        token
        for token in (b"MSForms.exd", b"DOCUME", b"HelpFile=")
        if token in OUT_XLAM.read_bytes()
    ]
    if leftover:
        raise SystemExit(f"legacy names remain in the add-in: {leftover}")
    print(f"wrote {OUT_XLAM} ({OUT_XLAM.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
