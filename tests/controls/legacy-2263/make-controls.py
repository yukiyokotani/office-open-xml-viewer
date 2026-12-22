"""Builds the controls of cases.json from the flat ODF sources in src/.

    python3 make-controls.py      (needs LibreOffice's soffice and olefile)

LibreOffice writes a plain DOC, XLS or PPT file; the script then changes the
bytes a case is about. Every patch keeps the length of its stream.
"""
import os
import re
import shutil
import struct
import subprocess
import tempfile

import olefile

HERE = os.path.dirname(os.path.abspath(__file__))


def convert(work, source, kind):
    subprocess.run(
        ["soffice", "--headless", f"-env:UserInstallation=file://{work}/profile",
         "--convert-to", kind, "--outdir", work, os.path.join(HERE, "src", source)],
        check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return os.path.join(work, os.path.splitext(source)[0] + "." + kind)


def control(base, name, stream, patch):
    out = os.path.join(HERE, name)
    shutil.copyfile(base, out)
    with olefile.OleFileIO(out, write_mode=True) as cfb:
        data = bytearray(cfb.openstream(stream).read())
        size = len(data)
        patch(data)
        assert len(data) == size, name
        cfb.write_stream(stream, bytes(data))


def records(data, kind):
    """Offsets of the bodies of the BIFF records of one kind."""
    at, found = 0, []
    while at + 4 <= len(data):
        code, size = struct.unpack_from("<HH", data, at)
        if code == kind:
            found.append(at + 4)
        at += 4 + size
    return found


def u16(data, at, value):
    struct.pack_into("<H", data, at, value)


def only(data, old, new):
    assert data.count(old) == 1 and len(old) == len(new), old.hex()
    at = data.index(old)
    data[at:at + len(old)] = new


def prop(code, value):
    return struct.pack("<HI", code, value)


# XLS -----------------------------------------------------------------------
def format_ids(first, second):
    # LibreOffice itself gives every CondFmt the nID 0 (bits 1 to 15).
    def patch(data):
        for at, value in zip(records(data, 0x01B0), (first, second)):
            u16(data, at + 2, value << 1)
    return patch


def row_heights(data):
    # Rows 1 and 2; row 3 keeps its 720 twips.
    first, second, _ = records(data, 0x0208)
    u16(data, first + 6, 0x8000)
    u16(data, second + 6, 13065)


def palette_57(data):
    (at,) = records(data, 0x0092)
    u16(data, at, 57)
    data[at + 10:at + 14] = b"\x12\x34\x56\x00"  # row 3: palette entry 2


def palette_7(data):
    """Keeps seven of the 56 colors; the stream is filled up after its end."""
    palette_57(data)
    (at,) = records(data, 0x0092)
    removed = (56 - 7) * 4
    struct.pack_into("<HH", data, at - 2, 2 + 7 * 4, 7)
    del data[at + 2 + 7 * 4:at + 2 + 56 * 4]
    data.extend(bytes(removed))
    (sheet,) = records(data, 0x0085)
    struct.pack_into("<I", data, sheet,
                     struct.unpack_from("<I", data, sheet)[0] - removed)


def anchor_text(data):
    # The TxO records say top, middle and bottom.
    ends = [m.start() for m in re.finditer(re.escape(b"\x87\x00"), data)]
    assert len(ends) == 3
    for at, value in zip(ends, (2, 0, 1)):
        data[at + 2:at + 6] = struct.pack("<I", value)


def zero_extents(data):
    # OfficeArtClientAnchorSheet: flag, colL, dxL, rwT, dyT, colR, dxR, rwB, dyB.
    anchors = [m.start() + 8 for m in re.finditer(
        re.escape(b"\x00\x00\x10\xf0\x12\x00\x00\x00"), data)]
    assert len(anchors) == 3
    width, height, both = anchors
    for at in (width, both):
        data[at + 10:at + 14] = data[at + 2:at + 6]
    for at in (height, both):
        data[at + 14:at + 18] = data[at + 6:at + 10]


# DOC -----------------------------------------------------------------------
def sizes(data):
    # sprmCHps: 15.5 pt and 16.5 pt become 0 and 3277 half-points.
    only(data, b"\x43\x4a\x1f\x00", b"\x43\x4a\x00\x00")
    only(data, b"\x43\x4a\x21\x00", b"\x43\x4a\xcd\x0c")


def border_type(data):
    # The four borders of BORDERTWO (0x654321): brcType 1 becomes 0xFF.
    old = b"\x65\x43\x21\x00\x08\x01"
    count = data.count(old)
    assert count == 4, count
    data[:] = data.replace(old, b"\x65\x43\x21\x00\x08\xff")
    for code in (b"\x24\x64", b"\x25\x64", b"\x26\x64", b"\x27\x64"):
        at = data.index(code)
        assert data[at + 2:at + 4] == b"\x08\x01"
        data[at + 3] = 0xFF


FILL_NAME = prop(0x0087, 1)


def drawing(shape_type, *changes):
    def patch(data):
        rectangle = b"\x12\x00\x0a\xf0\x08\x00\x00\x00"
        at = data.index(rectangle)
        u16(data, at, shape_type << 4 | 2)
        for old, new in changes:
            only(data, old, new)
    return patch


def name_first(data):
    """Moves the shape name before a wrap distance so identifiers stay sorted."""
    name = prop(0xC380, 14)
    only(data, prop(0x023F, 0x20000) + name,
         name + prop(0x0384, 0xFFFE9E40))  # -90560 EMU


# PPT -----------------------------------------------------------------------
def shape_types(data):
    at = 0
    for value in (12, 19, 93, 100, 136):
        at = data.index(b"\x22\x00\x0a\xf0\x08\x00\x00\x00", at)
        u16(data, at, value << 4 | 2)
        # LibreOffice's round-rectangle adjust value is no property of these
        # types; a text Boolean that states nothing takes its place.
        adjust = data.index(prop(0x0147, 25), at)
        data[adjust:adjust + 6] = prop(0x00BF, 0)
        at += 16


def main():
    with tempfile.TemporaryDirectory() as work:
        cf = convert(work, "cf.fods", "xls")
        color = convert(work, "color.fods", "xls")
        anchor = convert(work, "anchor.fods", "xls")
        text = convert(work, "size.fodt", "doc")
        types = convert(work, "types.fodp", "ppt")
        control(cf, "xls-01-cf-without-cfex.xls", "Workbook", format_ids(1, 2))
        control(cf, "xls-02-cf-duplicate-id.xls", "Workbook", format_ids(0, 0))
        control(color, "xls-03-row-height.xls", "Workbook", row_heights)
        control(color, "xls-04-palette-7.xls", "Workbook", palette_7)
        control(color, "xls-05-palette-57.xls", "Workbook", palette_57)
        control(anchor, "xls-06-text-anchor.xls", "Workbook", anchor_text)
        control(anchor, "xls-07-zero-extent.xls", "Workbook", zero_extents)
        control(text, "doc-01-character-size.doc", "WordDocument", sizes)
        control(text, "doc-02-border-type.doc", "WordDocument", border_type)
        control(text, "doc-03-wrap-distance.doc", "1Table", name_first)
        control(text, "doc-04-arc.doc", "1Table", drawing(19))
        control(text, "doc-05-arc-geometry.doc", "1Table",
                drawing(19, (FILL_NAME, prop(0x0143, 10800))))
        control(text, "doc-06-callout.doc", "1Table", drawing(42))
        control(text, "doc-07-callout-gap.doc", "1Table",
                drawing(42, (prop(0x023F, 0x20000), prop(0x0341, 457200))))
        control(types, "ppt-01-shape-types.ppt", "PowerPoint Document", shape_types)


if __name__ == "__main__":
    main()
