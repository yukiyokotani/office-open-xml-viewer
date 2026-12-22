"""Builds the controls of cases-2.json, which the PDFs of cases.json left open.

    python3 make-controls-2.py    (needs LibreOffice's soffice and olefile)
"""
import importlib
import re
import struct
import tempfile

first = importlib.import_module("make-controls")
from_first = first.control, first.convert, first.only, first.prop, first.records, first.u16
control, convert, only, prop, records, u16 = from_first


def low_rows(data):
    # Rows 1 and 2; row 3 keeps its 720 twips.
    one, two, _ = records(data, 0x0208)
    u16(data, one + 6, 1)
    u16(data, two + 6, 0)


def sizes(data):
    # sprmCHps: 15.5 pt and 16.5 pt become 1 and 6000 half-points.
    only(data, b"\x43\x4a\x1f\x00", b"\x43\x4a\x01\x00")
    only(data, b"\x43\x4a\x21\x00", b"\x43\x4a\x70\x17")


def borders(data):
    # Both boxes: brcType 1 becomes 0xFF in the Brc and in the Brc80.
    found = [m.start() for m in re.finditer(
        rb"[\x4e-\x51]\xc6\x08.{4}[\x08\x18]\x01", bytes(data), re.S)]
    assert len(found) == 8, found
    for at in found:
        data[at + 8] = 0xFF
    found = [m.start() for m in re.finditer(
        rb"[\x24-\x27]\x64[\x08\x18]\x01", bytes(data))]
    assert len(found) == 8, found
    for at in found:
        data[at + 3] = 0xFF


def drawing(shape_type, removed, added):
    """Sets the type and exchanges as many properties of the rectangle."""
    assert len(removed) == len(added)

    def patch(data):
        at = data.index(b"\x12\x00\x0a\xf0\x08\x00\x00\x00")
        u16(data, at, shape_type << 4 | 2)
        at += 16
        head, kind, _ = struct.unpack_from("<HHI", data, at)
        assert kind == 0xF00B
        entries = [struct.unpack_from("<HI", data, at + 8 + 6 * i) for i in range(head >> 4)]
        kept = [entry for entry in entries if entry[0] not in removed]
        assert len(kept) == len(entries) - len(removed), entries
        kept = sorted(kept + added, key=lambda entry: entry[0] & 0x3FFF)
        for index, entry in enumerate(kept):
            struct.pack_into("<HI", data, at + 8 + 6 * index, *entry)
    return patch


# Unset line colors and joins, and shadow Booleans that state nothing.
SPARE = (0x01C1, 0x01C2, 0x01D6, 0x01D7, 0x0085, 0x0087, 0x0183, 0x0180, 0x023F)
POINTS = list(zip(range(0x0147, 0x014D), (0x9CBD, 0x6B63, 0x7BED, 0x2DA4, 0x5B1D, 0x2DA4)))
CALLOUT = [(0x0344, 0x1F50E), (0x0345, 0xFFFF), (0x037F, 0x007F004E)]
SIDES = [(0x0384, 0xFFFE9E40), (0x0386, 0xFFFE9E40)]


def main():
    with tempfile.TemporaryDirectory() as work:
        stop = convert(work, "stop.fods", "xls")
        color = convert(work, "color.fods", "xls")
        text = convert(work, "size-2.fodt", "doc")
        control(stop, "xls-08-cf-stop.xls", "Workbook", lambda data: None)
        control(color, "xls-09-low-rows.xls", "Workbook", low_rows)
        control(text, "doc-08-character-size.doc", "WordDocument", sizes)
        control(text, "doc-09-border-type.doc", "WordDocument", borders)
        control(text, "doc-10-wrap-distance.doc", "1Table", drawing(1, SPARE[:2], SIDES))
        control(text, "doc-11-callout.doc", "1Table", drawing(42, SPARE[:6], POINTS))
        control(text, "doc-12-callout-drop.doc", "1Table",
                drawing(42, SPARE, POINTS + CALLOUT))


if __name__ == "__main__":
    main()
