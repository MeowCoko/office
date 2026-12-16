#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""xlsx_pack.py - Repack a directory into a valid .xlsx/.xlsm.

Usage:
    python3 xlsx_pack.py /tmp/work/ output.xlsx

Preserves package integrity:
- [Content_Types].xml is written first, then _rels, then the rest.
- vbaProject.bin is stored uncompressed (ZIP_STORED) so macros stay valid.
- All other parts are deflated.

Does NOT recompute sharedStrings counts or rebuild calcChain - edit those in the
unpacked dir if needed (see `office.py guide sheet`). Newly added formula cells
without a cached <v> are recalculated by Excel on open or via
`xlsx_editor.py recalc`.

实现移至 officekit.ooxml（与 docx/pptx 共用同一字节保真 IO）。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from officekit import ooxml  # noqa: E402


def main():
    if len(sys.argv) != 3:
        print("usage: xlsx_pack.py WORKDIR/ OUTPUT.xlsx", file=sys.stderr)
        return 2
    srcdir, out = sys.argv[1], sys.argv[2]
    if not os.path.isdir(srcdir):
        print("not a directory: " + srcdir, file=sys.stderr)
        return 1
    count, errors = ooxml.pack(srcdir, out)
    for e in errors:
        print("ERROR: " + e, file=sys.stderr)
    if errors:
        return 1
    print(f"packed {count} parts -> " + out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
