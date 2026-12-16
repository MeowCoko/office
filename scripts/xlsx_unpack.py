#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""xlsx_unpack.py - Unpack a workbook (ZIP of XML parts) into a directory.

Usage:
    python3 xlsx_unpack.py input.xlsx /tmp/work/

The directory can then be edited directly (UTF-8 XML) and repacked with
xlsx_pack.py. This is the format-preserving alternative to openpyxl round-trips.

实现移至 officekit.ooxml（与 docx/pptx 共用同一字节保真 IO）。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from officekit import ooxml  # noqa: E402


def main():
    if len(sys.argv) != 3:
        print("usage: xlsx_unpack.py INPUT.xlsx OUTDIR/", file=sys.stderr)
        return 2
    src, outdir = sys.argv[1], sys.argv[2]
    try:
        names = ooxml.unpack(src, outdir)
    except ValueError as e:
        print(str(e), file=sys.stderr)
        return 1
    print("unpacked " + str(len(names)) + " parts to " + outdir)
    flags = ooxml.detect_rich_features(names)
    if flags:
        print("NOTE: preserve these on repack -> " + ", ".join(flags))
    return 0


if __name__ == "__main__":
    sys.exit(main())
