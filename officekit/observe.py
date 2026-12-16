# -*- coding: utf-8 -*-
"""结构化只读观察与跨文档语义差异。"""
from __future__ import annotations

import difflib
from pathlib import Path


def _fmt(path):
    ext = Path(path).suffix.lower()
    return {".docx": "docx", ".pptx": "pptx", ".xlsx": "xlsx", ".xlsm": "xlsx"}.get(ext)


def _docx_items(path):
    from docx import Document
    doc = Document(str(path))
    items = []
    for i, para in enumerate(doc.paragraphs, 1):
        text = para.text.strip()
        if text:
            style = para.style.name if para.style else ""
            items.append({"id": "p%d" % i, "kind": "para", "style": style, "text": text})
    for ti, table in enumerate(doc.tables, 1):
        for ri, row in enumerate(table.rows, 1):
            text = " | ".join(cell.text.strip() for cell in row.cells)
            if text.strip(" |"):
                items.append({"id": "t%d.r%d" % (ti, ri), "kind": "row", "text": text})
    return items


def _pptx_items(path):
    from pptx import Presentation
    prs = Presentation(str(path))
    items = []
    for si, slide in enumerate(prs.slides, 1):
        for shi, shape in enumerate(slide.shapes, 1):
            if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                items.append({"id": "s%d.t%d" % (si, shi), "kind": "text", "slide": si,
                              "text": shape.text_frame.text.strip()})
            if getattr(shape, "has_table", False):
                for ri, row in enumerate(shape.table.rows, 1):
                    text = " | ".join(cell.text.strip() for cell in row.cells)
                    if text.strip(" |"):
                        items.append({"id": "s%d.t%d.r%d" % (si, shi, ri),
                                      "kind": "row", "slide": si, "text": text})
    return items


def _xlsx_items(path, sheet=None):
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    wb_f = load_workbook(str(path), read_only=True, data_only=False, keep_vba=False)
    wb_v = load_workbook(str(path), read_only=True, data_only=True, keep_vba=False)
    try:
        names = [sheet] if sheet else [wb_f.active.title]
        if any(name not in wb_f.sheetnames for name in names):
            raise ValueError("工作表不存在；可用: %s" % ", ".join(wb_f.sheetnames))
        items = []
        for name in names:
            ws_f, ws_v = wb_f[name], wb_v[name]
            for ri, (rf, rv) in enumerate(zip(ws_f.iter_rows(), ws_v.iter_rows()), 1):
                for ci, (cf, cv) in enumerate(zip(rf, rv), 1):
                    fv, vv = cf.value, cv.value
                    if fv is None and vv is None:
                        continue
                    is_formula = isinstance(fv, str) and fv.startswith("=")
                    shown = vv if vv is not None else fv
                    item = {"id": "%s!%s%d" % (name, get_column_letter(ci), ri),
                            "kind": "cell", "text": "" if shown is None else str(shown)}
                    if is_formula:
                        item["formula"] = fv
                    items.append(item)
        return items
    finally:
        wb_f.close()
        wb_v.close()


def read_items(path, sheet=None):
    fmt = _fmt(path)
    if fmt == "docx":
        items = _docx_items(path)
    elif fmt == "pptx":
        items = _pptx_items(path)
    elif fmt == "xlsx":
        items = _xlsx_items(path, sheet)
    else:
        raise ValueError("read_items 不支持的文件类型: %s" % Path(path).suffix)
    return fmt, items


def _seq_changes(old, new, limit):
    changes, counts, matched = [], {"added": 0, "removed": 0, "changed": 0}, 0

    def add(change):
        counts[change["change"]] += 1
        if len(changes) < limit:
            changes.append(change)

    matcher = difflib.SequenceMatcher(a=[x["text"] for x in old],
                                     b=[x["text"] for x in new], autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            matched += i2 - i1
        elif tag == "insert":
            for j in range(j1, j2):
                add({"change": "added", "newRef": new[j]["id"], "new": new[j]["text"]})
        elif tag == "delete":
            for i in range(i1, i2):
                add({"change": "removed", "oldRef": old[i]["id"], "old": old[i]["text"]})
        else:
            pairs = min(i2 - i1, j2 - j1)
            for k in range(pairs):
                add({"change": "changed", "oldRef": old[i1 + k]["id"],
                     "newRef": new[j1 + k]["id"], "old": old[i1 + k]["text"],
                     "new": new[j1 + k]["text"]})
            for i in range(i1 + pairs, i2):
                add({"change": "removed", "oldRef": old[i]["id"], "old": old[i]["text"]})
            for j in range(j1 + pairs, j2):
                add({"change": "added", "newRef": new[j]["id"], "new": new[j]["text"]})
    return changes, counts, matched


def _cell_repr(item):
    text, formula = item.get("text", ""), item.get("formula")
    return "%s (%s)" % (text, formula) if formula else text


def _xlsx_changes(old, new, limit):
    a = {x["id"]: x for x in old}
    b = {x["id"]: x for x in new}
    changes, counts, matched = [], {"added": 0, "removed": 0, "changed": 0}, 0

    def add(change):
        counts[change["change"]] += 1
        if len(changes) < limit:
            changes.append(change)

    for ref in sorted(set(a) | set(b)):
        if ref not in a:
            add({"change": "added", "newRef": ref, "new": _cell_repr(b[ref])})
        elif ref not in b:
            add({"change": "removed", "oldRef": ref, "old": _cell_repr(a[ref])})
        elif (a[ref].get("text"), a[ref].get("formula")) != (b[ref].get("text"), b[ref].get("formula")):
            add({"change": "changed", "ref": ref, "old": _cell_repr(a[ref]), "new": _cell_repr(b[ref])})
        else:
            matched += 1
    return changes, counts, matched


def diff_documents(old_path, new_path, limit=50, sheet=None):
    fmt = _fmt(old_path)
    if fmt is None or fmt != _fmt(new_path):
        raise ValueError("diff 需要两个同类型的 docx/pptx/xlsx 文件")
    _, old = read_items(old_path, sheet)
    _, new = read_items(new_path, sheet)
    if fmt == "xlsx":
        changes, counts, matched = _xlsx_changes(old, new, limit)
    else:
        changes, counts, matched = _seq_changes(old, new, limit)
    total = sum(counts.values())
    return {"fmt": fmt, "summary": dict(counts, matched=matched, total=total),
            "changes": changes, "truncated": total > len(changes)}
