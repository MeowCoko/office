#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""xlsx_xml.py - xlsx XML 层轻量封装（单元格寻址与命名空间绑定）。

直接修改 worksheet XML 时的常见错误包括：sheet 名称到部件路径的映射（需经
workbook.xml 与 rels 两步解析）、sharedStrings 共享索引（原地修改一个字符串
会影响所有引用它的单元格）、默认命名空间（lxml 直接执行 xpath 无法命中元素）。
本工具封装了这些处理：

  get   表.xlsx 数据!A1                      # 原生 XML 读取（openpyxl 无法打开时同样可用）
  set   表.xlsx -o out.xlsx 数据!A1 "文本"   # inlineStr 安全写入，其余部件字节不变
  set   ... 数据!B2 "=SUM(A1:B1)" 数据!C1 3  # 单次写入多格；公式不写缓存（由 recalc 回填）
  xpath 表.xlsx xl/worksheets/sheet1.xml "//d:row"   # 预绑定命名空间的只读探测

set 的安全性：
  * 文本使用 t="inlineStr" 写入，不经过 sharedStrings（共享字符串被多个单元格引用，
    原地修改会影响全表）；已有单元格的样式 s 属性原样保留
  * 仅重写命中的 worksheet 部件，其余 zip 条目按原字节与压缩方式复制
  * 数字判定：可解析为数值且无前导零时写为数值格，否则写为文本格（避免 0012 变为 12）
其他部件（chart、drawing、custom XML）不在本工具范围内，仍使用 unpack、修改、pack 流程。
"""
import argparse
import json
import os
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from lxml import etree

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# xpath 探测的预绑定前缀（d=主命名空间，r=关系，x14/mc=扩展兼容）
XPATH_NS = {
    "d": NS_MAIN,
    "r": NS_REL,
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


# ---------------------------------------------------------------- 公共工具

def _parse_ref(ref):
    """将 '数据!A1' 或 \"'我的 表'!B2\" 解析为 (sheet, 'A1')。"""
    if "!" not in ref:
        raise SystemExit("[错误] 引用需含工作表名，如 数据!A1")
    sheet, cell = ref.rsplit("!", 1)
    sheet = sheet.strip().strip("'\"")
    if not re.fullmatch(r"[A-Za-z]+[0-9]+", cell):
        raise SystemExit(f"[错误] 非法单元格引用 {cell!r}")
    return sheet, cell.upper()


def _col_key(cell):
    m = re.match(r"([A-Za-z]+)([0-9]+)", cell)
    letters, row = m.group(1).upper(), int(m.group(2))
    col = 0
    for ch in letters:
        col = col * 26 + (ord(ch) - 64)
    return (row, col)


def _sheet_part(z, sheet):
    """将 sheet 名称解析为 worksheet 部件路径（经 workbook.xml 与 rels 两步解析）。"""
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rid = None
    for el in wb.iter("{%s}sheet" % NS_MAIN):
        if el.get("name") == sheet:
            rid = el.get("{%s}id" % NS_REL)
            break
    if rid is None:
        raise SystemExit("[错误] 找不到工作表 %r（用 get 查可用表名前先核对拼写）"
                         % sheet)
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    for rel in rels:
        if rel.get("Id") == rid:
            t = rel.get("Target").lstrip("/")
            return t if t.startswith("xl/") else "xl/" + t
    raise SystemExit("[错误] 关系 %r 未指向 worksheet 部件" % rid)


def _shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = etree.fromstring(z.read("xl/sharedStrings.xml"))
    out = []
    for si in root.iter("{%s}si" % NS_MAIN):
        out.append("".join(t.text or "" for t in si.iter("{%s}t" % NS_MAIN)))
    return out


def _find_cell(root, cell):
    for c in root.iter("{%s}c" % NS_MAIN):
        if c.get("r") == cell:
            return c
    return None


def _cell_info(c, shared):
    """将 c 元素解析为 {type, value, formula, style}。"""
    t = c.get("t")
    f = c.find("{%s}f" % NS_MAIN)
    v = c.find("{%s}v" % NS_MAIN)
    info = {"style": c.get("s")}
    if t == "s" and v is not None:
        idx = int(v.text)
        info["type"] = "shared-string"
        info["value"] = shared[idx] if 0 <= idx < len(shared) else f"(越界索引 {idx})"
    elif t == "inlineStr":
        info["type"] = "inline-string"
        info["value"] = "".join(x.text or "" for x in
                                c.iter("{%s}t" % NS_MAIN))
    elif t == "str" and v is not None:
        info["type"] = "formula-cached-string"
        info["value"] = v.text
    elif t == "b" and v is not None:
        info["type"] = "boolean"
        info["value"] = "TRUE" if v.text == "1" else "FALSE"
    elif f is not None:
        info["type"] = "formula"
        info["formula"] = f.text
        info["value"] = v.text if v is not None else None
    else:
        info["type"] = "number" if v is not None else "empty"
        info["value"] = v.text if v is not None else None
    return info


# ---------------------------------------------------------------- get

def _open_pkg(path):
    """打开 xlsx 包；文件缺失/不是 zip 时给友好错误而非 traceback。"""
    if not os.path.isfile(path):
        raise SystemExit("[错误] 文件不存在: %s" % path)
    try:
        return zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise SystemExit("[错误] 不是有效 xlsx（zip 损坏或被截断）: %s" % path)


def cmd_get(args):
    sheet, cell = _parse_ref(args.ref)
    with _open_pkg(args.file) as z:
        part = _sheet_part(z, sheet)
        root = etree.fromstring(z.read(part))
        shared = _shared_strings(z)
    c = _find_cell(root, cell)
    info = _cell_info(c, shared) if c is not None else {
        "type": "empty", "value": None, "style": None}
    info.update({"sheet": sheet, "cell": cell, "part": part})
    if args.json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
    else:
        print("[%s] %s!%s  part=%s" % (info["type"], sheet, cell, part))
        if info.get("value") is not None:
            print("  值: %r" % info["value"])
        if info.get("formula"):
            print("  公式: %s" % info["formula"])
        if info.get("style"):
            print("  样式索引: %s" % info["style"])
    return 0


# ---------------------------------------------------------------- set

def _is_number(s):
    if not s:
        return False
    try:
        float(s)
    except ValueError:
        return False
    # 前导零保持为文本（0012 转为数值会变为 12，造成语义损失）
    return not (len(s) > 1 and s[0] == "0" and s[1].isdigit())


def _upsert_cell(root, cell):
    """按行/列序找到或创建 c 元素（新建行/格保持 sheetData 顺序合法）。"""
    sheet_data = root.find("{%s}sheetData" % NS_MAIN)
    if sheet_data is None:
        sheet_data = etree.SubElement(root, "{%s}sheetData" % NS_MAIN)
    row_n = _col_key(cell)[0]
    row = None
    for r in sheet_data.iter("{%s}row" % NS_MAIN):
        if int(r.get("r")) == row_n:
            row = r
            break
    if row is None:
        row = etree.Element("{%s}row" % NS_MAIN)
        row.set("r", str(row_n))
        after = None
        for r in sheet_data.iter("{%s}row" % NS_MAIN):
            if int(r.get("r")) > row_n:
                after = r
                break
        if after is not None:
            after.addprevious(row)
        else:
            sheet_data.append(row)
    for c in row.iter("{%s}c" % NS_MAIN):
        if c.get("r") == cell:
            return c
    c = etree.Element("{%s}c" % NS_MAIN)
    c.set("r", cell)
    after = None
    for sibling in row.iter("{%s}c" % NS_MAIN):
        if _col_key(sibling.get("r"))[1] > _col_key(cell)[1]:
            after = sibling
            break
    if after is not None:
        after.addprevious(c)
    else:
        row.append(c)
    return c


def cmd_set(args):
    if len(args.pairs) % 2:
        raise SystemExit("[错误] 参数应为 引用 值 成对出现")
    items = []
    for i in range(0, len(args.pairs), 2):
        sheet, cell = _parse_ref(args.pairs[i])
        items.append((sheet, cell, args.pairs[i + 1]))
    src = Path(args.file)
    if Path(args.out) and Path(args.out).resolve() == src.resolve():
        raise SystemExit("[错误] 输出文件不得覆盖输入文件")

    from officekit import backup
    backup.backup_file(src)

    with _open_pkg(src) as z:
        entries = [(n, z.read(n)) for n in z.namelist()]
    infos = {n for n, _ in entries}

    # 同一部件多格合并一次重写；不同 sheet 分别解析
    by_part = {}
    for sheet, cell, value in items:
        with _open_pkg(src) as z:
            part = _sheet_part(z, sheet)
        if part not in infos:
            raise SystemExit("[错误] 部件 %s 不在包内" % part)
        by_part.setdefault(part, []).append((cell, value))

    new_parts = {}
    for part, cells in by_part.items():
        xml = dict(entries)[part]
        root = etree.fromstring(xml)
        for cell, value in cells:
            c = _upsert_cell(root, cell)
            for ch in list(c):
                c.remove(ch)
            if value.startswith("="):
                c.attrib.pop("t", None)
                f = etree.SubElement(c, "{%s}f" % NS_MAIN)
                f.text = value[1:]        # <f> 内容不带前导 =
                # 不写 <v> 缓存，LibreOffice 或 Excel 打开时会重算；也可通过 xlsx recalc 显式回填
            elif _is_number(value):
                c.attrib.pop("t", None)
                v = etree.SubElement(c, "{%s}v" % NS_MAIN)
                v.text = value
            else:
                c.set("t", "inlineStr")
                is_el = etree.SubElement(c, "{%s}is" % NS_MAIN)
                t = etree.SubElement(is_el, "{%s}t" % NS_MAIN)
                t.text = value
                t.set(XML_SPACE, "preserve")
        new_parts[part] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)

    with zipfile.ZipFile(args.out, "w") as zout:
        for n, data in entries:
            zout.writestr(n, new_parts.get(n, data))
    changed = sorted(new_parts)
    print("[OK] 写入 %d 个单元格 -> %s" % (len(items), args.out))
    print("  变化部件: %s；其余条目字节级一致" % "、".join(changed))
    print("  公式格无缓存值，交付前跑 office.py xlsx recalc 回填")
    return 0


# ---------------------------------------------------------------- xpath

def cmd_xpath(args):
    with _open_pkg(args.file) as z:
        if args.part not in z.namelist():
            raise SystemExit("[错误] 部件 %r 不在包内（namelist 可先列出）"
                             % args.part)
        root = etree.fromstring(z.read(args.part))
    try:
        res = root.xpath(args.expr, namespaces=XPATH_NS)
    except etree.XPathError as e:
        raise SystemExit("[错误] xpath 语法错误: %s（d=主命名空间，r=关系，"
                         "x14/mc=扩展）" % e)
    if not isinstance(res, list):
        # count()/sum() 等返回标量（含 0），直接打印
        print("结果: %s" % res)
        return 0
    if not res and ":" not in args.expr:
        raise SystemExit(
            "[错误] 0 命中且表达式未用任何绑定前缀。本部件默认命名空间"
            "不是空命名空间，元素必须加前缀（如 //d:row、//d:f），"
            "裸写 //row 恒为 0 命中。已绑定: d=主命名空间, r=关系, "
            "x14/mc=扩展")
    print("命中 %d 处（d/r/x14/mc 前缀已绑定）" % len(res))
    for el in res[:args.limit]:
        s = etree.tostring(el, encoding="unicode")
        print("  - %s" % (s[:180] + ("…" if len(s) > 180 else "")))
    return 0


# ---------------------------------------------------------------- CLI

def main(argv=None):
    ap = argparse.ArgumentParser(description="xlsx XML 层薄封装（get/set/xpath）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    g = sub.add_parser("get", help="读单元格（原生 XML，含公式/样式索引/部件路径）")
    g.add_argument("file", help="xlsx 文件")
    g.add_argument("ref", help="单元格引用，如 数据!A1")
    g.add_argument("--json", action="store_true")
    g.set_defaults(func=cmd_get)

    s = sub.add_parser("set", help="写单元格（inlineStr 安全写，其余字节零改动）")
    s.add_argument("file", help="输入 xlsx")
    s.add_argument("-o", "--out", required=True, help="输出 xlsx（不得覆盖输入）")
    s.add_argument("pairs", nargs="+",
                   help="引用 值 成对，可多对；值以 = 开头为公式")
    s.set_defaults(func=cmd_set)

    x = sub.add_parser("xpath", help="命名空间预绑定的只读 xpath 探测")
    x.add_argument("file", help="xlsx 文件")
    x.add_argument("part", help="部件路径，如 xl/worksheets/sheet1.xml")
    x.add_argument("expr", help='xpath 表达式，前缀 d/r/x14/mc 已绑定，如 //d:row')
    x.add_argument("--limit", type=int, default=5)
    x.set_defaults(func=cmd_xpath)

    args = ap.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
