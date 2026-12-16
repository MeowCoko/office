# -*- coding: utf-8 -*-
"""preserve.py - openpyxl 安全回写层。

问题：openpyxl `load_workbook().save()` 按局部模型重写整个包，无法建模的部件
（宏、透视缓存、图表、切片器、迷你图、自定义 XML 等）被静默丢弃，worksheet 中
锚定这些特性的 XML 元素（drawing/extLst/oleObjects 等）及其关系也会一并消失。

方案（三层合并，自动完成）：
  1. 元素恢复：将原包 worksheet 顶层被 openpyxl 丢弃的元素
     （drawing / legacyDrawing / picture / oleObjects / controls /
      webPublishItems / extLst[迷你图、切片器入口、x14 条件格式]）
     原样嫁接回新 worksheet，r:id 按合并后的 rels 重新编号；
     同时全量合并 worksheet 级 rels（含无元素引用的 pivotTable 关系）。
  2. 工作簿级恢复：workbook.xml 的 extLst（slicerCaches 等）与
     workbook.xml.rels、根 _rels/.rels 按同样方式合并。
  3. 闭包注入：从最终包的关系图执行 BFS，被引用但缺失的部件从原包按字节回注
     （图表、图片、透视缓存与自定义部件由此完整保留）；
     xl/calcChain.xml 不回注（陈旧缓存可能导致文件损坏提示）。
  最后重建 [Content_Types].xml 并自验：openpyxl 可重新打开、富特性部件
  全部存在、extLst 标记完整。任一失败抛出 PreservationError，调用方中止。

边界：
  - add-chart / add-image 等写入绘图层的操作，在已含绘图层的文件上执行
    绘图锚点合并（_merge_drawing_layer）：会话新增对象嫁接回原 drawing，
    同名异容部件自动改名并同步 rels 与 Content_Types。
  - 原包中没有 rels 引用的富特性部件在重写时丢弃，仅记录 warning；
    被 rels 引用的富特性部件缺失属于 error（致命）。
  - 输出先写入临时文件，自验通过后才重命名为正式路径；失败时删除临时文件，
    不留下半成品。
  - .xlsm：加载时统一使用 keep_vba=True，宏由 openpyxl 原生保留，本层提供补充保护。
"""
import io
import os
import posixpath
import re
import zipfile

try:
    from lxml import etree as _etree
except ImportError:  # pragma: no cover
    _etree = None

from . import ooxml as _ooxml

# ---------------------------------------------------------------- 常量

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

# worksheet 顶层需要从原包恢复的元素
RESTORE_TAGS = ("drawing", "legacyDrawing", "legacyDrawingHF", "picture",
                "oleObjects", "controls", "webPublishItems", "extLst")
# 最终包已有同名顶层元素时，允许"逐子元素合并"的标签
MERGE_CHILD_TAGS = ("tableParts", "oleObjects", "controls")

# r:id 类属性（restored 元素内部需要按新 rels 重编号的引用）
R_ID_ATTRS = ("{%s}id" % R_NS, "{%s}embed" % R_NS, "{%s}link" % R_NS,
              "{%s}dm" % R_NS, "{%s}lo" % R_NS, "{%s}qs" % R_NS,
              "{%s}cs" % R_NS, "{%s}pict" % R_NS)

# 不回注的部件（陈旧 calcChain 是 Excel 提示文件损坏并修复的常见原因）
EXCLUDE_INJECT = ("xl/calcChain.xml",)

# 优先保留原包字节的部件前缀：openpyxl 无法正确重写这些部件，回写时恢复原字节，
# 以保留图表、形状锚点与媒体数据。例外：_merge_drawing_layer 合并过的 drawing/rels
# 不在覆盖范围内，否则合并结果会被回退，导致新图表丢失。
OVERWRITE_PREFIXES = ("xl/drawings/", "xl/charts/", "xl/media/",
                      "xl/slicers/", "xl/slicerCaches/", "xl/ctrlProps/",
                      "customXml/")

# 富特性部件模式：存在性校验集合（被引用但缺失为 ERROR；无引用的孤立部件为 warning）
RICH_PART_PATTERNS = ("xl/vbaProject.bin", "xl/pivotTables/", "xl/pivotCache/",
                      "xl/charts/", "xl/slicers/", "xl/slicerCaches/",
                      "xl/ctrlProps/", "customXml/")
# 这些模式下的部件被库重写（而非字节一致）只降级为 warning
LIB_MAY_REWRITE_PATTERNS = ("xl/pivotTables/", "xl/pivotCache/")

_SHEET_ORDER = None


def has_drawing_layer(src):
    """判断文件是否包含绘图层（图表或图片锚点）。写入绘图层的操作在此类文件上须使用 XML 路径。"""
    if isinstance(src, (list, tuple, set)):
        names = list(src)
    else:
        try:
            names = _ooxml.list_parts(src)
        except Exception:
            return True  # 读取失败时按包含绘图层处理，避免误判造成数据丢失
    return any(n.startswith("xl/drawings/") or n.startswith("xl/charts/")
               or "/drawings/" in n or "/charts/" in n for n in names)


def has_vba(src):
    try:
        return "xl/vbaProject.bin" in _ooxml.list_parts(src)
    except Exception:
        return False


def needs_preservation(src, _orig=None):
    """不含富特性、绘图、extLst 与 customXml 的文件可直接通过 openpyxl save（快速路径）。

    _orig: 已读入内存的 {name: bytes} 部件表（preserving_save 内部复用，
    避免同一 zip 二次全量读盘）。为 None 时从 src 读取。
    """
    if _orig is not None:
        names = list(_orig)
        zf = None
    else:
        try:
            names = _ooxml.list_parts(src)
        except Exception:
            return True
        zf = zipfile.ZipFile(src)
    try:
        if any(p in n for n in names for p in RICH_PART_PATTERNS):
            return True
        if any(n.startswith("xl/drawings/") or "/drawings/" in n for n in names):
            return True
        for n in names:
            if n.startswith("xl/worksheets/") and n.endswith(".xml"):
                raw = _orig[n] if _orig is not None else zf.read(n)
                head = raw[:65536].decode("utf-8", "ignore")
                if re.search(r"<(?:drawing|legacyDrawing|oleObjects|controls"
                             r"|extLst|picture)[ >/]", head):
                    return True
    finally:
        if zf is not None:
            zf.close()
    return False


class PreservationError(RuntimeError):
    """回写自验失败。调用方必须中止（不产出文件），并提示改用 XML 路径。"""


# ---------------------------------------------------------------- 小工具

def _el(tag, ns=MAIN_NS):
    return "{%s}%s" % (ns, tag)


def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _rels_path(part):
    d, b = posixpath.split(part)
    return posixpath.join(d, "_rels", b + ".rels") if d else "_rels/" + b + ".rels"


def _resolve(base_dir, target):
    """将 rels 的相对 Target 解析为包内绝对路径。base_dir 为所属部件所在目录。"""
    if target.startswith("/"):
        return target[1:]
    return posixpath.normpath(posixpath.join(base_dir or "", target)).lstrip("./")


def _parse_xml(data):
    return _etree.fromstring(data)


def _tostring(root):
    return _etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                           standalone=True)


_EMPTY_RELS = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               b'<Relationships xmlns="%s"/>' % RELS_NS.encode())


class _Rels:
    """一个 .rels 部件的内存视图：按 (Type, target) 去重合并、分配新 rId。"""

    def __init__(self, data, base_dir):
        self.base = base_dir
        self.root = _parse_xml(data) if data else _etree.Element(
            _el("Relationships", RELS_NS), nsmap={None: RELS_NS})
        self.by_key = {}
        self.by_id = {}
        for rel in self.root:
            rid = rel.get("Id")
            self.by_id[rid] = rel
            self.by_key[self._key(rel)] = rid

    def _key(self, rel):
        t = rel.get("Target")
        if rel.get("TargetMode") == "External":
            return (rel.get("Type"), "EXT:" + t)
        return (rel.get("Type"), _resolve(self.base, t))

    def max_rid(self):
        mx = 0
        for rid in self.by_id:
            m = re.fullmatch(r"rId(\d+)", rid or "")
            if m:
                mx = max(mx, int(m.group(1)))
        return mx

    def add(self, rtype, target, target_mode=None):
        key = (rtype, "EXT:" + target if target_mode == "External"
               else _resolve(self.base, target))
        if key in self.by_key:
            return self.by_key[key], False
        rid = "rId%d" % (self.max_rid() + 1)
        attrs = {"Id": rid, "Type": rtype, "Target": target}
        if target_mode:
            attrs["TargetMode"] = target_mode
        rel = _etree.SubElement(self.root, _el("Relationship", RELS_NS), attrs)
        self.by_key[key] = rid
        self.by_id[rid] = rel
        return rid, True

    def data(self):
        return _tostring(self.root)


def _rewire(el, rid_map):
    """递归重写元素树内的 r:id 类属性（由旧值映射为新值）。"""
    for a in R_ID_ATTRS:
        v = el.attrib.get(a)
        if v in rid_map:
            el.attrib[a] = rid_map[v]
    for c in el:
        _rewire(c, rid_map)


def _merge_children(ffinal, ofinal, tag, rid_map):
    """同名顶层容器逐子元素合并（同序列化签名去重）。"""
    fe = next((c for c in ffinal if _local(c.tag) == tag), None)
    oe = next((c for c in ofinal if _local(c.tag) == tag), None)
    if fe is None or oe is None:
        return
    sigs = {_etree.tostring(c) for c in fe}
    for child in oe:
        c2 = _etree.fromstring(_etree.tostring(child))
        _rewire(c2, rid_map)
        if _etree.tostring(c2) not in sigs:
            fe.append(c2)
            sigs.add(_etree.tostring(c2))


def _sheet_order():
    global _SHEET_ORDER
    if _SHEET_ORDER is None:
        order = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols",
                 "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges",
                 "scenarios", "autoFilter", "sortState", "dataConsolidate",
                 "customSheetViews", "mergeCells", "phoneticPr",
                 "conditionalFormatting", "dataValidations", "hyperlinks",
                 "printOptions", "pageMargins", "pageSetup", "headerFooter",
                 "rowBreaks", "colBreaks", "customProperties", "cellWatches",
                 "ignoredErrors", "smartTags", "drawing", "drawingHF", "picture",
                 "oleObjects", "controls", "webPublishItems", "tableParts",
                 "extLst"]
        _SHEET_ORDER = {t: i for i, t in enumerate(order)}
    return _SHEET_ORDER


def _insert_ordered(parent, el):
    order = _sheet_order()
    idx = order.get(_local(el.tag), 0)
    for i, c in enumerate(parent):
        if order.get(_local(c.tag), 999) > idx:
            parent.insert(i, el)
            return
    parent.append(el)


def _restore_sheet_elements(orig_sheet_xml, final_sheet_xml, rid_map):
    """把 orig worksheet 顶层被丢弃的元素嫁接回 final worksheet。"""
    warns = []
    ofinal = _parse_xml(orig_sheet_xml)
    ffinal = _parse_xml(final_sheet_xml)
    present = {_local(c.tag) for c in ffinal}

    for tag in RESTORE_TAGS:
        orig_els = [c for c in ofinal if _local(c.tag) == tag]
        if not orig_els:
            continue
        if tag in present:
            if tag in MERGE_CHILD_TAGS:
                _merge_children(ffinal, ofinal, tag, rid_map)
            elif tag == "extLst":
                warns.append("final sheet 已含 extLst，跳过原包 extLst 恢复（罕见）")
            # drawing 等元素已由会话写入（add-image 路径）：由上层校验拒绝，不在此处理
            continue
        for el in orig_els:
            el2 = _etree.fromstring(_etree.tostring(el))
            _rewire(el2, rid_map)
            _insert_ordered(ffinal, el2)
    for tag in MERGE_CHILD_TAGS:
        if any(_local(c.tag) == tag for c in ofinal):
            _merge_children(ffinal, ofinal, tag, rid_map)
    return _tostring(ffinal), warns


_DRAWING_RELTYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
_ANCHOR_TAGS = ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")
XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"


def _drawing_part_of(pkg, sheet_part, rels_data):
    """worksheet 的 drawing 部件路径（无则 None）。"""
    try:
        root = _parse_xml(pkg[sheet_part])
    except Exception:
        return None
    el = next((c for c in root if _local(c.tag) == "drawing"), None)
    if el is None:
        return None
    rid = el.get("{%s}id" % R_NS)
    try:
        rroot = _parse_xml(rels_data)
    except Exception:
        return None
    for rel in rroot:
        if rel.get("Id") == rid and rel.get("TargetMode") != "External":
            return _resolve(posixpath.dirname(sheet_part), rel.get("Target"))
    return None


def _pt_coords(pt_el):
    """from/to 元素的 (col, row) 文本值。"""
    col = row = None
    for c in pt_el:
        ln = _local(c.tag)
        if ln == "col":
            col = (c.text or "").strip()
        elif ln == "row":
            row = (c.text or "").strip()
    return (col, row)


def _anchor_sig(anchor):
    """计算锚点位置签名：tag 与 from/to 格点（或 pos/ext 尺寸）。

    用于判断是否为同一对象的重新序列化：既有图表或图片经过字节级重写后
    （如 LibreOffice recalc 产物再经 openpyxl 回写、跨 openpyxl 版本或序列化
    风格差异），部件字节会变化，但锚点位置不变；新增对象只会出现在新位置。
    因此以位置判断既有对象比字节比较更可靠。
    """
    sig = [_local(anchor.tag)]
    for child in anchor:
        ln = _local(child.tag)
        if ln in ("from", "to"):
            sig.append((ln,) + _pt_coords(child))
        elif ln in ("ext", "pos"):
            sig.append((ln, child.get("cx") or child.get("x"),
                        child.get("cy") or child.get("y")))
    return tuple(sig)


def _anchor_target_parts(anchor, rels, pkg):
    """锚点引用的内部部件路径集合（r:id/r:embed 等经 rels 解析）。"""
    out = set()
    for el in anchor.iter():
        for attr in R_ID_ATTRS:
            rid = el.get(attr)
            if not rid or rid not in rels.by_id:
                continue
            rel = rels.by_id[rid]
            if rel.get("TargetMode") == "External":
                continue
            out.add(_resolve(rels.base, rel.get("Target")))
    return out


def _next_free(taken, dir_path, base, ext):
    """目录内下一个空闲编号部件全路径：base 不含编号与扩展名。"""
    d = (dir_path + "/") if dir_path else ""
    i = 1
    while True:
        cand = "%s%s%d%s" % (d, base, i, ("." + ext) if ext else "")
        if cand not in taken:
            return cand
        i += 1


def _relocate(final, orig, old_path, taken, renamed, ct_hints):
    """将会话部件 old_path 重命名到空闲名称，并递归处理其 rels 闭包内的同名异容依赖。

    返回新路径。rels 文件同步改名；内容类型提示记录到 ct_hints。
    """
    d, base = posixpath.split(old_path)
    stem, ext = base.rsplit(".", 1) if "." in base else (base, "")
    stem_clean = re.sub(r"\d+$", "", stem)
    new_path = _next_free(taken, d, stem_clean, ext)
    renamed.add(new_path)
    final[new_path] = final[old_path]
    ct_hints[new_path] = old_path
    taken.add(new_path)
    old_rels, new_rels = _rels_path(old_path), _rels_path(new_path)
    if old_rels in final:
        final[new_rels] = final[old_rels]
        renamed.add(new_rels)
        taken.add(new_rels)
        # 递归处理：rels 指向的依赖若与原包同名异容，一并重命名
        try:
            rroot = _parse_xml(final[new_rels])
            for rel in rroot:
                if rel.get("TargetMode") == "External":
                    continue
                t = _resolve(posixpath.dirname(new_path), rel.get("Target"))
                if t in orig and orig.get(t) != final.get(t) and t in final:
                    nt = _relocate(final, orig, t, taken, renamed, ct_hints)
                    rel.set("Target", posixpath.relpath(
                        nt, posixpath.dirname(new_path)).replace(os.sep, "/")
                        if not nt.startswith("/") else nt)
        except Exception:
            pass
    return new_path


def _rel_target(rels, abs_path):
    """将包内绝对路径转换为相对 rels 目录的 Target（OPC 中 Target 为相对路径；
    写入绝对路径会使 openpyxl/Excel 将 "xl/charts/chart2.xml" 拼接为 "xl/drawings/xl/charts/..."）。"""
    if abs_path.startswith("/"):
        return abs_path
    try:
        return posixpath.relpath(abs_path, rels.base or ".")
    except ValueError:
        return abs_path


def _merge_drawing_layer(final, orig, orig_smap, final_smap, warnings):
    """绘图层锚点合并。

    策略：会话（openpyxl）重写的 drawing 中，引用部件与原包字节一致的锚点
    视为既有对象的重新锚定（丢弃，原 drawing 已包含）；引用新部件（不在原包中
    或同名异容）的锚点视为新增对象，合并进原 drawing；同名异容部件（如
    openpyxl 固定命名 chart1.xml）通过 _relocate 重命名到空闲名称，并同步
    rels 闭包与 Content_Types 提示。

    返回 (renamed_parts, ct_hints, merged_parts)：renamed_parts 为重命名后的部件，
    merged_parts 为本次合并重写过的 drawing/rels 路径（不能被原包字节覆盖）。
    """
    renamed, ct_hints, merged_paths = set(), {}, set()
    taken = set(orig) | set(final)
    for name, opart in orig_smap.items():
        fpart = final_smap.get(name)
        if not fpart or fpart not in final or opart not in orig:
            continue
        o_drawing = _drawing_part_of(orig, opart,
                                     orig.get(_rels_path(opart), _EMPTY_RELS))
        f_drawing = _drawing_part_of(final, fpart,
                                     final.get(_rels_path(fpart), _EMPTY_RELS))
        if not o_drawing or not f_drawing:
            continue  # 单侧无绘图层：元素嫁接/快速路径已覆盖
        if o_drawing == f_drawing and orig[o_drawing] == final[f_drawing]:
            continue  # 会话未动绘图层
        o_drels_data = orig.get(_rels_path(o_drawing))
        f_drels_data = final.get(_rels_path(f_drawing))
        if not o_drels_data or not f_drels_data:
            continue
        o_drels = _Rels(o_drels_data, posixpath.dirname(o_drawing))
        f_drels = _Rels(f_drels_data, posixpath.dirname(f_drawing))
        # 原包绘图引用的部件字节签名（判定「原有对象」）
        orig_part_bytes = {}
        for rid, rel in o_drels.by_id.items():
            if rel.get("TargetMode") != "External":
                t = _resolve(o_drels.base, rel.get("Target"))
                if t in orig:
                    orig_part_bytes[t] = orig[t]
        try:
            froot = _parse_xml(final[f_drawing])
        except Exception:
            continue
        merged = _parse_xml(orig[o_drawing])
        m_rels = _Rels(o_drels_data, posixpath.dirname(o_drawing))
        # 原包锚点位置签名：与最终锚点同位的对象是「既有对象的重序列化」，
        # 不是新对象（字节比较在此不可靠，见 _anchor_sig）
        orig_sigs = {_anchor_sig(a) for a in merged
                     if _local(a.tag) in _ANCHOR_TAGS}
        added = 0
        for anchor in froot:
            if _local(anchor.tag) not in _ANCHOR_TAGS:
                continue
            if _anchor_sig(anchor) in orig_sigs:
                continue  # 既有对象的重锚：丢弃（原包字节经安全网保留）
            targets = _anchor_target_parts(anchor, f_drels, final)
            if not targets:
                continue  # 无法判定引用关系的锚点不动
            is_new = any(orig_part_bytes.get(t) != final.get(t) for t in targets)
            if not is_new:
                continue  # 原有对象的重锚：丢弃
            rid_map = {}
            ok = True
            for t in sorted(targets):
                new_t = t
                if t in orig and orig.get(t) != final.get(t):
                    try:
                        new_t = _relocate(final, orig, t, taken,
                                          renamed, ct_hints)
                    except Exception:
                        ok = False
                        break
                # 将会话锚点中指向 t 的 rId 映射到合并后 rels 的新条目
                for el in anchor.iter():
                    for attr in R_ID_ATTRS:
                        rid = el.get(attr)
                        if rid and rid in f_drels.by_id:
                            rel = f_drels.by_id[rid]
                            if rel.get("TargetMode") != "External" and \
                                    _resolve(f_drels.base,
                                             rel.get("Target")) == t:
                                rid_map[rid] = m_rels.add(
                                    rel.get("Type"), _rel_target(m_rels, new_t),
                                    rel.get("TargetMode"))[0]
            if not ok:
                warnings.append("sheet[%s] 新锚点因部件搬迁失败被丢弃" % name)
                continue
            a2 = _etree.fromstring(_etree.tostring(anchor))
            _rewire(a2, rid_map)
            merged.append(a2)
            added += 1
        if added or renamed:
            final[o_drawing] = _tostring(merged)
            final[_rels_path(o_drawing)] = m_rels.data()
            merged_paths.update({o_drawing, _rels_path(o_drawing)})
            if added:
                warnings.append("sheet[%s] 绘图层合并：%d 个新增对象嫁接"
                                % (name, added))
    return renamed, ct_hints, merged_paths


def _write_zip(parts, out_path):
    names = sorted(parts, key=lambda n: (
        0 if n == "[Content_Types].xml" else
        1 if n.startswith("_rels/") or "/_rels/" in n else 2, n))
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            comp = zipfile.ZIP_STORED if n.endswith("vbaProject.bin") \
                else zipfile.ZIP_DEFLATED
            z.writestr(n, parts[n], compress_type=comp)


# ---------------------------------------------------------------- 主流程

def preserving_save(wb, orig_path, out_path, *, drop_parts=()):
    """openpyxl 安全回写：wb 上的修改正常生效，原包未建模部件按字节保留。

    返回报告 dict；自验失败时抛出 PreservationError，不产出 out_path。
    """
    if _etree is None:
        raise PreservationError("preserve 需要 lxml：pip install lxml")

    if orig_path is None:  # 全新文件，无需保留原包
        wb.save(out_path)
        return {"mode": "new", "preserved": [], "injected": [],
                "warnings": [], "errors": [], "ok": True}

    orig_path, out_path = str(orig_path), str(out_path)
    with zipfile.ZipFile(orig_path) as z:
        orig = {n: z.read(n) for n in z.namelist()}

    if not needs_preservation(orig_path, _orig=orig):  # 复用已读部件表，避免重复读盘
        wb.save(out_path)  # 快速路径：无富特性文件，与 v1 行为一致
        return {"mode": "fast", "preserved": [], "injected": [],
                "warnings": [], "errors": [], "ok": True}

    def sheet_map(wb_xml, wb_rels_data, wb_dir):
        smap = {}
        rroot = _parse_xml(wb_rels_data)
        rmap = {rel.get("Id"): _resolve(wb_dir, rel.get("Target"))
                for rel in rroot if rel.get("TargetMode") != "External"}
        wroot = _parse_xml(wb_xml)
        for sh in wroot.findall(_el("sheets") + "/" + _el("sheet")):
            rid = sh.get("{%s}id" % R_NS)
            if rid in rmap:
                smap[sh.get("name")] = rmap[rid]
        return smap

    orig_smap = sheet_map(orig["xl/workbook.xml"],
                          orig[_rels_path("xl/workbook.xml")], "xl")

    # 1) openpyxl 正常保存（内存中完成）
    buf = io.BytesIO()
    wb.save(buf)
    with zipfile.ZipFile(io.BytesIO(buf.getvalue())) as z:
        final = {n: z.read(n) for n in z.namelist()}

    final_smap = sheet_map(final["xl/workbook.xml"],
                           final[_rels_path("xl/workbook.xml")], "xl")
    warnings = []

    # 2) worksheet 级：元素嫁接 + rels 合并（按 sheet 名匹配 orig↔final）
    for name, opart in orig_smap.items():
        fpart = final_smap.get(name)
        if not fpart or fpart not in final or opart not in orig:
            continue  # 被删的 sheet：闭包注入自然不会带回它
        f_rels = _Rels(final.get(_rels_path(fpart), _EMPTY_RELS),
                       posixpath.dirname(fpart))
        o_rels = _Rels(orig.get(_rels_path(opart), _EMPTY_RELS),
                       posixpath.dirname(opart))
        rid_map = {}
        for rel in list(o_rels.root):
            rtype, target, mode = (rel.get("Type"), rel.get("Target"),
                                   rel.get("TargetMode"))
            new_rid, _ = (f_rels.add(rtype, target, "External")
                          if mode == "External" else f_rels.add(rtype, target))
            if new_rid != rel.get("Id"):
                rid_map[rel.get("Id")] = new_rid
        final[_rels_path(fpart)] = f_rels.data()
        new_xml, ws = _restore_sheet_elements(orig[opart], final[fpart], rid_map)
        final[fpart] = new_xml
        warnings.extend(ws)

    # 3) workbook 级：rels 合并 + extLst 恢复 + 根 rels 合并
    f_wbrels = _Rels(final[_rels_path("xl/workbook.xml")], "xl")
    o_wbrels = _Rels(orig.get(_rels_path("xl/workbook.xml"), _EMPTY_RELS), "xl")
    wb_rid_map = {}
    for rel in list(o_wbrels.root):
        rtype, target, mode = (rel.get("Type"), rel.get("Target"),
                               rel.get("TargetMode"))
        new_rid, _ = (f_wbrels.add(rtype, target, "External")
                      if mode == "External" else f_wbrels.add(rtype, target))
        if new_rid != rel.get("Id"):
            wb_rid_map[rel.get("Id")] = new_rid
    final[_rels_path("xl/workbook.xml")] = f_wbrels.data()

    if "_rels/.rels" in orig:
        f_root = _Rels(final.get("_rels/.rels", _EMPTY_RELS), "")
        o_root = _Rels(orig["_rels/.rels"], "")
        for rel in list(o_root.root):
            mode = rel.get("TargetMode")
            if mode == "External":
                f_root.add(rel.get("Type"), rel.get("Target"), "External")
            else:
                f_root.add(rel.get("Type"), rel.get("Target"))
        final["_rels/.rels"] = f_root.data()

    froot = _parse_xml(final["xl/workbook.xml"])
    oroot = _parse_xml(orig["xl/workbook.xml"])
    o_ext = next((c for c in oroot if _local(c.tag) == "extLst"), None)
    f_ext = next((c for c in froot if _local(c.tag) == "extLst"), None)
    if o_ext is not None and f_ext is None:
        ext2 = _etree.fromstring(_etree.tostring(o_ext))
        _rewire(ext2, wb_rid_map)
        froot.append(ext2)
        final["xl/workbook.xml"] = _tostring(froot)
    elif o_ext is not None and f_ext is not None \
            and _etree.tostring(o_ext) != _etree.tostring(f_ext):
        warnings.append("workbook extLst 双方均存在，保留 openpyxl 版本")

    # 3b) 绘图层锚点合并：openpyxl 重写 drawing 时会丢失图表与形状锚点（仅保留
    #     其可建模的图片）。以原包 drawing 为基础，将会话新增对象的锚点合并回来；
    #     命名冲突（openpyxl 固定从 chart1.xml 编号）自动重命名到空闲序号，并同步
    #     rels 与 Content_Types。由此 add-chart/add-image 可安全用于含绘图层的文件。
    renamed_parts, ct_hints, merged_paths = _merge_drawing_layer(
        final, orig, orig_smap, final_smap, warnings)

    # 3c) 残余覆盖保护：3b 重命名后，同名异容冲突仅剩会话重锚的原有对象
    #     （字节应与原包一致）；若仍有差异，保留原包字节并记录告警。
    #     3b 合并过的 drawing/rels 不参与覆盖（其差异即本次合并结果）。
    for n, data in orig.items():
        if n.startswith(OVERWRITE_PREFIXES) and n in final and final[n] != data:
            if n not in renamed_parts and n not in merged_paths:
                final[n] = data
                warnings.append("绘图部件 %s 被原包字节覆盖（会话改动丢弃）" % n)

    # 4) 闭包注入：从最终包关系图 BFS，被引用而缺失的部件从原包回注
    injected = []
    queue = [n for n in final if n.startswith("_rels/") or "/_rels/" in n]
    seen = set()
    while queue:
        rp = queue.pop()
        if rp in seen or rp not in final:
            continue
        seen.add(rp)
        try:
            rroot = _parse_xml(final[rp])
        except Exception:
            continue
        base_dir = posixpath.dirname(posixpath.dirname(rp))
        for rel in rroot:
            if rel.get("TargetMode") == "External":
                continue
            tpath = _resolve(base_dir, rel.get("Target"))
            if tpath in final or tpath in seen:
                continue
            if tpath in EXCLUDE_INJECT or tpath in drop_parts:
                continue
            if tpath in orig:
                final[tpath] = orig[tpath]
                injected.append(tpath)
                queue.append(_rels_path(tpath))

    # 5) [Content_Types].xml：tmp 为基 + 原包为注入部件补声明
    ct = _parse_xml(final["[Content_Types].xml"])
    have_defaults = {d.get("Extension") for d in ct if _local(d.tag) == "Default"}
    have_overrides = {o.get("PartName") for o in ct if _local(o.tag) == "Override"}
    ext2ct = {d.get("Extension"): d.get("ContentType")
              for d in ct if _local(d.tag) == "Default"}
    if "[Content_Types].xml" in orig:
        oct_ = _parse_xml(orig["[Content_Types].xml"])
        for d in oct_:
            if _local(d.tag) == "Default" and d.get("Extension") not in have_defaults:
                nd = _etree.fromstring(_etree.tostring(d))
                ct.append(nd)
                have_defaults.add(d.get("Extension"))
                ext2ct[d.get("Extension")] = d.get("ContentType")
        orig_ov = {o.get("PartName"): o for o in oct_
                   if _local(o.tag) == "Override"}
        for new_p, old_p in ct_hints.items():
            pn = "/" + new_p
            if pn in have_overrides:
                continue
            if new_p.rsplit(".", 1)[-1].lower() in ext2ct:
                continue
            src_ov = orig_ov.get("/" + old_p)
            if src_ov is not None:
                o2 = _etree.fromstring(_etree.tostring(src_ov))
                o2.set("PartName", pn)
                ct.append(o2)
                have_overrides.add(pn)
        for name in injected:
            pn = "/" + name
            if pn in have_overrides:
                continue
            ext = name.rsplit(".", 1)[-1].lower()
            if ext in ext2ct:
                continue  # Default 已覆盖（png/vml/bin 等由 Default 声明）
            ovo = orig_ov.get(pn)
            if ovo is not None:
                ct.append(_etree.fromstring(_etree.tostring(ovo)))
                have_overrides.add(pn)
    final["[Content_Types].xml"] = _tostring(ct)

    # 6) 写出到临时文件（保持顺序，VBA 以 STORED 存储）：自验通过后才重命名为正式输出，
    #    确保自验失败时不产出文件。
    tmp_out = "%s.%d.tmp.xlsx" % (out_path, os.getpid())
    try:
        _write_zip(final, tmp_out)

        # 7) 自验（从磁盘复核）
        report = _verify_preservation(orig, final, orig_smap, final_smap,
                                     tmp_out)
        local_warnings = report.pop("warnings", [])
        report.update({"mode": "preserve", "injected": sorted(injected),
                       "warnings": warnings + local_warnings,
                       "ok": not report["errors"]})
        if report["errors"]:
            raise PreservationError("; ".join(report["errors"]))
        os.replace(tmp_out, out_path)
    finally:
        if os.path.exists(tmp_out):
            try:
                os.remove(tmp_out)
            except OSError:
                pass
    return report


def _referenced_parts(pkg):
    """包内「被任何一个 .rels 指向」的部件集合。

    用于区分「真丢失」与「无任何引用的部件」（如孤儿 chart2.xml）：后者不进
    BFS 闭包，openpyxl 重写时天然丢弃，不应判为丢失而阻断后续编辑。
    """
    ref = set()
    for n, data in pkg.items():
        if not n.endswith(".rels"):
            continue
        base = posixpath.dirname(posixpath.dirname(n))
        try:
            root = _parse_xml(data)
        except Exception:
            continue
        for rel in root:
            if rel.get("TargetMode") == "External":
                continue
            ref.add(_resolve(base, rel.get("Target")))
    return ref


def _verify_preservation(orig, final, orig_smap, final_smap, out_path):
    errors, preserved, rewritten, warnings = [], [], [], []
    referenced = _referenced_parts(orig)
    rich_orig = [n for n in orig if any(p in n for p in RICH_PART_PATTERNS)]
    for n in rich_orig:
        if n in final:
            preserved.append(n)
            if orig[n] != final[n] \
                    and not any(p in n for p in LIB_MAY_REWRITE_PATTERNS):
                rewritten.append(n)
        elif n in referenced:
            errors.append("富特性部件丢失: %s" % n)
        else:
            warnings.append("原包孤儿部件无引用、未保留: %s" % n)
    # extLst 内容级校验（迷你图/切片器入口在 worksheet XML 内部）
    for name, opart in orig_smap.items():
        fpart = final_smap.get(name)
        if not fpart or fpart not in final or opart not in orig:
            continue
        oxml = orig[opart].decode("utf-8", "ignore")
        fxml = final[fpart].decode("utf-8", "ignore")
        for marker in ("sparklineGroups", "slicerList"):
            if marker in oxml and marker not in fxml:
                errors.append("sheet[%s] 丢失 %s（extLst 恢复失败）" % (name, marker))

    try:
        from openpyxl import load_workbook
        load_workbook(out_path, data_only=False)
    except Exception as e:
        errors.append("回写结果无法被 openpyxl 打开: %s" % e)
    return {"errors": errors, "warnings": warnings,
            "preserved": sorted(preserved),
            "rewritten_by_library": sorted(rewritten)}
