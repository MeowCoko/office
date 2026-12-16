# -*- coding: utf-8 -*-
"""OOXML 包（zip）字节保真读写与富特性探测。

xlsx、docx、pptx 均为 zip 包。openpyxl 等库调用 save() 时按局部模型重写整个包，
无法建模的部件（VBA、透视缓存、图表、切片器、迷你图、部分条件格式）会被静默丢弃；
此处提供的 unpack/pack 仅搬移字节，其余部件原样保留。

pack 顺序约定：[Content_Types].xml 最先，其次 _rels/，其余保持目录遍历顺序；
vbaProject.bin 以 ZIP_STORED 存储，否则宏可能失效。
"""
import os
import sys
import zipfile

# 包含任一部件即视为富特性文件，禁止 openpyxl 回写（openpyxl 仅能完整回写其自身生成的图表与图片）
RICH_FEATURE_PARTS = (
    "xl/vbaProject.bin",          # 宏
    "xl/pivotTables/",            # 透视表
    "xl/pivotCache/",             # 透视缓存
    "xl/charts/",                 # 图表
    "xl/sparklines.xml",          # 迷你图（常见于 worksheet xml 内，另见 detect）
    "xl/slicers/",                # 切片器
    "xl/timeline/",               # 时间线
)


def unpack(src, outdir):
    """将 OOXML 包解压到目录（UTF-8 XML 可直接编辑），返回部件名列表；不输出日志。"""
    if not zipfile.is_zipfile(src):
        raise ValueError(f"不是有效的 OOXML/zip 文件: {src}")
    os.makedirs(outdir, exist_ok=True)
    with zipfile.ZipFile(src) as z:
        z.extractall(outdir)
        names = z.namelist()
    return names


def _order_key(arc):
    if arc == "[Content_Types].xml":
        return (0, arc)
    if arc.startswith("_rels/"):
        return (1, arc)
    return (2, arc)


def pack(srcdir, out):
    """将目录重新打包为合法 OOXML，保持部件顺序与 VBA 不压缩约定。

    返回 (部件数, 错误列表)；错误列表非空时调用方应视为失败。
    不输出日志。"""
    if not os.path.isdir(srcdir):
        raise ValueError(f"目录不存在: {srcdir}")
    arcs = []
    for root, _dirs, files in os.walk(srcdir):
        for n in files:
            full = os.path.join(root, n)
            arc = os.path.relpath(full, srcdir).replace(os.sep, "/")
            arcs.append(arc)
    errors = []
    if "[Content_Types].xml" not in arcs:
        errors.append("[Content_Types].xml missing - output may be invalid")
    arcs.sort(key=_order_key)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for arc in arcs:
            full = os.path.join(srcdir, arc.replace("/", os.sep))
            comp = zipfile.ZIP_STORED if arc.endswith("vbaProject.bin") \
                else zipfile.ZIP_DEFLATED
            z.write(full, arc, compress_type=comp)
    return len(arcs), errors


def check_ooxml(src):
    """交付前完整性检查：确认 zip 结构可读且关键部件存在，返回错误消息列表。"""
    errors = []
    try:
        with zipfile.ZipFile(src) as z:
            if z.testzip() is not None:
                errors.append("zip 内存在损坏条目")
            names = set(z.namelist())
            for req in ("[Content_Types].xml", "_rels/.rels"):
                if req not in names:
                    errors.append(f"缺少必需部件: {req}")
            if "[Content_Types].xml" in names:
                data = z.read("[Content_Types].xml").decode("utf-8", "ignore")
                if "<Types" not in data:
                    errors.append("[Content_Types].xml 内容异常")
    except zipfile.BadZipFile as e:
        errors.append(f"zip 结构损坏: {e}")
    return errors


def detect_rich_features(src_or_names):
    """探测包内富特性。入参为文件路径或 namelist，返回可读的特性名称列表。"""
    if isinstance(src_or_names, (list, tuple, set)):
        names = list(src_or_names)
    else:
        try:
            with zipfile.ZipFile(src_or_names) as z:
                names = z.namelist()
        except Exception:
            return []
    found = []
    if "xl/vbaProject.bin" in names:
        found.append("VBA macros")
    if any("pivotTable" in n for n in names):
        found.append("pivot tables")
    if any(n.startswith("xl/charts/") or "/charts/chart" in n for n in names):
        found.append("charts")
    if any("slicer" in n.lower() for n in names):
        found.append("slicers")
    if any("sparkline" in n.lower() for n in names):
        found.append("sparklines")
    if any(n.startswith("xl/timeline/") for n in names):
        found.append("timelines")
    return found


def list_parts(src):
    with zipfile.ZipFile(src) as z:
        return z.namelist()
