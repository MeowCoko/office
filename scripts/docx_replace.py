# -*- coding: utf-8 -*-
"""
docx_replace.py - Word (.docx) 保真文本替换引擎

解决 Word 文本替换的两个核心问题：

1. 跨 run 文本定位
   Word 常因拼写检查、协同编辑、格式刷等原因将一段连续文字拆分为多个 run
   （w:r/w:t 节点），直接对 document.xml 做字符串替换会遗漏大量命中。
   本引擎将同一段落内相邻 w:t 的文本拼接后定位目标串：替换文本写入首个
   命中节点，其余被覆盖节点的文本清空；不增删任何 XML 元素，run 结构与
   全部格式属性（字体、颜色、字号、样式）保持不变。

2. 字节级保真
   zip 包内仅含目标文本的 XML 部件被修改；其余条目（样式表、主题、编号、
   字体表、图片……）按原始字节复制。命中部件也只改动被替换节点的文本内容，
   其余 XML 原样保留（保留原 XML 声明、属性顺序、命名空间前缀）。

覆盖范围：正文（含表格单元格、文本框、超链接内文本）、页眉、页脚、
脚注、尾注、批注（--scope all）；或仅正文（--scope body）。

安全边界：匹配不跨段落、不跨表格单元格（相邻 w:t 之间出现段落结束、
制表符、换行符、域代码等即视为文本不连续）；域代码 w:instrText 与
修订删除文本 w:delText 不参与匹配。

依赖：仅 Python 标准库（zipfile / re / json / bisect / difflib）。
"""

import bisect
import json
import re
import zipfile

__all__ = [
    "replace_in_docx", "replace_in_xml", "count_in_docx", "REPLACE_ALL_PARTS",
]

# ---------------------------------------------------------------- 文本内核（统一实现：officekit.ooxml_text）
# 算法在 docx 与 pptx 之间一致（段落内相邻文本节点拼接定位、首节点写入、字节级保真），
# 由 officekit.ooxml_text 统一提供，此处仅保留 docx 的部件选择、整包编排与验证。
import os  # noqa: E402
import sys  # noqa: E402

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from officekit import ooxml_text as _ot  # noqa: E402

SENTINEL = _ot.SENTINEL            # 兼容别名
WT_RE = _ot.PROFILES["docx"].text_re      # 兼容别名
BREAK_PAT = _ot.PROFILES["docx"].break_re  # 兼容别名
_unescape = _ot._unescape          # 兼容别名
_escape = _ot._escape              # 兼容别名
_PartAnalysis = _ot.PartAnalysis   # 兼容别名
_find_occurrences = _ot.find_occurrences  # 兼容别名

# 参与替换的部件（--scope all / body）
REPLACE_ALL_PARTS = (
    "word/document.xml", "word/footnotes.xml", "word/endnotes.xml",
)
REPLACE_ALL_PREFIXES = ("word/header", "word/footer", "word/comments")
REPLACE_BODY_PARTS = ("word/document.xml",)


def replace_in_xml(xml_text, old, new, case_sensitive=True, count_only=False,
                   is_regex=False):
    """docx 剖面的单部件查找/替换（委托 officekit.ooxml_text）。

    is_regex=True：old 为正则模式，new 为替换模板（支持反向引用）。"""
    return _ot.replace_in_xml(xml_text, old, new, profile="docx",
                              case_sensitive=case_sensitive, count_only=count_only,
                              is_regex=is_regex)


# ---------------------------------------------------------------- 整包替换

def _target_parts(names, scope):
    if scope == "body":
        return [n for n in names if n in REPLACE_BODY_PARTS]
    parts = [n for n in names if n in REPLACE_ALL_PARTS]
    parts += [n for n in names
              if n.endswith(".xml") and n.startswith(REPLACE_ALL_PREFIXES)]
    return parts


def replace_in_docx(src, dst, pairs, scope="all", case_sensitive=True,
                    dry_run=False, verify=True, backup=True, is_regex=False):
    r"""对整个 docx 执行（可能多对的）保真替换。

    pairs: [(old, new), ...]，按顺序链式执行（前一对的结果作为后一对的输入）
    is_regex=True 时 pairs 为 [(模式, 模板), ...]（支持 \1/\g<name> 反向引用）。
    返回报告 dict；dry_run=True 时不写出文件。
    """
    if not pairs:
        raise ValueError("pairs 为空")
    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        targets = _target_parts(names, scope)
        contents = {n: z.read(n) for n in names}
        infos = z.infolist()

    pair_stats = []      # [(old, new, {部件: found}), ...]
    modified = {}        # 部件名 -> 新文本
    for old, new in pairs:
        per_part = {}
        for part in targets:
            xml = modified.get(part)
            if xml is None:
                xml = contents[part].decode("utf-8")
            new_xml, st = replace_in_xml(xml, old, new, case_sensitive,
                                         count_only=dry_run, is_regex=is_regex)
            per_part[part] = st
            if not dry_run and new_xml is not None:
                modified[part] = new_xml
        pair_stats.append((old, new, per_part))

    report = {
        "src": src, "dst": None if dry_run else dst, "scope": scope,
        "dry_run": dry_run, "parts_scanned": targets,
        "pairs": pair_stats, "total_found": sum(
            st["found"] for _, _, pp in pair_stats for st in pp.values()),
    }
    if dry_run:
        return report

    # 默认备份（backup=False 可关闭）：目标文件已存在时先复制为 .bak
    if backup:
        import os as _os
        import shutil as _shutil
        if dst and _os.path.exists(dst):
            _shutil.copy2(dst, dst + ".bak")
            report["backup"] = dst + ".bak"

    # 重打包：仅 modified 部件换内容，其余条目按原字节/原压缩方式复制
    with zipfile.ZipFile(dst, "w") as zout:
        for item in infos:
            if item.filename in modified:
                data = modified[item.filename].encode("utf-8")
            else:
                data = contents[item.filename]
            zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
            zi.compress_type = item.compress_type
            zi.external_attr = item.external_attr
            zout.writestr(zi, data)
    report["parts_changed"] = sorted(modified.keys())

    if verify:
        report.update(_verify(src, dst, modified, pairs, targets,
                              case_sensitive, is_regex))
    return report


def _verify(src, dst, modified, pairs, targets, case_sensitive, is_regex=False):
    """替换后验证：条目一致性 / 字节级差异 / 残留计数 / 可打开性"""
    import os

    v = {}
    with zipfile.ZipFile(src) as z1, zipfile.ZipFile(dst) as z2:
        n1, n2 = z1.namelist(), z2.namelist()
        v["entry_list_identical"] = n1 == n2
        changed, unexpected = [], []
        for name in n1:
            if z1.read(name) != z2.read(name):
                if name in modified:
                    changed.append(name)
                else:
                    unexpected.append(name)
        v["changed_entries"] = sorted(changed)
        v["unexpected_changes"] = sorted(unexpected)
        v["other_entries_byte_identical"] = not unexpected

        # 残留计数（新文本若自身包含旧文本，残留>0 属正常，仅提示）
        residual = {}
        for old, new in pairs:
            cnt = 0
            for name in targets:
                xml = z2.read(name).decode("utf-8")
                _, st = replace_in_xml(xml, old, new, case_sensitive,
                                       count_only=True, is_regex=is_regex)
                cnt += st["found"]
            residual[old] = cnt
        v["residual"] = residual

    # python-docx 复检
    try:
        from docx import Document
        d1, d2 = Document(src), Document(dst)
        v["opens_ok"] = True
        v["paragraphs"] = (len(d1.paragraphs), len(d2.paragraphs))
        v["tables"] = (len(d1.tables), len(d2.tables))
    except ImportError:
        v["opens_ok"] = None
    except Exception as e:
        v["opens_ok"] = False
        v["open_error"] = str(e)
    v["size"] = (os.path.getsize(src), os.path.getsize(dst))
    return v


# ---------------------------------------------------------------- 计数工具

def count_in_docx(path, old, scope="all", case_sensitive=True, is_regex=False):
    """只统计 old 在 docx 中的出现次数（不改文件），返回 {部件: 次数}"""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        targets = _target_parts(names, scope)
        out = {}
        for part in targets:
            xml = z.read(part).decode("utf-8")
            _, st = replace_in_xml(xml, old, "", case_sensitive,
                                   count_only=True, is_regex=is_regex)
            if st["found"]:
                out[part] = st["found"]
        return out
