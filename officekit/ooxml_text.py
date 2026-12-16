# -*- coding: utf-8 -*-
"""ooxml_text.py - OOXML 跨 run 文本替换引擎（docx / pptx 共用）。

docx(w:) 与 pptx(a:) 的文本结构一致：将段落内相邻 <text> 节点拼接后定位，
替换文本写入首个命中节点，其余被覆盖节点内容清空；不增删任何 XML 元素，
run 结构与格式属性保持不变。包内仅修改命中部件，其余条目按原始字节复制。

剖面（profile）差异只在命名空间前缀与文本断点集合：
  docx : <w:t>，断点 = 段落/制表/换行/域代码/符号
  pptx : <a:t>，断点 = 段落/换行(a:br)/域(a:fld，其内文本为字段渲染值)/符号
  xlsx : <t>（sharedStrings 语义：同一字符串被多单元格共享，替换会同时生效），
         断点 = </si>、</is>；CLI 未启用（单元格级语义走 openpyxl+preserve）

依赖：仅 Python 标准库。
"""
import bisect
import re

__all__ = ["SENTINEL", "Profile", "PROFILES", "get_profile",
           "replace_in_xml", "count_occurrences", "PartAnalysis"]

SENTINEL = "\x00"  # 文本断点标记，永不参与匹配

_ENTITY_MAP = {"amp": "&", "lt": "<", "gt": ">", "quot": '"', "apos": "'"}
_ENTITY_RE = re.compile(r"&(#[0-9]+|#x[0-9a-fA-F]+|amp|lt|gt|quot|apos);")


def _unescape(s):
    """XML 文本节点内容 -> 原始文本"""
    def _sub(m):
        e = m.group(1)
        if e.startswith("#"):
            try:
                return chr(int(e[2:], 16) if e[1] in "xX" else int(e[1:]))
            except (ValueError, OverflowError):
                return m.group(0)
        return _ENTITY_MAP.get(e, m.group(0))
    return _ENTITY_RE.sub(_sub, s)


def _escape(s):
    """原始文本 -> XML 文本节点内容（最小转义）"""
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


class Profile(object):
    """一个格式的文本剖面：文本节点正则 + 断点正则 + 闭合标签。"""

    def __init__(self, name, prefix, breaks):
        p = re.escape(prefix)
        # 不会误配 <w:tab/>、<a:tns…> 等：其后必须紧跟空白或 >
        self.name = name
        self.text_re = re.compile(
            r"<%st(\s[^>]*)?>(.*?)</%st>" % (p, p), re.S)
        self.break_re = re.compile(breaks)
        self.close_tag = "</%st>" % p


PROFILES = {
    "docx": Profile("docx", "w:",
                    r"</w:p"
                    r"|<w:tab"
                    r"|<w:br"
                    r"|<w:cr"
                    r"|<w:instrText"
                    r"|<w:softHyphen"
                    r"|<w:noBreakHyphen"
                    r"|<w:sym"),
    "pptx": Profile("pptx", "a:",
                    r"</a:p"
                    r"|<a:br"
                    r"|<a:fld"
                    r"|<a:sym"),
    "xlsx": Profile("xlsx", "",
                    r"</si>"
                    r"|</is>"),
}


def get_profile(name):
    try:
        return PROFILES[name]
    except KeyError:
        raise ValueError("未知文本剖面: %s（可选 %s）"
                         % (name, ", ".join(sorted(PROFILES))))


class PartAnalysis(object):
    """对一个 XML 部件的分析：text 节点序列 + 拼接文本 + 位置映射"""

    def __init__(self, xml_text, profile):
        self.xml = xml_text
        self.profile = profile
        self.matches = []       # text_re.finditer 结果（原文位置）
        self.inner = []         # 各节点反转义后的原始文本
        self.segments = []      # [(拼接文本起点, 节点序号, 文本)]
        self.concat = []        # 逐段拼接（断点处插入 SENTINEL）
        pos = 0
        for m in profile.text_re.finditer(xml_text):
            self.matches.append(m)
            self.inner.append(_unescape(m.group(2)))

        prev_end = None
        for i, m in enumerate(self.matches):
            if prev_end is not None:
                gap = xml_text[prev_end:m.start()]
                if profile.break_re.search(gap):
                    self.concat.append(SENTINEL)  # 段落/单元格/域代码边界
                    pos += 1
            self.segments.append((pos, i, self.inner[i]))
            self.concat.append(self.inner[i])
            pos += len(self.inner[i])
            prev_end = m.end()
        self.C = "".join(self.concat)
        self._starts = [s[0] for s in self.segments]

    def locate(self, pos):
        """拼接文本位置 -> (节点序号, 节点内偏移)。断点位置不可定位。"""
        i = bisect.bisect_right(self._starts, pos) - 1
        if i < 0:
            raise IndexError("位置 %d 不在任何文本节点内" % pos)
        cstart, idx, text = self.segments[i]
        off = pos - cstart
        if off < 0 or off >= len(text):
            raise IndexError("位置 %d 位于文本断点上" % pos)
        return idx, off


def find_occurrences(concat, old, case_sensitive=True):
    """在拼接文本中查找 old 的全部非重叠出现（跨断点由 SENTINEL 天然阻止）"""
    if not old:
        return []
    if SENTINEL in old:
        return []
    hay = concat if case_sensitive else concat.casefold()
    needle = old if case_sensitive else old.casefold()
    out = []
    start = 0
    while True:
        i = hay.find(needle, start)
        if i < 0:
            return out
        out.append((i, i + len(old)))
        start = i + len(old)


def count_occurrences(xml_text, old, profile="docx", case_sensitive=True):
    pa = PartAnalysis(xml_text, get_profile(profile))
    return len(find_occurrences(pa.C, old, case_sensitive))


def replace_in_xml(xml_text, old, new, profile="docx",
                   case_sensitive=True, count_only=False, is_regex=False):
    """对一个 XML 部件执行一次查找（及替换）。

    is_regex=True 时 old 为正则模式、new 为替换模板（支持 \\1/\\g<name> 反向
    引用）：在拼接文本上 finditer 定位命中区间，跨 run 结构与字节级保真语义
    与字面模式完全一致。命中若跨越 SENTINEL（段落/单元格/制表符等断点）则
    跳过，与字面匹配不跨断点的安全边界一致。无效模式抛出 re.error。

    返回 (新xml或None, 统计dict)：
      stats = {"found": 出现次数, "spans": 涉及节点数, "cross_run": 跨节点出现数}
    count_only=True 时只统计，不构造新 XML。
    """
    prof = get_profile(profile) if isinstance(profile, str) else profile
    pa = PartAnalysis(xml_text, prof)
    if is_regex:
        flags = 0 if case_sensitive else re.IGNORECASE
        pat = re.compile(old, flags)
        occ, repls = [], []
        for m in pat.finditer(pa.C):
            if m.start() == m.end():
                continue                      # 零宽命中无文本可替换
            if SENTINEL in pa.C[m.start():m.end()]:
                continue                      # 跨断点命中 = 文本不连续，不换
            occ.append((m.start(), m.end()))
            repls.append(m.expand(new))
    else:
        occ = find_occurrences(pa.C, old, case_sensitive)
        repls = None
    stats = {"found": len(occ), "spans": 0, "cross_run": 0}
    if not occ or count_only:
        return (None, stats)

    # 收集每个节点的编辑区间（基于节点原始文本坐标，互不重叠）
    edits = {}
    touched = set()
    for i, (cs, ce) in enumerate(occ):
        repl = new if repls is None else repls[i]
        s1, o1 = pa.locate(cs)
        s2, o2 = pa.locate(ce - 1)
        touched.update(range(s1, s2 + 1))
        if s1 == s2:
            edits.setdefault(s1, []).append((o1, o2 + 1, repl))
        else:
            stats["cross_run"] += 1
            edits.setdefault(s1, []).append((o1, len(pa.inner[s1]), repl))
            for k in range(s1 + 1, s2):
                edits.setdefault(k, []).append((0, len(pa.inner[k]), ""))
            edits.setdefault(s2, []).append((0, o2 + 1, ""))
    stats["spans"] = len(touched)

    # 逐节点应用编辑，生成新节点文本
    new_inner = {}
    for idx, es in edits.items():
        es.sort(key=lambda e: e[0])
        pieces = []
        cur = 0
        for s, e, txt in es:
            if s < cur:
                raise RuntimeError("内部错误：节点 %d 编辑区间重叠" % idx)
            pieces.append(pa.inner[idx][cur:s])
            pieces.append(txt)
            cur = e
        pieces.append(pa.inner[idx][cur:])
        new_inner[idx] = "".join(pieces)

    # 从后往前回写原文（各节点区间互不相交，位置不会失效）
    out = xml_text
    for idx in sorted(new_inner.keys(), reverse=True):
        m = pa.matches[idx]
        text = new_inner[idx]
        open_tag = m.group(0)[: m.start(2) - m.start()]
        # 前导/尾随空白且缺少 xml:space 时补上，防止丢空格
        if text and (text[0].isspace() or text[-1].isspace()) \
                and "xml:space" not in open_tag:
            open_tag = open_tag[:-1] + ' xml:space="preserve">'
        replacement = open_tag + _escape(text) + prof.close_tag
        out = out[: m.start()] + replacement + out[m.end():]
    return (out, stats)
