#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify.py - 交付前程序化质量检查管线（office 全格式统一）。

通过单条命令生成结构化问题清单，以检查结果作为交付依据，替代人工反复目检。

检查项（按格式自动取舍）：
  C1 open          原生库可打开（docx/pptx/xlsx）
  C2 render        LibreOffice 渲染 PDF≥1 页、PNG 均非空
  C3 blank-page    近空白页检测（墨量 < 阈值 且 整页无文本；封面等有字页不误报）
  C4 text-integrity  源文本项在渲染 PDF 中的命中率（缺字/串版硬伤；去重+采样上限防大表退化）
  C5 placeholder   占位符残留（lorem/ipsum/占位/TODO/XXX…；xlsx 给工作表!单元格坐标）
  C6 overflow      文本越界（pdftotext -bbox 词框 vs 页面边界）
  C7 cjk-font      含中文但未声明东亚字体（docx: w:eastAsia；pptx: a:ea / 中文字体 latin）
  P1 page-count    pptx 幻灯片数 == PDF 页数
  D1 toc-stale     docx 含 TOC 域：渲染 PDF 中目录为缓存条目，页码可能过期（提醒）
  X1 formula       xlsx 公式静态校验（复用 formula_check 逻辑）
  X2 recalc-diff   xlsx 重算前后缓存值 diff（--recalc-diff，发现陈旧缓存）
  V1 visual-diff   与基线渲染的逐页视觉回归（--baseline-dir；warning 级，--strict 下失败）
  V2 baseline-pages 页数与基线不一致（--baseline-dir；warning 级）

用法:
    python3 verify.py 报告.docx
    python3 verify.py deck.pptx --json
    python3 verify.py 模型.xlsx --recalc-diff
    python3 verify.py 报告.docx deck.pptx 模型.xlsx   # 多文件：逐个校验并汇总退出码
    python3 verify.py 报告.docx --strict             # 零警告门槛（warning 也判失败）
    python3 verify.py deck.pptx --baseline-dir preview_v1/   # 改前渲染目录

退出码: 0 = 无 error 级问题；1 = 存在 error（或 --strict 下有 warning；多文件=任一失败）；2 = 用法/环境错误。
依赖: LibreOffice + poppler-utils(pdftotext/pdftoppm) + Pillow（可选，缺则降级）。
"""
import argparse
import copy
import json
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import os as _os
sys.path.insert(0, _os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))))
from officekit import lo as _ok_lo  # noqa: E402
from officekit import state as _state  # noqa: E402

PIL_OK = True
try:
    from PIL import Image
except ImportError:
    PIL_OK = False

DEFAULT_MIN_FOUND = 0.90
DEFAULT_MAX_ITEMS = 800
PLACEHOLDER_PAT = re.compile(
    r"lorem\s*ipsum|占位|placeholder|示例文本|这里写|XXX+|TODO[:：]|待填写", re.I)

_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf]")
# 常见中日韩字体名（latin 槽声明这些字体视为已覆盖 CJK 渲染意图）
_CJK_FONT_HINT = re.compile(
    r"yahei|simhei|simsun|nsimsun|fangsong|kaiti|stxihei|stkaiti|stzhongs|"
    r"simfang|lisu|youyuan|msyh|微软雅黑|宋体|黑体|楷体|仿宋|隶书|幼圆|"
    r"(?:noto|source|adobe)[\w\- ]*cjk|source.*han|wenquanyi|pingfang|"
    r"jhenghei|gothic|meiryo|yugoth|malgun|dotum|gulim", re.I)

_XL_ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#N/A", "#NAME?", "#NULL!", "#NUM!")


def _norm(s):
    return re.sub(r"\s+", "", str(s)).casefold()


# ---------------------------------------------------------------- 源文本提取

def _source_items(path):
    """返回 (fmt, [文本项])。文本项 = 渲染结果中理应出现的字符串。"""
    ext = Path(path).suffix.lower()
    items = []
    if ext == ".docx":
        from docx import Document
        doc = Document(path)
        for p in doc.paragraphs:
            t = p.text.strip()
            if len(t) >= 2:
                items.append(t)
        for tb in doc.tables:
            for row in tb.rows:
                for cell in row.cells:
                    t = cell.text.strip()
                    if len(t) >= 2:
                        items.append(t)
        return "docx", items
    if ext == ".pptx":
        from pptx import Presentation
        from pptx.oxml.ns import qn

        def para_text(para):
            """段落内全部 <a:t> 文本：含 a:r 运行与 a:fld 字段缓存文本。

            para.runs 只覆盖 a:r，a:fld（页码/日期等字段）内的缓存文本会漏采，
            导致字段文本被改坏时 C4 查不出来。
            """
            return "".join(t.text or "" for t in para._p.iter(qn("a:t")))

        def walk(shapes):
            C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
            A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
            for sh in shapes:
                if sh.shape_type == 6:  # GROUP
                    walk(sh.shapes)
                    continue
                if sh.has_text_frame:
                    for para in sh.text_frame.paragraphs:
                        t = para_text(para).strip()
                        if len(t) >= 2:
                            items.append(t)
                # 图表文本：系列名/类别住 chart*.xml（strCache 与字面 c:v），
                # 标题与数据标签的富文本位于 a:t；若不采集，C4 将无法检查图表文本
                if getattr(sh, "has_chart", False) and sh.has_chart:
                    cs = sh.chart._chartSpace
                    for t in cs.iter(A + "t"):
                        v = (t.text or "").strip()
                        if len(v) >= 2:
                            items.append(v)
                    for sc in cs.iter(C + "strCache"):
                        for v in sc.iter(C + "v"):
                            s = (v.text or "").strip()
                            if len(s) >= 2:
                                items.append(s)
                    for tx in cs.iter(C + "tx"):
                        for v in tx.findall(C + "v"):
                            s = (v.text or "").strip()
                            if len(s) >= 2:
                                items.append(s)
                if getattr(sh, "has_table", False) and sh.has_table:
                    for row in sh.table.rows:
                        for cell in row.cells:
                            t = cell.text.strip()
                            if len(t) >= 2:
                                items.append(t)
        prs = Presentation(path)
        for slide in prs.slides:
            walk(slide.shapes)
        return "pptx", items, len(prs.slides._sldIdLst)
    if ext in (".xlsx", ".xlsm", ".xls"):
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=False)
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and len(c.value.strip()) >= 2 \
                            and not c.value.startswith("="):
                        items.append(c.value.strip())
        return "xlsx", items
    return ext, items


# ------------------------------------------------------- 静态结构检查（免渲染）

def _check_cjk_font(path, fmt):
    """C7：文档包含 CJK 字符但未声明东亚字体时返回 warning（基于渲染近似检测）。

    声明来源：docx 为 rFonts w:eastAsia（styles/document，需排除 w:lang 的
    语言标记）或主题 a:ea；pptx 为主题 a:ea、run 级 a:ea，或 latin 槽直接
    声明中日韩字体（deck-kit/recipes 推荐写法）。
    """
    import zipfile
    slide_re = re.compile(r"ppt/slides/slide\d+\.xml$")
    theme_re = re.compile(r"(?:word|ppt)/theme/theme\d+\.xml$")
    try:
        with zipfile.ZipFile(path) as z:  # 所需 XML 必须在 with 内读出
            names = z.namelist()
            doc_xml = ""
            styles_xml = ""
            theme_xml = ""
            slides_xml = []
            if fmt == "docx":
                if "word/document.xml" in names:
                    doc_xml = z.read("word/document.xml").decode("utf-8", "ignore")
                if "word/styles.xml" in names:
                    styles_xml = z.read("word/styles.xml").decode("utf-8", "ignore")
                theme_xml = "".join(z.read(n).decode("utf-8", "ignore")
                                    for n in names if theme_re.match(n))
            elif fmt == "pptx":
                theme_xml = "".join(z.read(n).decode("utf-8", "ignore")
                                    for n in names if theme_re.match(n))
                slides_xml = [z.read(n).decode("utf-8", "ignore")
                              for n in names if slide_re.match(n)]
    except Exception:
        return None

    ea_declared = re.compile(r'<a:ea[^>]*typeface="[^"]+"')
    ea_in_rfonts = re.compile(r'<w:rFonts[^>]*\bw:eastAsia="[^"]+"')
    if fmt == "docx":
        if not _CJK_RE.search(doc_xml):
            return None
        if ea_in_rfonts.search(styles_xml) or ea_in_rfonts.search(doc_xml):
            return None
        if ea_declared.search(theme_xml):
            return None
        return {"sev": "warning", "code": "cjk-font",
                "detail": "文档含中文但未声明东亚字体（styles/document 均无 rFonts "
                          "w:eastAsia，主题 a:ea 为空），缺少字体时可能显示为方框或衬线异常",
                "remedy": "docx_pro.py create/renderer.py 默认声明 Calibri+等线；"
                          "手工编辑时给样式 rFonts 设 w:eastAsia"}
    if fmt == "pptx":
        if not any(_CJK_RE.search(s) for s in slides_xml):
            return None
        if ea_declared.search(theme_xml):
            return None
        for s in slides_xml:
            if ea_declared.search(s):
                return None
            # latin 槽直接声明中日韩字体时视为已覆盖
            if any(_CJK_FONT_HINT.search(m) for m in
                   re.findall(r'<a:latin[^>]*typeface="([^"]+)"', s)):
                return None
        return {"sev": "warning", "code": "cjk-font",
                "detail": "演示文稿含中文但主题 a:ea 为空、文本未用中日韩字体，"
                          "跨机播放可能回退西文字体",
                "remedy": "文本 fontFace 用 Microsoft YaHei / Noto Sans CJK SC 等，"
                          "或改主题字体方案"}
    return None


def _check_toc(path, fmt):
    """D1：docx 包含 TOC 域时返回 info 提示（LibreOffice 渲染目录使用缓存条目，页码可能过期）。"""
    if fmt != "docx":
        return None
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:  # 在 with 内读出，防 closed-archive
            xml = z.read("word/document.xml").decode("utf-8", "ignore")
    except Exception:
        return None
    if re.search(r"<w:instrText[^>]*>[^<]*\bTOC\b", xml):
        return {"sev": "info", "code": "toc-stale",
                "detail": "文档含 TOC 域：渲染 PDF 中目录为缓存条目，编辑后页码可能过期",
                "remedy": "交付前在 Word 中 F9 更新域，或用 docx_pro.py toc 重建目录"}
    return None


def _placeholder_locations(path, fmt):
    """C5 配套：返回 [(位置, 文本)]。xlsx=工作表!单元格，pptx=第N页，docx=段N/表N。"""
    hits = []
    try:
        if fmt == "xlsx":
            from openpyxl import load_workbook
            wb = load_workbook(path, data_only=False)
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and not c.value.startswith("=") \
                                and PLACEHOLDER_PAT.search(c.value):
                            hits.append((f"{ws.title}!{c.coordinate}",
                                         c.value.strip()))
        elif fmt == "pptx":
            from pptx import Presentation
            for si, slide in enumerate(Presentation(path).slides, 1):
                for sh in slide.shapes:
                    if sh.has_text_frame and PLACEHOLDER_PAT.search(sh.text_frame.text):
                        hits.append((f"第{si}页", sh.text_frame.text.strip()))
        elif fmt == "docx":
            from docx import Document
            doc = Document(path)
            for i, p in enumerate(doc.paragraphs, 1):
                if PLACEHOLDER_PAT.search(p.text):
                    hits.append((f"段{i}", p.text.strip()))
            for ti, tb in enumerate(doc.tables, 1):
                for row in tb.rows:
                    for cell in row.cells:
                        if PLACEHOLDER_PAT.search(cell.text):
                            hits.append((f"表{ti}", cell.text.strip()))
    except Exception:
        return []
    seen, out = set(), []
    for loc, txt in hits:
        key = (loc, txt)
        if key not in seen:
            seen.add(key)
            out.append((loc, txt))
    return out


# ---------------------------------------------------------------- PDF 工具

def _pdf_pages_text(pdf):
    """返回 [每页文本]。

    一次 pdftotext 提取全文，按换页符 \\f 切页（替代逐页 spawn：
    N 页 = N 个进程，大文档慢数倍）。页数以 pdfinfo 为准，缺页回填空串，
    保证与 C3 使用的 PNG 页序列严格对齐。
    """
    r = subprocess.run(["pdftotext", "-enc", "UTF-8", pdf, "-"],
                       capture_output=True, text=True, timeout=120)
    parts = (r.stdout or "").split("\f")
    # pdftotext 在每页末尾输出一个 \f，最后可能多出一个空段
    if parts and parts[-1] == "":
        parts.pop()
    n = _pdf_page_count(pdf)
    if len(parts) < n:
        parts += [""] * (n - len(parts))
    return parts


def _pdf_page_count(pdf):
    r = subprocess.run(["pdfinfo", pdf], capture_output=True, text=True, timeout=30)
    m = re.search(r"Pages:\s+(\d+)", r.stdout)
    return int(m.group(1)) if m else 0


def _pdf_word_boxes(pdf):
    """调用 pdftotext -bbox，返回 [(page_idx, xMin, yMin, xMax, yMax, text)] 与页宽高。"""
    out = []
    sizes = {}
    with tempfile.NamedTemporaryFile("w+", suffix=".xhtml", delete=False) as f:
        tmp = f.name
    try:
        subprocess.run(["pdftotext", "-bbox", pdf, tmp],
                       capture_output=True, text=True, timeout=90)
        with open(tmp, encoding="utf-8", errors="ignore") as fh:
            html = fh.read()
        pi = -1
        for m in re.finditer(r'<page width="([\d.]+)" height="([\d.]+)">'
                             r'|<word xMin="([\d.-]+)" yMin="([\d.-]+)" '
                             r'xMax="([\d.-]+)" yMax="([\d.-]+)">([^<]*)</word>', html):
            if m.group(1):
                pi += 1
                sizes[pi] = (float(m.group(1)), float(m.group(2)))
            else:
                out.append((pi, float(m.group(3)), float(m.group(4)),
                            float(m.group(5)), float(m.group(6)), m.group(7)))
    finally:
        os.unlink(tmp)
    return out, sizes


def _ink_ratio(png):
    if not PIL_OK:
        return None
    try:
        img = Image.open(png).convert("L")
        img = img.resize((min(img.width, 400), min(img.height, 400)))
        px = list(img.getdata())
        ink = sum(1 for v in px if v < 245)
        return ink / len(px) if px else 1.0
    except Exception:
        return None


def _visual_diff(png_a, png_b):
    if not PIL_OK:
        return None
    try:
        a = Image.open(png_a).convert("L").resize((64, 64))
        b = Image.open(png_b).convert("L").resize((64, 64))
        da, db = list(a.getdata()), list(b.getdata())
        return sum(abs(x - y) for x, y in zip(da, db)) / len(da)
    except Exception:
        return None


# ---------------------------------------------------------------- 主流程

def verify(path, baseline_dir=None, min_found=DEFAULT_MIN_FOUND,
           recalc_diff=False, dpi=110, timeout=180,
           max_items=DEFAULT_MAX_ITEMS):
    issues = []
    p = str(path)
    ext = Path(p).suffix.lower()

    def add(sev, code, detail, page=None, remedy=None, samples=None):
        issues.append({"severity": sev, "code": code, "page": page,
                       "detail": detail, "remedy": remedy,
                       "samples": (samples or [])[:5]})

    # C1 open
    fmt_items = None
    try:
        r = _source_items(p)
        fmt = r[0]
        fmt_items = r[1]
        slide_count = r[2] if fmt == "pptx" and len(r) > 2 else None
    except Exception as e:
        add("error", "open", f"文件无法用原生库打开: {e}",
            remedy="文件可能已损坏，请按 unpack、修复、pack 的流程恢复")
        return {"ok": False, "file": p, "fmt": ext, "pages": 0,
                "issues": issues, "summary": _summary(issues)}

    # C7/D1 静态结构检查（不依赖渲染；渲染失败也应给出）
    for chk in (_check_cjk_font(p, fmt), _check_toc(p, fmt)):
        if chk:
            add(chk["sev"], chk["code"], chk["detail"], remedy=chk.get("remedy"))

    # C2 render
    with tempfile.TemporaryDirectory(prefix="office_verify_") as tmp:
        # 两遍渲染：ink 与视觉判定均降采样到 ≤400px，高 DPI 全量栅格化开销较大。
        # 第一遍以 dpi//2 全量栅格化筛选候选页，可疑页再以全 DPI 复核（避免低 DPI 丢失细线）。
        # 视觉回归（--baseline-dir）要求与基线使用相同 DPI，因此执行单遍全量渲染。
        two_pass = baseline_dir is None and dpi >= 80
        try:
            pdf = _ok_lo.to_format(p, "pdf", tmp, timeout=timeout,
                                   force_recalc=True)
            pages = _ok_lo.pdf_to_pngs(
                pdf, tmp, "page",
                dpi=max(50, dpi // 2) if two_pass else dpi,
                timeout=timeout)
        except Exception as e:
            add("error", "render", f"LibreOffice 渲染失败: {e}",
                remedy="确认 soffice/pdftoppm 可用（doctor.py），或加大超时")
            return {"ok": False, "file": p, "fmt": fmt, "pages": 0,
                    "issues": issues, "summary": _summary(issues)}
        if not pages:
            add("error", "render", "未得到任何页面")
            return {"ok": False, "file": p, "fmt": fmt, "pages": 0,
                    "issues": issues, "summary": _summary(issues)}

        # P1 pptx 页数一致
        if fmt == "pptx" and slide_count is not None \
                and slide_count != len(pages):
            add("error", "page-count",
                f"幻灯片 {slide_count} 张但渲染 {len(pages)} 页",
                remedy="检查隐藏页/分节渲染异常")

        # 页面文本提取（C3/C4/C5 共用）
        page_texts = _pdf_pages_text(pdf)

        # C3 近空白页：墨量过低的整页无文本页（渲染异常信号）。
        # 全格式统一要求"页面无文本"：封面等有字低墨页不误报。
        # 候选线 = 阈值×3：低 DPI 只会低估墨量（细线丢失），高于候选线的页
        # 在全 DPI 下必然也高于阈值，因此不会被遗漏；候选页以全 DPI 复核确认。
        threshold = 0.0005 if fmt == "xlsx" else 0.005
        ink = {}
        for i, png in enumerate(pages, 1):
            ink[i] = _ink_ratio(png)
        if two_pass:
            cand = [i for i, r in ink.items()
                    if r is not None and r < threshold * 3]
            for i in cand:
                hi = _ok_lo.pdf_to_pngs(pdf, tmp, f"hi{i}", dpi=dpi,
                                        timeout=timeout, first=i, last=i)
                if hi:
                    ink[i] = _ink_ratio(hi[0])
        empty_pages = [i for i, r in ink.items()
                       if r is not None and r < threshold
                       and not page_texts[i - 1].strip()]
        if empty_pages:
            add("error", "blank-page",
                f"近空白页: {sorted(empty_pages)}（墨量低于阈值）",
                remedy="检查内容是否渲染失败（缺字体/图片丢失/整页溢出）",
                page=sorted(empty_pages)[0])

        # C4 文本完整性（去重 + 采样上限，防大表 O(N×M) 检索退化）
        uniq, seen = [], set()
        for it in fmt_items:
            k = _norm(it)
            if k and k not in seen:
                seen.add(k)
                uniq.append(it)
        total = len(uniq)
        sampled = total > max_items
        if sampled:
            step = total / max_items
            checked = [uniq[int(i * step)] for i in range(max_items)]
        else:
            checked = uniq
        all_text = _norm("".join(page_texts))
        missing = [it for it in checked if _norm(it) not in all_text]
        found_ratio = 1.0
        if checked:
            found_ratio = 1 - len(missing) / len(checked)
        if checked and found_ratio < min_found:
            sev = "error" if found_ratio < min_found - 0.1 else "warning"
            scale = f"（源文本 {total} 项，采样 {len(checked)}）" if sampled else ""
            add(sev, "text-integrity",
                f"源文本命中率 {found_ratio:.0%}（阈值 {min_found:.0%}），"
                f"缺失 {len(missing)}/{len(checked)} 项{scale}",
                remedy="逐页目检 PNG 定位缺字/串版；xlsx 宽表检查列宽与打印分页",
                samples=missing)

        # C5 占位符残留（带定位：xlsx=工作表!单元格，pptx=第N页，docx=段/表）
        residue = [it for it in fmt_items if PLACEHOLDER_PAT.search(it)]
        if residue:
            locs = _placeholder_locations(p, fmt)
            n = len(locs) if locs else len(residue)
            samples = ([f"{loc}: {txt[:28]}" for loc, txt in locs]
                       if locs else residue)
            add("warning", "placeholder", f"疑似占位符残留 {n} 处",
                samples=samples, remedy="删除或替换占位文本后重新验证")

        # C6 文本越界
        boxes, sizes = _pdf_word_boxes(pdf)
        over = []
        for (pi, x0, y0, x1, y1, txt) in boxes:
            if pi not in sizes or not txt.strip():
                continue
            w, h = sizes[pi]
            if x1 > w + 2 or y1 > h + 2 or x0 < -2 or y0 < -2:
                over.append((pi + 1, txt.strip()[:20]))
        if over:
            add("error", "overflow", f"文本越界 {len(over)} 处（词框超出页面）",
                page=over[0][0], samples=[f"p{a}:{b}" for a, b in over],
                remedy="缩短文本/加大文本框/调小字号，或检查负坐标")

        # V1 视觉回归
        if baseline_dir and os.path.isdir(baseline_dir):
            base_pngs = sorted(
                f for f in os.listdir(baseline_dir) if f.endswith(".png"))
            changed = []
            for i, png in enumerate(pages):
                if i < len(base_pngs):
                    d = _visual_diff(os.path.join(baseline_dir, base_pngs[i]), png)
                    if d is not None and d > 8:
                        changed.append(i + 1)
            if changed:
                add("warning", "visual-diff",
                    f"与基线相比 {len(changed)} 页有视觉变化: {changed[:10]}",
                    remedy="确认变化符合本次编辑意图；--strict 下此项即失败")
            if base_pngs and len(base_pngs) != len(pages):
                add("warning", "baseline-pages",
                    f"页数与基线不一致: 基线 {len(base_pngs)} 页 / 当前 {len(pages)} 页",
                    remedy="确认增删页符合预期，或重新生成基线目录")

        # X1/X2 xlsx 附加检查
        if fmt == "xlsx":
            try:
                from openpyxl import load_workbook as _lw
                wbv = _lw(p, data_only=True)
                errs = []
                for ws in wbv.worksheets:
                    for row in ws.iter_rows():
                        for c in row:
                            if isinstance(c.value, str) \
                                    and c.value in _XL_ERR_TOKENS:
                                errs.append(f"[{ws.title}] {c.coordinate} {c.value}")
                if errs:
                    add("error", "formula-errors",
                        f"缓存错误值 {len(errs)} 处",
                        samples=errs,
                        remedy="请先执行 office.py edit <文件> --recalc --strict；"
                               "若仍未通过，使用 office.py tool formula_check.py <文件> --report")
            except Exception as e:
                add("warning", "formula-check-skip", f"公式检查跳过: {e}")
            if recalc_diff:
                try:
                    tmp2 = os.path.join(tmp, "recalc")
                    os.makedirs(tmp2, exist_ok=True)
                    rec = _ok_lo.to_format(p, "xlsx", tmp2, timeout=timeout,
                                           force_recalc=True)
                    from openpyxl import load_workbook as _lw2
                    a = _lw(p, data_only=True)
                    b = _lw2(rec, data_only=True)
                    diffs = []
                    for ws_a, ws_b in zip(a.worksheets, b.worksheets):
                        for row in ws_a.iter_rows():
                            for c in row:
                                if c.value != ws_b[c.coordinate].value:
                                    diffs.append(
                                        f"[{ws_a.title}] {c.coordinate}: "
                                        f"{c.value!r} -> {ws_b[c.coordinate].value!r}")
                    if diffs:
                        add("warning", "recalc-diff",
                            f"重算后 {len(diffs)} 个缓存值将变化（陈旧缓存）",
                            samples=diffs,
                            remedy="执行 office.py edit <文件> --recalc --strict 回填缓存值后重新校验")
                except Exception as e:
                    add("warning", "recalc-diff-skip", f"重算对比跳过: {e}")

        return {"ok": not any(i["severity"] == "error" for i in issues),
                "file": p, "fmt": fmt, "pages": len(pages),
                "issues": issues, "summary": _summary(issues)}


def _summary(issues):
    from collections import Counter
    c = Counter(i["severity"] for i in issues)
    return {"errors": c.get("error", 0), "warnings": c.get("warning", 0),
            "infos": c.get("info", 0)}


def _err_report(path, code, detail):
    return {"ok": False, "file": str(path), "fmt": Path(path).suffix.lower(),
            "pages": 0,
            "issues": [{"severity": "error", "code": code, "page": None,
                        "detail": detail, "remedy": None, "samples": []}],
            "summary": {"errors": 1, "warnings": 0, "infos": 0}}


def _print_report(report, max_items=5):
    print(f"verify: {report['file']}  fmt={report['fmt']}  pages={report['pages']}")
    rank = {"error": 0, "warning": 1, "info": 2}
    issues = sorted(report["issues"], key=lambda i: rank.get(i["severity"], 9))
    for i in issues[:max_items]:
        loc = f" p{i['page']}" if i.get("page") else ""
        print(f"  [{i['severity'].upper():7}] {i['code']}{loc}: {i['detail']}")
        for s in (i.get("samples") or [])[:3]:
            print(f"      - {s}")
        if i.get("remedy") and i["severity"] == "error":
            print(f"      补救: {i['remedy']}")
    if len(issues) > max_items:
        print(f"  … 另有 {len(issues) - max_items} 条，完整清单加 --json")
    s = report["summary"]
    print(f"RESULT: {'PASS' if report['ok'] else 'FAIL'} "
          f"(errors={s['errors']}, warnings={s['warnings']}, infos={s['infos']})")


VERIFY_CACHE_VERSION = 2


def _cache_key(path, args):
    digest = _state.sha256_file(path)
    spec = {"v": VERIFY_CACHE_VERSION, "sha": digest, "dpi": args.dpi,
            "minFound": args.min_found, "maxItems": args.max_items,
            "recalcDiff": bool(args.recalc_diff), "file": str(Path(path).resolve())}
    return json.dumps(spec, sort_keys=True, separators=(",", ":"))


def _cached_report(path, args):
    if args.no_cache or args.baseline_dir:
        return None
    try:
        report = _state.cache_get("verify", _cache_key(path, args))
    except OSError:
        return None
    if not isinstance(report, dict) or not {"ok", "summary", "issues", "pages"} <= set(report):
        return None
    result = copy.deepcopy(report)
    result["cached"] = True
    return result


def main():
    ap = argparse.ArgumentParser(
        description="交付前程序化 QA：渲染+文本完整性+越界+占位符+公式+视觉回归"
                    "（多文件：逐个校验，汇总退出码）")
    ap.add_argument("files", nargs="+", help="docx/pptx/xlsx 文件（可传多个）")
    ap.add_argument("--baseline-dir", default=None,
                    help="上一次验证的 PNG 目录（视觉回归）")
    ap.add_argument("--min-found", type=float, default=DEFAULT_MIN_FOUND,
                    help="源文本命中率阈值（默认 0.90）")
    ap.add_argument("--recalc-diff", action="store_true",
                    help="xlsx：重算前后缓存值对比（较慢）")
    ap.add_argument("--max-items", type=int, default=DEFAULT_MAX_ITEMS,
                    help=f"文本完整性检查的源文本项上限（默认 {DEFAULT_MAX_ITEMS}，"
                         "超出按等距采样）")
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--strict", action="store_true",
                    help="零警告门槛：warning 视同失败（退出码非零），"
                         "与 xlsx recalc --strict 对齐")
    ap.add_argument("--json", action="store_true", help="仅输出 JSON")
    ap.add_argument("--no-cache", action="store_true", help="忽略内容寻址校验缓存并重新验证")
    args = ap.parse_args()

    reports = []
    for f in args.files:
        if not os.path.exists(f):
            # 单文件保持原行为（stderr + 退出码 2）；多文件降级为逐项 error 报告
            if len(args.files) == 1:
                print(f"文件不存在: {f}", file=sys.stderr)
                return 2
            reports.append(_err_report(f, "open", "文件不存在（其余文件继续校验）"))
            continue
        cached = _cached_report(f, args)
        if cached is not None:
            reports.append(cached)
            continue
        try:
            report = verify(f, baseline_dir=args.baseline_dir,
                            min_found=args.min_found,
                            recalc_diff=args.recalc_diff, dpi=args.dpi,
                            max_items=args.max_items)
            report["cached"] = False
            reports.append(report)
            if not args.no_cache and not args.baseline_dir:
                try:
                    _state.cache_set("verify", _cache_key(f, args), report)
                except OSError:
                    pass
        except Exception as e:
            reports.append(_err_report(f, "internal", str(e)))

    multi = len(reports) > 1
    if args.strict:
        # 零警告门槛：warning 视同失败（报告与退出码同步收紧）
        for r in reports:
            r["ok"] = r["ok"] and r["summary"].get("warnings", 0) == 0
        r_strict = [r for r in reports if not r["ok"]]
        if r_strict and not args.json:
            for r in r_strict:
                w = r["summary"].get("warnings", 0)
                if w:
                    print(f"  strict: {r['file']} 有 {w} 处 warning，视同失败")
    ok = all(r["ok"] for r in reports)

    if args.json:
        if multi:
            agg = {"ok": ok, "files": reports,
                   "summary": {
                       k: sum(r["summary"].get(k, 0) for r in reports)
                       for k in ("errors", "warnings", "infos")}}
            print(json.dumps(agg, ensure_ascii=False, separators=(",", ":")))
        else:
            print(json.dumps(reports[0], ensure_ascii=False, separators=(",", ":")))
    else:
        for r in reports:
            _print_report(r)
        if multi:
            npass = sum(1 for r in reports if r["ok"])
            print(f"RESULT: {'ALL PASS' if ok else 'FAILED'} "
                  f"({npass}/{len(reports)} 文件通过)")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
