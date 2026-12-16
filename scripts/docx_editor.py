#!/usr/bin/env python3
"""DOCX 通用编辑脚本 v1.0 - 批量替换（保留格式与超链接）、段落、表格、图片、公式与页面设置"""
import argparse
import sys
import shutil
import logging
import tempfile
from pathlib import Path
from typing import Optional

try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from lxml import etree
except ImportError as e:
    print(f"依赖缺失: {e}. 请运行: pip install python-docx lxml")
    sys.exit(1)

# 接入共享内核 officekit（统一备份实现）
import os as _os
sys.path.insert(0, _os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))))
from officekit import backup as _ok_backup  # noqa: E402

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import mathtext
    MATPLOTLIB_OK = True
except ImportError:
    MATPLOTLIB_OK = False

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger("docx_editor")

def _backup(path: Path):
    _ok_backup.backup_file(path, logger=logger)

def _load_doc(path: str):
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在: {path}")
    if p.suffix.lower() != ".docx":
        logger.warning(f"文件后缀为 {p.suffix}，可能不被 python-docx 支持")
    return Document(path)

def _copy_run_formatting(source_run, target_run):
    """将源 run 的格式复制到目标 run。"""
    if not source_run or not target_run:
        return
    try:
        target_run.font.name = source_run.font.name
        if source_run.font.size:
            target_run.font.size = source_run.font.size
        target_run.bold = source_run.bold
        target_run.italic = source_run.italic
        target_run.underline = source_run.underline
        if source_run.font.color and source_run.font.color.rgb:
            target_run.font.color.rgb = source_run.font.color.rgb
    except Exception:
        pass

def _replace_text_in_xml_element(element, old_text: str, new_text: str) -> bool:
    """
    在 XML 元素树中递归替换文本，保留所有 XML 结构（超链接、特殊格式等）。
    遍历所有 w:t 文本节点和 tail 文本。
    """
    nsmap = {
        'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    }
    modified = False

    if element.text and old_text in element.text:
        element.text = element.text.replace(old_text, new_text)
        modified = True

    for child in element:
        if _replace_text_in_xml_element(child, old_text, new_text):
            modified = True
        if child.tail and old_text in child.tail:
            child.tail = child.tail.replace(old_text, new_text)
            modified = True

    return modified

def _replace_in_paragraph(para, old_text: str, new_text: str) -> bool:
    """
    智能段落文本替换，三级策略：
    1. 单 Run 内替换（100% 保留格式）
    2. XML 树级替换（保留超链接、列表等结构）
    3. 段落重建（回退方案，保留首个 Run 格式）
    """
    if old_text not in para.text:
        return False

    for run in para.runs:
        if old_text in run.text:
            run.text = run.text.replace(old_text, new_text)
            return True

    try:
        if _replace_text_in_xml_element(para._p, old_text, new_text):
            if old_text not in para.text:
                return True
    except Exception:
        pass

    first_run = para.runs[0] if para.runs else None
    new_text_content = para.text.replace(old_text, new_text)
    para.clear()
    new_run = para.add_run(new_text_content)
    _copy_run_formatting(first_run, new_run)
    return True

def replace_text(input_path: str, output_path: str, old_text: str, new_text: str, dry_run: bool = False):
    try:
        doc = _load_doc(input_path)
        total = 0
        changes = []

        for para in doc.paragraphs:
            original = para.text
            if _replace_in_paragraph(para, old_text, new_text):
                total += 1
                changes.append(f"  [段落] {original[:60]}...")

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        original = para.text
                        if _replace_in_paragraph(para, old_text, new_text):
                            total += 1
                            changes.append(f"  [表格单元格] {original[:60]}...")

        for section in doc.sections:
            for hdr in [section.header, section.first_page_header, section.even_page_header]:
                if hdr:
                    for para in hdr.paragraphs:
                        original = para.text
                        if _replace_in_paragraph(para, old_text, new_text):
                            total += 1
                            changes.append(f"  [页眉] {original[:60]}...")

            for ftr in [section.footer, section.first_page_footer, section.even_page_footer]:
                if ftr:
                    for para in ftr.paragraphs:
                        original = para.text
                        if _replace_in_paragraph(para, old_text, new_text):
                            total += 1
                            changes.append(f"  [页脚] {original[:60]}...")

        if dry_run:
            print(f"[Dry Run] 将影响 {total} 处文本:")
            for c in changes:
                print(c)
            return

        doc.save(output_path)
        logger.info(f"已替换 {total} 处文字，保存至: {output_path}")
    except Exception as e:
        logger.error(f"替换失败: {e}")
        sys.exit(1)

DEFAULT_ASCII_FONT = "Calibri"
DEFAULT_EA_FONT = "等线"

def _apply_cjk_font_defaults(doc, ascii_font: str = DEFAULT_ASCII_FONT,
                             ea_font: str = DEFAULT_EA_FONT):
    """新建文档时为常用段落样式显式声明中英文字体。

    python-docx 默认模板的东亚字体为空（主题 minorEastAsia typeface=""），
    Word 端会按系统做字体替换渲染，导致字重/字形混乱（伪粗体）且与
    LibreOffice 预览不一致。显式声明后渲染行为可控。
    仅声明样式级字体（Normal / Heading*），不触碰 run 级格式；
    编辑已有文档时不调用本函数，避免改变原有样式。
    """
    try:
        from docx.enum.style import WD_STYLE_TYPE
        from docx.oxml.ns import qn
        for style in doc.styles:
            try:
                if style.type != WD_STYLE_TYPE.PARAGRAPH:
                    continue
                sname = style.name or ""
                if sname == "Normal":
                    style.font.name = ascii_font  # 设置 w:ascii / w:hAnsi
                    rpr = style.element.get_or_add_rPr()
                    rpr.get_or_add_rFonts().set(qn("w:eastAsia"), ea_font)
                elif sname.startswith("Heading"):
                    rpr = style.element.get_or_add_rPr()
                    rpr.get_or_add_rFonts().set(qn("w:eastAsia"), ea_font)
            except Exception as e:
                logger.debug(f"样式 {getattr(style, 'name', '?')} 字体声明跳过: {e}")
    except Exception as e:
        logger.warning(f"中文字体默认声明失败（不影响文件生成）: {e}")

ALIGN_CHOICES = ["left", "center", "right", "justify"]

def _set_align(para, align: Optional[str]):
    """设置段落对齐；align 为 None 或不合法时保持原样。"""
    if not align:
        return
    align_map = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    if align in align_map:
        para.alignment = align_map[align]

def add_paragraph(input_path: Optional[str], output_path: str, text: str,
                  style: Optional[str] = None, align: Optional[str] = None):
    try:
        if input_path:
            doc = _load_doc(input_path)
            is_new_doc = False
        else:
            doc = Document()
            is_new_doc = True
        if is_new_doc:
            # 新建文档必须显式声明字体，否则 Word 端渲染不可控（伪粗体/字重混乱）
            _apply_cjk_font_defaults(doc)
        para = doc.add_paragraph(text)
        if style:
            try:
                para.style = style
            except Exception:
                logger.warning(f"样式 '{style}' 应用失败，使用默认样式")
        _set_align(para, align)
        doc.save(output_path)
        logger.info(f"已添加段落，保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加段落失败: {e}")
        sys.exit(1)

def read_document(input_path: str):
    try:
        doc = _load_doc(input_path)
        print(f"文档: {input_path}")
        print(f"段落数: {len(doc.paragraphs)}")
        print(f"表格数: {len(doc.tables)}")
        print("--- 段落内容 ---")
        for i, para in enumerate(doc.paragraphs, 1):
            style_name = para.style.name if para.style else "None"
            print(f"  [{i}] ({style_name}) {para.text}")
        if doc.tables:
            print("--- 表格内容 ---")
            for t_idx, table in enumerate(doc.tables, 1):
                print(f"  表格 {t_idx} ({len(table.rows)}x{len(table.columns)}):")
                for r_idx, row in enumerate(table.rows):
                    cells = [cell.text for cell in row.cells]
                    print(f"    行{r_idx}: {cells}")
    except Exception as e:
        logger.error(f"读取失败: {e}")
        sys.exit(1)

def add_table(input_path: str, output_path: str, rows: int, cols: int,
              style: Optional[str] = None, data: Optional[str] = None):
    try:
        doc = _load_doc(input_path)
        # 解析 --data："行1格,行1格;行2格,行2格"（行以;分隔，格以,分隔）
        data_rows = None
        if data:
            data_rows = [row.split(",") for row in data.split(";")]
            d_rows, d_cols = len(data_rows), max(len(r) for r in data_rows)
            for r in data_rows:
                r.extend([""] * (d_cols - len(r)))  # 补齐短行
            if (rows is not None and rows != d_rows) or (cols is not None and cols != d_cols):
                logger.info(f"按 --data 自动调整表格尺寸: {rows}x{cols} -> {d_rows}x{d_cols}")
            rows, cols = d_rows, d_cols
        elif rows is None or cols is None:
            raise ValueError("必须提供 --rows/--cols 或 --data 之一")
        table = doc.add_table(rows=rows, cols=cols)
        if style:
            try:
                table.style = style
            except Exception:
                logger.warning(f"表格样式 '{style}' 应用失败")
        for i in range(cols):
            header = data_rows[0][i] if data_rows else f"列{i+1}"
            table.cell(0, i).text = header
        if data_rows:
            for r_idx, row_data in enumerate(data_rows[1:], start=1):
                for c_idx, val in enumerate(row_data):
                    table.cell(r_idx, c_idx).text = val
        doc.save(output_path)
        logger.info(f"已添加表格 ({rows}x{cols})，保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加表格失败: {e}")
        sys.exit(1)

_LENGTH_UNITS = {"inch": 1.0, "in": 1.0, "cm": 1 / 2.54,
                  "mm": 1 / 25.4, "pt": 1 / 72.0}


def _to_inches(value):
    """将 '2.5cm'、'1in'、'72pt' 或裸数值（单位英寸）转换为英寸。"""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().lower()
    for unit in ("inch", "cm", "mm", "in", "pt"):
        if s.endswith(unit):
            return float(s[:-len(unit)].strip()) * _LENGTH_UNITS[unit]
    return float(s)


def set_margin(input_path: str, output_path: str,
               top: Optional[float] = None, bottom: Optional[float] = None,
               left: Optional[float] = None, right: Optional[float] = None):
    try:
        doc = _load_doc(input_path)
        for section in doc.sections:
            if top is not None:
                section.top_margin = Inches(_to_inches(top))
            if bottom is not None:
                section.bottom_margin = Inches(_to_inches(bottom))
            if left is not None:
                section.left_margin = Inches(_to_inches(left))
            if right is not None:
                section.right_margin = Inches(_to_inches(right))
        doc.save(output_path)
        s = doc.sections[0]
        logger.info("已设置页边距（上%.0f/下%.0f/左%.0f/右%.0f mm），保存至: %s"
                    % (s.top_margin.mm, s.bottom_margin.mm,
                       s.left_margin.mm, s.right_margin.mm, output_path))
    except Exception as e:
        logger.error(f"设置页边距失败: {e}")
        sys.exit(1)

def add_image(input_path: str, output_path: str, image_path: str,
              width: Optional[float] = None, align: Optional[str] = None):
    try:
        doc = _load_doc(input_path)
        if width:
            doc.add_picture(image_path, width=Inches(width))
        else:
            doc.add_picture(image_path)
        # add_picture 追加的正文最后一个段落即图片所在段落
        _set_align(doc.paragraphs[-1], align)
        doc.save(output_path)
        logger.info(f"已插入图片，保存至: {output_path}" + (f"（对齐: {align}）" if align else ""))
    except Exception as e:
        logger.error(f"插入图片失败: {e}")
        sys.exit(1)

def _has_cjk(text: str) -> bool:
    """检测文本中是否包含 CJK 字符。"""
    return any('\u4e00' <= ch <= '\u9fff' for ch in text)


def _use_cjk_font() -> bool:
    """注册第一个可用的中文字体，成功返回 True。"""
    from matplotlib import font_manager
    for name in ("微软雅黑", "等线", "Noto Sans SC", "Noto Sans CJK SC",
                 "WenQuanYi Zen Hei", "WenQuanYi Micro Hei"):
        try:
            font_manager.findfont(name, fallback_to_default=False)
            plt.rcParams["font.family"] = name
            plt.rcParams["axes.unicode_minus"] = False
            return True
        except Exception:
            continue
    return False


def _render_latex_to_image(latex: str, dpi: int = 300) -> Path:
    """使用 matplotlib 将 LaTeX 公式渲染为透明背景 PNG。"""
    if not MATPLOTLIB_OK:
        raise RuntimeError("缺少 matplotlib，请运行: pip install matplotlib")
    latex_clean = latex.strip()
    if latex_clean.startswith("$") and latex_clean.endswith("$"):
        latex_clean = latex_clean[1:-1]
    if latex_clean.startswith(r"\[") and latex_clean.endswith(r"\]"):
        latex_clean = latex_clean[2:-2]

    if _has_cjk(latex_clean):
        # mathtext 不支持 CJK（渲染为方块），含中文时退化为纯文本渲染并显式指定中文字体
        if not _use_cjk_font():
            logger.warning("未找到可用中文字体，公式中的中文可能显示为方块")
        formula_text = latex_clean
    else:
        formula_text = f"${latex_clean}$"

    fig, ax = plt.subplots(figsize=(max(2, len(latex_clean) * 0.15), 0.8))
    ax.text(0.5, 0.5, formula_text, fontsize=24, ha="center", va="center")
    ax.axis("off")
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    fig.patch.set_alpha(0)
    ax.set_facecolor("none")

    tmp = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
    tmp.close()
    plt.savefig(tmp.name, dpi=dpi, bbox_inches="tight", pad_inches=0.05,
                transparent=True, format="png")
    plt.close(fig)
    return Path(tmp.name)

def add_formula(input_path: str, output_path: str,
                latex: Optional[str] = None, omml_file: Optional[str] = None,
                width: Optional[float] = None, align: Optional[str] = None):
    try:
        doc = _load_doc(input_path)
        if omml_file:
            omml_path = Path(omml_file)
            if not omml_path.exists():
                raise FileNotFoundError(f"OMML 文件不存在: {omml_file}")
            omml_xml = omml_path.read_text(encoding="utf-8")
            math_elem = etree.fromstring(omml_xml.encode("utf-8"))
            para = doc.add_paragraph()
            para._p.append(math_elem)
            _set_align(para, align)
            logger.info("已插入 OMML 可编辑公式")
        elif latex:
            img_path = _render_latex_to_image(latex)
            if width:
                doc.add_picture(str(img_path), width=Inches(width))
            else:
                doc.add_picture(str(img_path))
            _set_align(doc.paragraphs[-1], align)
            img_path.unlink(missing_ok=True)
            logger.info(f"已渲染 LaTeX 公式为图片并插入: {latex}")
        else:
            raise ValueError("请提供 --latex 或 --omml-file 参数")
        doc.save(output_path)
        logger.info(f"保存至: {output_path}")
    except Exception as e:
        logger.error(f"插入公式失败: {e}")
        sys.exit(1)

def main():
    parser = argparse.ArgumentParser(description="DOCX 文档编辑工具 v1.0")
    parser.add_argument("--no-backup", action="store_true", help="不创建备份文件")
    subparsers = parser.add_subparsers(dest="command", required=True)

    # 替换操作统一通过 docx_pro.py replace 执行（docx_replace.py 字节级保真、跨 run 重分布、生成 .bak）；
    # 本脚本不提供 replace 子命令，避免多入口与段落重建策略在格式敏感文档上造成格式丢失。
    add_p = subparsers.add_parser("add-paragraph", help="添加段落")
    add_p.add_argument("-i", "--input", default=None, help="输入文件（留空则新建）")
    add_p.add_argument("-o", "--output", required=True)
    add_p.add_argument("--text", required=True)
    add_p.add_argument("--style", default=None, help="段落样式，如 'Heading 1'、'Normal'")
    add_p.add_argument("--align", choices=["left", "center", "right", "justify"], default=None)

    read_p = subparsers.add_parser("read", help="读取文档内容")
    read_p.add_argument("-i", "--input", required=True)

    tbl_p = subparsers.add_parser("add-table", help="添加表格")
    tbl_p.add_argument("-i", "--input", required=True)
    tbl_p.add_argument("-o", "--output", required=True)
    tbl_p.add_argument("--rows", type=int, default=None)
    tbl_p.add_argument("--cols", type=int, default=None)
    tbl_p.add_argument("--style", default=None, help="表格样式，如 'Light Grid Accent 1'")
    tbl_p.add_argument("--data", default=None,
                       help="表格内容：行以;分隔、格以,分隔，如 '产品,Q1;产品A,120'；提供时自动按内容定尺寸")

    mrg_p = subparsers.add_parser("set-margin", help="设置页面边距")
    mrg_p.add_argument("-i", "--input", required=True)
    mrg_p.add_argument("-o", "--output", required=True)
    mrg_p.add_argument("--top", type=str, default=None, help="上边距；裸数=英寸，可带后缀 cm/mm/pt/in（如 2.5cm）")
    mrg_p.add_argument("--bottom", type=str, default=None, help="下边距；同上")
    mrg_p.add_argument("--left", type=str, default=None, help="左边距；同上")
    mrg_p.add_argument("--right", type=str, default=None, help="右边距；同上")

    img_p = subparsers.add_parser("add-image", help="插入图片")
    img_p.add_argument("-i", "--input", required=True)
    img_p.add_argument("-o", "--output", required=True)
    img_p.add_argument("--image", required=True, help="图片文件路径")
    img_p.add_argument("--width", type=float, default=None, help="图片宽度（英寸）")
    img_p.add_argument("--align", choices=ALIGN_CHOICES, default=None,
                       help="图片对齐（设置图片所在段落对齐，默认 left/继承样式）")

    formula_p = subparsers.add_parser("add-formula", help="插入公式（LaTeX 渲染为图片 或 OMML 可编辑公式）")
    formula_p.add_argument("-i", "--input", required=True)
    formula_p.add_argument("-o", "--output", required=True)
    formula_p.add_argument("--latex", default=None, help="LaTeX 公式字符串，如 'E=mc^2'")
    formula_p.add_argument("--omml-file", default=None, help="OMML XML 文件路径（插入可编辑公式）")
    formula_p.add_argument("--width", type=float, default=None, help="图片宽度（英寸，仅 --latex 有效）")
    formula_p.add_argument("--align", choices=ALIGN_CHOICES, default=None,
                           help="公式对齐（--latex 与 --omml-file 均有效，默认继承样式）")

    args = parser.parse_args()

    # 只读路径不落盘：read 不产生 .bak（备份仅服务于真实写操作）
    read_only = args.command == "read"
    if not read_only and not args.no_backup and args.input and Path(args.input).exists():
        _backup(Path(args.input))

    if args.command == "add-paragraph":
        add_paragraph(args.input, args.output, args.text, args.style, args.align)
    elif args.command == "read":
        read_document(args.input)
    elif args.command == "add-table":
        add_table(args.input, args.output, args.rows, args.cols, args.style, args.data)
    elif args.command == "set-margin":
        set_margin(args.input, args.output, args.top, args.bottom, args.left, args.right)
    elif args.command == "add-image":
        add_image(args.input, args.output, args.image, args.width, args.align)
    elif args.command == "add-formula":
        add_formula(args.input, args.output, args.latex, args.omml_file, args.width, args.align)

if __name__ == "__main__":
    main()
