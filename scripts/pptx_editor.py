#!/usr/bin/env python3
"""PPTX 通用编辑脚本 v1.0 - 幻灯片、文本框、图片、表格、备注编辑与批量替换"""
import argparse
import io
import sys
import shutil
import logging
from pathlib import Path
from typing import Optional

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
except ImportError as e:
    print(f"依赖缺失: {e}. 请运行: pip install python-pptx")
    sys.exit(1)

# 接入共享内核 officekit（统一备份实现）
import os as _os
sys.path.insert(0, _os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))))
from officekit import backup as _ok_backup  # noqa: E402

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger("pptx_editor")

def _backup(path: Path):
    _ok_backup.backup_file(path, logger=logger)

def _load_prs(path: str):
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在: {path}")
    if p.suffix.lower() != ".pptx":
        logger.warning(f"文件后缀为 {p.suffix}，可能不被 python-pptx 支持")
    return Presentation(path)

def _pick_layout(prs, layout_idx: int, context: str = ""):
    """布局索引回退：越界时降级到最近可用布局并记录告警，避免编辑命令失败。

    pptxgenjs / deck-kit 产物通常只有 1 个布局（索引 0），而 python-pptx
    默认模板有 11 个；按默认模板硬编码的索引（1 为标题和内容、6 为空白）在
    pptxgenjs 产物上必然越界。
    """
    n = len(prs.slide_layouts)
    if layout_idx < n:
        return prs.slide_layouts[layout_idx]
    if n == 0:
        print("错误: 演示文稿没有任何可用布局")
        sys.exit(1)
    fallback = min(layout_idx, n - 1)
    logger.warning("布局索引 %d 超出范围 (0-%d)%s，已回退到布局 %d"
                   % (layout_idx, n - 1, context, fallback))
    return prs.slide_layouts[fallback]

def replace_text(input_path: str, output_path: str, old_text: str, new_text: str,
                 dry_run: bool = False, scope: str = "all",
                 case_sensitive: bool = True, pairs=None):
    """跨 run 字节级保真替换（基于 officekit.ooxml_text 的 pptx 配置）。

    将相邻 <a:t> 拼接后定位（pptx 同样会将一段文字拆分为多个 run），替换文本
    写入首个命中节点，其余被覆盖节点清空；run 结构与格式属性保持不变。包内
    仅修改命中部件，其余条目按原始字节复制（python-pptx 的 text_frame 整体替换
    会统一格式，本引擎不会）。
    pairs: [(old, new), ...] 多对映射（--map），按顺序链式执行。
    """
    import zipfile
    from officekit import ooxml_text as _ot

    if pairs is None:
        pairs = [(old_text, new_text)]

    part_prefixes = ("ppt/slides/", "ppt/notesSlides/") \
        if scope == "all" else ("ppt/slides/",)

    try:
        with zipfile.ZipFile(input_path) as z:
            names = z.namelist()
            contents = {n: z.read(n) for n in names}
            infos = z.infolist()
        targets = [n for n in names
                   if n.endswith(".xml") and n.startswith(part_prefixes)]

        pair_stats = []
        modified = {}
        for old, new in pairs:
            per_part = {}
            for part in targets:
                xml = contents[part].decode("utf-8")
                new_xml, st = _ot.replace_in_xml(
                    xml, old, new, profile="pptx", case_sensitive=case_sensitive)
                if st["found"]:
                    per_part[part] = st["found"]
                    if not dry_run:
                        modified[part] = new_xml
                        contents[part] = new_xml.encode("utf-8")
            pair_stats.append((old, new, per_part))

        if dry_run:
            total = sum(sum(d.values()) for _, _, d in pair_stats)
            print(f"[Dry Run] 将影响 {total} 处文本:")
            for old, new, per_part in pair_stats:
                for part, cnt in per_part.items():
                    print(f"  {part}: 「{old}」->「{new}」 ×{cnt}")
            for old, new, per_part in pair_stats:
                if not per_part:
                    print(f"  未命中: 「{old}」")
            return
        if not modified:
            print("未找到任何命中，未写出文件")
            return
        # 字节级保真重打包：仅命中部件为新字节，其余原始条目原样复制
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in infos:
                data = contents[info.filename]
                comp = zipfile.ZIP_STORED \
                    if info.filename.endswith("vbaProject.bin") \
                    else (info.compress_type if info.compress_type
                          != zipfile.ZIP_STORED else zipfile.ZIP_DEFLATED)
                zout.writestr(info, data, compress_type=comp)
        with open(output_path, "wb") as f:
            f.write(buf.getvalue())
        total = sum(sum(d.values()) for _, _, d in pair_stats)
        print(f"已替换 {total} 处文字，保存至: {output_path}")
        print(f"  变化部件: {', '.join(sorted(modified))}；"
              f"其余 zip 条目字节级一致: True")
    except Exception as e:
        logger.error(f"替换失败: {e}")
        sys.exit(1)

def add_slide(input_path: Optional[str], output_path: str, layout_idx: int = 1,
              title: Optional[str] = None, subtitle: Optional[str] = None,
              content: Optional[str] = None):
    """添加幻灯片。input_path 为 None 时新建演示文稿。"""
    try:
        if input_path:
            prs = _load_prs(input_path)
        else:
            prs = Presentation()
        if layout_idx >= len(prs.slide_layouts):
            layout = _pick_layout(prs, layout_idx, "（add-slide）")
        else:
            layout = prs.slide_layouts[layout_idx]
        used_idx = list(prs.slide_layouts).index(layout)
        slide = prs.slides.add_slide(layout)
        if slide.shapes.title and title:
            slide.shapes.title.text = title
        elif title:
            left = top = Inches(0.5)
            width = Inches(9)
            height = Inches(1)
            txBox = slide.shapes.add_textbox(left, top, width, height)
            txBox.text_frame.text = title
        # 副标题：写入 layout 0 的副标题占位符
        if subtitle:
            sub_ph = None
            try:
                sub_ph = slide.placeholders[1]
            except (KeyError, IndexError):
                pass
            if sub_ph is not None and sub_ph.has_text_frame:
                sub_ph.text_frame.text = subtitle
            else:
                logger.warning("该布局无副标题占位符，已忽略 --subtitle")
        # 正文要点：写入正文占位符，条目以;分隔
        if content:
            items = [s.strip() for s in content.split(";") if s.strip()]
            body_ph = None
            for ph in slide.placeholders:
                if ph.placeholder_format.idx != 0 and ph.has_text_frame:
                    body_ph = ph
                    break
            if body_ph is not None:
                body_ph.text_frame.text = items[0]
                for item in items[1:]:
                    body_ph.text_frame.add_paragraph().text = item
            else:
                logger.warning("该布局无正文占位符，已忽略 --content")
        prs.save(output_path)
        logger.info(f"已添加幻灯片（布局 {used_idx}），保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加幻灯片失败: {e}")
        sys.exit(1)

def read_presentation(input_path: str):
    try:
        prs = _load_prs(input_path)
        print(f"演示文稿: {input_path}")
        print(f"幻灯片总数: {len(prs.slides)}")
        print(f"可用布局数: {len(prs.slide_layouts)}")
        for i, slide in enumerate(prs.slides, 1):
            texts = []
            for shape in slide.shapes:
                if shape.has_text_frame and shape.text_frame.text.strip():
                    texts.append(shape.text_frame.text.strip())
                if shape.has_table:
                    table_texts = []
                    for row in shape.table.rows:
                        row_text = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                        if row_text:
                            table_texts.append(" | ".join(row_text))
                    if table_texts:
                        texts.append("[表格] " + "; ".join(table_texts[:2]))
            if texts:
                for t in texts:
                    print(f"  幻灯片 {i}: {t}")
            else:
                print(f"  幻灯片 {i}: (无文本)")
    except Exception as e:
        logger.error(f"读取失败: {e}")
        sys.exit(1)

def add_image(input_path: str, output_path: str, image_path: str,
                left: float, top: float, width: Optional[float] = None,
                height: Optional[float] = None, slide: Optional[int] = None):
    """插入图片。

    slide 为 1-based 幻灯片编号：指定则插入到该已有页（页数不变）；
    不指定则新建一页再插图（页数 +1）。
    """
    try:
        prs = _load_prs(input_path)
        if slide is None:
            layout = _pick_layout(prs, 6, "（新建页插图）")
            target = prs.slides.add_slide(layout)
            where = "已新建一页并插入"
        else:
            if slide < 1 or slide > len(prs.slides):
                print(f"错误: 幻灯片索引 {slide} 超出范围 (1-{len(prs.slides)})")
                sys.exit(1)
            target = prs.slides[slide - 1]
            where = f"已插入幻灯片 {slide}"
        kwargs = {"left": Inches(left), "top": Inches(top)}
        if width:
            kwargs["width"] = Inches(width)
        if height:
            kwargs["height"] = Inches(height)
        target.shapes.add_picture(image_path, **kwargs)
        prs.save(output_path)
        logger.info(f"{where}图片（共 {len(prs.slides)} 页），保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加图片失败: {e}")
        sys.exit(1)

def _parse_table_data(spec):
    """--data 文本 -> 二维列表。行以 ; 分隔，行内单元格以 , 分隔。"""
    if not spec:
        return []
    rows = []
    for raw in spec.split(";"):
        if not raw.strip():
            continue
        rows.append([c.strip() for c in raw.split(",")])
    return rows


def add_table(input_path: str, output_path: str, layout_idx: int,
              rows: Optional[int], cols: Optional[int], left: float, top: float,
              width: float, height: float, slide_idx: Optional[int] = None,
              data: Optional[str] = None):
    """添加表格。--slide 指定已有页面时在原位置插入，否则新建一页；--data 指定表格内容。"""
    try:
        prs = _load_prs(input_path)
        cells = _parse_table_data(data)
        if slide_idx is not None:
            if slide_idx < 1 or slide_idx > len(prs.slides):
                print(f"错误: 幻灯片索引 {slide_idx} 超出范围 (1-{len(prs.slides)})")
                sys.exit(1)
            slide = prs.slides[slide_idx - 1]
        else:
            layout = _pick_layout(prs, layout_idx, "（add-table）")
            slide = prs.slides.add_slide(layout)
        if cells:
            nrows = len(cells)
            ncols = max(len(r) for r in cells)
            if rows is not None and cols is not None and (rows, cols) != (nrows, ncols):
                logger.warning(f"--rows/--cols ({rows}x{cols}) 与 --data ({nrows}x{ncols}) 不一致，以 --data 为准")
            rows, cols = nrows, ncols
        table = slide.shapes.add_table(rows, cols, Inches(left), Inches(top),
                                       Inches(width), Inches(height)).table
        if cells:
            for i, row in enumerate(cells):
                for j in range(cols):
                    table.cell(i, j).text = row[j] if j < len(row) else ""
        else:
            for i in range(cols):
                table.cell(0, i).text = f"列{i+1}"
        where = f"幻灯片 {slide_idx}" if slide_idx is not None else "新页"
        prs.save(output_path)
        logger.info(f"已添加表格 ({rows}x{cols}) 至{where}，保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加表格失败: {e}")
        sys.exit(1)

def add_textbox(input_path: str, output_path: str, slide_idx: int, text: str,
                left: float, top: float, width: float, height: float,
                size: Optional[int] = None, bold: bool = False,
                align: Optional[str] = None):
    """向已有幻灯片添加参数化文本框。"""
    try:
        prs = _load_prs(input_path)
        if slide_idx < 1 or slide_idx > len(prs.slides):
            print(f"错误: 幻灯片索引 {slide_idx} 超出范围 (1-{len(prs.slides)})")
            sys.exit(1)
        slide = prs.slides[slide_idx - 1]
        txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        tf = txBox.text_frame
        tf.word_wrap = True
        tf.text = text
        para = tf.paragraphs[0]
        if size:
            para.font.size = Pt(size)
        if bold:
            para.font.bold = True
        if align:
            para.alignment = PP_ALIGN[align.upper()]
        prs.save(output_path)
        logger.info(f"已向幻灯片 {slide_idx} 添加文本框，保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加文本框失败: {e}")
        sys.exit(1)

def add_note(input_path: str, output_path: str, slide_idx: int, text: str):
    try:
        prs = _load_prs(input_path)
        if slide_idx < 1 or slide_idx > len(prs.slides):
            print(f"错误: 幻灯片索引 {slide_idx} 超出范围 (1-{len(prs.slides)})")
            sys.exit(1)
        slide = prs.slides[slide_idx - 1]
        notes_slide = slide.notes_slide
        notes_text_frame = notes_slide.notes_text_frame
        notes_text_frame.text = text
        prs.save(output_path)
        logger.info(f"已为幻灯片 {slide_idx} 添加备注，保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加备注失败: {e}")
        sys.exit(1)

def delete_slide(input_path: str, output_path: str, index: int):
    """
    安全删除幻灯片。
    修复：增加关系完整性校验，避免残留关系导致文件损坏。
    """
    try:
        prs = _load_prs(input_path)
        if index < 1 or index > len(prs.slides):
            print(f"错误: 幻灯片索引 {index} 超出范围 (1-{len(prs.slides)})")
            sys.exit(1)

        slide_id_elem = prs.slides._sldIdLst[index - 1]
        rId = slide_id_elem.rId

        slide_part = prs.slides[index - 1].part

        try:
            rels = list(slide_part.rels.values())
            for rel in rels:
                if rel.reltype not in (
                    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout',
                ):
                    slide_part.drop_rel(rel.rId)
        except Exception as rel_err:
            logger.warning(f"清理幻灯片关系时发生警告（通常可忽略）: {rel_err}")

        prs.part.drop_rel(rId)

        prs.slides._sldIdLst.remove(slide_id_elem)

        remaining_rids = {sldId.rId for sldId in prs.slides._sldIdLst}
        for rel in list(prs.part.rels.values()):
            # 精确匹配 slide 类型：'slide' in reltype 会误命中 slideMaster，
            # 导致母版关系被删、presentation.xml 残留悬空 r:id 引用（文件损坏）
            if rel.rId not in remaining_rids and rel.reltype.endswith('/slide'):
                logger.warning(f"发现残留幻灯片关系: {rel.rId}，正在清理")
                prs.part.drop_rel(rel.rId)

        prs.save(output_path)
        logger.info(f"已安全删除幻灯片 {index}，保存至: {output_path}")
    except Exception as e:
        logger.error(f"删除幻灯片失败: {e}")
        sys.exit(1)

def main():
    parser = argparse.ArgumentParser(description="PPTX 演示文稿编辑工具 v1.0")
    parser.add_argument("--no-backup", action="store_true", help="不创建备份文件")
    subparsers = parser.add_subparsers(dest="command", required=True)

    rep_p = subparsers.add_parser("replace", help="批量替换文字")
    rep_p.add_argument("-i", "--input", required=True)
    rep_p.add_argument("-o", "--output", required=True)
    rep_p.add_argument("--old", default=None, help="待替换文本（与 --new 配对；与 --map 二选一）")
    rep_p.add_argument("--new", default=None, help="替换后文本（与 --old 配对；与 --map 二选一）")
    rep_p.add_argument("--dry-run", action="store_true", help="预览替换结果")
    rep_p.add_argument("--scope", choices=["all", "body"], default="all",
                       help="all=幻灯片+备注(默认)，body=仅幻灯片")
    rep_p.add_argument("--ignore-case", action="store_true", help="忽略大小写")
    rep_p.add_argument("--map", dest="map_file", default=None,
                       help="批量映射 JSON（[[\"旧\",\"新\"],...] 或 {\"旧\":\"新\"}）")

    add_p = subparsers.add_parser("add-slide", help="添加幻灯片（支持新建）")
    add_p.add_argument("-i", "--input", default=None, help="输入文件（留空则新建）")
    add_p.add_argument("-o", "--output", required=True)
    add_p.add_argument("--layout", type=int, default=1, help="布局索引（0=标题页, 1=标题和内容, 6=空白）")
    add_p.add_argument("--title", default=None, help="幻灯片标题")
    add_p.add_argument("--subtitle", default=None, help="副标题（layout 0 有效）")
    add_p.add_argument("--content", default=None, help="正文要点，条目以;分隔（layout 1 有效）")

    read_p = subparsers.add_parser("read", help="读取演示文稿内容")
    read_p.add_argument("-i", "--input", required=True)

    img_p = subparsers.add_parser("add-image", help="添加图片")
    img_p.add_argument("-i", "--input", required=True)
    img_p.add_argument("-o", "--output", required=True)
    img_p.add_argument("--image", required=True, help="图片文件路径")
    img_p.add_argument("--left", type=float, required=True, help="左边距（英寸）")
    img_p.add_argument("--top", type=float, required=True, help="上边距（英寸）")
    img_p.add_argument("--width", type=float, default=None, help="宽度（英寸）")
    img_p.add_argument("--height", type=float, default=None, help="高度（英寸）")
    img_p.add_argument("--slide", type=int, default=None,
                       help="幻灯片编号（从1开始）；指定则插入该已有页，不改变页数；不传则新建一页")

    tbl_p = subparsers.add_parser("add-table", help="添加表格")
    tbl_p.add_argument("-i", "--input", required=True)
    tbl_p.add_argument("-o", "--output", required=True)
    tbl_p.add_argument("--layout", type=int, default=6)
    tbl_p.add_argument("--rows", type=int, default=None, help="行数（与 --cols 配对；给 --data 则由数据定）")
    tbl_p.add_argument("--cols", type=int, default=None, help="列数（与 --rows 配对；给 --data 则由数据定）")
    tbl_p.add_argument("--left", type=float, required=True)
    tbl_p.add_argument("--top", type=float, required=True)
    tbl_p.add_argument("--width", type=float, required=True)
    tbl_p.add_argument("--height", type=float, required=True)
    tbl_p.add_argument("--slide", type=int, default=None,
                       help="幻灯片编号（从1开始）；指定则插入该已有页，不传则新建一页")
    tbl_p.add_argument("--data", default=None,
                       help="表格内容：行以;分隔、格以,分隔，如 '产品,Q1;产品A,120'")

    note_p = subparsers.add_parser("add-note", help="添加演讲备注")
    note_p.add_argument("-i", "--input", required=True)
    note_p.add_argument("-o", "--output", required=True)
    note_p.add_argument("--slide", type=int, required=True, help="幻灯片编号（从1开始）")
    note_p.add_argument("--text", required=True, help="备注内容")

    tbx_p = subparsers.add_parser("add-textbox", help="向已有幻灯片添加文本框")
    tbx_p.add_argument("-i", "--input", required=True)
    tbx_p.add_argument("-o", "--output", required=True)
    tbx_p.add_argument("--slide", type=int, required=True, help="幻灯片编号（从1开始）")
    tbx_p.add_argument("--text", required=True, help="文本内容")
    tbx_p.add_argument("--left", type=float, required=True, help="左边距（英寸）")
    tbx_p.add_argument("--top", type=float, required=True, help="上边距（英寸）")
    tbx_p.add_argument("--width", type=float, required=True, help="宽度（英寸）")
    tbx_p.add_argument("--height", type=float, required=True, help="高度（英寸）")
    tbx_p.add_argument("--size", type=int, default=None, help="字号（磅）")
    tbx_p.add_argument("--bold", action="store_true")
    tbx_p.add_argument("--align", choices=["left", "center", "right"], default=None)

    del_p = subparsers.add_parser("delete-slide", help="安全删除幻灯片")
    del_p.add_argument("-i", "--input", required=True)
    del_p.add_argument("-o", "--output", required=True)
    del_p.add_argument("--index", type=int, required=True, help="幻灯片编号（从1开始）")

    args = parser.parse_args()

    # 只读路径不落盘：read 与 dry-run 不产生 .bak（备份仅服务于真实写操作）
    read_only = args.command == "read" or (args.command == "replace" and args.dry_run)
    if not read_only and not args.no_backup and args.input and Path(args.input).exists():
        _backup(Path(args.input))

    if args.command == "replace":
        pairs = None
        if getattr(args, "map_file", None):
            import json as _json
            with open(args.map_file, encoding="utf-8-sig") as f:
                m = _json.load(f)
            pairs = [(k, v) for k, v in m.items()] if isinstance(m, dict) \
                else [(p[0], p[1]) for p in m]
        if pairs is None and (args.old is None or args.new is None):
            parser.error("需要 --old/--new 或 --map")
        replace_text(args.input, args.output, args.old, args.new, args.dry_run,
                     scope=args.scope, case_sensitive=not args.ignore_case,
                     pairs=pairs)
    elif args.command == "add-slide":
        add_slide(args.input, args.output, args.layout, args.title, args.subtitle, args.content)
    elif args.command == "add-textbox":
        add_textbox(args.input, args.output, args.slide, args.text,
                    args.left, args.top, args.width, args.height,
                    args.size, args.bold, args.align)
    elif args.command == "read":
        read_presentation(args.input)
    elif args.command == "add-image":
        add_image(args.input, args.output, args.image, args.left, args.top,
                  args.width, args.height, args.slide)
    elif args.command == "add-table":
        if (args.rows is None or args.cols is None) and not args.data:
            parser.error("需要 --rows/--cols 或 --data")
        add_table(args.input, args.output, args.layout, args.rows, args.cols,
                  args.left, args.top, args.width, args.height,
                  args.slide, args.data)
    elif args.command == "add-note":
        add_note(args.input, args.output, args.slide, args.text)
    elif args.command == "delete-slide":
        delete_slide(args.input, args.output, args.index)

if __name__ == "__main__":
    main()
