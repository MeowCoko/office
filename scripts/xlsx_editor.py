#!/usr/bin/env python3
"""XLSX 通用编辑脚本 v1.0 - 单元格、样式、图表编辑与 LibreOffice 公式重算（recalc）。"""
import argparse
import json
import sys
import math
import shutil
import subprocess
import tempfile
import uuid
import logging
from pathlib import Path
from typing import Optional, List

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.chart import (
        BarChart, LineChart, PieChart, ScatterChart,
        AreaChart, RadarChart, BubbleChart, StockChart, DoughnutChart
    )
    from openpyxl.chart.reference import Reference
    from openpyxl.utils import get_column_letter
except ImportError as e:
    print(f"依赖缺失: {e}. 请运行: pip install openpyxl")
    sys.exit(1)

# 接入共享内核 officekit（统一实现备份、LibreOffice recalc 与安全回写）
import os as _os
sys.path.insert(0, _os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))))
from officekit import backup as _ok_backup  # noqa: E402
from officekit import lo as _ok_lo  # noqa: E402
from officekit import preserve as _ok_preserve  # noqa: E402

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger("xlsx_editor")

def _backup(path: Path):
    _ok_backup.backup_file(path, logger=logger)

def _load_wb(path: str, data_only: bool = False):
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在: {path}")
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        logger.warning(f"文件后缀为 {p.suffix}，可能不被 openpyxl 支持")
    # 屏蔽「Sparkline extension not supported」告警：preserve 层会按字节保留迷你图，
    # 该告警仅说明 openpyxl 自身不建模，输出反而造成误解。
    import warnings as _w
    with _w.catch_warnings():
        _w.filterwarnings("ignore", message="Sparkline Group extension.*")
        # 包含宏的文件统一使用 keep_vba=True（由 openpyxl 原生保留 vbaProject.bin），无宏时不影响结果
        return load_workbook(path, data_only=data_only,
                             keep_vba=p.suffix.lower() == ".xlsm" or _ok_preserve.has_vba(path))

def _preserving_write(wb, input_path, output_path):
    """统一安全回写入口：富文件使用 preserve（未建模部件按字节回注并自验），普通文件走快速路径。"""
    rep = _ok_preserve.preserving_save(wb, input_path, output_path)
    if rep.get("preserved"):
        logger.info("安全回写：保留未建模部件 %d 个（%s）",
                    len(rep["preserved"]), ", ".join(rep["preserved"][:6])
                    + ("…" if len(rep["preserved"]) > 6 else ""))
    if rep.get("warnings"):
        for w in rep["warnings"]:
            logger.warning("preserve 警告: %s", w)
    return rep

# ---------------------------------------------------------------- 绘图层兼容说明
# 安全回写层（officekit.preserve）已支持绘图层锚点合并：
# add-chart 与 add-image 在含绘图层的文件上同样可安全执行，
# 新对象锚点会合并到原 drawing，部件命名冲突会自动重命名。
def detect_rich_features(path: Path) -> dict:
    """探测富特性（信息性，供 read 与诊断使用）：检查 zip 部件名并扫描原始 XML。

    与 xlsx_reader._zip_features 的口径保持一致：迷你图仅存在于工作表扩展 XML
    （x14:sparklineGroup / x14:sparkline），切片器也可能仅以 slicerCache 引用出现，
    因此必须扫描每个工作表部件，不能在首次命中后提前退出，也不能只检查部件名。
    """
    import zipfile
    feats = {"vba": False, "pivot_tables": False, "pivot_cache": False,
             "charts": False, "slicers": False, "sparklines": False}
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        feats["vba"] = "xl/vbaProject.bin" in names
        feats["pivot_tables"] = any("pivotTable" in n for n in names)
        feats["pivot_cache"] = any("pivotCache" in n for n in names)
        feats["charts"] = any(n.startswith("xl/charts/") for n in names)
        feats["slicers"] = any(n.startswith("xl/slicers/") for n in names) \
            or any("slicer" in n.lower() for n in names)
        for n in names:
            if n.startswith("xl/worksheets/") and n.endswith(".xml"):
                try:
                    xml = z.read(n).decode("utf-8", "ignore")
                except Exception:
                    continue
                if "sparklineGroup" in xml or "x14:sparkline" in xml:
                    feats["sparklines"] = True
                if "slicerCache" in xml:
                    feats["slicers"] = True
    return feats

def _parse_value(value: str):
    """类型转换：整数或浮点字符串（含负数）转换为 int/float，公式与文本原样返回。"""
    v = value.strip()
    if v.startswith("=") or "_" in v:
        return value
    try:
        return int(v)
    except ValueError:
        pass
    try:
        f = float(v)
    except ValueError:
        return value
    return f if math.isfinite(f) else value

def read_workbook(input_path: str, sheet_name: Optional[str] = None):
    try:
        # 两份视图：公式（data_only=False）+ 缓存值（data_only=True）。
        # 有缓存值则输出值，无缓存值则输出公式文本（避免公式单元格显示为空）。
        wb_f = _load_wb(input_path, data_only=False)
        wb_v = _load_wb(input_path, data_only=True)
        target = sheet_name if sheet_name else wb_f.active.title
        if target not in wb_f.sheetnames:
            print(f"错误: 工作表 '{target}' 不存在。可用表: {wb_f.sheetnames}")
            return
        ws_f, ws_v = wb_f[target], wb_v[target]
        print(f"--- 工作表: {target} ---")
        no_cache = 0
        for row_f, row_v in zip(ws_f.iter_rows(), ws_v.iter_rows()):
            cells = []
            for cf, cv in zip(row_f, row_v):
                fv = cf.value
                if isinstance(fv, str) and fv.startswith("="):
                    if cv.value is None:      # 公式无缓存值：显示公式本身
                        cells.append(fv)
                        no_cache += 1
                    else:
                        cells.append(cv.value)
                else:
                    cells.append(cv.value)
            print(tuple(cells))
        if no_cache:
            print(f"注意: {no_cache} 个公式无缓存值，已按公式文本显示"
                  f"（office.py xlsx recalc 可回填）")
    except Exception as e:
        logger.error(f"读取失败: {e}")
        sys.exit(1)

def write_cell(input_path: Optional[str], output_path: str,
               sheet_name: Optional[str], cell: str, value: str):
    try:
        if input_path:
            wb = _load_wb(input_path)
        else:
            wb = Workbook()
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
        ws[cell] = _parse_value(value)
        _preserving_write(wb, input_path, output_path)
        logger.info(f"已写入 {cell}={value}，保存至: {output_path}")
    except Exception as e:
        logger.error(f"写入失败: {e}")
        sys.exit(1)

def batch_replace(input_path: str, output_path: str,
                  old_value: str, new_value: str,
                  sheet_name: Optional[str] = None,
                  dry_run: bool = False):
    try:
        wb = _load_wb(input_path)
        sheets = [wb[sheet_name]] if sheet_name and sheet_name in wb.sheetnames else wb.worksheets
        total = 0
        changes: List[str] = []
        for ws in sheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None and old_value in str(cell.value):
                        old = cell.value
                        cell.value = str(cell.value).replace(old_value, new_value)
                        total += 1
                        changes.append(f"  [{ws.title}] {cell.coordinate}: {old} -> {cell.value}")
        if dry_run:
            print(f"[Dry Run] 将影响 {total} 个单元格:")
            for c in changes:
                print(c)
            return
        _preserving_write(wb, input_path, output_path)
        logger.info(f"已替换 {total} 处数据，保存至: {output_path}")
    except Exception as e:
        logger.error(f"批量替换失败: {e}")
        sys.exit(1)

def add_sheet(input_path: str, output_path: str, name: str, index: Optional[int] = None):
    try:
        wb = _load_wb(input_path)
        if name in wb.sheetnames:
            logger.warning(f"工作表 '{name}' 已存在，将跳过")
        else:
            wb.create_sheet(title=name, index=index)
            logger.info(f"已创建工作表: {name}")
        _preserving_write(wb, input_path, output_path)
        logger.info(f"保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加工作表失败: {e}")
        sys.exit(1)

def delete_sheet(input_path: str, output_path: str, name: str):
    try:
        wb = _load_wb(input_path)
        if name not in wb.sheetnames:
            print(f"错误: 工作表 '{name}' 不存在。可用表: {wb.sheetnames}")
            sys.exit(1)
        del wb[name]
        logger.info(f"已删除工作表: {name}")
        _preserving_write(wb, input_path, output_path)
        logger.info(f"保存至: {output_path}")
    except Exception as e:
        logger.error(f"删除工作表失败: {e}")
        sys.exit(1)

def add_chart(input_path: str, output_path: str, sheet_name: str,
              chart_type: str, data_range: str, title: str, target_cell: str,
              categories: Optional[str] = None):
    """
    添加图表。支持 bar/line/pie/scatter/area/radar/bubble/stock/doughnut
    九种类型，以及 categories 分类轴标签。
    """
    try:
        wb = _load_wb(input_path)
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                print(f"错误: 工作表 '{sheet_name}' 不存在。可用表: {wb.sheetnames}")
                sys.exit(1)
            ws = wb[sheet_name]
        else:
            ws = wb.active
        parts = data_range.split(":")
        if len(parts) != 2:
            raise ValueError("数据范围格式错误，应为如 B1:D4")
        start, end = parts
        min_col = ws[start].column
        min_row = ws[start].row
        max_col = ws[end].column
        max_row = ws[end].row

        chart_map = {
            "bar": BarChart(),
            "line": LineChart(),
            "pie": PieChart(),
            "scatter": ScatterChart(),
            "area": AreaChart(),
            "radar": RadarChart(),
            "bubble": BubbleChart(),
            "stock": StockChart(),
            "doughnut": DoughnutChart(),
        }
        chart = chart_map.get(chart_type.lower())
        if chart is None:
            raise ValueError(f"不支持的图表类型: {chart_type}。可用: {', '.join(chart_map.keys())}")

        data = Reference(ws, min_col=min_col, min_row=min_row, max_row=max_row, max_col=max_col)
        chart.add_data(data, titles_from_data=True)
        if categories:
            cparts = categories.split(":")
            if len(cparts) != 2:
                raise ValueError("分类范围格式错误，应为如 A2:A4")
            cstart, cend = cparts
            cat = Reference(ws, min_col=ws[cstart].column, min_row=ws[cstart].row,
                            max_col=ws[cend].column, max_row=ws[cend].row)
            chart.set_categories(cat)
        chart.title = title
        ws.add_chart(chart, target_cell)
        _preserving_write(wb, input_path, output_path)
        logger.info(f"已添加 {chart_type} 图表，保存至: {output_path}")
    except Exception as e:
        logger.error(f"添加图表失败: {e}")
        sys.exit(1)

def set_style(input_path: str, output_path: str, range_str: str,
              bold: bool = False, italic: bool = False, underline: bool = False,
              color: Optional[str] = None, bg_color: Optional[str] = None,
              size: Optional[int] = None, font_name: Optional[str] = None,
              align_h: Optional[str] = None, align_v: Optional[str] = None,
              number_format: Optional[str] = None):
    try:
        wb = _load_wb(input_path)
        ws = wb.active
        parts = range_str.split(":")
        if len(parts) == 1:
            cells = [ws[range_str]]
        else:
            cells = ws[range_str]
        font_kwargs = {}
        if bold:
            font_kwargs["bold"] = True
        if italic:
            font_kwargs["italic"] = True
        if underline:
            font_kwargs["underline"] = "single"
        if color:
            font_kwargs["color"] = color
        if size:
            font_kwargs["size"] = size
        if font_name:
            font_kwargs["name"] = font_name
        font = Font(**font_kwargs) if font_kwargs else None
        fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid") if bg_color else None
        alignment = None
        if align_h or align_v:
            alignment = Alignment(horizontal=align_h or "general", vertical=align_v or "bottom")

        for row in cells:
            for cell in (row if isinstance(row, tuple) else [row]):
                if font:
                    cell.font = font
                if fill:
                    cell.fill = fill
                if alignment:
                    cell.alignment = alignment
                if number_format:
                    cell.number_format = number_format
        _preserving_write(wb, input_path, output_path)
        logger.info(f"已设置样式，保存至: {output_path}")
    except Exception as e:
        logger.error(f"设置样式失败: {e}")
        sys.exit(1)

def freeze_pane(input_path: str, output_path: str, cell: str):
    try:
        wb = _load_wb(input_path)
        ws = wb.active
        ws.freeze_panes = cell
        _preserving_write(wb, input_path, output_path)
        logger.info(f"已冻结窗格至 {cell}，保存至: {output_path}")
    except Exception as e:
        logger.error(f"冻结窗格失败: {e}")
        sys.exit(1)

def merge_cells(input_path: str, output_path: str, range_str: str):
    try:
        wb = _load_wb(input_path)
        ws = wb.active
        ws.merge_cells(range_str)
        _preserving_write(wb, input_path, output_path)
        logger.info(f"已合并单元格 {range_str}，保存至: {output_path}")
    except Exception as e:
        logger.error(f"合并单元格失败: {e}")
        sys.exit(1)

# ---- 服务端公式重算（依赖 LibreOffice）----

# profile/重算配置统一由 officekit.lo 管理（池化复用），此处不再单独建 profile。

def _find_formula_cells(path: str):
    """返回 [(工作表名, 坐标, 公式文本), ...]"""
    wb = _load_wb(path, data_only=False)
    found = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    found.append((ws.title, cell.coordinate, cell.value))
    return found

def recalc_formulas(input_path: str, output_path: str,
                    strict: bool = False, timeout: int = 120):
    """
    服务端公式重算：通过 LibreOffice headless 载入并回写 xlsx，为公式写入缓存值，
    使 openpyxl(data_only=True) 与 pandas 可直接读取计算结果，无需打开 Excel。
    """
    if shutil.which("soffice") is None:
        logger.error("未找到 LibreOffice (soffice)。请安装: apt install libreoffice")
        sys.exit(1)
    if Path(input_path).suffix.lower() == ".xlsm":
        logger.error("recalc 不支持 .xlsm（LibreOffice 回写会丢失 VBA 宏）。请先另存为 .xlsx")
        sys.exit(1)

    formulas = _find_formula_cells(input_path)
    src = Path(input_path).resolve()
    try:
        with tempfile.TemporaryDirectory() as tmp:
            converted = _ok_lo.to_format(src, "xlsx", tmp,
                                         timeout=timeout, force_recalc=True)
            shutil.copy2(converted, output_path)
    except RuntimeError as e:
        logger.error(str(e))
        sys.exit(1)

    if not formulas:
        logger.info(f"文件中没有公式，已原样回写至: {output_path}")
        return

    # 校验：逐个检查公式单元格是否已写入有效缓存值
    wb_check = _load_wb(output_path, data_only=True)
    failed = []
    for sheet, coord, formula in formulas:
        v = wb_check[sheet][coord].value
        if v is None or (isinstance(v, str) and v.startswith("#")):
            failed.append(f"  [{sheet}] {coord} {formula} -> {v if v is not None else 'None'}")
    ok = len(formulas) - len(failed)
    logger.info(f"重算完成: {ok}/{len(formulas)} 个公式已写入缓存值，保存至: {output_path}")
    if failed:
        print(f"以下 {len(failed)} 个公式未得到有效结果（通常为 LibreOffice 不支持的函数或引用错误）:")
        for line in failed[:20]:
            print(line)
        if len(failed) > 20:
            print(f"  ... 其余 {len(failed) - 20} 条省略")
        if strict:
            sys.exit(1)

def main():
    parser = argparse.ArgumentParser(description="XLSX 工作簿编辑工具 v1.0")
    parser.add_argument("--no-backup", action="store_true", help="不创建备份文件")
    subparsers = parser.add_subparsers(dest="command", required=True)

    read_p = subparsers.add_parser("read", help="读取工作表内容")
    read_p.add_argument("-i", "--input", required=True, help="输入文件路径")
    read_p.add_argument("--sheet", default=None, help="工作表名称（默认活动表）")

    write_p = subparsers.add_parser("write", help="写入单元格")
    write_p.add_argument("-i", "--input", default=None, help="输入文件路径（留空则新建）")
    write_p.add_argument("-o", "--output", required=True, help="输出文件路径")
    write_p.add_argument("--sheet", default=None, help="工作表名称")
    write_p.add_argument("--cell", required=True, help="单元格坐标，如 A1")
    write_p.add_argument("--value", required=True, help="写入值（整数/浮点自动转换类型，含负数；公式以 = 开头原样写入）")

    rep_p = subparsers.add_parser("batch-replace", help="批量替换文本")
    rep_p.add_argument("-i", "--input", required=True)
    rep_p.add_argument("-o", "--output", required=True)
    rep_p.add_argument("--old", required=True, help="待替换文本")
    rep_p.add_argument("--new", required=True, help="新文本")
    rep_p.add_argument("--sheet", default=None, help="限定工作表（默认所有）")
    rep_p.add_argument("--dry-run", action="store_true", help="预览替换结果，不写入")

    add_s_p = subparsers.add_parser("add-sheet", help="添加工作表")
    add_s_p.add_argument("-i", "--input", required=True)
    add_s_p.add_argument("-o", "--output", required=True)
    add_s_p.add_argument("--name", required=True, help="工作表名称")
    add_s_p.add_argument("--index", type=int, default=None, help="插入位置索引")

    del_s_p = subparsers.add_parser("delete-sheet", help="删除工作表")
    del_s_p.add_argument("-i", "--input", required=True)
    del_s_p.add_argument("-o", "--output", required=True)
    del_s_p.add_argument("--name", required=True, help="工作表名称")

    chart_p = subparsers.add_parser("add-chart", help="添加图表（9 种类型）")
    chart_p.add_argument("-i", "--input", required=True)
    chart_p.add_argument("-o", "--output", required=True)
    chart_p.add_argument("--sheet", default=None, help="工作表名称（默认活动表）")
    chart_p.add_argument("--type", 
                         choices=["bar", "line", "pie", "scatter", "area", "radar", "bubble", "stock", "doughnut"], 
                         default="bar",
                         help="图表类型")
    chart_p.add_argument("--data-range", required=True, help="数据范围，如 B1:D4")
    chart_p.add_argument("--categories", default=None,
                         help="分类轴标签范围，如 A2:A4（柱状/折线/雷达/饼类图表有效）")
    chart_p.add_argument("--title", default="Chart", help="图表标题")
    chart_p.add_argument("--target-cell", "--anchor", dest="target_cell", default="E5",
                         help="图表放置位置（别名 --anchor，默认 E5）")

    style_p = subparsers.add_parser("set-style", help="设置单元格样式")
    style_p.add_argument("-i", "--input", required=True)
    style_p.add_argument("-o", "--output", required=True)
    style_p.add_argument("--range", required=True, help="单元格范围，如 A1:D1")
    style_p.add_argument("--bold", action="store_true")
    style_p.add_argument("--italic", action="store_true")
    style_p.add_argument("--underline", action="store_true")
    style_p.add_argument("--color", default=None, help="字体颜色（RGB，如 FF0000）")
    style_p.add_argument("--bg-color", default=None, help="背景颜色（RGB，如 FFFF00）")
    style_p.add_argument("--size", type=int, default=None, help="字号")
    style_p.add_argument("--font", default=None, help="字体名称")
    style_p.add_argument("--align-h", choices=["left", "center", "right", "general"], default=None)
    style_p.add_argument("--align-v", choices=["top", "center", "bottom"], default=None)
    style_p.add_argument("--number-format", default=None,
                         help="数字格式，如 0.0%%、#,##0.00")

    freeze_p = subparsers.add_parser("freeze-pane", help="冻结窗格")
    freeze_p.add_argument("-i", "--input", required=True)
    freeze_p.add_argument("-o", "--output", required=True)
    freeze_p.add_argument("--cell", required=True, help="冻结位置，如 B2")

    merge_p = subparsers.add_parser("merge-cells", help="合并单元格")
    merge_p.add_argument("-i", "--input", required=True)
    merge_p.add_argument("-o", "--output", required=True)
    merge_p.add_argument("--range", required=True, help="合并范围，如 A1:D1")

    recalc_p = subparsers.add_parser(
        "recalc",
        help="服务端公式重算（LibreOffice 写入公式缓存值，无需打开 Excel）"
    )
    recalc_p.add_argument("-i", "--input", required=True, help="输入文件路径（.xlsx）")
    recalc_p.add_argument("-o", "--output", required=True, help="输出文件路径")
    recalc_p.add_argument("--strict", action="store_true",
                          help="存在未能计算的公式时，以退出码 1 结束")
    recalc_p.add_argument("--timeout", type=int, default=120,
                          help="LibreOffice 转换超时秒数（默认 120）")

    args = parser.parse_args()

    # 只读路径不落盘：read 与 dry-run 不产生 .bak（备份仅服务于真实写操作）
    read_only = args.command == "read" or (args.command == "batch-replace" and args.dry_run)
    if not read_only and not args.no_backup and args.input and Path(args.input).exists():
        _backup(Path(args.input))

    # 绘图层锚点合并由 officekit.preserve 实现后，
    # add-chart 与 add-image 在含绘图层的文件上同样可安全执行；
    # detect_rich_features 仅用于信息性探测。

    if args.command == "read":
        read_workbook(args.input, args.sheet)
    elif args.command == "write":
        write_cell(args.input, args.output, args.sheet, args.cell, args.value)
    elif args.command == "batch-replace":
        batch_replace(args.input, args.output, args.old, args.new, args.sheet, args.dry_run)
    elif args.command == "add-sheet":
        add_sheet(args.input, args.output, args.name, args.index)
    elif args.command == "delete-sheet":
        delete_sheet(args.input, args.output, args.name)
    elif args.command == "add-chart":
        add_chart(args.input, args.output, args.sheet, args.type, args.data_range, args.title, args.target_cell, args.categories)
    elif args.command == "set-style":
        set_style(args.input, args.output, args.range,
                  args.bold, args.italic, args.underline,
                  args.color, args.bg_color, args.size, args.font,
                  args.align_h, args.align_v, args.number_format)
    elif args.command == "freeze-pane":
        freeze_pane(args.input, args.output, args.cell)
    elif args.command == "merge-cells":
        merge_cells(args.input, args.output, args.range)
    elif args.command == "recalc":
        recalc_formulas(args.input, args.output, args.strict, args.timeout)

if __name__ == "__main__":
    main()
