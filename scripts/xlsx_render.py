#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""xlsx_render.py - 将工作簿渲染为 PNG/PDF，供视觉检查使用。

通过 LibreOffice（soffice）转换为 PDF，再使用 poppler（pdftoppm）将每页栅格化为 PNG，
并确保默认使用支持 CJK 的字体，使中文正常显示。

用法：
    python3 xlsx_render.py FILE --out review/                 # 每页 PNG 与 PDF
    python3 xlsx_render.py FILE --pdf-only --out review/      # 仅生成 PDF
    python3 xlsx_render.py --diff OLD.xlsx NEW.xlsx --html review/diff.html

说明：
- 依赖 soffice 与 pdftoppm（可通过 doctor.py 检查）。
- --diff 生成的 HTML 会并排嵌入修改前后的 PNG，便于非技术审阅。
"""
import argparse
import base64
import glob
import os
import shutil
import sys
import tempfile

# 接入共享内核 officekit（统一实现 LibreOffice 转换、PDF 栅格化与 CJK 字体探测）
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from officekit import cjk as _ok_cjk  # noqa: E402
from officekit import lo as _ok_lo    # noqa: E402


def to_pdf(src, outdir):
    """Convert workbook to PDF via LibreOffice headless. Returns pdf path."""
    pdf = _ok_lo.to_format(src, "pdf", outdir, timeout=180, force_recalc=True)
    return str(pdf)


def pdf_to_pngs(pdf, outdir, prefix):
    return [str(p) for p in _ok_lo.pdf_to_pngs(pdf, outdir, prefix, dpi=120, timeout=180)]


def render(src, outdir, pdf_only=False):
    font = _ok_cjk.pick_cjk_font()
    if font is None:
        print("WARNING: no CJK font detected; Chinese text may render as boxes. "
              "Run doctor.py and install Noto Sans CJK.", file=sys.stderr)
    else:
        print(f"Using CJK font hint: {font}", file=sys.stderr)
    pdf = to_pdf(src, outdir)
    print(f"PDF: {pdf}")
    if pdf_only:
        return [pdf]
    base = os.path.splitext(os.path.basename(src))[0]
    pngs = pdf_to_pngs(pdf, outdir, base + "_p")
    for p in pngs:
        print(f"PNG: {p}")
    return pngs


def _b64(path):
    with open(path, "rb") as f:
        return base64.b64encode(f.read()).decode("ascii")


def render_diff_html(old_src, new_src, html_path):
    outdir = os.path.dirname(os.path.abspath(html_path)) or "."
    work = tempfile.mkdtemp(prefix="xlsx_diff_")
    old_pngs = render(old_src, os.path.join(work, "old"))
    new_pngs = render(new_src, os.path.join(work, "new"))
    n = max(len(old_pngs), len(new_pngs))
    rows = []
    for i in range(n):
        left = f'<img src="data:image/png;base64,{_b64(old_pngs[i])}"/>' if i < len(old_pngs) else "<em>(no page)</em>"
        right = f'<img src="data:image/png;base64,{_b64(new_pngs[i])}"/>' if i < len(new_pngs) else "<em>(no page)</em>"
        rows.append(f"<tr><td>{left}</td><td>{right}</td></tr>")
    os.makedirs(outdir, exist_ok=True)
    css = (
        "body{font-family:'Noto Sans CJK SC','Microsoft YaHei',sans-serif;"
        "margin:16px;background:#fafafa}"
        "table{border-collapse:collapse;width:100%}"
        "th,td{border:1px solid #ddd;padding:8px;vertical-align:top;width:50%}"
        "th{background:#222;color:#fff;position:sticky;top:0}"
        "img{max-width:100%;border:1px solid #eee}"
    )
    html = (
        '<!doctype html><html lang="zh"><head><meta charset="utf-8">'
        "<title>XLSX before/after diff</title>"
        "<style>" + css + "</style></head><body>"
        "<h2>\u7f16\u8f91\u524d\u540e\u5bf9\u6bd4 / Before vs After</h2>"
        "<p>Left = " + os.path.basename(old_src) + " (\u539f\u59cb) "
        "&nbsp;|&nbsp; Right = " + os.path.basename(new_src) + " (\u4fee\u6539\u540e)</p>"
        "<table><tr><th>\u539f\u59cb Before</th><th>\u4fee\u6539\u540e After</th></tr>"
        + "".join(rows) +
        "</table></body></html>"
    )
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    shutil.rmtree(work, ignore_errors=True)  # PNG 已内嵌进 HTML，临时目录用完即清
    print(f"HTML diff: {html_path}")
    return html_path


def main():
    ap = argparse.ArgumentParser(description="Render workbook to PNG/PDF (CJK-aware) or before/after HTML diff")
    ap.add_argument("file", nargs="?", help="workbook to render")
    ap.add_argument("--out", default="review/", help="output directory")
    ap.add_argument("--pdf-only", action="store_true")
    ap.add_argument("--diff", nargs=2, metavar=("OLD", "NEW"), help="render two files for comparison")
    ap.add_argument("--html", help="output HTML path for --diff")
    args = ap.parse_args()

    if args.diff:
        html = args.html or os.path.join(args.out, "diff.html")
        render_diff_html(args.diff[0], args.diff[1], html)
        return 0

    if not args.file:
        ap.error("FILE is required unless --diff is used")
    render(args.file, args.out, pdf_only=args.pdf_only)
    return 0


if __name__ == "__main__":
    sys.exit(main())
