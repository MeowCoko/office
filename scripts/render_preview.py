#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""render_preview.py v2.0 - 文档渲染预览工具

将 docx/pptx/xlsx 等文档经 LibreOffice headless 渲染为 PDF，再逐页转换为 PNG，
用于交付前的视觉检查（排版、文本、图表与公式显示值）。

依赖（系统级，与 Python 库无关）:
    - LibreOffice (soffice):    apt install libreoffice
    - poppler-utils (pdftoppm): apt install poppler-utils

用法:
    python render_preview.py -i output.docx --outdir preview/
    python render_preview.py -i output.pptx --outdir preview/ --verify
    python render_preview.py -i output.xlsx --outdir preview/ --dpi 150 --verify

行为说明:
    - docx 按页、pptx 按幻灯片、xlsx 按打印分页，输出 <前缀>-1.png, -2.png ...
    - 隔离 LO profile（officekit.lo），可安全并发
    - 载入时强制全量重算（OOXMLRecalcMode=0），公式在渲染图中显示最新计算值
    - --verify: 页数>=1 且 PNG 均非空，否则退出码 1
"""
import argparse
import json
import sys
from pathlib import Path

import os as _os
sys.path.insert(0, _os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))))
from officekit import cjk as _ok_cjk  # noqa: E402
from officekit import lo as _ok_lo    # noqa: E402
from officekit import state as _state  # noqa: E402


def main():
    parser = argparse.ArgumentParser(
        description="文档渲染预览工具：LibreOffice headless 转 PDF，再逐页转 PNG（用于检查排版）"
    )
    parser.add_argument("-i", "--input", required=True, help="输入文档路径（docx/pptx/xlsx 等）")
    parser.add_argument("--outdir", default=None,
                        help="PNG 输出目录；默认 <OFFICE_STATE_DIR>/preview/<输入 SHA 前 12 位>，不写入 skill 目录")
    parser.add_argument("--dpi", type=int, default=110, help="渲染分辨率（默认 110，范围 50-300）")
    parser.add_argument("--timeout", type=int, default=120, help="单步操作超时秒数（默认 120）")
    parser.add_argument("--brief", action="store_true", help="只输出页数、变更页等摘要，不列出全部 PNG 路径")
    parser.add_argument("--manifest", default=None, help="把含完整 PNG 列表的结果写入 JSON 文件")
    parser.add_argument("--no-cache", action="store_true", help="忽略内容寻址渲染缓存并重新渲染")
    parser.add_argument(
        "--verify", action="store_true",
        help="启用基础断言（页数>=1 且 PNG 均非空），失败时退出码为 1"
    )
    args = parser.parse_args()

    if not (50 <= args.dpi <= 300):
        print(f"错误: --dpi 须在 50-300 之间，当前 {args.dpi}")
        sys.exit(2)

    src = Path(args.input).resolve()
    if not src.exists():
        print(f"渲染失败: 输入文件不存在: {src}")
        sys.exit(1)
    if args.outdir:
        outdir = Path(args.outdir).resolve()
    else:
        outdir = (_state.state_dir() / "preview" / _state.sha256_file(src)[:12]).resolve()
    key = json.dumps({"v": 2, "sha": _state.sha256_file(src), "dpi": args.dpi,
                      "outdir": str(outdir)}, sort_keys=True, separators=(",", ":"))
    manifest = None
    from_cache = False
    if not args.no_cache:
        cached = _state.cache_get("render", key)
        files = cached.get("files") if isinstance(cached, dict) else None
        if isinstance(files, list) and files and all(
                Path(e["path"]).is_file()
                and Path(e["path"]).stat().st_size == e["size"]
                and Path(e["path"]).stat().st_mtime_ns == e["mtimeNs"] for e in files):
            manifest = cached
            from_cache = True
    if manifest is None:
        warn = _ok_cjk.font_warning()
        if warn:
            print(warn)
        try:
            pages = _ok_lo.render_document(args.input, outdir,
                                           dpi=args.dpi, timeout=args.timeout)
        except RuntimeError as e:
            print(f"渲染失败: {e}")
            sys.exit(1)
        files = []
        for p in pages:
            st = p.stat()
            files.append({"path": str(p.resolve()), "size": st.st_size, "mtimeNs": st.st_mtime_ns})
        manifest = {"pages": len(files), "files": files}
        if not args.no_cache:
            _state.cache_set("render", key, manifest)
    pages = [Path(e["path"]) for e in manifest["files"]]
    empty = [p for p in pages if p.stat().st_size == 0]

    hashes = [_state.sha256_file(p) for p in pages]
    previous = _state.cache_get("render-last", str(src))
    before = previous.get("hashes", []) if isinstance(previous, dict) else []
    changed = [i + 1 for i, digest in enumerate(hashes)
               if i >= len(before) or before[i] != digest]
    summary = {"ok": True, "pages": len(pages), "dpi": args.dpi,
               "outdir": str(outdir), "cached": from_cache,
               "changedPages": changed,
               "removedPages": max(0, len(before) - len(hashes))}
    _state.cache_set("render-last", str(src), {"hashes": hashes})
    full = dict(summary, pngs=[str(p) for p in pages])
    if args.manifest:
        _state.atomic_write_json(args.manifest, full)
        summary["manifest"] = str(Path(args.manifest).resolve())
    if not args.brief:
        summary["pngs"] = full["pngs"]
    print(json.dumps(summary, ensure_ascii=False, separators=(",", ":")))

    if args.verify:
        if not pages:
            print("校验失败: 未生成任何页面")
            sys.exit(1)
        if empty:
            print(f"校验失败: {len(empty)} 个 PNG 为空文件: "
                  f"{', '.join(p.name for p in empty)}")
            sys.exit(1)
        print(f"校验通过: {len(pages)} 页 PNG 均有效")


if __name__ == "__main__":
    main()
