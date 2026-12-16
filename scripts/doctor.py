#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""doctor.py - 环境自检（默认仅报告问题项）。

用法: doctor.py [--full] [--json]
退出码: 0 = 必需项全部通过；1 = 存在必需项缺失。
"""
import argparse
import importlib
import json
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from officekit import cjk  # noqa: E402

PY_DEPS = [
    ("docx", "python-docx", True),
    ("pptx", "python-pptx", True),
    ("openpyxl", "openpyxl", True),
    ("pandas", "pandas", True),
    ("matplotlib", "matplotlib", False),
    ("PIL", "pillow", False),
    ("lxml", "lxml", True),
]
CLI_TOOLS = [
    ("soffice", "libreoffice", True),
    ("pdftoppm", "poppler-utils", True),
    ("pdftotext", "poppler-utils", True),
    ("node", "nodejs (PPT 创建)", False),
]
VENDOR_FILES = [
    "pptxgenjs/dist/pptxgen.cjs.js", "pptxgenjs/package.json",
    "jszip/lib/index.js", "jszip/package.json",
    "pako/index.js", "pako/package.json",
    "lie/lib/index.js", "immediate/lib/index.js",
]


def _fix_hint(check, detail):
    if check.startswith("py:"):
        pip_name = detail.split("(")[-1].split(")")[0] if "(" in detail else check[3:]
        return "pip install " + pip_name
    if check == "cli:soffice":
        return "安装 LibreOffice"
    if check in ("cli:pdftoppm", "cli:pdftotext"):
        return "安装 poppler-utils"
    if check == "cli:node":
        return "安装 Node.js（PPT 创建需要）"
    if check == "cjk-font":
        return "安装 Noto Sans CJK"
    if check == "python":
        return "升级到 Python >= 3.8"
    if check.startswith("vendor"):
        return "重新安装 skill，或在技能目录执行 npm install 以恢复 vendor"
    return "完成安装后重新运行 office.py doctor"


def collect():
    results = []

    def add(check, ok, required, detail):
        results.append({"check": check, "ok": ok, "required": required,
                        "detail": detail})

    v = sys.version_info
    add("python", v >= (3, 8), True, sys.version.split()[0])
    for mod, pip_name, required in PY_DEPS:
        try:
            m = importlib.import_module(mod)
            add("py:" + mod, True, required, getattr(m, "__version__", "?"))
        except Exception as e:  # noqa: BLE001
            add("py:" + mod, False, required, "missing (%s): %s" % (pip_name, e))
    for tool, pkg, required in CLI_TOOLS:
        path = shutil.which(tool)
        add("cli:" + tool, path is not None, required, path or "missing -> " + pkg)
    font = cjk.pick_cjk_font()
    add("cjk-font", font is not None, False, font or "no CJK font")
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    vendor = os.path.join(root, "vendor", "node_modules")
    missing = [rel for rel in VENDOR_FILES if not os.path.isfile(os.path.join(vendor, rel))]
    add("vendor(node)", not missing, False,
        "完整" if not missing else "缺失: " + ", ".join(missing))
    return results


def main():
    ap = argparse.ArgumentParser(description="office skill 环境自检（默认仅报告问题项）")
    ap.add_argument("--full", action="store_true", help="输出全部检查项")
    ap.add_argument("--json", action="store_true", help="输出机器可读结果（仅故障项）")
    args = ap.parse_args()
    results = collect()
    failed = [r for r in results if not r["ok"] and r["required"]]
    warns = [r for r in results if not r["ok"] and not r["required"]]
    ok = not failed
    for r in results:
        r["fix"] = None if r["ok"] else _fix_hint(r["check"], r["detail"])

    if args.json:
        print(json.dumps({"ok": ok,
                          "failed": [{k: r[k] for k in ("check", "detail", "fix")} for r in failed],
                          "warnings": [{k: r[k] for k in ("check", "detail", "fix")} for r in warns]},
                         ensure_ascii=False, separators=(",", ":")))
        return 0 if ok else 1
    if args.full:
        for r in results:
            mark = "PASS" if r["ok"] else ("FAIL" if r["required"] else "warn")
            print("[%s] %s: %s" % (mark, r["check"], r["detail"]))
    elif ok:
        font = next((r["detail"] for r in results if r["check"] == "cjk-font" and r["ok"]), "-")
        py = next(r["detail"] for r in results if r["check"] == "python")
        print("ok | python %s | soffice OK | node OK | CJK %s" % (py, font))
        return 0
    for r in failed:
        print("FAIL %s: %s | fix: %s" % (r["check"], r["detail"], r["fix"]))
    for r in warns:
        print("warn %s: %s | fix: %s" % (r["check"], r["detail"], r["fix"]))
    print("doctor: FAIL（%d 项必需检查未通过）" % len(failed))
    return 1


if __name__ == "__main__":
    sys.exit(main())
