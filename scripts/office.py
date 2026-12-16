#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""office.py - office skill 统一入口（动词优先，自描述）。

动词：read create edit replace convert diff verify render schema doctor guide api。
参数说明：office.py api <verb>；任务清单：office.py guide <topic>；旧脚本：office.py tool <script>
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
from officekit.console import ensure_utf8_console  # noqa: E402
from officekit import backup as _backup  # noqa: E402
from officekit import state as _state  # noqa: E402
from officekit import observe as _observe  # noqa: E402

ENV = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8",
           PYTHONDONTWRITEBYTECODE="1", PYTHONWARNINGS="ignore")
_VENDOR = os.path.join(ROOT, "vendor", "node_modules")
ENV["NODE_PATH"] = _VENDOR + (os.pathsep + ENV["NODE_PATH"] if ENV.get("NODE_PATH") else "")

EXT_FMT = {".docx": "docx", ".doc": "docx", ".pptx": "pptx",
           ".ppt": "pptx", ".xlsx": "xlsx", ".xlsm": "xlsx", ".xls": "xlsx"}

API = [
    ("read", "提取文本/结构", "[--sheet S] [--structure] [--json] [--limit N] [--offset N] [--max-chars N]"),
    ("create", "新建文件（json/md/js/模板）", "--from plan.json|plan.md|compile.js [--theme T] [--toc] [--cover]"),
    ("edit", "单次调用完成多处修改", "<op>... | --from plan.json [--dry-run] [--snapshot SHA] [-o OUT] [--no-verify]"),
    ("replace", "保真替换（默认 dry-run）", "-f 旧 -t 新 | --map pairs.json [--regex] [--sheet S] [--snapshot SHA] [--apply]"),
    ("convert", "md<->docx 互转", "IN OUT [--theme T] [--images]"),
    ("verify", "交付校验（以退出码表示结果）", "FILE... [--json] [--strict] [--baseline-dir D] [--no-cache]"),
    ("render", "逐页渲染 PNG 供人工检查", "FILE [--outdir D] [--dpi N] [--verify] [--brief] [--manifest F] [--no-cache]"),
    ("diff", "语义比较两份文档", "OLD NEW [--limit N] [--sheet S]"),
    ("schema", "运行时 schema", "docx-outline"),
    ("doctor", "环境自检（仅报告问题项）", "[--full] [--json]"),
    ("guide", "任务清单", "word|slides|sheet|fix|style"),
    ("tool", "调用旧脚本", "<script.py> args..."),
]

EDIT_OPS = {
    "docx": {
        "--add-para": dict(value=True, opts=("--style", "--align")),
        "--add-table": dict(value=True, opts=("--table-style",)),
        "--margin": dict(value=True, opts=()),
        "--add-image": dict(value=True, opts=("--width", "--align")),
        "--add-formula": dict(value=True, opts=("--omml-file", "--width", "--align")),
        "--toc": dict(value=False, opts=("--levels",)),
        "--watermark": dict(value=True, opts=("--color", "--opacity")),
    },
    "pptx": {
        "--add-slide": dict(value=False, opts=("--layout", "--title", "--subtitle", "--content")),
        "--add-textbox": dict(value=True, opts=("--slide", "--left", "--top", "--width",
                                                "--height", "--size", "--bold", "--align")),
        "--add-image": dict(value=True, opts=("--slide", "--left", "--top", "--width", "--height")),
        "--add-table": dict(value=True, opts=("--slide", "--left", "--top", "--width",
                                              "--height", "--layout")),
        "--add-note": dict(value=True, opts=("--slide",)),
        "--delete-slide": dict(value=True, opts=()),
    },
    "xlsx": {
        "--cell": dict(value=True, opts=("--sheet",)),
        "--add-sheet": dict(value=True, opts=()),
        "--delete-sheet": dict(value=True, opts=()),
        "--freeze": dict(value=True, opts=()),
        "--merge": dict(value=True, opts=()),
        "--style": dict(value=True, opts=("--bold", "--italic", "--size", "--color",
                                          "--bg", "--font", "--align-h", "--numfmt")),
        "--recalc": dict(value=False, opts=("--strict",)),
    },
}
BOOL_OPTS = {"--bold", "--italic", "--strict"}


# ---------------------------------------------------------------- 基础设施

def fmt_of(path):
    return EXT_FMT.get(os.path.splitext(str(path))[1].lower())


def _run(script, args, capture=False):
    cmd = [sys.executable, os.path.join(HERE, script), *args]
    if capture:
        return subprocess.run(cmd, env=ENV, capture_output=True, text=True,
                              encoding="utf-8", errors="replace")
    return subprocess.run(cmd, env=ENV)


def _fail(msg, rc=2):
    print("错误: " + msg, file=sys.stderr)
    return rc


def _print_child(res, tail=25):
    for text in ((res.stdout or "").strip(), (res.stderr or "").strip()):
        if not text:
            continue
        lines = text.splitlines()
        if len(lines) > tail:
            lines = ["…"] + lines[-tail:]
        print("\n".join(lines))


def _auto_out(path):
    root, ext = os.path.splitext(path)
    return root + "-out" + ext


def _kv(opts, mapping):
    out = []
    for src, dst in mapping.items():
        if src not in opts:
            continue
        v = opts[src]
        if v is True:
            out.append(dst)
        else:
            out.extend([dst, str(v)])
    return out


def _need_file(path):
    if not os.path.exists(path):
        raise SystemExit(_fail("文件不存在: " + path))
    fmt = fmt_of(path)
    if fmt is None:
        raise SystemExit(_fail("不支持的文件类型: " + path))
    return fmt


def _verify_brief(path):
    """写入后自动校验，返回结构化摘要；校验不可用或失败均不视为成功状态。"""
    if os.path.splitext(path)[1].lower() in (".md", ".csv"):
        return {"ok": True, "state": "skipped"}
    res = _run("verify.py", [path, "--json"], capture=True)
    if res.returncode == 2:
        print("verify: skipped（环境缺依赖，请运行 office.py doctor）")
        return {"ok": False, "state": "unavailable", "exitCode": 2}
    try:
        rep = json.loads(res.stdout)
    except Exception:  # noqa: BLE001
        print("verify: 结果无法解析，运行 office.py verify %s" % path)
        return {"ok": False, "state": "unparseable", "exitCode": 1}
    s = rep.get("summary", {})
    ok = bool(rep.get("ok"))
    state = "PASS" if ok else "FAIL"
    print("verify: %s (pages=%s, errors=%s, warnings=%s)"
          % (state, rep.get("pages"), s.get("errors", 0), s.get("warnings", 0)))
    errs = [i for i in rep.get("issues", []) if i.get("severity") == "error"][:3]
    for i in errs:
        print("  - %s: %s" % (i.get("code"), i.get("detail")))
    if not ok:
        print("  完整: office.py verify %s --json" % path)
    return {"ok": ok, "state": state, "pages": rep.get("pages", 0),
            "errors": s.get("errors", 0), "warnings": s.get("warnings", 0),
            "infos": s.get("infos", 0), "cached": bool(rep.get("cached"))}


def _done(out, note, verify=True):
    """写入完成后的统一出口；verify 失败或不可用时返回非零退出码。"""
    if not verify:
        print("ok %s | %s | unverified" % (out, note))
        return 0
    result = _verify_brief(out)
    if result.get("state") == "skipped":
        print("ok %s | %s" % (out, note))
        return 0
    if result.get("ok"):
        print("ok %s | %s | verified" % (out, note))
        return 0
    print("FAILED %s | %s | verify=%s" % (out, note, result.get("state")))
    return int(result.get("exitCode", 1))


# ---------------------------------------------------------------- 自描述

def cmd_api(argv):
    if argv:
        verb = argv[0]
        if verb == "edit":
            print("edit  FILE <op>... | --from plan.json [--dry-run] [--snapshot SHA] [-o OUT] [--no-verify]")
            print("  docx: --add-para TEXT [--style S|--align A] | --add-table DATA [--table-style S]")
            print("        --margin \"top=2.5cm,left=1in\" | --add-image PATH [--width W]")
            print("        --add-formula LATEX [--omml-file F] | --toc [--levels 1-3] | --watermark TEXT")
            print("  pptx: --add-slide [--layout N|--title T|--subtitle S|--content C]")
            print("        --add-textbox TEXT [--slide N|--left|--top|--width|--height|--size|--bold]")
            print("        --add-image PATH | --add-table DATA | --add-note TEXT | --delete-slide N")
            print("  xlsx: --cell A1=值（可重复）| --add-sheet N | --delete-sheet N | --freeze B2")
            print("        --merge A1:D1 | --style A1:D1 [--bold|--numfmt F|--color C] | --recalc [--strict]")
            print("  示例: office.py edit 表.xlsx --cell A1=值 --style A1:D1 --bold")
            print("        office.py edit deck.pptx --add-slide --title 结论 --add-textbox 谢谢 --slide 5 --left 3.5 --top 3")
            print("  plan.json: {\"argv\":[op...], \"snapshot\":\"可选 SHA\", \"output\":\"可选\"}；dry-run 只校验并返回 snapshot")
            return 0
        for name, desc, usage in API:
            if name == verb:
                print("%s  %s\n用法: office.py %s %s" % (name, desc, name, usage))
                return 0
        return _fail("未知动词 %r；office.py api 查看全部" % verb)
    print("用法: office.py <verb> FILE ...（参数不确定时可通过 office.py api <verb> 查询）")
    for name, desc, usage in API:
        print("  %-8s %-22s %s" % (name, desc, usage))
    print("约定：edit 可串联多个操作；写操作自动生成 .bak 并执行 verify，verify 失败返回非零；替换默认执行 dry-run。")
    return 0


def cmd_guide(argv):
    from guides import TOPICS
    if not argv or argv[0] not in TOPICS:
        print("可选: " + " | ".join(TOPICS))
        return 0 if not argv else _fail("未知 topic %r" % argv[0])
    print(TOPICS[argv[0]].strip())
    return 0


# ---------------------------------------------------------------- read

def cmd_read(argv):
    if not argv:
        return _fail("用法: office.py read FILE [--sheet S] [--structure] [--json] [--limit N] [--offset N] [--max-chars N]")
    file, sheet, structure, as_json, limit, offset, max_chars = argv[0], None, False, False, 120, 0, 12000
    i = 1
    while i < len(argv):
        a = argv[i]
        try:
            if a == "--sheet":
                sheet = argv[i + 1]; i += 2
            elif a == "--structure":
                structure = True; i += 1
            elif a == "--json":
                as_json = True; i += 1
            elif a == "--limit":
                limit = int(argv[i + 1]); i += 2
            elif a == "--offset":
                offset = max(0, int(argv[i + 1])); i += 2
            elif a == "--max-chars":
                max_chars = max(0, int(argv[i + 1])); i += 2
            else:
                return _fail("read 未知参数 " + a)
        except (IndexError, ValueError):
            return _fail("read 参数无效: " + a)
    fmt = _need_file(file)
    if fmt == "xlsx" and structure:
        args = [file] + (["--sheet", sheet] if sheet else []) + (["--json"] if as_json else [])
        res = _run("xlsx_reader.py", args, capture=True)
    elif as_json:
        try:
            out_fmt, items = _observe.read_items(file, sheet)
        except Exception as e:  # noqa: BLE001
            return _fail("读取失败: %s" % e)
        total = len(items)
        candidates = items[offset:] if limit == 0 else items[offset:offset + limit]
        shown, used = [], 0
        for item in candidates:
            remaining = (max_chars - used) if max_chars else None
            if remaining is not None and remaining <= 1:
                break
            copy = dict(item)
            text = copy.get("text", "")
            if remaining is not None and len(text) > remaining:
                copy["text"] = text[:remaining - 1] + "…"
                copy["textTruncated"] = True
            used += len(copy.get("text", ""))
            shown.append(copy)
        next_offset = offset + len(shown)
        doc = {"ok": True, "v": 1, "kind": "read", "file": file, "fmt": out_fmt,
               "snapshot": _state.snapshot(file)["snapshot"], "count": total,
               "offset": offset, "shown": len(shown), "truncated": next_offset < total,
               "next": next_offset if next_offset < total else None, "items": shown}
        print(json.dumps(doc, ensure_ascii=False, separators=(",", ":")))
        return 0
    elif fmt == "xlsx":
        args = ["read", "-i", file] + (["--sheet", sheet] if sheet else [])
        res = _run("xlsx_editor.py", args, capture=True)
    elif fmt == "docx":
        res = _run("docx_editor.py", ["read", "-i", file], capture=True)
    else:
        res = _run("pptx_editor.py", ["read", "-i", file], capture=True)
    if res.returncode != 0:
        _print_child(res)
        return res.returncode or 1
    lines = (res.stdout or "").rstrip().splitlines()
    view = lines[offset:]
    shown_lines = view[:limit] if limit else view
    if shown_lines:
        print("\n".join(shown_lines))
    if len(view) > len(shown_lines):
        print("… 另有 %d 行（offset=%d，--limit 0 查看全部）"
              % (len(view) - len(shown_lines), offset + len(shown_lines)))
    return 0


# ---------------------------------------------------------------- create

def cmd_create(argv):
    if not argv:
        return _fail("用法: office.py create OUT --from plan.json|plan.md|compile.js")
    out = argv[0]
    src = None
    passthrough = []
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--from":
            src = argv[i + 1]; i += 2
        else:
            passthrough.append(a); i += 1
    fmt = fmt_of(out)
    if fmt is None:
        return _fail("输出类型不支持: " + out)
    if src:
        ext = os.path.splitext(src)[1].lower()
        if ext == ".json":
            res = _run("docx_pro.py", ["create", "-j", src, "-o", out] + passthrough, capture=True)
        elif ext == ".md":
            res = _run("docx_pro.py", ["from-md", src, "-o", out] + passthrough, capture=True)
        elif ext == ".js":
            node = shutil.which("node")
            if not node:
                return _fail("未安装 node（PPT 创建依赖）")
            res = subprocess.run([node, os.path.basename(src)],
                                 cwd=os.path.dirname(os.path.abspath(src)) or ".",
                                 env=ENV, capture_output=True, text=True,
                                 encoding="utf-8", errors="replace")
            if res.returncode != 0:
                _print_child(res)
                return res.returncode
            if not os.path.exists(out):
                return _fail("%s 未生成，请检查 compile.js 中 deck.save(...) 的输出路径" % out)
            return _done(out, "node compile")
        else:
            return _fail("--from 仅支持 .json/.md/.js")
        if res.returncode != 0:
            _print_child(res)
            return res.returncode or 1
    else:
        if fmt == "xlsx":
            from openpyxl import Workbook
            Workbook().save(out)
            print("ok %s | 新建空工作簿（可通过 edit 填充内容）" % out)
            return 0
        return _fail("create %s 需要 --from（docx: plan.json/plan.md；pptx: compile.js）" % fmt)
    return _done(out, "create")


# ---------------------------------------------------------------- edit

def _split_ops(fmt, tokens):
    table = EDIT_OPS[fmt]
    ops, cur, i = [], None, 0
    while i < len(tokens):
        t = tokens[i]
        if t in table:
            spec = table[t]
            val = None
            i += 1
            if spec["value"]:
                if i >= len(tokens):
                    raise ValueError("%s 缺少取值" % t)
                val = tokens[i]
                i += 1
            cur = {"flag": t, "value": val, "opts": {}}
            ops.append(cur)
            continue
        if cur is None or not t.startswith("--"):
            raise ValueError("无法识别 %r；可用 op: %s" % (t, ", ".join(sorted(table))))
        if t not in table[cur["flag"]]["opts"]:
            raise ValueError("%s 不支持 %s；可用: %s"
                             % (cur["flag"], t, ", ".join(table[cur["flag"]]["opts"]) or "无"))
        if t in BOOL_OPTS:
            cur["opts"][t] = True
            i += 1
        else:
            if i + 1 >= len(tokens):
                raise ValueError("%s 缺少取值" % t)
            cur["opts"][t] = tokens[i + 1]
            i += 2
    return ops


def _op_to_cmd(fmt, op):
    f, v, o = op["flag"], op["value"], op["opts"]
    if fmt == "docx":
        if f == "--add-para":
            return ("docx_editor.py",
                    ["add-paragraph", "--text", v] + _kv(o, {"--style": "--style", "--align": "--align"}))
        if f == "--add-table":
            return ("docx_editor.py",
                    ["add-table", "--data", v] + _kv(o, {"--table-style": "--style"}))
        if f == "--margin":
            args = ["set-margin"]
            for part in v.split(","):
                k, _, val = part.partition("=")
                k = k.strip().lower()
                if k not in ("top", "bottom", "left", "right") or not val.strip():
                    raise ValueError("margin 写法: top=2.5cm,left=1in")
                args += ["--" + k, val.strip()]
            return ("docx_editor.py", args)
        if f == "--add-image":
            return ("docx_editor.py",
                    ["add-image", "--image", v] + _kv(o, {"--width": "--width", "--align": "--align"}))
        if f == "--add-formula":
            args = ["add-formula"]
            if o.get("--omml-file"):
                args += ["--omml-file", o["--omml-file"]]
            else:
                args += ["--latex", v]
            return ("docx_editor.py", args + _kv(o, {"--width": "--width", "--align": "--align"}))
        if f == "--toc":
            return ("docx_pro.py", ["toc"] + _kv(o, {"--levels": "--levels"}))
        if f == "--watermark":
            return ("docx_pro.py",
                    ["watermark", "-t", v] + _kv(o, {"--color": "--color", "--opacity": "--opacity"}))
    if fmt == "pptx":
        if f == "--add-slide":
            return ("pptx_editor.py",
                    ["add-slide"] + _kv(o, {"--layout": "--layout", "--title": "--title",
                                            "--subtitle": "--subtitle", "--content": "--content"}))
        if f == "--add-textbox":
            args = ["add-textbox", "--text", v,
                    "--left", o.get("--left", "0.5"), "--top", o.get("--top", "0.5"),
                    "--width", o.get("--width", "9"), "--height", o.get("--height", "1.2")]
            return ("pptx_editor.py",
                    args + _kv(o, {"--slide": "--slide", "--size": "--size",
                                   "--bold": "--bold", "--align": "--align"}))
        if f == "--add-image":
            args = ["add-image", "--image", v,
                    "--left", o.get("--left", "0.5"), "--top", o.get("--top", "0.5")]
            return ("pptx_editor.py",
                    args + _kv(o, {"--slide": "--slide", "--width": "--width", "--height": "--height"}))
        if f == "--add-table":
            args = ["add-table", "--data", v,
                    "--left", o.get("--left", "0.5"), "--top", o.get("--top", "1"),
                    "--width", o.get("--width", "9"), "--height", o.get("--height", "3")]
            return ("pptx_editor.py",
                    args + _kv(o, {"--slide": "--slide", "--layout": "--layout"}))
        if f == "--add-note":
            if not o.get("--slide"):
                raise ValueError("--add-note 需要 --slide N")
            return ("pptx_editor.py", ["add-note", "--text", v, "--slide", o["--slide"]])
        if f == "--delete-slide":
            return ("pptx_editor.py", ["delete-slide", "--index", v])
    if fmt == "xlsx":
        if f == "--cell":
            cell, sep, val = v.partition("=")
            if not sep:
                raise ValueError("--cell 写法: A1=值（公式: B2==SUM(A1:A9)）")
            return ("xlsx_editor.py",
                    ["write", "--cell", cell.strip(), "--value", val] + _kv(o, {"--sheet": "--sheet"}))
        if f == "--add-sheet":
            return ("xlsx_editor.py", ["add-sheet", "--name", v])
        if f == "--delete-sheet":
            return ("xlsx_editor.py", ["delete-sheet", "--name", v])
        if f == "--freeze":
            return ("xlsx_editor.py", ["freeze-pane", "--cell", v])
        if f == "--merge":
            return ("xlsx_editor.py", ["merge-cells", "--range", v])
        if f == "--style":
            return ("xlsx_editor.py",
                    ["set-style", "--range", v] + _kv(o, {"--bold": "--bold", "--italic": "--italic",
                                                          "--size": "--size", "--color": "--color",
                                                          "--bg": "--bg-color", "--font": "--font",
                                                          "--align-h": "--align-h",
                                                          "--numfmt": "--number-format"}))
        if f == "--recalc":
            return ("xlsx_editor.py", ["recalc"] + (["--strict"] if o.get("--strict") else []))
    raise ValueError("不支持的操作 " + f)


def _load_edit_plan(ref):
    """读取 {argv, snapshot?, output?, verify?} 或纯 argv 数组。"""
    if ref == "-":
        raw = sys.stdin.read().lstrip("\ufeff")
    elif ref.startswith("@"):
        with open(ref[1:], encoding="utf-8-sig") as fh:
            raw = fh.read()
    elif ref.lstrip().startswith(("{", "[")):
        raw = ref
    else:
        with open(ref, encoding="utf-8-sig") as fh:
            raw = fh.read()
    plan = json.loads(raw)
    extra = plan if isinstance(plan, dict) else {}
    tokens = extra.get("argv") if isinstance(plan, dict) else plan
    if not isinstance(tokens, list) or not tokens or not all(isinstance(x, str) for x in tokens):
        raise ValueError("plan 需为字符串 argv 数组，或含非空 argv 字符串数组的对象")
    return tokens, extra


def cmd_edit(argv):
    if not argv:
        return _fail("用法: office.py edit FILE <op>...（op 列表: office.py api edit）")
    file = argv[0]
    fmt = _need_file(file)
    out, verify, tokens = None, True, []
    plan_ref, snapshot, dry_run = None, None, False
    i = 1
    while i < len(argv):
        a = argv[i]
        if a in ("-o", "--out"):
            out = argv[i + 1]; i += 2
        elif a == "--no-verify":
            verify = False; i += 1
        elif a == "--from":
            plan_ref = argv[i + 1]; i += 2
        elif a == "--snapshot":
            snapshot = argv[i + 1]; i += 2
        elif a == "--dry-run":
            dry_run = True; i += 1
        else:
            tokens.append(a); i += 1
    try:
        if plan_ref is not None:
            plan_tokens, extra = _load_edit_plan(plan_ref)
            tokens = plan_tokens + tokens
            if snapshot is None:
                snapshot = extra.get("snapshot")
            if out is None:
                out = extra.get("output")
            if "verify" in extra and "--no-verify" not in argv:
                verify = bool(extra["verify"])
        ops = _split_ops(fmt, tokens)
        if not ops:
            raise ValueError("至少需要一个编辑操作；可用操作见 office.py api edit")
        cmds = [_op_to_cmd(fmt, op) for op in ops]
    except (OSError, ValueError) as e:
        return _fail(str(e))
    out = out or _auto_out(file)
    if os.path.abspath(out) == os.path.abspath(file):
        out = _auto_out(file)
    ext = os.path.splitext(file)[1]
    try:
        with _state.lock_files([file, out]):
            actual = _state.snapshot(file)
            if snapshot and not actual["sha256"].startswith(str(snapshot).lower()):
                return _fail("snapshot 不匹配: 当前快照 %s（请重新获取 snapshot 后重试）" % actual["snapshot"])
            if dry_run:
                print(json.dumps({"ok": True, "dryRun": True, "file": file, "fmt": fmt,
                                  "snapshot": actual["snapshot"], "output": out,
                                  "ops": [op["flag"] for op in ops]},
                                 ensure_ascii=False, separators=(",", ":")))
                return 0
            tmpdir = tempfile.mkdtemp(prefix="office_edit_")
            cur = file
            try:
                for idx, (script, args) in enumerate(cmds):
                    nxt = os.path.join(tmpdir, "s%02d%s" % (idx, ext))
                    if script.endswith("_editor.py"):
                        args = ["--no-backup"] + args + ["-i", cur, "-o", nxt]
                    else:  # docx_pro.py: 位置参数 docx 在子命令之后
                        args = [args[0], cur, "-o", nxt] + args[1:]
                    res = _run(script, args, capture=True)
                    if res.returncode != 0:
                        _print_child(res)
                        return res.returncode or 1
                    cur = nxt
                _backup.backup_file(file)
                _state.atomic_publish(cur, out)
            finally:
                shutil.rmtree(tmpdir, ignore_errors=True)
    except (OSError, RuntimeError) as e:
        return _fail(str(e))
    return _done(out, "%d ops" % len(ops), verify)


# ---------------------------------------------------------------- replace

def _load_pairs(args_find, args_to, map_arg):
    pairs = list(zip(args_find, args_to))
    if map_arg:
        if os.path.isfile(map_arg):
            with open(map_arg, encoding="utf-8-sig") as f:
                data = json.load(f)
        else:
            data = json.loads(map_arg)
        if isinstance(data, dict):
            pairs += list(data.items())
        elif data and isinstance(data[0], dict):
            pairs += [(d["find"], d["to"]) for d in data]
        else:
            pairs += [(a, b) for a, b in data]
    return pairs


def cmd_replace(argv):
    if not argv:
        return _fail("用法: office.py replace FILE -f 旧 -t 新 [--apply]")
    file = argv[0]
    fmt = _need_file(file)
    find, to, map_arg = [], [], None
    regex = scope = sheet = snapshot = None
    icase = apply = False
    out = None
    i = 1
    while i < len(argv):
        a = argv[i]
        if a in ("-f", "--find"):
            find.append(argv[i + 1]); i += 2
        elif a in ("-t", "--to"):
            to.append(argv[i + 1]); i += 2
        elif a == "--map":
            map_arg = argv[i + 1]; i += 2
        elif a == "--regex":
            regex = True; i += 1
        elif a == "--scope":
            scope = argv[i + 1]; i += 2
        elif a == "--sheet":
            sheet = argv[i + 1]; i += 2
        elif a == "--snapshot":
            snapshot = argv[i + 1]; i += 2
        elif a == "--ignore-case":
            icase = True; i += 1
        elif a == "--apply":
            apply = True; i += 1
        elif a == "--dry-run":
            i += 1
        elif a in ("-o", "--out"):
            out = argv[i + 1]; i += 2
        else:
            return _fail("replace 未知参数 " + a)
    try:
        pairs = _load_pairs(find, to, map_arg)
    except Exception as e:  # noqa: BLE001
        return _fail("--map 解析失败: %s" % e)
    if not pairs:
        return _fail("需要通过 -f/-t 或 --map 提供替换对")
    if sheet is not None and fmt != "xlsx":
        return _fail("--sheet 仅用于 xlsx；pptx 用 --scope")
    if icase and fmt != "pptx":
        return _fail("--ignore-case 仅用于 pptx")
    if regex and fmt != "docx":
        return _fail("%s 不支持 --regex（仅 docx 支持）" % fmt)
    out = out or _auto_out(file)
    if os.path.abspath(out) == os.path.abspath(file):
        out = _auto_out(file)
    try:
        with _state.lock_files([file, out]):
            actual = _state.snapshot(file)
            if snapshot and not actual["sha256"].startswith(str(snapshot).lower()):
                return _fail("snapshot 不匹配: 当前快照 %s（请重新获取 snapshot 后重试）" % actual["snapshot"])
            if not apply:
                print("snapshot: " + actual["snapshot"])
            if apply:
                _backup.backup_file(file)
            if fmt == "docx":
                args = ["replace", file, "-o", out]
                for a, b in pairs:
                    args += ["-f", a, "-t", b]
                if regex:
                    args.append("--regex")
                if scope:
                    args += ["--scope", scope]
                if not apply:
                    args.append("--dry-run")
                res = _run("docx_pro.py", args, capture=True)
                if res.returncode != 0:
                    _print_child(res)
                    return res.returncode or 1
                _print_child(res, tail=30)
            else:
                tmpdir = tempfile.mkdtemp(prefix="office_rep_")
                cur = file
                try:
                    for idx, (a, b) in enumerate(pairs):
                        nxt = os.path.join(tmpdir, "r%02d%s" % (idx, os.path.splitext(file)[1]))
                        if fmt == "pptx":
                            args = ["--no-backup", "replace", "-i", cur, "-o", nxt,
                                    "--old", a, "--new", b]
                            if scope:
                                args += ["--scope", scope]
                            if icase:
                                args.append("--ignore-case")
                        else:
                            args = ["--no-backup", "batch-replace", "-i", cur, "-o", nxt,
                                    "--old", a, "--new", b]
                            if sheet or scope:
                                args += ["--sheet", sheet or scope]
                        if not apply:
                            args.append("--dry-run")
                        res = _run("pptx_editor.py" if fmt == "pptx" else "xlsx_editor.py",
                                   args, capture=True)
                        if res.returncode != 0:
                            _print_child(res)
                            return res.returncode or 1
                        if not apply:
                            _print_child(res, tail=30)
                        else:
                            cur = nxt
                    if apply:
                        if not os.path.exists(cur):
                            print("未命中：0 处（未生成输出文件）")
                            return 0
                        _state.atomic_publish(cur, out)
                finally:
                    shutil.rmtree(tmpdir, ignore_errors=True)
    except (OSError, RuntimeError) as e:
        return _fail(str(e))
    if not apply:
        print("dry-run 完成；确认无误后添加 --apply 写入文件")
        return 0
    return _done(out, "%d 对替换" % len(pairs))


# ---------------------------------------------------------------- convert / 其余

def cmd_convert(argv):
    if len(argv) < 2:
        return _fail("用法: office.py convert IN OUT（md<->docx）")
    src, out = argv[0], argv[1]
    si, so = os.path.splitext(src)[1].lower(), os.path.splitext(out)[1].lower()
    rest = argv[2:]
    if si == ".md" and so == ".docx":
        res = _run("docx_pro.py", ["from-md", src, "-o", out] + rest, capture=True)
    elif si == ".docx" and so == ".md":
        res = _run("docx_pro.py", ["to-md", src, "-o", out] + rest, capture=True)
    else:
        return _fail("convert 仅支持 .md->.docx 与 .docx->.md（其他转换请使用 create/edit）")
    if res.returncode != 0:
        _print_child(res)
        return res.returncode or 1
    return _done(out, "convert")


def cmd_verify(argv):
    return _run("verify.py", argv).returncode if argv else _fail("用法: office.py verify FILE...")


def cmd_diff(argv):
    if len(argv) < 2:
        return _fail("用法: office.py diff OLD NEW [--limit N] [--sheet S]")
    old, new = argv[0], argv[1]
    limit, sheet = 50, None
    i = 2
    try:
        while i < len(argv):
            if argv[i] == "--limit":
                limit = max(1, int(argv[i + 1])); i += 2
            elif argv[i] == "--sheet":
                sheet = argv[i + 1]; i += 2
            else:
                return _fail("diff 未知参数 " + argv[i])
    except (IndexError, ValueError):
        return _fail("diff 参数无效")
    try:
        result = _observe.diff_documents(old, new, limit=limit, sheet=sheet)
    except Exception as e:  # noqa: BLE001
        return _fail("diff 失败: %s" % e)
    result = {"ok": True, "v": 1, "old": old, "new": new, **result}
    print(json.dumps(result, ensure_ascii=False, separators=(",", ":")))
    return 0


def cmd_render(argv):
    if not argv:
        return _fail("用法: office.py render FILE [--outdir D] [--dpi N]")
    return _run("render_preview.py", ["-i", argv[0]] + argv[1:]).returncode


def cmd_doctor(argv):
    return _run("doctor.py", argv).returncode


def cmd_schema(argv):
    return _run("docx_pro.py", ["schema"] + argv).returncode


def cmd_tool(argv):
    if not argv:
        print("可用脚本: " + ", ".join(sorted(
            f for f in os.listdir(HERE) if f.endswith((".py", ".js")))))
        return 0
    return _run(os.path.basename(argv[0]), argv[1:]).returncode


def _lock_output(func, index):
    """为目标文件参数加锁，覆盖 create/convert 等仍直接写输出的命令。"""
    def wrapped(argv):
        if len(argv) <= index:
            return func(argv)
        try:
            with _state.lock_files([argv[index]]):
                return func(argv)
        except (OSError, RuntimeError) as e:
            return _fail(str(e))
    return wrapped


cmd_create = _lock_output(cmd_create, 0)
cmd_convert = _lock_output(cmd_convert, 1)


VERBS = {
    "api": cmd_api, "guide": cmd_guide, "read": cmd_read, "create": cmd_create,
    "edit": cmd_edit, "replace": cmd_replace, "convert": cmd_convert, "diff": cmd_diff,
    "verify": cmd_verify, "render": cmd_render, "doctor": cmd_doctor,
    "schema": cmd_schema, "tool": cmd_tool,
}


def main():
    ensure_utf8_console()
    argv = [("--height" if a == "--h" else a) for a in sys.argv[1:]]
    if not argv or argv[0] in ("-h", "--help", "help"):
        return cmd_api([])
    verb, rest = argv[0], argv[1:]
    if verb in VERBS:
        return VERBS[verb](rest)
    if verb in ("docx", "pptx", "xlsx", "excel", "ppt", "word", "powerpoint"):
        print("旧式入口已合并：可通过 office.py api 查看动词；单个旧命令可通过 office.py tool <script> 调用",
              file=sys.stderr)
        return 2
    print("未知动词 %r；可通过 office.py api 查看全部动词" % verb, file=sys.stderr)
    return 2


if __name__ == "__main__":
    try:
        sys.exit(main())
    except BrokenPipeError:
        sys.exit(0)
