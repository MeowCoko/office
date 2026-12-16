# -*- coding: utf-8 -*-
"""LibreOffice 集成（统一实现）。

封装以下能力的公共实现：
- 隔离 profile 池（按 plain/recalc 分池复用，减少冷启动开销；并发安全见 make_profile）
- 强制 OOXML 全量重算的 registrymodifications.xcu（xlsx 渲染与重算需要，
  LibreOffice 默认对 xlsx 保留陈旧缓存值）
- headless 转换与 PDF 逐页栅格化
"""
import os
import shutil
import subprocess
import tempfile
import time
import uuid
from pathlib import Path

# 预置 profile：强制 LibreOffice 载入 OOXML 时全量重算
FORCE_RECALC_XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load">
  <prop oor:name="OOXMLRecalcMode" oor:op="fuse">
   <value>0</value>
  </prop>
 </item>
</oor:items>
"""

SUPPORTED_EXT = {
    ".docx", ".doc", ".pptx", ".ppt", ".xlsx", ".xlsm", ".xls",
    ".odt", ".odp", ".ods", ".rtf", ".csv",
}

# LibreOffice 对无法识别的输入会按纯文本静默渲染，因此先执行完整性预检
_OOXML_MAGIC_ENTRY = {
    ".docx": "word/document.xml",
    ".pptx": "ppt/presentation.xml",
    ".xlsx": "xl/workbook.xml",
}


def _profile_uri(profile):
    # Windows 下必须转成合法 file URI（反斜杠路径会导致 soffice 失败）
    return "file:///" + os.path.abspath(str(profile)).replace(os.sep, "/")


# ---------------------------------------------------------------- profile 池
# profile 池化：按用途（plain / recalc）分池复用，避免 soffice 重复执行
# 字体与注册表初始化。并发安全：每个 profile 同一时刻最多一个 soffice 实例
# （使用 O_EXCL 锁文件；进程被强制终止遗留的锁按 mtime 过期回收）。
# 转换失败或超时的 profile 视为可能损坏并弃用，下次转换时重新创建。
POOL_ROOT = Path(tempfile.gettempdir()) / "office_skill_lo_pool"
POOL_MAX_FREE = 8        # 每种 flavor 最多保留的空闲 profile 数
LOCK_STALE_SEC = 900     # 锁文件 15 分钟无更新视为残留


def _write_recalc_xcu(profile: Path):
    user = profile / "user"
    user.mkdir(parents=True, exist_ok=True)
    xcu = user / "registrymodifications.xcu"
    if not xcu.exists() or "OOXMLRecalcMode" not in xcu.read_text(
            encoding="utf-8", errors="ignore"):
        xcu.write_text(FORCE_RECALC_XCU, encoding="utf-8")


def _acquire_lock(d: Path):
    fd = os.open(str(d / "inuse.lock"), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    os.close(fd)


def _checkout_profile(force_recalc: bool) -> Path:
    """取一个空闲 profile（无空闲则新建）。flavor 分池防止配置交叉污染。"""
    flavor = "recalc" if force_recalc else "plain"
    root = POOL_ROOT / flavor
    root.mkdir(parents=True, exist_ok=True)
    now = time.time()
    for d in sorted(root.glob("p_*")):
        lock = d / "inuse.lock"
        try:
            if lock.exists() and now - lock.stat().st_mtime > LOCK_STALE_SEC:
                lock.unlink()                      # 陈旧锁回收
            _acquire_lock(d)
        except (FileExistsError, OSError):
            continue                               # 被其他进程占用/已损坏
        if force_recalc:
            _write_recalc_xcu(d)                   # soffice 退出可能覆写，确保在场
        return d
    d = root / ("p_" + uuid.uuid4().hex[:10])
    d.mkdir(parents=True, exist_ok=True)
    try:
        _acquire_lock(d)
    except FileExistsError:
        pass
    if force_recalc:
        _write_recalc_xcu(d)
    _trim_pool(root)
    return d


def _trim_pool(root: Path):
    """空闲 profile 超量时删除最旧的（占用中的不动）。"""
    frees = [d for d in sorted(root.glob("p_*")) if not (d / "inuse.lock").exists()]
    for d in frees[:max(0, len(frees) - POOL_MAX_FREE)]:
        shutil.rmtree(d, ignore_errors=True)


def _release_profile(profile: Path, poisoned=False):
    try:
        if poisoned:
            shutil.rmtree(profile, ignore_errors=True)   # 失败的 profile 直接弃用
        else:
            (Path(profile) / "inuse.lock").unlink(missing_ok=True)
    except OSError:
        pass


def make_profile(purpose="work", force_recalc=False) -> Path:
    """取得一个 LO profile（池化复用，见模块头注释）。

    purpose 仅保留旧调用兼容（recalc/convert 等），实际 flavor 由
    force_recalc 决定。用完必须 release_profile() 归还；转换失败时
    release_profile(p, poisoned=True) 弃用。
    """
    return _checkout_profile(force_recalc)


def release_profile(profile, poisoned=False):
    """归还 profile 到池；poisoned=True 时删除（可能已损坏）。"""
    _release_profile(Path(profile), poisoned=poisoned)


def run(cmd, timeout):
    return subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)


def precheck_document(src):
    """渲染/重算前快速完整性检查：合法 zip 且含关键部件，否则早失败。"""
    import zipfile
    src = Path(src)
    magic = _OOXML_MAGIC_ENTRY.get(src.suffix.lower())
    if magic is None:  # 旧版 .doc/.ppt/.xls 为 OLE2 容器，跳过
        return
    if not zipfile.is_zipfile(src):
        raise RuntimeError(
            f"{src.name} 不是合法的 OOXML 包（zip 结构损坏），"
            "LibreOffice 会将其按纯文本渲染，已提前终止")
    with zipfile.ZipFile(src) as zf:
        names = zf.namelist()
    if magic not in names:
        raise RuntimeError(
            f"{src.name} 缺少关键部件 {magic}，文件可能已损坏或不是有效的 "
            f"{src.suffix} 文档")


def ensure_tools():
    if shutil.which("soffice") is None:
        raise RuntimeError("未找到 LibreOffice (soffice)。请安装: apt install libreoffice")
    if shutil.which("pdftoppm") is None:
        raise RuntimeError("未找到 pdftoppm。请安装: apt install poppler-utils")


def _scan_dir(d, prefix, suffix):
    """列出 d 下以 prefix 开头、suffix 结尾的文件（字典序）。

    不用 glob：文件名可能含 [ ] * ? 等元字符，glob 会误匹配或抛 ValueError。
    """
    try:
        names = os.listdir(d)
    except (FileNotFoundError, NotADirectoryError):
        return []
    return sorted(Path(d) / n for n in names
                  if n.startswith(prefix) and n.endswith(suffix))


def to_format(src, fmt, outdir, timeout=180, force_recalc=False):
    """soffice headless 转换为指定格式（pdf/xlsx/...）。返回输出文件路径。

    force_recalc=True 时使用强制重算 profile（xlsx 回写缓存值必须）。
    profile 从池中取出复用；失败/超时弃用（防损坏 profile 污染后续转换）。
    """
    soffice_bin = shutil.which("soffice")
    if soffice_bin is None:
        raise RuntimeError("未找到 LibreOffice (soffice)。请安装: apt install libreoffice")
    src = Path(src).resolve()
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    profile = make_profile("convert", force_recalc=force_recalc)
    failed = False
    try:
        try:
            proc = run([
                soffice_bin, "--headless", "--norestore", "--nologo",
                f"-env:UserInstallation={_profile_uri(profile)}",
                "--convert-to", fmt, "--outdir", str(outdir), str(src),
            ], timeout)
        except subprocess.TimeoutExpired:
            failed = True   # 进程被终止，profile 状态未知，弃用
            raise RuntimeError(f"LibreOffice 转换超时（>{timeout}s）")
        # 优先取 <同名>.<fmt>，否则任意 <fmt> 文件（LO 输出名 = 输入名 + 新后缀）
        outs = _scan_dir(outdir, src.stem + ".", "." + fmt) \
            or _scan_dir(outdir, "", "." + fmt)
        if not outs:
            # 仅在返回成功但无输出时视为可疑；LibreOffice 明确报错退出（rc!=0，
            # 如格式不支持）属于用户级错误，profile 状态正常，可归还复用
            failed = (proc.returncode == 0)
            detail = (proc.stderr or proc.stdout or "").strip()[-300:]
            raise RuntimeError(f"LibreOffice 转换 {fmt} 失败: {detail or '未知原因'}")
        return outs[0]
    finally:
        release_profile(profile, poisoned=failed)


def to_pdf(src, outdir, timeout=180):
    return to_format(src, "pdf", outdir, timeout)


def pdf_to_pngs(pdf, outdir, prefix, dpi=110, timeout=180, first=None, last=None):
    """PDF -> 逐页 PNG，返回按页码排序的路径列表。

    first/last 指定页码范围（从 1 开始，包含端点，对应 pdftoppm -f/-l），
    verify 两遍渲染时用于仅重渲可疑页，避免整本重新栅格化。
    """
    if shutil.which("pdftoppm") is None:
        raise RuntimeError("未找到 pdftoppm。请安装: apt install poppler-utils")
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    stem = outdir / prefix
    cmd = ["pdftoppm", "-png", "-r", str(dpi)]
    if first is not None:
        cmd += ["-f", str(int(first))]
    if last is not None:
        cmd += ["-l", str(int(last))]
    cmd += [str(pdf), str(stem)]
    run(cmd, timeout)
    # pdftoppm 输出固定为 <前缀>-<页码>.png；用 listdir 扫描避开 glob 元字符
    pages = sorted(_scan_dir(outdir, prefix + "-", ".png"), key=_page_num)
    return pages


def _page_num(p: Path) -> int:
    """从 '前缀-12.png' 中提取页码用于数值排序。"""
    tail = Path(p).stem.rsplit("-", 1)[-1]
    try:
        return int(tail)
    except ValueError:
        return 0


def render_document(input_path, outdir, dpi=110, timeout=120):
    """渲染主流程：文档 -> PDF -> PNG 列表。失败抛 RuntimeError。

    docx 按页、pptx 按幻灯片、xlsx 按打印分页；
    公式在渲染图中显示最新计算值（强制重算 profile）。
    """
    src = Path(input_path).resolve()
    if not src.exists():
        raise RuntimeError(f"输入文件不存在: {src}")
    if src.suffix.lower() not in SUPPORTED_EXT:
        raise RuntimeError(
            f"不支持的格式: {src.suffix}。支持: {', '.join(sorted(SUPPORTED_EXT))}")
    precheck_document(src)
    ensure_tools()

    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    # 清理同前缀旧图，避免上次渲染的多余页面残留（listdir 扫描，避开 glob 元字符）
    for old in _scan_dir(outdir, src.stem + "-", ".png"):
        old.unlink()

    # 不能直接转为 PNG：docx 仅输出首页、pptx 仅输出第一张，必须先经 PDF
    # PDF 为中间产物，写入独立临时目录并在 finally 中清理，避免临时文件残留
    pdf_dir = tempfile.mkdtemp(prefix="lo_render_")
    try:
        pdf = to_format(src, "pdf", pdf_dir,
                        timeout=timeout, force_recalc=True)
        pages = pdf_to_pngs(pdf, outdir, src.stem, dpi=dpi, timeout=timeout)
    except subprocess.TimeoutExpired:
        raise RuntimeError(f"渲染超时（>{timeout}s）。可尝试 --timeout 加大或减小 --dpi")
    finally:
        shutil.rmtree(pdf_dir, ignore_errors=True)

    if not pages:
        raise RuntimeError("PDF 已生成但未得到任何 PNG（请检查 poppler-utils 安装）")
    return pages
