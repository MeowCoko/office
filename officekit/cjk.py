# -*- coding: utf-8 -*-
"""CJK 字体探测（统一实现）。

渲染中文前确认可用 CJK 字体；缺失时向 doctor 与渲染器提供明确信号，
避免生成中文显示为方框的预览图。
"""
import os
import shutil
import subprocess

CJK_FONT_CANDIDATES = [
    "Noto Sans CJK SC", "Noto Sans CJK TC", "Noto Sans CJK JP",
    "Source Han Sans SC", "Source Han Sans CN", "WenQuanYi Zen Hei",
    "WenQuanYi Micro Hei", "Microsoft YaHei", "SimHei", "SimSun",
]


def pick_cjk_font():
    """返回第一个可用的 CJK 字体族名；找不到时返回 None。

    Windows 默认无 fc-list，CJK 字体文件位于 C:\\Windows\\Fonts，
    此时回退到已知 CJK 族名。
    """
    if not shutil.which("fc-list"):
        if os.name == "nt":
            return "Microsoft YaHei"
        return None
    try:
        out = subprocess.run(["fc-list", "family"], capture_output=True,
                             text=True, timeout=20).stdout
    except Exception:  # noqa: BLE001
        return None
    low = out.lower()
    for f in CJK_FONT_CANDIDATES:
        if f.lower() in low:
            return f
    # 回退：使用任意可用的 zh 字体
    try:
        zh = subprocess.run(["fc-list", ":lang=zh", "family"], capture_output=True,
                            text=True, timeout=20).stdout
        first = [ln.strip() for ln in zh.splitlines() if ln.strip()]
        return first[0].split(",")[0] if first else None
    except Exception:  # noqa: BLE001
        return None


def font_warning() -> str:
    """返回渲染器可复用的告警文案；存在可用字体时返回空字符串。"""
    font = pick_cjk_font()
    if font is None:
        return ("WARNING: no CJK font detected; Chinese text may render as "
                "boxes. Run doctor.py and install Noto Sans CJK.")
    return ""
