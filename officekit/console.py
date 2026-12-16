# -*- coding: utf-8 -*-
"""控制台编码兼容处理。

中文 Windows 终端通常使用 GBK：保留终端原编码以确保中文正常显示，
同时启用 errors=replace，避免个别字符触发 UnicodeEncodeError 导致脚本中断。
所有 CLI 入口在 main() 开头调用一次 ensure_utf8_console() 即可。
"""
import io
import sys


def ensure_utf8_console():
    for name in ("stdout", "stderr"):
        stream = getattr(sys, name, None)
        if stream is None or not hasattr(stream, "buffer"):
            continue
        try:
            enc = stream.encoding or "utf-8"
            setattr(sys, name, io.TextIOWrapper(
                stream.buffer, encoding=enc, errors="replace"))
        except Exception:
            pass
