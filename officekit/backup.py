# -*- coding: utf-8 -*-
"""统一 .bak 备份。

写操作先对输入做 .bak 备份（CLI 以 --no-backup 关闭）。备份是写入前置条件；
失败默认抛出 RuntimeError，避免在无恢复副本时继续修改。
"""
import os
import shutil
import tempfile
from pathlib import Path


def backup_file(path, logger=None) -> "Path | None":
    """为 path 原子创建 path.bak；创建失败抛出 RuntimeError。

    文件不存在返回 None。同名旧备份在成功替换时才被覆盖。
    """
    p = Path(path)
    if not p.exists():
        return None
    bak = p.with_suffix(p.suffix + ".bak")
    fd, tmp = tempfile.mkstemp(prefix=".%s." % bak.name, suffix=".tmp", dir=str(p.parent))
    os.close(fd)
    try:
        shutil.copy2(p, tmp)
        os.replace(tmp, bak)
        if logger:
            logger.info(f"已备份至: {bak}")
        return bak
    except Exception as e:
        try:
            os.unlink(tmp)
        except FileNotFoundError:
            pass
        if logger:
            logger.error(f"备份失败: {e}")
        raise RuntimeError(f"无法创建备份 {bak}: {e}") from e
