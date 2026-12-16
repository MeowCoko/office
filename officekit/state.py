# -*- coding: utf-8 -*-
"""可复用的文件快照、缓存、原子发布与目标文件锁。"""
from __future__ import annotations

import contextlib
import hashlib
import json
import os
import shutil
import tempfile
import time
from pathlib import Path

CACHE_SCHEMA = 1


def state_dir() -> Path:
    root = os.environ.get("OFFICE_STATE_DIR")
    return Path(root) if root else Path(tempfile.gettempdir()) / "office-skill"


def sha256_file(path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def snapshot(path) -> dict:
    p = Path(path)
    digest = sha256_file(p)
    return {"snapshot": digest[:16], "sha256": digest}


def _atomic_write(path: Path, data: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".%s." % path.name, suffix=".tmp", dir=str(path.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(data)
        os.replace(tmp, path)
    finally:
        try:
            os.unlink(tmp)
        except FileNotFoundError:
            pass


def atomic_write_json(path, value) -> None:
    _atomic_write(Path(path), json.dumps(value, ensure_ascii=False, separators=(",", ":")))


def _cache_file(group: str, key: str) -> Path:
    digest = hashlib.sha256(str(key).encode("utf-8")).hexdigest()
    return state_dir() / "cache" / group / (digest + ".json")


def cache_get(group: str, key: str):
    path = _cache_file(group, key)
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(value, dict) and value.get("schema") == CACHE_SCHEMA:
            return value.get("value")
    except (OSError, ValueError):
        pass
    return None


def cache_set(group: str, key: str, value, keep: int = 200) -> None:
    path = _cache_file(group, key)
    _atomic_write(path, json.dumps({"schema": CACHE_SCHEMA, "value": value},
                                  ensure_ascii=False, separators=(",", ":")))
    files = sorted(path.parent.glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
    for old in files[keep:]:
        try:
            old.unlink()
        except OSError:
            pass


def atomic_publish(src, dst) -> None:
    """将临时产物复制到目标目录后原子替换目标文件。"""
    dst = Path(dst)
    fd, tmp = tempfile.mkstemp(prefix=".%s." % dst.name, suffix=".tmp", dir=str(dst.parent))
    os.close(fd)
    try:
        shutil.copy2(src, tmp)
        os.replace(tmp, dst)
    finally:
        try:
            os.unlink(tmp)
        except FileNotFoundError:
            pass


def _lock_path(path: Path) -> Path:
    return path.parent / (".%s.office.lock" % path.name)


@contextlib.contextmanager
def lock_files(paths, timeout: float = 30.0, stale_after: float = 1800.0):
    """按路径排序后获取独占锁，避免多进程同时改写同一文件。"""
    targets = sorted({Path(p).resolve() for p in paths if p}, key=str)
    acquired = []
    started = time.monotonic()
    try:
        for target in targets:
            lock = _lock_path(target)
            while True:
                try:
                    fd = os.open(str(lock), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                    with os.fdopen(fd, "w", encoding="utf-8") as fh:
                        fh.write("%d %f" % (os.getpid(), time.time()))
                    acquired.append(lock)
                    break
                except FileExistsError:
                    try:
                        if time.time() - lock.stat().st_mtime > stale_after:
                            lock.unlink(missing_ok=True)
                            continue
                    except OSError:
                        pass
                    if time.monotonic() - started >= timeout:
                        raise RuntimeError("目标文件正被其他任务写入: %s" % target)
                    time.sleep(0.1)
        yield
    finally:
        for lock in reversed(acquired):
            try:
                lock.unlink(missing_ok=True)
            except OSError:
                pass
