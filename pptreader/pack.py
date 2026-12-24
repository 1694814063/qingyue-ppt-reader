# -*- coding: utf-8 -*-
# 轻阅 · PPT 阅读器 —— 把 PPTX 转成双击即放映的离线 HTML
# Copyright © 2026 1694814063
#
# 本程序是自由软件：你可以依据自由软件基金会发布的 GNU Affero 通用公共许可证
# 第 3 版（或你选择的任何更新版本）重新分发和／或修改它。本程序按“原样”提供，
# 不附带任何担保；甚至不附带适销性或特定用途适用性的默示担保。详见 LICENSE。
# 完整条款：<https://www.gnu.org/licenses/agpl-3.0.html>

"""把转换好的文件夹打成一个包。

为什么要有这个：转出来的目录里通常有几千个碎文件（图片、音视频、字体），
往 U 盘里拷的时候每个文件都要单独一次目录项写入 + 一次寻道，
小文件越多速度越飘，卡在几 MB/s 是常态。
打成**一个不压缩的 zip**（`zip-store`）体积几乎不变，但文件数变 1，
U 盘就变成顺序写入，速度稳定、总时间明显更短。

只用标准库：zipfile / tarfile；7z 走本机已装的 7-Zip（没有就不用这条路）。
"""
from __future__ import annotations

import os
import shutil
import subprocess
import tarfile
import time
import zipfile

# 格式标识 -> 界面上的说明
FORMATS = {
    "zip-store": "zip（不压缩：体积不变，拷 U 盘最快最稳）",
    "zip": "zip（压缩：传网盘更小，打包慢一些）",
    "targz": "tar.gz（Mac / Linux 原生能解）",
    "7z": "7z（压缩比最高，需要本机装 7-Zip）",
}

# 界面下拉框里显示的顺序
ORDER = ("zip-store", "zip", "targz", "7z")


class PackError(Exception):
    """打包失败（调用方负责降级成一句提示，不要打断转换结果）。"""


def seven_zip():
    """找本机的 7-Zip 可执行文件；找不到返回 None。"""
    for name in ("7z.exe", "7z", "7za.exe", "7za"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\7-Zip\7z.exe",
              r"C:\Program Files (x86)\7-Zip\7z.exe",
              "/usr/bin/7z", "/usr/bin/7za", "/usr/local/bin/7z"):
        if os.path.isfile(p):
            return p
    return None


def is_available(fmt):
    """这个格式现在能不能用（7z 要看本机有没有装）。"""
    if fmt == "7z":
        return seven_zip() is not None
    return fmt in FORMATS


def human(n):
    if n >= 1073741824:
        return "%.2f GB" % (n / 1073741824.0)
    return "%.1f MB" % (n / 1048576.0)


def _default_out(src_dir, fmt):
    base = os.path.basename(src_dir.rstrip("\\/")) or "输出"
    ext = {"zip-store": ".zip", "zip": ".zip", "targz": ".tar.gz", "7z": ".7z"}[fmt]
    return os.path.join(os.path.dirname(os.path.abspath(src_dir)), base + ext)


def _walk_files(src_dir):
    """稳定顺序地列出所有文件（相对路径），顺便统计总量。"""
    out = []
    total = 0
    for dirpath, dirnames, files in os.walk(src_dir):
        dirnames.sort()
        for f in sorted(files):
            full = os.path.join(dirpath, f)
            try:
                n = os.path.getsize(full)
            except OSError:
                continue
            rel = os.path.relpath(full, src_dir)
            out.append((full, rel, n))
            total += n
    return out, total


def pack(src_dir, fmt="zip-store", out_path=None, level=6, progress=None,
         cancel=None):
    """把 src_dir 打成一个包。

    参数
        fmt       : FORMATS 里的键
        out_path  : 输出路径，默认放在 src_dir 同级的 `名字.zip`
        level     : 压缩级别（zip 1-9，targz 1-9；zip-store 忽略）
        progress  : 回调 progress(text)
        cancel    : 可调用对象，返回 True 则中止并删除半成品

    返回 (包路径, 字节数, 用时秒)。失败抛 PackError。
    """
    say = progress or (lambda *a, **k: None)
    if fmt not in FORMATS:
        raise PackError("不认识的打包格式：%s" % fmt)
    if not os.path.isdir(src_dir):
        raise PackError("没有这个文件夹：%s" % src_dir)

    out_path = out_path or _default_out(src_dir, fmt)
    out_path = os.path.abspath(out_path)
    root = os.path.basename(src_dir.rstrip("\\/")) or "输出"
    files, total = _walk_files(src_dir)
    if not files:
        raise PackError("这个文件夹是空的，没什么可打包")
    if os.path.abspath(os.path.dirname(out_path)) == os.path.abspath(src_dir):
        raise PackError("包不能放在被压缩的文件夹里面，换一个输出位置")

    t0 = time.time()
    say("打包中：%d 个文件，共 %s…" % (len(files), human(total)))

    try:
        if fmt == "7z":
            exe = seven_zip()
            if not exe:
                raise PackError("本机没装 7-Zip，用不了 7z，换成 zip 吧")
            mode = {1: "-mx=1", 3: "-mx=3", 6: "-mx=5", 9: "-mx=9"}.get(level, "-mx=5")
            cmd = [exe, "a", mode, "-bso0", "-bsp0", out_path, src_dir]
            proc = subprocess.run(cmd, capture_output=True)
            if proc.returncode != 0:
                detail = (proc.stderr or b"").decode("utf-8", "ignore").strip()
                raise PackError("7-Zip 打包失败：%s" % (detail or proc.returncode))
        elif fmt == "targz":
            with tarfile.open(out_path, "w:gz", compresslevel=max(1, min(9, level))) as tf:
                for i, (full, rel, _) in enumerate(files):
                    if cancel and cancel():
                        raise PackError("已取消打包")
                    tf.add(full, arcname=os.path.join(root, rel))
                    if i % 200 == 0:
                        say("打包中：%d/%d" % (i + 1, len(files)))
        else:
            stored = (fmt == "zip-store")
            comp = zipfile.ZIP_STORED if stored else zipfile.ZIP_DEFLATED
            with zipfile.ZipFile(out_path, "w", comp, allowZip64=True) as zf:
                for i, (full, rel, _) in enumerate(files):
                    if cancel and cancel():
                        raise PackError("已取消打包")
                    info = zipfile.ZipInfo.from_file(full, os.path.join(root, rel))
                    info.compress_type = comp
                    if not stored:
                        # compresslevel 只对 deflate 生效；不同 Python 版本写法不同，兜底 try
                        try:
                            info._compresslevel = max(1, min(9, level))
                        except Exception:
                            pass
                    with open(full, "rb") as src, zf.open(info, "w") as dst:
                        shutil.copyfileobj(src, dst, 1024 * 512)
                    if i % 200 == 0:
                        say("打包中：%d/%d" % (i + 1, len(files)))
    except PackError:
        _remove(out_path)
        raise
    except Exception as exc:
        _remove(out_path)
        raise PackError("打包出错：%s" % exc)

    if cancel and cancel():
        _remove(out_path)
        raise PackError("已取消打包")

    size = os.path.getsize(out_path)
    sec = time.time() - t0
    return out_path, size, sec


def _remove(path):
    try:
        if os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass
