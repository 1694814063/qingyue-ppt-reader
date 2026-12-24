# -*- coding: utf-8 -*-
# 轻阅 · PPT 阅读器 —— 把 PPTX 转成双击即放映的离线 HTML
# Copyright © 2026 1694814063
#
# 本程序是自由软件：你可以依据自由软件基金会发布的 GNU Affero 通用公共许可证
# 第 3 版（或你选择的任何更新版本）重新分发和／或修改它。本程序按“原样”提供，
# 不附带任何担保；甚至不附带适销性或特定用途适用性的默示担保。详见 LICENSE。
# 完整条款：<https://www.gnu.org/licenses/agpl-3.0.html>

r"""轻阅 · PPT 阅读器 —— 入口。

双击运行会打开图形界面；带参数运行则是命令行模式：
    python pptreader.py 福.pptx
    python pptreader.py 福.pptx --single          # 输出成一个 HTML 文件
    python pptreader.py 福.pptx --no-fonts        # 不内置字体
    python pptreader.py 福.pptx -o D:\out --no-open
    python pptreader.py 福.pptx --pack zip-store   # 顺便打包，拷 U 盘更快
"""
from __future__ import annotations

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)


def cli(argv):
    from pptreader.core import convert, open_reader

    src = None
    out = None
    single = False
    fonts = True
    do_open = True
    media = 40.0
    with_hidden = False
    autoplay = True
    audio_autoplay = False
    pack_fmt = None
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in ("-o", "--out"):
            i += 1
            out = argv[i] if i < len(argv) else None
        elif a == "--single":
            single = True
        elif a == "--no-fonts":
            fonts = False
        elif a == "--no-autoplay":
            autoplay = False
        elif a == "--audio-autoplay":
            audio_autoplay = True
        elif a == "--autoplay":
            autoplay = True
        elif a == "--with-hidden":
            with_hidden = True
        elif a in ("--pack", "--zip"):
            i += 1
            pack_fmt = argv[i] if i < len(argv) else "zip-store"
            if pack_fmt in ("1", ""):
                pack_fmt = "zip-store"
        elif a == "--no-open":
            do_open = False
        elif a in ("--media-limit",):
            i += 1
            try:
                media = float(argv[i])
            except (IndexError, ValueError):
                media = 40.0
        elif a in ("-h", "--help", "/?"):
            print(__doc__)
            return 0
        elif src is None:
            src = a
        i += 1

    if not src:
        print(__doc__)
        return 2
    if not out:
        base = os.path.splitext(os.path.basename(src))[0]
        out = os.path.join(os.path.dirname(os.path.abspath(src)), base + "_阅读版")
    r = convert(src, out, single=single, embed_fonts=fonts,
                media_limit_mb=media, progress=lambda t: print("  " + t),
                with_hidden=with_hidden, autoplay=autoplay,
                audio_autoplay=audio_autoplay, pack_fmt=pack_fmt)
    if not r.ok:
        print("失败：" + r.error)
        return 1
    print("完成：%d 页，%.1f 秒，%.2f MB" % (r.slides, r.seconds, r.size / 1048576.0))
    if r.hidden:
        print("已跳过 %d 页隐藏幻灯片（要一起放加 --with-hidden）" % r.hidden)
    print("视频自动播放：%s（关掉加 --no-autoplay）" % ("开" if autoplay else "关"))
    print("音频自动播放：%s（打开加 --audio-autoplay）"
          % ("开" if audio_autoplay else "关"))
    if r.fonts:
        print("内置字体：" + "、".join(r.fonts))
    if r.anim_steps or r.anim_pages:
        print("还原动画：%d 页切换 / %d 个入场步骤" % (r.anim_pages, r.anim_steps))
    for w in r.warnings:
        print("提示：" + w)
    print("输出：" + r.html_path)
    if r.pack_path:
        print("打包：" + r.pack_path)
    if do_open:
        open_reader(r.html_path)
    return 0


def main():
    args = [a for a in sys.argv[1:] if a.strip()]
    if args:
        sys.exit(cli(args))
    from pptreader.gui import run
    run()


if __name__ == "__main__":
    main()
