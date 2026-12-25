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
    python pptreader.py 福.pptx --fonts free      # 字体策略：all / free / off
    python pptreader.py 福.pptx --no-fonts        # 不内置字体（等于 --fonts off）
    python pptreader.py 福.pptx -o D:\out --no-open
    python pptreader.py 福.pptx --pack zip-store   # 顺便打包（none 就是不打包）
    python pptreader.py 福.pptx --no-notices       # 输出目录里不附第三方声明
    python pptreader.py 福.pptx --office           # 借本机 PowerPoint 把图表/SmartArt 转图
    python pptreader.py 福.pptx --autoplay-list '{"17":[1]}'   # 逐条指定哪几个媒体自动播
"""
from __future__ import annotations

import json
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
    font_policy = "all"
    with_notices = True
    office = False
    auto_list = None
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
            font_policy = "off"
        elif a in ("--fonts", "--font"):
            i += 1
            v = (argv[i] if i < len(argv) else "all").strip().lower()
            if v in ("all", "全部", "1"):
                font_policy, fonts = "all", True
            elif v in ("free", "自由"):
                font_policy, fonts = "free", True
            elif v in ("off", "none", "0", "不嵌"):
                font_policy, fonts = "off", False
            else:
                print("--fonts 只认 all / free / off，收到：%s" % v)
                return 2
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
            elif pack_fmt.lower() in ("none", "off", "0", "不打包"):
                pack_fmt = None
        elif a == "--no-notices":
            with_notices = False
        elif a in ("--office", "--charts"):
            office = True
        elif a in ("--autoplay-list", "--autoplay-json"):
            i += 1
            arg = argv[i] if i < len(argv) else ""
            try:
                if arg and os.path.isfile(arg):
                    with open(arg, encoding="utf-8") as f:
                        auto_list = json.load(f)
                elif arg:
                    auto_list = json.loads(arg)
            except Exception as exc:
                print("--autoplay-list 读不懂：%s" % exc)
                return 2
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
                audio_autoplay=audio_autoplay, font_policy=font_policy,
                with_notices=with_notices, pack_fmt=pack_fmt,
                autoplay_list=auto_list, office=office)
    if not r.ok:
        print("失败：" + r.error)
        return 1
    print("完成：%d 页，%.1f 秒，%.2f MB" % (r.slides, r.seconds, r.size / 1048576.0))
    if r.hidden:
        print("已跳过 %d 页隐藏幻灯片（要一起放加 --with-hidden）" % r.hidden)
    print("视频自动播放：%s（没给 --autoplay-list 时按 PPT 里的播放设置；"
          "全局兜底 %s，关掉加 --no-autoplay）"
          % ("按 PPT 设置" if auto_list is None else "按 --autoplay-list",
             "开" if autoplay else "关"))
    print("音频自动播放：全局兜底 %s（没给清单时同样按 PPT 设置）"
          % ("开" if audio_autoplay else "关"))
    print("字体策略：%s" % {"all": "全部字体", "free": "只嵌可自由分发的字体",
                            "off": "不嵌字体（用本机字体）"}[font_policy])
    if r.fonts:
        print("内置字体：" + "、".join(r.fonts))
    if r.notices_path:
        print("第三方声明：" + r.notices_path)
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
