# -*- coding: utf-8 -*-
# 轻阅 · PPT 阅读器 —— 把 PPTX 转成双击即放映的离线 HTML
# Copyright © 2026 1694814063
#
# 本程序是自由软件：你可以依据自由软件基金会发布的 GNU Affero 通用公共许可证
# 第 3 版（或你选择的任何更新版本）重新分发和／或修改它。本程序按“原样”提供，
# 不附带任何担保；甚至不附带适销性或特定用途适用性的默示担保。详见 LICENSE。
# 完整条款：<https://www.gnu.org/licenses/agpl-3.0.html>

"""转换流水线：pptx -> 可放映的 HTML。"""
from __future__ import annotations

import os
import re
import sys
import time

from .ooxml import P, A, ln, Package
from .render import Renderer, emu2px
from .fonts import FontBook, is_common
from . import shell

NOTICES_NAME = "第三方声明.txt"


class Result:
    def __init__(self):
        self.ok = False
        self.error = ""
        self.html_path = ""
        self.slides = 0
        self.size = 0
        self.fonts = []
        self.anim_pages = 0
        self.anim_steps = 0
        self.hidden = 0
        self.warnings = []
        self.seconds = 0.0
        self.pack_path = ""     # 打包后的文件（没打包则为空）
        self.pack_size = 0
        self.notices_path = ""  # 附在输出目录里的第三方声明（没附则为空）


def _notes_texts(pkg, slide_part):
    """备注页文字。"""
    part = pkg.rel_by_type(slide_part, "notesSlide")
    if not part:
        return ""
    root = pkg.xml(part)
    if root is None:
        return ""
    out = []
    for sp in root.iter():
        if ln(sp.tag) != "sp":
            continue
        ph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
        if ph is not None and (ph.get("type") or "") in ("sldNum", "hdr", "ftr", "dt"):
            continue
        tx = sp.find(P + "txBody")
        if tx is None:
            continue
        for p in tx.findall(A + "p"):
            text = "".join((t.text or "") for t in p.findall(".//" + A + "t"))
            if text.strip():
                out.append(text)
    return "\n".join(out)


def _doc_title(pkg, path):
    root = pkg.xml("docProps/core.xml")
    if root is not None:
        for el in root:
            if ln(el.tag) == "title" and (el.text or "").strip():
                return el.text.strip()
    return os.path.splitext(os.path.basename(path))[0]


def notices_text():
    """第三方声明的正文（随程序打包的 THIRD-PARTY-NOTICES.txt）。

    单文件 exe 里 PyInstaller 会把它解到 sys._MEIPASS；脚本模式就在包目录的上一级。
    找不到就返回空字符串，转换照常进行，只多一条提示。
    """
    cands = []
    mei = getattr(sys, "_MEIPASS", None)
    if mei:
        cands.append(os.path.join(mei, "THIRD-PARTY-NOTICES.txt"))
    here = os.path.dirname(os.path.abspath(__file__))
    cands.append(os.path.join(here, "THIRD-PARTY-NOTICES.txt"))
    cands.append(os.path.join(os.path.dirname(here), "THIRD-PARTY-NOTICES.txt"))
    cands.append(os.path.join(os.getcwd(), "THIRD-PARTY-NOTICES.txt"))
    for p in cands:
        try:
            if os.path.isfile(p):
                with open(p, encoding="utf-8") as f:
                    return f.read()
        except OSError:
            pass
    return ""


def convert(pptx_path, out_dir, single=False, embed_fonts=True,
            media_limit_mb=40, progress=None, open_after=False,
            with_hidden=False, autoplay=True, audio_autoplay=False,
            font_policy="all", notice=True, with_notices=True,
            pack_fmt=None, pack_level=6):
    t0 = time.time()
    r = Result()
    say = progress or (lambda *a, **k: None)

    if not os.path.isfile(pptx_path):
        r.error = "找不到文件：%s" % pptx_path
        return r
    if not pptx_path.lower().endswith((".pptx", ".pptm", ".ppsx")):
        r.error = "只支持 .pptx / .pptm / .ppsx（老版 .ppt 请先在 PowerPoint 里另存为 pptx）"
        return r
    try:
        pkg = Package(pptx_path)
    except Exception as exc:
        r.error = "这个文件打不开，可能不是有效的 pptx（%s）" % exc
        return r

    try:
        all_parts = pkg.slide_parts()
        hidden_parts = [p for p in all_parts if pkg.is_hidden(p)]
        # 隐藏页也照样渲染（超链接可能指向它），只是放映时跳过
        parts = all_parts
        skip = set() if with_hidden else set(hidden_parts)
        r.hidden = len(skip)
        if not all_parts:
            r.error = "文件里没有可放映的幻灯片"
            return r
        if len(skip) == len(all_parts):
            r.error = "这个文件只有隐藏幻灯片，换成 PowerPoint 也放不出来"
            return r
        os.makedirs(out_dir, exist_ok=True)
        mode = "single" if single else "multi"
        say("正在解析版式与母版…")
        rd = Renderer(pkg, out_dir, mode=mode,
                      media_limit=int(media_limit_mb * 1024 * 1024) if single else 0,
                      embed_fonts=embed_fonts)
        rd.slide_index = dict((p, i) for i, p in enumerate(all_parts))
        cols = []
        metas = []
        anim_pages = 0
        step_total = 0
        total = len(parts)
        for i, part in enumerate(parts):
            say("渲染第 %d/%d 页…" % (i + 1, total))
            html, meta = rd.render_slide(part, i + 1,
                                         hidden=part in skip)
            meta["hidden"] = part in skip
            cols.append(html)
            metas.append(meta)
            if meta.get("steps"):
                anim_pages += 1
                step_total += len(meta["steps"])
        say("整理字体…")
        notes = []
        for part in parts:
            try:
                notes.append(_notes_texts(pkg, part))
            except Exception:
                notes.append("")

        fb = FontBook(pkg, out_dir, enabled=embed_fonts, mode=mode,
                      policy=font_policy)
        picked = []
        for low, name in sorted(rd.used_fonts.items()):
            if is_common(name):
                continue
            if fb.add(name):
                picked.append(name)
        r.fonts = picked
        r.warnings = list(rd.warnings) + list(fb.warnings)
        if fb.skipped:
            r.warnings.append("为遵守字体授权，未内置：%s（这类字体只能在本机放映时用，"
                              "生成的文件要公开传播请接受字形略有差异）"
                              % "、".join(fb.skipped))

        if r.hidden:
            r.warnings.append("已跳过 %d 页隐藏幻灯片（和 PowerPoint 放映时一致）" % r.hidden)
        width = emu2px(rd.sw)
        height = emu2px(rd.sh)
        width = max(1, int(round(width * 1.0)))
        height = max(1, int(round(height * 1.0)))
        html = shell.build_html(_doc_title(pkg, pptx_path), cols,
                                hidden=[bool(m.get("hidden")) for m in metas],
                                fontface_css="".join(fb.css),
                                notes=notes, meta=metas,
                                width=width, height=height,
                                autoplay=autoplay,
                                audio_autoplay=audio_autoplay,
                                notice=notice)
        r.anim_pages = anim_pages
        r.anim_steps = step_total
        html_path = os.path.join(out_dir, "index.html")
        with open(html_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(html)
        if with_notices:
            text = notices_text()
            if text:
                npath = os.path.join(out_dir, NOTICES_NAME)
                try:
                    with open(npath, "w", encoding="utf-8", newline="\n") as f:
                        f.write(text)
                    r.notices_path = npath
                except OSError as exc:
                    r.warnings.append("第三方声明没写进输出目录（%s），不影响放映" % exc)
            else:
                r.warnings.append("没找到 THIRD-PARTY-NOTICES.txt，输出目录里没附声明；"
                                  "对外分发时请把这份文件放在程序旁边")
        big = getattr(rd.assets, "big", [])
        if single and big:
            detail = "、".join("%s（%.0fMB）" % (os.path.basename(u), n / 1048576.0)
                              for u, n in big)
            r.warnings.append("这些音视频超过单文件内嵌上限，仍放在 assets 里，"
                              "拷贝时请把整个文件夹一起带走：%s。"
                              "要强行内嵌可加 --media-limit 400" % detail)
        pkg.close()

        size = 0
        for dirpath, _, files in os.walk(out_dir):
            for f in files:
                try:
                    size += os.path.getsize(os.path.join(dirpath, f))
                except OSError:
                    pass
        r.ok = True
        r.html_path = html_path
        if pack_fmt:
            try:
                from . import pack as _pack
                say("正在打包（%s）…" % _pack.FORMATS.get(pack_fmt, pack_fmt))
                path, psize, psec = _pack.pack(
                    out_dir, fmt=pack_fmt, level=pack_level,
                    progress=say)
                r.pack_path = path
                r.pack_size = psize
                say("打包完成：%.1f 秒，%s" % (psec, _pack.human(psize)))
            except Exception as exc:
                # 打包失败不影响已经转好的文件，只提示一句
                r.warnings.append("打包没成功（%s）；HTML 已经转好了，不影响放映" % exc)
        r.slides = total - len(skip)
        r.size = size
        r.seconds = time.time() - t0
        return r
    except Exception as exc:
        r.error = "转换出错：%s" % exc
        return r
    finally:
        try:
            pkg.close()
        except Exception:
            pass


def open_reader(html_path, fullscreen=True):
    """优先用 Edge/Chrome 的应用窗口放映（没有地址栏），否则回退默认浏览器。"""
    import subprocess
    import sys
    import webbrowser
    from urllib.parse import quote
    url = "file:///%s?bare=1&wantfs=1#1" % quote(
        html_path.replace("\\", "/").lstrip("/"), safe="/:")

    if sys.platform.startswith("win"):
        cands = [
            os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
            os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"),
            os.path.expandvars(r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
            os.path.expandvars(r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"),
            os.path.expandvars(r"%LocalAppData%\Google\Chrome\Application\chrome.exe"),
        ]
        for exe in cands:
            if exe and os.path.isfile(exe):
                # 用独立配置目录，保证下面的参数一定生效（浏览器已开着时参数会被忽略）
                prof = os.path.join(os.path.expanduser("~"), "AppData", "Local",
                                    "轻阅", "browser")
                try:
                    os.makedirs(prof, exist_ok=True)
                except OSError:
                    prof = None
                args = [exe, "--app=" + url,
                        "--autoplay-policy=no-user-gesture-required",
                        "--no-first-run", "--no-default-browser-check",
                        "--disable-features=Translate"]
                if prof:
                    args.append("--user-data-dir=" + prof)
                if fullscreen:
                    args.append("--start-fullscreen")
                try:
                    subprocess.Popen(args, close_fds=True)
                    return True
                except OSError:
                    continue
    try:
        return webbrowser.open(url.replace("?bare=1&wantfs=1", ""))
    except Exception:
        return False
