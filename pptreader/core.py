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

import json
import os
import re
import sys
import time

from .ooxml import P, A, R, ln, Package
from .render import Renderer, emu2px, AUDIO_EXT
from .fonts import FontBook, is_common
from . import shell
from . import office

NOTICES_NAME = "第三方声明.txt"
# v3.2 简易编辑的硬上限：单文件版不给编辑；页数或 HTML 体积超过就只读
EDIT_MAX_PAGES = 60
EDIT_MAX_BYTES = 80 * 1024 * 1024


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
        self.editable = False   # 这份 HTML 能不能用 E 键进简易编辑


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


AUTOPLAY_NAME = "autoplay.json"


def ppt_autoplay_flags(root):
    """从一页 slide XML 里读 PPT 自己的音视频播放设置。

    PowerPoint 把"进页就播"写成主时间轴里的 mediacall + ``cmd="playFrom(...)"``，
    "点一下才播"写成 interactiveSeq 里 ``cmd="togglePause"``。返回 {spid: True/False}。
    """
    out = {}
    if root is None:
        return out
    try:
        for cmd in root.iter(P + "cmd"):
            c = (cmd.get("cmd") or "").strip().lower()
            if not c:
                continue
            spid = None
            bh = cmd.find(P + "cBhvr")
            if bh is not None:
                tgt = bh.find(P + "tgtEl")
                sp = tgt.find(P + "spTgt") if tgt is not None else None
                if sp is not None:
                    spid = sp.get("spid")
            if not spid:
                continue
            if c.startswith("play"):
                out[spid] = True
            elif c == "togglepause":
                out.setdefault(spid, False)
    except Exception:
        return out
    return out


def scan_media(pptx_path):
    """扫出每页的音视频（顺序与渲染时一致），给「音视频自动播放」的界面用。

    返回 [{"page":1,"i":0,"kind":"video"/"audio","name":"x.mp4","mb":12.3,
           "hidden":False,"auto":True/False/None,"part":"ppt/media/x.mp4"}]
    ``auto`` 就是 PPT 里这一条自己的设置（True 进页就播、False 点了才播、None 读不出来）。
    """
    pkg = Package(pptx_path)
    out = []
    try:
        for page, part in enumerate(pkg.slide_parts(), 1):
            root = pkg.xml(part)
            if root is None:
                continue
            tree = root.find(P + "cSld/" + P + "spTree")
            if tree is None:
                continue
            flags = ppt_autoplay_flags(root)
            n = 0
            for pic in tree.iter(P + "pic"):
                nv = pic.find(P + "nvPicPr")
                nvpr = nv.find(P + "nvPr") if nv is not None else None
                if nvpr is None:
                    continue
                spid = None
                cnv = nv.find(P + "cNvPr") if nv is not None else None
                if cnv is not None:
                    spid = cnv.get("id")
                rid = None
                for tag in ("videoFile", "audioFile", "quickTimeFile", "wavAudioFile"):
                    node = nvpr.find(A + tag)
                    if node is None:
                        continue
                    rid = node.get(R + "link") or node.get(R + "embed")
                    if rid:
                        break
                if not rid:
                    continue
                target = pkg.target_of(part, rid) or ""
                ext = os.path.splitext(target)[1].lower()
                try:
                    size = pkg.size_of(target)
                except Exception:
                    size = 0
                out.append({"page": page, "i": n,
                            "kind": "audio" if ext in AUDIO_EXT else "video",
                            "name": os.path.basename(target),
                            "mb": round(size / 1048576.0, 2),
                            "hidden": bool(pkg.is_hidden(part)),
                            "auto": flags.get(spid),
                            "part": target})
                n += 1
    finally:
        try:
            pkg.close()
        except Exception:
            pass
    return out


def autoplay_spec_from_ppt(pptx_path):
    """把 PPT 自己的播放设置翻成「逐条清单」：{页号: [要自动播的序号]}。

    只列有音视频的页；某页列表为空＝这页全都点了才播。读不出来的条目按"点了才播"处理。
    """
    spec = {}
    for it in scan_media(pptx_path):
        page = it["page"]
        spec.setdefault(page, [])
        if it.get("auto"):
            spec[page].append(it["i"])
    for page in spec:
        spec[page] = sorted(spec[page])
    return spec


def _load_autoplay(out_dir):
    p = os.path.join(out_dir, AUTOPLAY_NAME)
    try:
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def _office_shots(pptx_path, pages, say=None):
    """借 PowerPoint 导出整页图，返回 {页号: png}；不可用就返回空。"""
    say = say or (lambda *a, **k: None)
    if not office.available():
        say("本机没有检测到 PowerPoint，图表保持占位框")
        return {}
    try:
        return office.export_slides(pptx_path, pages, width=1920, height=1080,
                                    log=say)
    except Exception as exc:
        say("PowerPoint 转图异常：%s" % exc)
        return {}


def convert(pptx_path, out_dir, single=False, embed_fonts=True,
            media_limit_mb=40, progress=None, open_after=False,
            with_hidden=False, autoplay=True, audio_autoplay=False,
            font_policy="all", notice=True, with_notices=True,
            autoplay_list=None, pack_fmt=None, pack_level=6, office=False):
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
        # 逐条自动播放：给了就用给的，没给就看输出目录里上次存的清单
        spec = autoplay_list
        spec_from = "命令行给的清单"
        if spec is None:
            spec = _load_autoplay(out_dir)
            spec_from = "输出目录里的 %s" % AUTOPLAY_NAME
        if spec is None:
            # 没有人工清单就按 PPT 自己的播放设置：进页就播的那几条才自动播
            try:
                spec = autoplay_spec_from_ppt(pptx_path)
                spec_from = "PPT 里的播放设置"
            except Exception as exc:
                spec = None
                r.warnings.append("读不出 PPT 的自动播放设置：%s" % exc)
        auto_pages = {}
        if spec:
            for k, v in dict(spec).items():
                try:
                    pno = int(k)
                except (TypeError, ValueError):
                    continue
                try:
                    auto_pages[pno] = set(int(x) for x in (v or []))
                except (TypeError, ValueError):
                    auto_pages[pno] = set()
            say("逐条自动播放：按%s处理，%d 页有音视频" % (spec_from, len(auto_pages)))
        say("正在解析版式与母版…")
        rd = Renderer(pkg, out_dir, mode=mode,
                      media_limit=int(media_limit_mb * 1024 * 1024) if single else 0,
                      embed_fonts=embed_fonts, auto_pages=auto_pages)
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
        # 图表 / SmartArt / 嵌入对象：先用占位框跑完一遍，再看要不要借 PowerPoint 转图。
        # 转图成功就只重渲染那几页，失败保持占位框，绝不阻断整份转换。
        if rd.raster_req:
            if office:
                say("借本机 PowerPoint 导出图表/SmartArt（%d 页）…" % len(rd.raster_req))
                shots = _office_shots(pptx_path, sorted(rd.raster_req), say)
                if shots:
                    wpx = emu2px(rd.sw)
                    hpx = emu2px(rd.sh)
                    for no, png in shots.items():
                        try:
                            with open(png, "rb") as f:
                                data = f.read()
                            url = rd.assets.path_for(data, "img", ".png")
                        except Exception as exc:
                            r.warnings.append("第 %d 页图表转图失败：%s" % (no, exc))
                            continue
                        rd.raster[no] = (url, wpx, hpx)
                    healed = 0
                    for idx, part in enumerate(parts):
                        no = idx + 1
                        if no not in rd.raster:
                            continue
                        html, meta = rd.render_slide(part, no, hidden=part in skip)
                        meta["hidden"] = part in skip
                        cols[idx] = html
                        metas[idx] = meta
                        healed += 1
                    if healed:
                        say("已把 %d 页里的图表/SmartArt 换成图片" % healed)
                        left = sorted(set(rd.raster_req) - set(rd.raster))
                        if left:
                            r.warnings.append("第 %s 页的图表没转成功，仍是占位框"
                                              % "、".join(str(x) for x in left))
                    else:
                        r.warnings.append("图表转图没成功，保留占位框")
                else:
                    r.warnings.append("没能借 PowerPoint 转图（没装 Office 或导出失败），"
                                      "图表与 SmartArt 仍是占位框")
            else:
                need = "、".join(sorted(set(rd.raster_labels.values())))
                r.warnings.append("%s仍是占位框：可在设置里勾选"
                                  "「用本机 PowerPoint 处理图表与艺术字」后重转" % need)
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
        r.warnings = r.warnings + list(rd.warnings) + list(fb.warnings)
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
        # v3.2：单文件版与超过 60 页的课件不给编辑（改起来容易乱，也怕卡）
        editable = (not single) and len(parts) <= EDIT_MAX_PAGES
        html = shell.build_html(_doc_title(pkg, pptx_path), cols,
                                hidden=[bool(m.get("hidden")) for m in metas],
                                fontface_css="".join(fb.css),
                                notes=notes, meta=metas,
                                width=width, height=height,
                                autoplay=autoplay,
                                audio_autoplay=audio_autoplay,
                                notice=notice, editable=editable)
        r.anim_pages = anim_pages
        r.anim_steps = step_total
        html_path = os.path.join(out_dir, "index.html")
        with open(html_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(html)
        if editable:
            try:
                if os.path.getsize(html_path) > EDIT_MAX_BYTES:
                    # HTML 太大（多半是嵌了字体/小图），编辑模式会遇到卡顿，直接关掉
                    html = shell.build_html(_doc_title(pkg, pptx_path), cols,
                                            hidden=[bool(m.get("hidden")) for m in metas],
                                            fontface_css="".join(fb.css),
                                            notes=notes, meta=metas,
                                            width=width, height=height,
                                            autoplay=autoplay,
                                            audio_autoplay=audio_autoplay,
                                            notice=notice, editable=False)
                    with open(html_path, "w", encoding="utf-8", newline="\n") as f:
                        f.write(html)
                    editable = False
            except OSError:
                pass
        r.editable = editable
        if auto_pages:
            try:
                with open(os.path.join(out_dir, AUTOPLAY_NAME), "w",
                          encoding="utf-8", newline="\n") as f:
                    json.dump(dict((str(k), sorted(v)) for k, v in auto_pages.items()),
                              f, ensure_ascii=False, indent=1)
            except OSError:
                pass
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


def open_reader(html_path, fullscreen=True, edit=False):
    """优先用 Edge/Chrome 的应用窗口放映（没有地址栏），否则回退默认浏览器。

    edit=True 时用窗口模式（不占全屏）打开简易编辑：E 键进出、拖动改位置、
    双击改字，改动只存在浏览器本地，可导出 edits.json / 新 HTML。
    """
    import subprocess
    import sys
    import webbrowser
    from urllib.parse import quote
    qs = "?bare=1&wantfs=1" + ("&edit=1" if edit else "")
    url = "file:///%s%s#1" % (quote(
        html_path.replace("\\", "/").lstrip("/"), safe="/:"), qs)
    if edit:
        fullscreen = False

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
        return webbrowser.open(url.replace(qs, ""))
    except Exception:
        return False
