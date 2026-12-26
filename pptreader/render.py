# -*- coding: utf-8 -*-
# 轻阅 · PPT 阅读器 —— 把 PPTX 转成双击即放映的离线 HTML
# Copyright © 2026 1694814063
#
# 本程序是自由软件：你可以依据自由软件基金会发布的 GNU Affero 通用公共许可证
# 第 3 版（或你选择的任何更新版本）重新分发和／或修改它。本程序按“原样”提供，
# 不附带任何担保；甚至不附带适销性或特定用途适用性的默示担保。详见 LICENSE。
# 完整条款：<https://www.gnu.org/licenses/agpl-3.0.html>

"""把一页 slide 渲染成绝对定位的 HTML 片段。"""
from __future__ import annotations

import hashlib
import math
import os
import re

from .ooxml import (A, P, R, ln, emu2px, safe_float, esc, color_of,
                    Package, Theme)
from .anim import parse_transition, parse_timing, shape_anim_map

# 预设形状 -> CSS
PRESET_CSS = {
    "ellipse": "border-radius:50%",
    "triangle": "clip-path:polygon(50% 0,100% 100%,0 100%)",
    "rtTriangle": "clip-path:polygon(0 0,100% 100%,0 100%)",
    "diamond": "clip-path:polygon(50% 0,100% 50%,50% 100%,0 50%)",
    "parallelogram": "clip-path:polygon(22% 0,100% 0,78% 100%,0 100%)",
    "trapezoid": "clip-path:polygon(22% 0,78% 0,100% 100%,0 100%)",
    "hexagon": "clip-path:polygon(25% 0,75% 0,100% 50%,75% 100%,25% 100%,0 50%)",
    "pentagon": "clip-path:polygon(50% 0,100% 38%,82% 100%,18% 100%,0 38%)",
    "chevron": "clip-path:polygon(0 0,75% 0,100% 50%,75% 100%,0 100%,25% 50%)",
    "homePlate": "clip-path:polygon(0 0,84% 0,100% 50%,84% 100%,0 100%)",
    "rightArrow": "clip-path:polygon(0 25%,60% 25%,60% 0,100% 50%,60% 100%,60% 75%,0 75%)",
    "leftArrow": "clip-path:polygon(0 50%,40% 0,40% 25%,100% 25%,100% 75%,40% 75%,40% 100%)",
    "downArrow": "clip-path:polygon(25% 0,75% 0,75% 60%,100% 60%,50% 100%,0 60%,25% 60%)",
    "upArrow": "clip-path:polygon(50% 0,100% 40%,75% 40%,75% 100%,25% 100%,25% 40%,0 40%)",
    "star5": "clip-path:polygon(50% 0,61% 35%,98% 35%,68% 57%,79% 91%,50% 70%,21% 91%,32% 57%,2% 35%,39% 35%)",
    "star4": "clip-path:polygon(50% 0,62% 38%,100% 50%,62% 62%,50% 100%,38% 62%,0 50%,38% 38%)",
    "heart": "clip-path:polygon(50% 100%,8% 55%,0 30%,20% 8%,50% 22%,80% 8%,100% 30%,92% 55%)",
}

AUDIO_EXT = {".mp3", ".wav", ".m4a", ".aac", ".flac", ".wma", ".ogg", ".oga"}
VIDEO_OK = {".mp4", ".m4v", ".webm", ".ogv", ".ogg"}


def ext_of(part):
    return os.path.splitext(part or "")[1].lower()


def is_audio(part):
    return ext_of(part) in AUDIO_EXT


class Assets:
    """图片 / 音视频 / 字体落地（同样内容只存一份）。"""

    def __init__(self, out_dir, mode="multi", media_limit=40 * 1024 * 1024):
        self.dir = out_dir
        self.mode = mode                 # multi / single / multi_flat
        self.media_limit = media_limit
        self._cache = {}
        self.flat = {}                   # url -> data(uri) 单文件模式
        self.big = []                    # 单文件模式装不下的音视频

    def path_for(self, data, subdir, ext):
        if data is None:
            return None
        ext = (ext or "").lower()
        key = (subdir, hashlib.sha1(data).hexdigest(), ext)
        if key in self._cache:
            return self._cache[key]
        if self.mode == "single" and subdir in ("img", "media"):
            # 内嵌为 data URI
            if subdir == "media" and self.media_limit and len(data) > self.media_limit:
                url = self._write(subdir, key[1], ext, data)
                self.big.append((url, len(data)))
            else:
                url = "data:%s;base64,%s" % (MIME.get(ext, "application/octet-stream"),
                                             base64_encode(data))
                self.flat[url] = 1
        else:
            url = self._write(subdir, key[1], ext, data)
        self._cache[key] = url
        return url

    def add_stream(self, pkg, part, subdir="media"):
        """音视频边读边写盘（不占内存，也不因 zip 里 CRC 字段损坏而丢片）。"""
        ext = os.path.splitext(part)[1].lower()
        ck = ("stream", part, ext)
        if ck in self._cache:
            return self._cache[ck]
        size = pkg.size_of(part)
        if self.mode == "single" and (not self.media_limit or size <= self.media_limit):
            data = pkg.blob(part)
            if not data:
                url = self._write_stream(pkg, part, subdir, ext)
                if url:
                    self.big.append((url, size))
            else:
                url = "data:%s;base64,%s" % (MIME.get(ext, "application/octet-stream"),
                                             base64_encode(data))
                self.flat[url] = 1
        else:
            url = self._write_stream(pkg, part, subdir, ext)
            if url and self.mode == "single":
                self.big.append((url, size))
        if not url:
            return None
        self._cache[ck] = url
        return url

    def _write_stream(self, pkg, part, subdir, ext):
        d = os.path.join(self.dir, "assets", subdir)
        os.makedirs(d, exist_ok=True)
        want = pkg.size_of(part)
        tmp = os.path.join(d, ".tmp-%s%s" % (
            hashlib.sha1(part.encode("utf-8")).hexdigest()[:8], ext))
        h = hashlib.sha1()
        try:
            got = self._raw_copy(pkg, part, tmp, h)
        except Exception:
            got = -1
        if got != want:
            try:
                os.remove(tmp)
            except OSError:
                pass
            return None
        name = h.hexdigest()[:14] + ext
        dst = os.path.join(d, name)
        try:
            os.replace(tmp, dst)
        except OSError:
            pass
        return "assets/%s/%s" % (subdir, name)

    def _raw_copy(self, pkg, part, tmp, h):
        """绕过 zipfile 的 CRC 校验，直接把条目字节抠出来（有些课件 CRC 是坏的）。"""
        import zlib
        info = pkg.zf.getinfo(part)
        fp = pkg.zf.fp
        fp.seek(info.header_offset)
        hdr = fp.read(30)
        nlen = int.from_bytes(hdr[26:28], "little")
        elen = int.from_bytes(hdr[28:30], "little")
        fp.seek(info.header_offset + 30 + nlen + elen)
        got = 0
        with open(tmp, "wb") as out:
            if info.compress_type == 0:
                left = info.file_size
                while left > 0:
                    b = fp.read(min(1 << 20, left))
                    if not b:
                        break
                    out.write(b)
                    h.update(b)
                    left -= len(b)
                    got += len(b)
            else:
                dec = zlib.decompressobj(-15)
                left = info.compress_size
                while left > 0:
                    b = fp.read(min(1 << 20, left))
                    if not b:
                        break
                    left -= len(b)
                    chunk = dec.decompress(b)
                    if chunk:
                        out.write(chunk)
                        h.update(chunk)
                        got += len(chunk)
                tail = dec.flush()
                if tail:
                    out.write(tail)
                    h.update(tail)
                    got += len(tail)
        return got

    def _write(self, subdir, digest, ext, data):
        d = os.path.join(self.dir, "assets", subdir)
        os.makedirs(d, exist_ok=True)
        name = digest[:14] + ext
        with open(os.path.join(d, name), "wb") as f:
            f.write(data)
        return "assets/%s/%s" % (subdir, name)


def base64_encode(data):
    import base64
    return base64.b64encode(data).decode("ascii")


MIME = {
    ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
    ".gif": "image/gif", ".bmp": "image/bmp", ".svg": "image/svg+xml",
    ".webp": "image/webp", ".tif": "image/tiff", ".tiff": "image/tiff",
    ".mp4": "video/mp4", ".m4v": "video/mp4", ".webm": "video/webm",
    ".ogv": "video/ogg", ".ogg": "audio/ogg", ".mov": "video/quicktime",
    ".avi": "video/x-msvideo", ".wmv": "video/x-ms-wmv", ".mkv": "video/x-matroska",
    ".mp3": "audio/mpeg", ".wav": "audio/wav", ".m4a": "audio/mp4",
    ".aac": "audio/aac", ".flac": "audio/flac", ".wma": "audio/x-ms-wma",
}


class SlideCtx:
    def __init__(self, pkg, part, theme, size, levels, ph_layout=None, ph_master=None):
        self.pkg = pkg
        self.part = part
        self.theme = theme
        self.sw, self.sh = size
        self.levels = levels
        self.ph_layout = ph_layout or {}
        self.ph_master = ph_master or {}
        self.skip_ph = False
        self.slide_no = 0
        self.anim = {}          # spid -> (step, effect)


# ------------------------------------------------------------------ 属性解析
def parse_ppr(p):
    d = {}
    if p is None:
        return d
    if p.get("algn"):
        d["algn"] = p.get("algn")
    if p.get("marL"):
        d["marL"] = emu2px(p.get("marL"))
    if p.get("indent"):
        d["indent"] = emu2px(p.get("indent"))
    if p.get("lvl"):
        d["lvl"] = int(safe_float(p.get("lvl")))
    lnp = p.find(A + "lnSpc")
    if lnp is not None:
        pct = lnp.find(A + "spcPct")
        pts = lnp.find(A + "spcPts")
        if pct is not None:
            d["lnPct"] = safe_float(pct.get("val"), 100000) / 100000.0
        elif pts is not None:
            d["lnPts"] = safe_float(pts.get("val")) / 100.0
    for tag, key in (("spcBef", "spcBef"), ("spcAft", "spcAft")):
        node = p.find(A + tag)
        if node is not None:
            pts = node.find(A + "spcPts")
            if pts is not None:
                d[key] = safe_float(pts.get("val")) / 100.0
    if p.find(A + "buNone") is not None:
        d["bullet"] = "none"
    bc = p.find(A + "buChar")
    if bc is not None:
        d["bullet"] = "buChar"
        d["buChar"] = bc.get("char") or "•"
    ba = p.find(A + "buAutoNum")
    if ba is not None:
        d["bullet"] = "buAutoNum"
        d["buAuto"] = ba.get("type") or "arabicPeriod"
    bclr = p.find(A + "buClr")
    if bclr is not None:
        d["buColorEl"] = bclr
    bsz = p.find(A + "buSzPct")
    if bsz is not None:
        d["buSz"] = safe_float(bsz.get("val"), 100000) / 100000.0
    return d


def _lst_levels(node):
    out = {}
    if node is None:
        return out
    for i in range(1, 10):
        p = node.find(A + "lvl%dpPr" % i)
        if p is not None:
            out[i - 1] = parse_ppr(p)
    return out


def parse_rpr(r):
    d = {}
    if r is None:
        return d
    if r.get("sz"):
        d["size"] = safe_float(r.get("sz")) / 100.0
    if r.get("b") in ("1", "true"):
        d["bold"] = True
    if r.get("i") in ("1", "true"):
        d["italic"] = True
    u = r.get("u")
    if u and u != "none":
        d["underline"] = True
    if r.get("strike") and r.get("strike") != "noStrike":
        d["strike"] = True
    if r.get("spc"):
        d["spc"] = safe_float(r.get("spc")) / 100.0
    if r.get("baseline"):
        d["baseline"] = safe_float(r.get("baseline")) / 1000.0
    if r.get("cap") == "all":
        d["cap"] = "all"
    fill = r.find(A + "solidFill")
    if fill is not None:
        d["color_el"] = fill
    grad = r.find(A + "gradFill")
    if grad is not None:
        d["grad_el"] = grad
    hl = r.find(A + "highlight")
    if hl is not None:
        d["hl_el"] = hl
    for k in ("latin", "ea", "cs"):
        node = r.find(A + k)
        if node is not None and node.get("typeface"):
            d[k] = node.get("typeface")
    eff = r.find(A + "effectLst")
    if eff is not None:
        d["eff_el"] = eff
    ln = r.find(A + "ln")
    if ln is not None:
        sf = ln.find(A + "solidFill")
        if sf is not None:
            d["ol_el"] = sf
            d["ol_w"] = safe_float(ln.get("w"), 12700)
    hc = r.find(A + "hlinkClick")
    if hc is not None:
        d["link_rid"] = hc.get(R + "id") or ""
        d["link_action"] = hc.get("action") or ""
    return d


def ph_key(ph):
    if ph is None:
        return None
    idx = ph.get("idx")
    if idx is not None:
        return "idx:" + idx
    return "type:" + (ph.get("type") or "body")


def ph_kind(ph):
    t = (ph.get("type") or "") if ph is not None else ""
    if t in ("title", "ctrTitle"):
        return "title"
    if t in ("ftr", "sldNum", "dt", "hdr"):
        return "other"
    return "body"


# ------------------------------------------------------------------ 渲染器
class Renderer:
    def __init__(self, pkg: Package, out_dir, mode="multi",
                 media_limit=40 * 1024 * 1024, embed_fonts=True,
                 auto_pages=None):
        self.pkg = pkg
        self.out = out_dir
        self.assets = Assets(out_dir, mode, media_limit)
        self.theme = pkg.theme()
        self.sw, self.sh = pkg.slide_size()
        self.embed_fonts = embed_fonts
        self.auto_pages = auto_pages or {}   # {页号: {媒体序号…}} 逐条自动播放
        self.raster = {}                     # {页号: (url, 宽px, 高px)} 整页转图
        self.raster_req = set()              # 需要整页转图的页号
        self.raster_labels = {}              # 页号 -> 需要的对象类型说明
        self.warnings = []
        self._warned = set()
        self.used_fonts = {}
        self.embedded = {}       # 小写原名 -> @font-face family
        self.fontface = []
        self.slide_index = {}
        self._clip_id = 0

    # ---------------------------------------------------------- 基础
    def warn(self, msg):
        if msg not in self._warned:
            self._warned.add(msg)
            self.warnings.append(msg)

    def map_font(self, name):
        if not name:
            return ""
        t = self.theme
        table = {
            "+mj-lt": t.major_latin, "+mj-ea": t.major_ea or t.major_latin,
            "+mj-cs": t.major_cs or t.major_latin,
            "+mn-lt": t.minor_latin, "+mn-ea": t.minor_ea or t.minor_latin,
            "+mn-cs": t.minor_cs or t.minor_latin,
        }
        low = name.strip().lower()
        if low in table:
            return table[low] or ""
        if name.startswith("+"):
            return ""
        return name

    def font_stack(self, names):
        fams = []
        for n in names:
            n = self.map_font(n)
            if not n:
                continue
            fam = self.embedded.get(n.strip().lower())
            fam = fam or n
            if fam not in fams:
                fams.append(fam)
                self.used_fonts.setdefault(n.strip().lower(), n)
        for f in ("Microsoft YaHei", "PingFang SC", "Noto Sans SC", "sans-serif"):
            if f not in fams:
                fams.append(f)
        return ",".join("'%s'" % f if f != "sans-serif" else f for f in fams)

    def color(self, el, default=None):
        return color_of(el, self.theme, default)

    # ---------------------------------------------------------- 背景
    def background_css(self, slide_part, layout_part, master_part):
        for part in (slide_part, layout_part, master_part):
            root = self.pkg.xml(part) if part else None
            if root is None:
                continue
            bg = root.find(".//" + P + "cSld/" + P + "bg")
            if bg is None:
                continue
            css = self._fill_css(bg, part)
            if css:
                return css
            ref = bg.find(P + "bgRef")
            if ref is not None:
                idx = int(safe_float(ref.get("idx"), 0))
                if idx >= 1001:      # 主题背景填充 = 纯色
                    c = self.color(ref, "#ffffff")
                    if c:
                        return "background-color:%s" % c
        return "background-color:#ffffff"

    def _fill_css(self, node, part=None):
        if node is None:
            return ""
        bgpr = node.find(P + "bgPr")
        if bgpr is not None:
            node = bgpr
        sf = node.find(A + "solidFill")
        if sf is not None:
            c = self.color(sf)
            if c:
                return "background-color:%s" % c
        gf = node.find(A + "gradFill")
        if gf is not None:
            stops = []
            for gs in gf.findall(A + "gsLst/" + A + "gs"):
                pos = safe_float(gs.get("pos"), 0) / 1000.0
                stops.append("%s %.2f%%" % (color_of(gs, self.theme, "#ffffff"), pos))
            if stops:
                lin = gf.find(A + "lin")
                ang = safe_float(lin.get("ang"), 5400000) / 60000.0 if lin is not None else 90
                # DrawingML 的角度从三点钟方向顺时针量，CSS 从十二点钟方向量
                css_ang = (ang + 90) % 360
                return "background:linear-gradient(%.0fdeg,%s)" % (css_ang, ",".join(stops))
        bf = node.find(A + "blipFill")
        if bf is not None:
            blip = bf.find(A + "blip")
            rid = blip.get(R + "embed") if blip is not None else None
            url = self._blip_url_any(rid, part)
            if url:
                return ("background-image:url('%s');background-size:cover;"
                        "background-position:center" % url)
        return ""

    def _grad_text_css(self, node):
        """艺术字的渐变填充：CSS 里用 background-clip:text 近似。"""
        if node is None:
            return ""
        stops = []
        for gs in node.findall(A + "gsLst/" + A + "gs"):
            pos = safe_float(gs.get("pos"), 0) / 1000.0
            stops.append("%s %.2f%%" % (color_of(gs, self.theme, "#ffffff"), pos))
        if len(stops) < 2:
            return ""
        lin = node.find(A + "lin")
        ang = safe_float(lin.get("ang"), 5400000) / 60000.0 if lin is not None else 90
        css_ang = (ang + 90) % 360
        return ("background:linear-gradient(%.0fdeg,%s);-webkit-background-clip:text;"
                "background-clip:text;color:transparent"
                % (css_ang, ",".join(stops)))

    def _blip_url_any(self, rid, part):
        tp = self.pkg.target_of(part, rid)
        if not tp:
            return None
        data = self.pkg.blob(tp)
        if not data:
            return None
        ext = ext_of(tp)
        if ext in (".emf", ".wmf"):
            self.warn("EMF/WMF 矢量图浏览器无法显示，已跳过（%s）" % os.path.basename(tp))
            return None
        return self.assets.path_for(data, "img", ext)

    # ---------------------------------------------------------- 占位符表
    def _ph_map(self, part):
        """{key: {'g':geom, 'levels':{lvl:props}}}"""
        m = {}
        root = self.pkg.xml(part) if part else None
        if root is None:
            return m
        tree = root.find(P + "cSld/" + P + "spTree")
        if tree is None:
            return m
        for sp in tree:
            if ln(sp.tag) != "sp":
                continue
            ph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
            if ph is None:
                continue
            key = ph_key(ph)
            xfrm = sp.find(P + "spPr/" + A + "xfrm")
            g = self._geom(xfrm) if xfrm is not None else None
            lst = sp.find(P + "txBody/" + A + "lstStyle")
            m[key] = {"g": g, "levels": _lst_levels(lst), "type": ph.get("type") or ""}
        return m

    def render_slide(self, part, number=0, hidden=False):
        pkg = self.pkg
        root = pkg.xml(part)
        if root is None:
            return '<div class="stage s-empty"></div>', {"trans": None, "steps": []}
        layout = pkg.rel_by_type(part, "slideLayout")
        master = pkg.rel_by_type(layout, "slideMaster") if layout else None
        if master is None:
            master = pkg.rel_by_type("ppt/presentation.xml", "slideMaster")

        levels = self._master_levels(master)
        ph_layout = self._ph_map(layout)
        ph_master = self._ph_map(master)
        ctx = SlideCtx(pkg, part, self.theme, (self.sw, self.sh), levels,
                       ph_layout, ph_master)
        ctx.slide_no = number
        ctx.media_n = 0
        ctx.media = []
        trans = parse_transition(root, max(0, (number or 1) - 1))
        steps, _has = parse_timing(root, emu2px(self.sw), emu2px(self.sh))
        ctx.anim = shape_anim_map(steps)

        chunks = []
        if master:
            chunks += self._layer_shapes(master, ctx)
        if layout:
            chunks += self._layer_shapes(layout, ctx)

        tree = root.find(P + "cSld/" + P + "spTree")
        if tree is not None:
            for el in tree:
                try:
                    chunks.append(self.render_node(el, ctx))
                except Exception as exc:
                    self.warn("第 %s 页有个元素渲染失败：%s" % (part, exc))

        bg = self.background_css(part, layout, master)
        html = ('<div class="stage" style="width:%.3fpx;height:%.3fpx;%s">%s</div>'
                % (emu2px(self.sw), emu2px(self.sh), bg, "".join(chunks)))
        meta = {"trans": trans,
                "media": ctx.media,
                "steps": [{"auto": st["auto"], "delay": st["delay"],
                           "items": st["items"]} for st in steps]}
        return html, meta

    def _layer_shapes(self, part, ctx):
        root = self.pkg.xml(part)
        if root is None:
            return []
        sub = SlideCtx(self.pkg, part, self.theme, (self.sw, self.sh), ctx.levels,
                       ctx.ph_layout, ctx.ph_master)
        sub.skip_ph = True
        out = []
        tree = root.find(P + "cSld/" + P + "spTree")
        if tree is None:
            return out
        for el in tree:
            try:
                out.append(self.render_node(el, sub))
            except Exception:
                continue
        return out

    def _master_levels(self, master):
        out = {"title": {}, "body": {}, "other": {}}
        root = self.pkg.xml(master) if master else None
        if root is None:
            return out
        ts = root.find(P + "txStyles")
        if ts is None:
            return out
        for key, tag in (("title", "titleStyle"), ("body", "bodyStyle"),
                         ("other", "otherStyle")):
            node = ts.find(P + tag)
            if node is not None:
                out[key] = _lst_levels(node)
        return out

    # ---------------------------------------------------------- 节点分发
    def render_node(self, el, ctx):
        tag = ln(el.tag)
        if tag in ("nvGrpSpPr", "grpSpPr", "extLst"):
            return ""
        if tag == "AlternateContent":
            # mc:Choice / mc:Fallback：取第一个能渲染的分支，避免整块内容丢失
            branch = None
            for child in el:
                if ln(child.tag) in ("Choice", "Fallback"):
                    branch = child
                    if ln(child.tag) == "Fallback":
                        break
            if branch is None:
                return ""
            out = []
            for sub in branch:
                out.append(self.render_node(sub, ctx))
            return "".join(out)
        if tag == "sp":
            return self._sp(el, ctx)
        if tag == "pic":
            return self._pic(el, ctx)
        if tag == "graphicFrame":
            return self._frame(el, ctx)
        if tag == "grpSp":
            return self._group(el, ctx)
        if tag == "cxnSp":
            return self._conn(el, ctx)
        return ""

    def _geom(self, xfrm):
        d = {"x": 0.0, "y": 0.0, "w": 0.0, "h": 0.0, "rot": 0.0,
             "flipH": False, "flipV": False}
        if xfrm is None:
            return d
        off = xfrm.find(A + "off")
        ext = xfrm.find(A + "ext")
        if off is not None:
            d["x"] = emu2px(off.get("x"))
            d["y"] = emu2px(off.get("y"))
        if ext is not None:
            d["w"] = emu2px(ext.get("cx"))
            d["h"] = emu2px(ext.get("cy"))
        if xfrm.get("rot"):
            d["rot"] = safe_float(xfrm.get("rot")) / 60000.0
        d["flipH"] = xfrm.get("flipH") in ("1", "true")
        d["flipV"] = xfrm.get("flipV") in ("1", "true")
        return d

    def _box_css(self, g):
        css = ["left:%.3fpx" % g["x"], "top:%.3fpx" % g["y"],
               "width:%.3fpx" % g["w"], "height:%.3fpx" % g["h"]]
        tf = []
        if g["rot"]:
            tf.append("rotate(%.2fdeg)" % g["rot"])
        if g["flipH"]:
            tf.append("scaleX(-1)")
        if g["flipV"]:
            tf.append("scaleY(-1)")
        if tf:
            css.append("transform:" + " ".join(tf))
        return ";".join(css)

    # ---------------------------------------------------------- 超链接
    def _link_attrs(self, ctx, rid, action):
        """把 PPT 的超链接翻译成 data 属性；返回 (attrs, is_url)。"""
        act = (action or "").lower()
        if act.startswith("ppaction://hlinksldjump"):
            tp = self.pkg.target_of(ctx.part, rid) if rid else None
            idx = self.slide_index.get(tp) if tp else None
            if idx is not None:
                return ' data-go="%d"' % (idx + 1), False
            return "", False
        if act.startswith("ppaction://hlinkshowjump"):
            m = re.search(r"jump=(\w+)", act)
            if m:
                return ' data-jump="%s"' % m.group(1), False
            return "", False
        if act.startswith("ppaction://media"):
            return ' data-media="1"', False
        if act.startswith("ppaction"):
            return "", False
        rel = self.pkg.rels(ctx.part).get(rid) if rid else None
        href = rel[0] if rel else ""
        if not href or href.startswith("ppaction"):
            return "", False
        return ' data-url="%s"' % esc(href), True

    def _shape_link(self, el, ctx):
        """形状/图片整体挂的超链接（p:cNvPr/a:hlinkClick）。"""
        for tag in ("nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvGrpSpPr", "nvCxnSpPr"):
            c = el.find(P + tag + "/" + P + "cNvPr")
            if c is None:
                continue
            hc = c.find(A + "hlinkClick")
            if hc is None:
                return "", ""
            rid = hc.get(R + "id") or ""
            act = hc.get("action") or ""
            attrs, is_url = self._link_attrs(ctx, rid, act)
            if is_url:
                attrs += ' data-tab="1"'
            return attrs, (" lnk" if attrs else "")
        return "", ""

    # ---------------------------------------------------------- 动画属性
    def _anim_attr(self, el, ctx):
        table = getattr(ctx, "anim", None)
        if not table or el is None:
            return ""
        spid = None
        for tag in ("nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvGrpSpPr", "nvCxnSpPr"):
            node = el.find(P + tag + "/" + P + "cNvPr")
            if node is not None:
                spid = node.get("id")
                break
        if not spid or spid not in table:
            return ""
        step, eff = table[spid]
        return (' data-a="%d" data-sid="%s" data-out="%d"'
                % (step, spid, 1 if eff.get("cls") == "exit" else 0))

    # ---------------------------------------------------------- 形状
    def _shape_fill_css(self, el, spPr, part=None):
        # spPr 里显式写了 noFill 时，主题样式里的 fillRef 不生效（PPT 就是这么画的）
        if spPr is not None and spPr.find(A + "noFill") is not None:
            return ""
        css = self._fill_css(spPr, part)
        if css:
            return css
        # 借用主题形状样式（p:style/a:fillRef）
        style = el.find(P + "style")
        if style is None:
            return ""
        ref = style.find(A + "fillRef")
        if ref is None:
            return ""
        idx = int(safe_float(ref.get("idx"), 0))
        if idx == 0:
            return ""
        c = self.color(ref)
        return "background-color:%s" % c if c else ""

    def _line_css(self, el, spPr):
        css = []
        ln_el = spPr.find(A + "ln") if spPr is not None else None
        if ln_el is not None and ln_el.find(A + "noFill") is not None:
            return css
        w = emu2px(ln_el.get("w")) if (ln_el is not None and ln_el.get("w")) else None
        c = None
        if ln_el is not None:
            sf = ln_el.find(A + "solidFill")
            if sf is not None:
                c = self.color(sf)
        if c is None:
            style = el.find(P + "style")
            if style is not None:
                ref = style.find(A + "lnRef")
                if ref is not None:
                    c = self.color(ref)
                    if w is None:
                        idx = int(safe_float(ref.get("idx"), 1))
                        w = emu2px(12700) * max(1, idx)
        if c is None:
            return css
        css.append("border:%.2fpx solid %s" % (w or emu2px(12700) or 1.0, c))
        if ln_el is not None:
            dash = ln_el.find(A + "prstDash")
            val = dash.get("val") if dash is not None else None
            if val and val != "solid":
                css.append("border-style:%s" % ("dotted" if val == "sysDot" else "dashed"))
        return css

    def _shadow_parts(self, sh):
        """outerShdw 节点 -> (dx, dy, blur, rgba 字符串)"""
        blur = emu2px(sh.get("blurRad"))
        dist = emu2px(sh.get("dist"))
        ang = safe_float(sh.get("dir"), 0) / 60000.0
        dx = dist * math.cos(math.radians(ang))
        dy = dist * math.sin(math.radians(ang))
        c = self.color(sh, "#000000")
        alpha = 0.35
        for clr in sh:
            al = clr.find(A + "alpha")
            if al is not None:
                alpha = safe_float(al.get("val"), 35000) / 100000.0
        r, g, b = int(c[1:3], 16), int(c[3:5], 16), int(c[5:7], 16)
        return dx, dy, blur, "rgba(%d,%d,%d,%.2f)" % (r, g, b, alpha)

    def _shadow_css(self, spPr):
        if spPr is None:
            return []
        sh = spPr.find(A + "effectLst/" + A + "outerShdw")
        if sh is None:
            return []
        dx, dy, blur, color = self._shadow_parts(sh)
        return ["box-shadow:%.1fpx %.1fpx %.1fpx %s" % (dx, dy, blur, color)]

    def _text_shadow_css(self, eff):
        if eff is None:
            return []
        sh = eff.find(A + "outerShdw")
        if sh is None:
            return []
        dx, dy, blur, color = self._shadow_parts(sh)
        if abs(dx) < 0.3 and abs(dy) < 0.3 and blur < 0.3:
            return []
        return ["text-shadow:%.1fpx %.1fpx %.1fpx %s" % (dx, dy, blur, color)]

    def _sp(self, el, ctx):
        nv = el.find(P + "nvSpPr")
        ph = nv.find(P + "nvPr/" + P + "ph") if nv is not None else None
        if ph is not None and ctx.skip_ph:
            return ""
        spPr = el.find(P + "spPr")
        xfrm = spPr.find(A + "xfrm") if spPr is not None else None
        g = self._geom(xfrm) if xfrm is not None else {"x": 0.0, "y": 0.0, "w": 0.0,
                                                       "h": 0.0, "rot": 0.0,
                                                       "flipH": False, "flipV": False}
        if ph is not None and (g["w"] <= 0 or g["h"] <= 0):
            key = ph_key(ph)
            for table in (ctx.ph_layout, ctx.ph_master):
                item = table.get(key)
                if item and item["g"]:
                    g = dict(item["g"])
                    break
        if g["w"] <= 0 or g["h"] <= 0:
            return ""

        css = [self._box_css(g)]
        fill = self._shape_fill_css(el, spPr, ctx.part)
        if fill:
            css.append(fill)
        css += self._line_css(el, spPr)
        css += self._shadow_css(spPr)

        clip_svg = ""
        geom_prst = spPr.find(A + "prstGeom") if spPr is not None else None
        cust = spPr.find(A + "custGeom") if spPr is not None else None
        if cust is not None:
            d = self._cust_path(cust, g)
            if d:
                self._clip_id += 1
                cid = "cp%d" % self._clip_id
                clip_svg = ('<svg width="0" height="0" style="position:absolute">'
                            '<defs><clipPath id="%s"><path d="%s"/></clipPath></defs></svg>'
                            % (cid, d))
                css.append("clip-path:url(#%s)" % cid)
        elif geom_prst is not None:
            prst = geom_prst.get("prst") or ""
            extra = PRESET_CSS.get(prst, "")
            if extra:
                css.append(extra)
            if prst in ("roundRect", "round1Rect", "round2SameRect", "round2DiagRect"):
                adj = 16667
                gd = geom_prst.find(A + "avLst/" + A + "gd")
                if gd is not None:
                    adj = safe_float(gd.get("fmla", "").replace("val ", ""), 16667)
                rad = min(g["w"], g["h"]) * adj / 100000.0
                css.append("border-radius:%.1fpx" % rad)

        inner = ""
        tx = el.find(P + "txBody")
        if tx is not None:
            html, pad, justify, fit, has_text = self._text_html(tx, ctx, ph)
            if has_text:
                if fit == "sp":
                    css.append("height:auto")
                if pad:
                    css.append(pad)
                css.append("display:flex;flex-direction:column;justify-content:%s"
                           % justify)
                inner = html
        l_attr, l_cls = self._shape_link(el, ctx)
        return '<div class="s%s" style="%s"%s%s>%s%s</div>' % (
            l_cls, ";".join(c for c in css if c), self._anim_attr(el, ctx),
            l_attr, clip_svg, inner)

    def _cust_path(self, cust, g):
        path = cust.find(A + "pathLst/" + A + "path")
        if path is None:
            return ""
        pw = safe_float(path.get("w")) or g["w"] or 1.0
        ph = safe_float(path.get("h")) or g["h"] or 1.0
        kx, ky = g["w"] / pw, g["h"] / ph

        def pt(node):
            return (safe_float(node.get("x")) * kx, safe_float(node.get("y")) * ky)

        parts = []
        for seg in path:
            t = ln(seg.tag)
            pts = seg.findall(A + "pt")
            if t == "moveTo" and pts:
                x, y = pt(pts[0])
                parts.append("M%.2f,%.2f" % (x, y))
            elif t == "lnTo" and pts:
                x, y = pt(pts[0])
                parts.append("L%.2f,%.2f" % (x, y))
            elif t == "cubicBezTo" and len(pts) == 3:
                a1, a2, a3 = pt(pts[0]), pt(pts[1]), pt(pts[2])
                parts.append("C%.2f,%.2f %.2f,%.2f %.2f,%.2f"
                             % (a1[0], a1[1], a2[0], a2[1], a3[0], a3[1]))
            elif t == "quadBezTo" and len(pts) == 2:
                a1, a2 = pt(pts[0]), pt(pts[1])
                parts.append("Q%.2f,%.2f %.2f,%.2f" % (a1[0], a1[1], a2[0], a2[1]))
            elif t == "arcTo" and pts:
                x, y = pt(pts[0])
                parts.append("L%.2f,%.2f" % (x, y))
            elif t == "close":
                parts.append("Z")
        return " ".join(parts)

    def _conn(self, el, ctx):
        spPr = el.find(P + "spPr")
        xfrm = spPr.find(A + "xfrm") if spPr is not None else None
        g = self._geom(xfrm)
        if g["w"] <= 0 and g["h"] <= 0:
            return ""
        c = "#8a8a8a"
        w = 1.5
        ln_el = spPr.find(A + "ln") if spPr is not None else None
        if ln_el is not None:
            sf = ln_el.find(A + "solidFill")
            if sf is not None:
                c = self.color(sf, c) or c
            if ln_el.get("w"):
                w = max(1.0, emu2px(ln_el.get("w")))
            if ln_el.find(A + "solidFill") is None:
                # 线条颜色走主题样式（p:style/a:lnRef）
                st = el.find(P + "style")
                ref = st.find(A + "lnRef") if st is not None else None
                if ref is not None:
                    c = self.color(ref, c) or c
            else:
                c = self.color(ln_el.find(A + "solidFill"), c) or c
        # 箭头端点（每条线一个独立的 marker，避免多条箭头的 id 打架、颜色串掉）
        cnv = el.find(P + "nvCxnSpPr/" + P + "cNvPr")
        mid = "ah" + ((cnv.get("id") if cnv is not None else "") or "")
        arrow = ""
        if ln_el is not None:
            tail = ln_el.find(A + "tailEnd")
            head = ln_el.find(A + "headEnd")
            if tail is not None and tail.get("type") not in (None, "none"):
                arrow = ' marker-end="url(#%s)"' % mid
            if head is not None and head.get("type") not in (None, "none"):
                arrow += ' marker-start="url(#%s)"' % mid
        anim = self._anim_attr(el, ctx)
        # 没有箭头的细横线/细竖线用一条色块画，省一个 SVG
        if not arrow:
            if g["h"] < 2:
                return ('<div class="s" style="%s;height:%.2fpx;background:%s"%s></div>'
                        % (self._box_css(g), w, c, anim))
            if g["w"] < 2:
                return ('<div class="s" style="%s;width:%.2fpx;background:%s"%s></div>'
                        % (self._box_css(g), w, c, anim))
        marker = ""
        if arrow:
            marker = ('<defs><marker id="%s" viewBox="0 0 10 10" refX="9" refY="5" '
                      'markerWidth="6" markerHeight="6" orient="auto-start-reverse">'
                      '<path d="M0,0 L10,5 L0,10 z" fill="%s"/></marker></defs>'
                      % (mid, c))
        css = self._box_css(g)
        if arrow:
            # 近水平的箭头线高度可能不到 1px：给容器留 1px，箭头靠 overflow 露出来
            css += ";min-width:1px;min-height:1px"
        return ('<div class="s" style="%s"%s><svg width="100%%" height="100%%" '
                'style="overflow:visible">%s<line x1="0" y1="0" x2="%.2f" y2="%.2f" '
                'stroke="%s" stroke-width="%.2f"%s/></svg></div>'
                % (css, anim, marker, g["w"], g["h"], c, w, arrow))

    # ---------------------------------------------------------- 图片
    def _pic(self, el, ctx):
        spPr = el.find(P + "spPr")
        xfrm = spPr.find(A + "xfrm") if spPr is not None else None
        g = self._geom(xfrm)
        if g["w"] <= 0 or g["h"] <= 0:
            return ""
        blipFill = el.find(P + "blipFill")
        blip = blipFill.find(A + "blip") if blipFill is not None else None
        rid = None
        if blip is not None:
            rid = blip.get(R + "embed") or blip.get(R + "link")
        src = self._blip_url_any(rid, ctx.part) if rid else None

        # 视频 / 音频：p:nvPicPr/p:nvPr/a:videoFile（音频也可能挂在这里）
        media_rid = media_part = None
        nv = el.find(P + "nvPicPr")
        nvpr = nv.find(P + "nvPr") if nv is not None else None
        if nvpr is not None:
            for tag in ("videoFile", "audioFile", "quickTimeFile", "wavAudioFile"):
                node = nvpr.find(A + tag)
                if node is None:
                    continue
                media_rid = node.get(R + "link") or node.get(R + "embed")
                if media_rid:
                    break
        if media_rid:
            media_part = self.pkg.target_of(ctx.part, media_rid)
            return self._media(g, ctx, media_rid, media_part, src, el)

        base = [self._box_css(g), "overflow:hidden"]
        if not src:
            base.append("border:1px dashed #c8c8c8")
            return '<div class="s" style="%s"></div>' % ";".join(base)

        crop = blipFill.find(A + "srcRect")
        if crop is not None:
            cl = safe_float(crop.get("l")) / 100000.0
            ct = safe_float(crop.get("t")) / 100000.0
            cr = safe_float(crop.get("r")) / 100000.0
            cb = safe_float(crop.get("b")) / 100000.0
        else:
            cl = ct = cr = cb = 0.0
        # 图片透明度（PowerPoint 的“图片透明度”存成 <a:alphaModFix amt="...">）
        if blip is not None:
            amf = blip.find(A + "alphaModFix")
            if amf is not None and amf.get("amt"):
                op = safe_float(amf.get("amt"), 100000) / 100000.0
                if op < 0.999:
                    base.append("opacity:%.3f" % max(0.0, op))
        css = self._shadow_css(spPr)
        if css:
            base += css
        if any((cl, ct, cr, cb)):
            vw = max(0.02, 1 - cl - cr)
            vh = max(0.02, 1 - ct - cb)
            iw, ih = g["w"] / vw, g["h"] / vh
            inner = ('<img src="%s" alt="" style="position:absolute;width:%.2fpx;'
                     'height:%.2fpx;left:%.2fpx;top:%.2fpx">'
                     % (src, iw, ih, -iw * cl, -ih * ct))
        else:
            inner = ('<img src="%s" alt="" style="width:100%%;height:100%%;'
                     'object-fit:fill">' % src)
        l_attr, l_cls = self._shape_link(el, ctx)
        return '<div class="s%s" style="%s"%s%s>%s</div>' % (
            l_cls, ";".join(base), self._anim_attr(el, ctx), l_attr, inner)

    # ---------------------------------------------------------- 音视频
    def _media(self, g, ctx, rid, part, poster, el=None):
        anim = self._anim_attr(el, ctx)
        # 本页第几个媒体（从 0 起，按出现顺序），逐条自动播放靠它对齐
        mi = getattr(ctx, "media_n", 0)
        ctx.media_n = mi + 1
        ext = ext_of(part) if part else ""
        auto = None
        page_auto = getattr(self, "auto_pages", {}) or {}
        if ctx.slide_no in page_auto:
            auto = 1 if mi in page_auto[ctx.slide_no] else 0
        if not hasattr(ctx, "media"):
            ctx.media = []
        ctx.media.append({"i": mi,
                          "kind": "audio" if ext in AUDIO_EXT else "video",
                          "name": os.path.basename(part) if part else "",
                          "auto": auto})
        mi_attr = ' data-mi="%d"' % mi + ('' if auto is None else ' data-auto="%d"' % auto)
        url = self.assets.add_stream(self.pkg, part) if part else None
        if not url:
            rel = self.pkg.rels(ctx.part).get(rid)
            base = os.path.basename(rel[0]) if rel else ""
            if base:
                for n in sorted(self.pkg.names):
                    if "/media/" in n and os.path.basename(n) == base:
                        part = n
                        url = self.assets.add_stream(self.pkg, n)
                        if url:
                            break
        if not url:
            self.warn("有音视频文件缺失，已用封面图代替")
            if poster:
                return ('<div class="s" style="%s;overflow:hidden"%s><img src="%s" alt="" '
                        'style="width:100%%;height:100%%;object-fit:fill"></div>'
                        % (self._box_css(g), mi_attr, poster))
            return ('<div class="s" style="%s;border:1px dashed #c8c8c8"%s></div>'
                    % (self._box_css(g), mi_attr))

        ext = ext_of(part)
        if ext in AUDIO_EXT:
            la, lc = self._shape_link(el, ctx) if el is not None else ("", "")
            return ('<div class="s%s" style="%s"%s%s%s>'
                    '<div class="ap" data-src="%s" title="点击播放/暂停">'
                    '<span>\u25b6</span></div></div>'
                    % (lc, self._box_css(g), anim, la, mi_attr, url))

        if ext not in VIDEO_OK:
            self.warn("视频格式 %s 浏览器可能无法播放（建议在 PPT 里改用 mp4/H.264）" % ext)
        pos = ('poster="%s" ' % poster) if poster else ""
        la, lc = self._shape_link(el, ctx) if el is not None else ("", "")
        # 视频框又扁又小（常见于被人拖成一条窄带的视频）：浏览器原生控件条塞不进去，
        # 只会露出进度条、看不到播放键。这类改成「封面 + 点一下放大播放」。
        thin = g["h"] < 60 or (g["h"] > 0 and g["w"] / g["h"] > 6.5)
        if thin:
            xs = " xs" if g["h"] < 34 else ""
            return ('<div class="s mvmini%s" style="%s;background:#000"%s%s%s>'
                    '<video class="mv" src="%s" %splaysinline preload="metadata" '
                    'style="width:100%%;height:100%%;object-fit:contain"></video>'
                    '<span class="mvpb" title="点击放大播放"><i>\u25b6</i>'
                    '<em>播放</em></span></div>'
                    % (xs, self._box_css(g), anim, la, mi_attr, url, pos))
        return ('<div class="s%s" style="%s;background:#000"%s%s%s>'
                '<video class="mv" src="%s" %scontrols playsinline preload="metadata" '
                'style="width:100%%;height:100%%;object-fit:contain"></video></div>'
                % (lc, self._box_css(g), anim, la, mi_attr, url, pos))

    # ---------------------------------------------------------- 组合
    def _group(self, el, ctx):
        grpSpPr = el.find(P + "grpSpPr")
        xfrm = grpSpPr.find(A + "xfrm") if grpSpPr is not None else None
        g = self._geom(xfrm)
        ch_off = xfrm.find(A + "chOff") if xfrm is not None else None
        ch_ext = xfrm.find(A + "chExt") if xfrm is not None else None
        ox = emu2px(ch_off.get("x")) if ch_off is not None else 0.0
        oy = emu2px(ch_off.get("y")) if ch_off is not None else 0.0
        cw = emu2px(ch_ext.get("cx")) if ch_ext is not None else g["w"]
        chh = emu2px(ch_ext.get("cy")) if ch_ext is not None else g["h"]
        sx = g["w"] / cw if cw else 1.0
        sy = g["h"] / chh if chh else 1.0
        inner = []
        for child in el:
            inner.append(self.render_node(child, ctx))
        return ('<div class="s" style="%s"%s>'
                '<div style="position:absolute;left:0;top:0;width:%.3fpx;height:%.3fpx;'
                'transform:scale(%.5f,%.5f) translate(%.3fpx,%.3fpx);'
                'transform-origin:0 0">%s</div></div>'
                % (self._box_css(g), self._anim_attr(el, ctx), cw or 1, chh or 1,
                   sx, sy, -ox, -oy, "".join(inner)))

    # ---------------------------------------------------------- 表格 / 图表 / 媒体
    def _frame(self, el, ctx):
        xfrm = el.find(P + "xfrm")
        g = self._geom(xfrm)
        tbl = el.find(".//" + A + "tbl")
        if tbl is not None:
            return self._table(tbl, g, ctx, el)
        if (el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart")
                is not None
                or el.find(".//" + A + "chart") is not None):
            label = "图表"
        elif el.find(".//" + A + "relIds") is not None:
            label = "SmartArt"
        else:
            label = "嵌入对象"
        pic = self._raster_html(g, ctx)
        if pic:
            return pic
        self.raster_req.add(ctx.slide_no)
        self.raster_labels[ctx.slide_no] = label
        return ('<div class="s" style="%s;border:1px dashed #cacaca;'
                'display:flex;align-items:center;justify-content:center;'
                'color:#9a9a9a;font-size:15px">%s</div>'
                % (self._box_css(g), label))

    def _raster_html(self, g, ctx):
        """用本机 PowerPoint 导出的整页 PNG，按坐标裁出这一块。"""
        item = self.raster.get(ctx.slide_no)
        if not item:
            return ""
        url, w, h = item
        if not (g["w"] > 0 and g["h"] > 0 and w > 0 and h > 0):
            return ""
        inner = ('<img src="%s" alt="" style="position:absolute;max-width:none;'
                 'width:%.3f%%;height:%.3f%%;left:%.3f%%;top:%.3f%%">'
                 % (url, w / g["w"] * 100.0, h / g["h"] * 100.0,
                    -g["x"] / g["w"] * 100.0, -g["y"] / g["h"] * 100.0))
        return ('<div class="s" style="%s;overflow:hidden">%s</div>'
                % (self._box_css(g), inner))

    def _table(self, tbl, g, ctx, el=None):
        cols = tbl.findall(A + "tblGrid/" + A + "gridCol")
        widths = [emu2px(c.get("w")) for c in cols]
        total = sum(widths) or g["w"] or 1.0
        k = (g["w"] / total) if g["w"] else 1.0
        widths = [w * k for w in widths]
        # 表样式：只做最常见的「首行强调 + 隔行底纹 + 总计行」，不穷举样式表
        sty = self._table_style(tbl)
        out = ['<table style="border-collapse:collapse;table-layout:fixed;width:%.2fpx">'
               % (g["w"] or total)]
        out.append("<colgroup>" + "".join('<col style="width:%.2fpx">' % w
                                          for w in widths) + "</colgroup>")
        rows = tbl.findall(A + "tr")
        nrow = len(rows)
        for ri, tr in enumerate(rows):
            h = emu2px(tr.get("h")) if tr.get("h") else 0
            out.append('<tr style="height:%.2fpx">' % h)
            band = ""
            if sty:
                if ri == 0 and sty["first"]:
                    band = sty["head"]
                elif ri == nrow - 1 and nrow > 2 and sty["last"]:
                    band = sty["last_css"]
                elif sty["band"] and ri % 2 == 1:
                    band = sty["band_css"]
            for tc in tr.findall(A + "tc"):
                if tc.get("hMerge") in ("1", "true") or tc.get("vMerge") in ("1", "true"):
                    continue
                span = int(safe_float(tc.get("gridSpan"), 1))
                vspan = int(safe_float(tc.get("rowSpan"), 1))
                attrs = ""
                if span > 1:
                    attrs += ' colspan="%d"' % span
                if vspan > 1:
                    attrs += ' rowspan="%d"' % vspan
                tcpr = tc.find(A + "tcPr")
                style = ["vertical-align:middle", "overflow:hidden"]
                pad = self._cell_pad(tcpr)
                style.append(pad)
                diag = self._diag_css(tcpr) if tcpr is not None else ""
                edges = []
                if tcpr is not None:
                    fill = self._fill_css(tcpr)
                    if fill:
                        style.append(fill)
                    for side, key in (("lnL", "left"), ("lnR", "right"),
                                      ("lnT", "top"), ("lnB", "bottom")):
                        node = tcpr.find(A + side)
                        if node is None:
                            continue
                        if node.find(A + "noFill") is not None:
                            style.append("border-%s:none" % key)
                            continue
                        c = self.color(node.find(A + "solidFill"), "#d9d9d9")
                        w = max(1.0, emu2px(node.get("w")) if node.get("w") else 1.0)
                        dash = node.find(A + "prstDash")
                        kind = "solid"
                        if dash is not None:
                            v = dash.get("val") or ""
                            kind = {"dash": "dashed", "sysDash": "dashed",
                                    "lgDash": "dashed", "dot": "dotted",
                                    "sysDot": "dotted", "dashDot": "dashed",
                                    "lgDashDot": "dashed", "lgDashDotDot": "dashed",
                                    "sysDashDot": "dashed"}.get(v, "solid")
                        if node.get("cmpd") in ("dbl", "thickThin", "thinThick",
                                                "tri", "thinThickThin"):
                            kind = "double"
                            w = max(3.0, w)
                        style.append("border-%s:%.2fpx %s %s" % (key, w, kind, c))
                        edges.append((side, c, w))
                    anchor = tcpr.get("anchor")
                    if anchor == "b":
                        style.append("vertical-align:bottom")
                else:
                    for key in ("left", "right", "top", "bottom"):
                        style.append("border-%s:1px solid #d9d9d9" % key)
                if band:
                    style = [x for x in style if not x.startswith("background")]
                    style.append(band)
                if diag:
                    style.append(diag)
                tx = tc.find(A + "txBody")
                cell_html, align = ("", "left")
                if tx is not None:
                    cell_html, align = self._cell_html(tx, ctx)
                style.append("text-align:%s" % align)
                out.append('<td style="%s"%s>%s</td>'
                           % (";".join(style), attrs, cell_html))
            out.append("</tr>")
        out.append("</table>")
        return '<div class="s" style="%s;overflow:hidden"%s>%s</div>' % (
            self._box_css(g), self._anim_attr(el, ctx), "".join(out))

    def _theme_color(self, name):
        c = self.theme.colors.get(name) or ""
        return ("#" + c) if c and not c.startswith("#") else (c or None)

    def _mix(self, c1, c2="#ffffff", k=0.5):
        """两色线性混合，k=0 全 c1，k=1 全 c2。"""
        def rgb(c):
            c = c.lstrip("#")
            if len(c) == 3:
                c = "".join(ch * 2 for ch in c)
            try:
                return [int(c[i:i + 2], 16) for i in (0, 2, 4)]
            except Exception:
                return [255, 255, 255]
        a, b = rgb(c1), rgb(c2)
        return "#%02x%02x%02x" % tuple(int(round(a[i] * (1 - k) + b[i] * k))
                                      for i in range(3))

    def _table_style(self, tbl):
        """把 tableStyleId + firstRow/bandRow/lastRow 折成几条 CSS 色带。

        PowerPoint 的完整样式表有上百张，这里只认「强调色 1～6」这一族：
        首行实色底 + 白字、隔行浅色底、总计行略深。认不出来就返回 None，
        表格退回原来的白底细线，不会更难看。
        """
        pr = tbl.find(A + "tblPr")
        if pr is None:
            return None
        sid = pr.find(A + "tableStyleId")
        flag = lambda k: pr.get(k) in ("1", "true")
        if not (flag("firstRow") or flag("bandRow") or flag("lastRow")):
            return None
        accent = self._theme_color("accent1") or "#4472C4"
        # 样式 id 里能区分「用哪个强调色」的信息不在 XML 里，用的就是主题 accent；
        # 少数灰阶样式（No Style 系列）读出来只有边框，这里靠 fill 缺失自然退化。
        head = ("background-color:%s;color:#ffffff;font-weight:700"
                % accent) if flag("firstRow") else ""
        band = ("background-color:%s" % self._mix(accent, "#ffffff", 0.86)
                if flag("bandRow") else "")
        last = ("background-color:%s" % self._mix(accent, "#ffffff", 0.55)
                if flag("lastRow") else "")
        if not (head or band or last):
            return None
        return {"first": flag("firstRow"), "band": flag("bandRow"),
                "last": flag("lastRow"), "head": head,
                "band_css": band, "last_css": last, "id": sid.text if sid is not None else ""}

    def _cell_pad(self, tcpr):
        """单元格内边距：PPT 默认 0.1 英寸左右，读 marL/marR/marT/marB。"""
        def emu(name, dflt):
            if tcpr is not None and tcpr.get(name):
                return emu2px(tcpr.get(name))
            return dflt
        t = emu("marT", 4.8)
        r = emu("marR", 9.6)
        b = emu("marB", 4.8)
        l = emu("marL", 9.6)
        return "padding:%.2fpx %.2fpx %.2fpx %.2fpx" % (t, r, b, l)

    def _diag_css(self, tcpr):
        """斜线表头：lnTlToBr / lnBlToTr 用 CSS 渐变画一条斜线。"""
        layers = []
        for side, direction in (("lnTlToBr", "to bottom right"),
                                ("lnBlToTr", "to top right")):
            node = tcpr.find(A + side)
            if node is None or node.find(A + "noFill") is not None:
                continue
            c = self.color(node.find(A + "solidFill"), "#000000") or "#000000"
            w = max(1.0, emu2px(node.get("w")) if node.get("w") else 1.0)
            half = min(49.0, max(0.2, w / 2.0))
            layers.append("linear-gradient(%s,transparent %.2f%%,%s %.2f%%,"
                          "%s %.2f%%,transparent %.2f%%)"
                          % (direction, 50 - half, c, 50 - half, c,
                             50 + half, 50 + half))
        if not layers:
            return ""
        return "background-image:%s" % ",".join(layers)

    # ---------------------------------------------------------- 文字
    def _levels_for(self, tx, ctx, ph):
        # 只有占位符才继承母版/版式的文本样式；普通形状与表格单元格不套用，
        # 否则每个形状、每个单元格都会冒出一个母版项目符号
        levels = {}
        if ph is not None:
            for lvl, props in ctx.levels.get(ph_kind(ph), {}).items():
                levels[lvl] = dict(props)
        key = ph_key(ph)
        if key:
            item = ctx.ph_layout.get(key)
            if item:
                for lvl, props in item["levels"].items():
                    levels.setdefault(lvl, {}).update(props)
        lst = tx.find(A + "lstStyle")
        if lst is not None:
            for lvl, props in _lst_levels(lst).items():
                levels.setdefault(lvl, {}).update(props)
        return levels

    def _cell_html(self, tx, ctx):
        body = tx.find(A + "bodyPr")
        anchor = body.get("anchor") if body is not None else None
        align = {"ctr": "center", "r": "right"}.get(anchor or "", "left")
        levels = self._levels_for(tx, ctx, None)
        parts = []
        for p in self._par_html(tx, ctx, levels, cell=True):
            parts.append(p[0])
        return "".join(parts), align

    def _text_html(self, tx, ctx, ph=None):
        body = tx.find(A + "bodyPr")
        l_ins = safe_float(body.get("lIns"), 91440) if body is not None else 91440
        r_ins = safe_float(body.get("rIns"), 91440) if body is not None else 91440
        t_ins = safe_float(body.get("tIns"), 45720) if body is not None else 45720
        b_ins = safe_float(body.get("bIns"), 45720) if body is not None else 45720
        anchor = (body.get("anchor") if body is not None else None) or "t"
        wrap = (body.get("wrap") if body is not None else None) or "square"
        vert = body.get("vert") if body is not None else None
        fit = ""
        scale = 1.0
        if body is not None:
            if body.find(A + "spAutoFit") is not None:
                fit = "sp"
            else:
                norm = body.find(A + "normAutofit")
                if norm is not None:
                    fit = "norm"
                    fs = norm.get("fontScale")
                    if fs:
                        scale = safe_float(fs, 100000) / 100000.0
        justify = {"ctr": "center", "r": "flex-end", "just": "center",
                   "dist": "center"}.get(anchor, "flex-start")
        # PowerPoint 允许文字略微压到右侧内边距上（实测行宽可超出右内边距），
        # 这里把右内边距算作可用宽度，避免比 PowerPoint 早一个字折行。
        pad = "padding:%.2fpx 0 %.2fpx %.2fpx" % (
            emu2px(t_ins), emu2px(b_ins), emu2px(l_ins))
        levels = self._levels_for(tx, ctx, ph)
        items = self._par_html(tx, ctx, levels, scale=scale, wrap=wrap)
        if not items:
            return "", "", justify, fit, False
        style = [pad, "text-align:left",
                 "white-space:pre" if wrap == "none" else "white-space:pre-wrap",
                 "word-break:break-word", "line-height:1.22"]
        if vert in ("vert", "eaVert"):
            style.append("writing-mode:vertical-rl")
        elif vert == "vert270":
            style.append("writing-mode:vertical-rl;transform:rotate(180deg)")
        html = "".join(p[0] for p in items)
        return html, ";".join(style), justify, fit, True

    def _par_html(self, tx, ctx, levels, scale=1.0, wrap="square", cell=False):
        items = []
        auto = 1
        for p in tx.findall(A + "p"):
            ppr = parse_ppr(p.find(A + "pPr"))
            lvl = ppr.get("lvl", 0)
            base = dict(levels.get(lvl, {}))
            for k, v in ppr.items():
                base[k] = v
            st = []
            if base.get("lnPct"):
                # PowerPoint 的百分比行距乘的是字体自身行高（约 1.22em），
                # 而 CSS 的 line-height 百分比乘的是字号，这里补上系数。
                st.append("line-height:%.3f" % (base["lnPct"] * 1.22))
            elif base.get("lnPts"):
                st.append("line-height:%.2fpx" % (base["lnPts"] * 96.0 / 72.0))
            if base.get("spcBef"):
                st.append("margin-top:%.2fpx" % (base["spcBef"] * 96.0 / 72.0))
            if base.get("spcAft"):
                st.append("margin-bottom:%.2fpx" % (base["spcAft"] * 96.0 / 72.0))
            algn = base.get("algn")
            if algn:
                st.append("text-align:%s" % {"ctr": "center", "r": "right",
                                             "just": "justify",
                                             "dist": "justify"}.get(algn, "left"))
            marl = base.get("marL") or 0
            indent = base.get("indent") or 0
            if marl:
                st.append("margin-left:%.2fpx" % marl)

            segs = []
            n_text = 0
            for node in p:
                tag = ln(node.tag)
                if tag == "r":
                    rpr = parse_rpr(node.find(A + "rPr"))
                    t = node.find(A + "t")
                    text = (t.text or "") if t is not None else ""
                    if not text:
                        continue
                    n_text += len(text.strip())
                    segs.append(self._run(text, rpr, base, ctx, scale))
                elif tag == "br":
                    segs.append("<br>")
                elif tag == "fld":
                    t = node.find(A + "t")
                    raw = (t.text or "") if t is not None else ""
                    if node.get("type") == "slidenum":
                        raw = str(ctx.slide_no or 1)
                    if raw:
                        n_text += len(raw.strip())
                        segs.append(esc(raw))
            inner = "".join(segs)

            bullet = ""
            b = base.get("bullet")
            if b == "buChar":
                bullet = base.get("buChar") or "•"
            elif b == "buAutoNum":
                bullet = auto_num(base.get("buAuto", "arabicPeriod"), auto)
            auto = auto + 1 if b == "buAutoNum" else 1

            if bullet and n_text:
                bc = ""
                if base.get("buColorEl") is not None:
                    c = self.color(base["buColorEl"])
                    if c:
                        bc = "color:%s;" % c
                bs = ""
                if base.get("buSz"):
                    bs = "font-size:%.2fem;" % base["buSz"]
                lead = abs(indent) if indent else (marl or 18.0)
                if cell:
                    inner = esc(bullet) + "&nbsp;" + inner
                else:
                    # 悬挂缩进：符号占位后把文字拉回 marL，换行仍对齐正文
                    inner = ('<span style="%s%sdisplay:inline-block;width:%.1fpx;'
                             'margin-left:-%.1fpx;white-space:nowrap;text-indent:0">'
                             '%s</span>%s'
                             % (bc, bs, lead, lead, esc(bullet), inner))
            items.append(('<p style="%s">%s</p>'
                          % (";".join(st), inner if inner else ""), n_text))
        # 去掉尾部空段落（形状自带的空文本框会撑出多余行高）
        while items and not items[-1][1]:
            items.pop()
        return items

    def _run(self, text, rpr, base, ctx, scale=1.0):
        css = []
        size = rpr.get("size") or base.get("size")
        if size:
            css.append("font-size:%.2fpx" % (size * scale * 96.0 / 72.0))
        if rpr.get("bold") or base.get("bold"):
            css.append("font-weight:700")
        if rpr.get("italic") or base.get("italic"):
            css.append("font-style:italic")
        deco = []
        if rpr.get("underline") or base.get("underline"):
            deco.append("underline")
        if rpr.get("strike") or base.get("strike"):
            deco.append("line-through")
        if deco:
            css.append("text-decoration:" + " ".join(deco))
        c = self.color(rpr.get("color_el")) or self.color(base.get("color_el"))
        gcss = self._grad_text_css(rpr.get("grad_el") or base.get("grad_el"))
        if gcss:
            css.append(gcss)
        elif c:
            css.append("color:%s" % c)
        hl = self.color(rpr.get("hl_el"))
        if hl:
            css.append("background-color:%s" % hl)
        names = []
        for k in ("latin", "ea", "cs"):
            v = rpr.get(k) or base.get(k)
            if v:
                names.append(v)
        css.append("font-family:%s" % self.font_stack(names))
        # PowerPoint 里汉字的步进约为 0.97em（字体自身 advance 略小于 1em），
        # 浏览器按 1em 排会早一个字折行；这里按 em 补一点点负字距。
        if not (rpr.get("spc") or base.get("spc")):
            css.append("letter-spacing:-0.03em")
        css += self._text_shadow_css(rpr.get("eff_el") or base.get("eff_el"))
        olc = self.color(rpr.get("ol_el") or base.get("ol_el"))
        if olc:
            w = emu2px(rpr.get("ol_w") or base.get("ol_w") or 12700) * 0.9
            css.append("-webkit-text-stroke:%.2fpx %s" % (max(0.4, w), olc))
            css.append("paint-order:stroke fill")
        if rpr.get("spc"):
            css.append("letter-spacing:%.2fpx" % (rpr["spc"] * 96.0 / 72.0))
        if rpr.get("baseline"):
            css.append("vertical-align:%s" % ("super" if rpr["baseline"] > 0 else "sub"))
            css.append("font-size:smaller")
        if rpr.get("cap") == "all":
            css.append("text-transform:uppercase")
        body = esc(text).replace("\n", "<br>")
        rid = rpr.get("link_rid")
        act = rpr.get("link_action")
        if rid or act:
            attrs, is_url = self._link_attrs(ctx, rid, act)
            if attrs:
                if is_url:
                    return ('<a class="lnk" href="%s" target="_blank" '
                            'style="%s">%s</a>'
                            % (attrs.split('"')[1], ";".join(css), body))
                return ('<a class="lnk" href="#" %s style="%s">%s</a>'
                        % (attrs.strip(), ";".join(css), body))
        return '<span style="%s">%s</span>' % (";".join(css), body)


def auto_num(kind, n):
    pre = ""
    if kind.startswith("romanUc") or kind.startswith("romanLc"):
        vals = [(10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
        out, v = "", n
        for num, sym in vals:
            while v >= num:
                out += sym
                v -= num
        out = out if kind.startswith("romanUc") else out.lower()
        pre = kind.split("romanUc")[-1].split("romanLc")[-1]
        return out + {"ParenBoth": ")", "ParenR": ")", "Period": "."}.get(pre, ".")
    if kind.startswith("alphaUc") or kind.startswith("alphaLc"):
        ch = chr(ord("A") + (n - 1) % 26)
        if kind.startswith("alphaLc"):
            ch = ch.lower()
        pre = kind.replace("alphaUc", "").replace("alphaLc", "")
        return ch + {"ParenBoth": ")", "ParenR": ")", "Period": "."}.get(pre, ".")
    pre = kind.replace("arabic", "")
    return str(n) + {"ParenBoth": ")", "ParenR": ")", "Period": "."}.get(pre, ".")
