# -*- coding: utf-8 -*-
# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

"""pptx 包解析：zip + OOXML，只用标准库，不依赖 Office。"""
from __future__ import annotations

import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]
R = "{%s}" % NS["r"]


def ln(tag):
    if not isinstance(tag, str):
        return ""
    i = tag.rfind("}")
    return tag[i + 1:] if i >= 0 else tag


def emu2px(v, k=96.0 / 914400.0):
    try:
        return float(v) * k
    except (TypeError, ValueError):
        return 0.0


def safe_float(v, d=0.0):
    try:
        return float(v)
    except (TypeError, ValueError):
        return d


def esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


class Theme:
    def __init__(self):
        self.colors = {
            "dk1": "000000", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6",
            "accent1": "4472C4", "accent2": "ED7D31", "accent3": "A5A5A5",
            "accent4": "FFC000", "accent5": "5B9BD5", "accent6": "70AD47",
            "hlink": "0563C1", "folHlink": "954F72",
        }
        self.major_latin = "Calibri Light"
        self.major_ea = ""
        self.major_cs = ""
        self.minor_latin = "Calibri"
        self.minor_ea = ""
        self.minor_cs = ""


class Package:
    """打开 pptx，按 part 取 XML / 二进制，按 rels 找关联。"""

    def __init__(self, path):
        self.path = path
        self.zf = zipfile.ZipFile(path)
        self.names = set(self.zf.namelist())
        self._xml = {}
        self._rels = {}

    def close(self):
        try:
            self.zf.close()
        except Exception:
            pass

    def has(self, part):
        return bool(part) and part in self.names

    def open_part(self, part):
        """流式打开 zip 里的一个部件（大视频用，不占内存）。"""
        return self.zf.open(part)

    def size_of(self, part):
        try:
            return self.zf.getinfo(part).file_size
        except Exception:
            return 0

    def blob(self, part):
        if not self.has(part):
            return None
        try:
            return self.zf.read(part)
        except Exception:
            return None

    def xml(self, part):
        if part in self._xml:
            return self._xml[part]
        root = None
        data = self.blob(part)
        if data:
            try:
                root = ET.fromstring(data)
            except ET.ParseError:
                root = None
        self._xml[part] = root
        return root

    def rels(self, part):
        if part in self._rels:
            return self._rels[part]
        d, f = posixpath.split(part)
        rel_part = posixpath.join(d, "_rels", f + ".rels")
        out = {}
        root = self.xml(rel_part)
        if root is not None:
            for rel in root:
                rid = rel.get("Id")
                if not rid:
                    continue
                typ = (rel.get("Type") or "").rsplit("/", 1)[-1]
                target = rel.get("Target") or ""
                ext = rel.get("TargetMode") == "External"
                if ext:
                    tp = target
                elif target.startswith("/"):
                    tp = target.lstrip("/")
                else:
                    tp = posixpath.normpath(posixpath.join(d, target))
                out[rid] = (tp, typ, ext)
        self._rels[part] = out
        return out

    def target_of(self, part, rid):
        if not rid:
            return None
        rel = self.rels(part).get(rid)
        if rel and not rel[2]:
            return rel[0]
        return None

    def rel_by_type(self, part, typ):
        if not part:
            return None
        for tp, t, ext in self.rels(part).values():
            if not ext and t == typ and self.has(tp):
                return tp
        return None

    # ---- 结构
    def slide_parts(self):
        root = self.xml("ppt/presentation.xml")
        out = []
        lst = root.find(P + "sldIdLst") if root is not None else None
        if lst is not None:
            for sid in lst.findall(P + "sldId"):
                tp = self.target_of("ppt/presentation.xml", sid.get(R + "id"))
                if self.has(tp):
                    out.append(tp)
        if not out:
            def key(n):
                m = re.search(r"slide(\d+)\.xml$", n)
                return int(m.group(1)) if m else 0
            out = sorted((n for n in self.names
                          if re.match(r"ppt/slides/slide\d+\.xml$", n)), key=key)
        return out

    def is_hidden(self, part):
        """PPT 里「隐藏幻灯片」= p:sld 根节点 show="0"。"""
        root = self.xml(part)
        if root is None:
            return False
        return (root.get("show") or "").strip().lower() in ("0", "false")

    def slide_size(self):
        root = self.xml("ppt/presentation.xml")
        w, h = 12192000, 6858000
        if root is not None:
            sz = root.find(P + "sldSz")
            if sz is not None:
                w = int(safe_float(sz.get("cx"), w)) or w
                h = int(safe_float(sz.get("cy"), h)) or h
        return w, h

    def theme(self):
        th = Theme()
        part = None
        master = self.rel_by_type("ppt/presentation.xml", "slideMaster")
        if master:
            part = self.rel_by_type(master, "theme")
        if part is None:
            cands = sorted(n for n in self.names
                           if re.match(r"ppt/theme/theme\d+\.xml$", n))
            part = cands[0] if cands else None
        root = self.xml(part) if part else None
        if root is None:
            return th
        scheme = root.find(".//" + A + "clrScheme")
        if scheme is not None:
            for child in scheme:
                name = ln(child.tag)
                el = child[0] if len(child) else None
                if el is None:
                    continue
                val = el.get("val") or el.get("lastClr") or ""
                if val:
                    th.colors[name] = val
        fs = root.find(".//" + A + "fontScheme")
        if fs is not None:
            for which in ("major", "minor"):
                node = fs.find(A + which + "Font")
                if node is None:
                    continue
                for sub in ("latin", "ea", "cs"):
                    el = node.find(A + sub)
                    if el is not None:
                        setattr(th, "%s_%s" % (which, sub), el.get("typeface") or "")
        return th


# ------------------------------------------------------------------ 颜色
def _apply_mods(hexv, mods):
    import colorsys
    try:
        r = int(hexv[0:2], 16) / 255.0
        g = int(hexv[2:4], 16) / 255.0
        b = int(hexv[4:6], 16) / 255.0
    except (ValueError, IndexError):
        return "#000000"
    for kind, val in mods:
        if kind in ("lumMod", "lumOff"):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            l = l * val if kind == "lumMod" else l + val
            r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), s)
        elif kind == "tint":
            r = r + (1 - r) * (1 - val)
            g = g + (1 - g) * (1 - val)
            b = b + (1 - b) * (1 - val)
        elif kind == "shade":
            r, g, b = r * val, g * val, b * val
    return "#%02x%02x%02x" % (max(0, min(255, int(round(r * 255)))),
                              max(0, min(255, int(round(g * 255)))),
                              max(0, min(255, int(round(b * 255)))))


def color_of(el, theme, default=None):
    """把一个颜色容器（srgbClr/schemeClr…）解析成 #rrggbb 或 rgba(...)。"""
    if el is None:
        return default
    for child in el:
        name = ln(child.tag)
        hexv = None
        if name == "srgbClr":
            hexv = (child.get("val") or "").upper()
        elif name == "schemeClr":
            hexv = (theme.colors.get(child.get("val") or "", "") or "").upper()
        elif name == "sysClr":
            hexv = (child.get("lastClr") or "000000").upper()
        if not hexv:
            continue
        mods = []
        alpha = None
        for m in child:
            key = ln(m.tag)
            if key == "alpha":
                alpha = safe_float(m.get("val"), 100000) / 100000.0
            elif key in ("lumMod", "lumOff", "tint", "shade"):
                mods.append((key, safe_float(m.get("val"), 100000) / 100000.0))
        out = _apply_mods(hexv, mods)
        if alpha is not None and alpha < 0.999 and out.startswith("#") and len(out) == 7:
            r = int(out[1:3], 16); g = int(out[3:5], 16); b = int(out[5:7], 16)
            return "rgba(%d,%d,%d,%.3f)" % (r, g, b, max(0.0, min(1.0, alpha)))
        return out
    return default
