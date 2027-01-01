# -*- coding: utf-8 -*-
# 轻阅 · PPT 阅读器 —— 把 PPTX 转成双击即放映的离线 HTML
# Copyright © 2026 1694814063
#
# 本程序是自由软件：你可以依据自由软件基金会发布的 GNU Affero 通用公共许可证
# 第 3 版（或你选择的任何更新版本）重新分发和／或修改它。本程序按“原样”提供，
# 不附带任何担保；甚至不附带适销性或特定用途适用性的默示担保。详见 LICENSE。
# 完整条款：<https://www.gnu.org/licenses/agpl-3.0.html>

"""字体：优先用 PPT 内嵌字体，其次从本机同名字体补齐，生成 @font-face。"""
from __future__ import annotations

import base64
import os
import re
import sys

from .ooxml import A, P, R, ln

# 常见字体（大家机器上基本都有，不必打包，避免体积膨胀）
COMMON = {
    "宋体", "simsun", "新宋体", "nsimsun", "黑体", "simhei", "微软雅黑",
    "microsoft yahei", "microsoft yahei ui", "等线", "dengxian", "楷体", "kaiti",
    "仿宋", "fangsong", "宋体-简", "arial", "calibri", "calibri light",
    "times new roman", "tahoma", "verdana", "segoe ui", "courier new",
    "georgia", "trebuchet ms", "cambria", "consolas", "century gothic",
    "arial black", "impact", "comic sans ms", "wingdings", "symbol",
}

# 可以随生成文件一起分发的自由字体（开源或厂商明确允许免费商用/再分发）。
# 只在「仅嵌入可自由分发的字体」模式下生效，用于对外传播的场景。
FREE_FONTS = {
    "思源黑体", "source han sans", "source han sans cn", "source han sans sc",
    "思源宋体", "source han serif", "source han serif sc",
    "noto sans", "noto sans sc", "noto sans cjk", "noto serif", "noto serif sc",
    "noto sans cjk sc", "noto serif cjk sc",
    "霞鹜文楷", "lxgw wenkai", "lxgw wenkai screen", "霞鹜新晰黑",
    "文泉驿", "wenquanyi", "wenquanyi micro hei", "文泉驿微米黑", "文泉驿正黑",
    "得意黑", "smiley sans", "更纱黑体", "sarasa gothic", "sarasa ui sc",
    "阿里巴巴普惠体", "alibaba pu hui ti",
    "harmonyos sans", "鸿蒙字体", "misans", "mi sans", "oppo sans",
    "jetbrains mono", "fira code", "source code pro", "noto mono",
    "dejavu sans", "dejavu serif", "liberation sans", "liberation serif",
}

# 中文名 <-> 英文名（本机字体表只登记英文名时用得上）
ZH2EN = {
    "宋体": "simsun", "新宋体": "nsimsun", "黑体": "simhei", "微软雅黑": "microsoft yahei",
    "等线": "dengxian", "等线 Light": "dengxian light", "楷体": "kaiti",
    "仿宋": "fangsong", "隶书": "lisu", "幼圆": "youyuan", "华文细黑": "stheiti light",
    "华文楷体": "stkaiti", "华文宋体": "stsong", "华文仿宋": "stfangsong",
    "华文中宋": "stzhongsong", "华文新魏": "stxinwei", "华文琥珀": "sthupo",
    "华文彩云": "stcaiyun", "华文行楷": "stxingkai", "华文隶书": "stliti",
    "方正舒体": "fzshuti", "方正姚体": "fzyaoti", "思源黑体": "source han sans",
    "思源宋体": "source han serif", "阿里巴巴普惠体": "alibaba pu hui ti",
    "汉仪旗黑": "hyqihei", "微软雅黑 Light": "microsoft yahei light",
}

# 厂商族名兜底：本机没装厂商字体（如华文楷体 / STKaiti）时，用同族通用字体顶替。
# 键为小写族名，值为按顺序尝试的兜底族名（中文名或 ZH2EN 里的英文名均可）。
VENDOR_FALLBACK = {
    # 华文（ST）系列
    "华文楷体": ["楷体"], "stkaiti": ["楷体", "kaiti"],
    "华文宋体": ["宋体"], "stsong": ["宋体", "simsun"],
    "华文中宋": ["宋体"], "stzhongsong": ["宋体", "simsun"],
    "华文仿宋": ["仿宋"], "stfangsong": ["仿宋", "fangsong"],
    "华文细黑": ["黑体"], "stheiti light": ["黑体", "simhei"], "stheiti": ["黑体", "simhei"],
    "华文隶书": ["隶书"], "stliti": ["隶书", "lisu"],
    "华文行楷": ["楷体"], "stxingkai": ["楷体", "kaiti"],
    "华文新魏": ["楷体"], "stxinwei": ["楷体", "kaiti"],
    "华文琥珀": ["黑体"], "sthupo": ["黑体", "simhei"],
    "华文彩云": ["黑体"], "stcaiyun": ["黑体", "simhei"],
}

# 可直接剥掉的厂商前缀（中文 / 英文），剥完拿剩余部分再去表里找
_VENDOR_PREFIX_ZH = ("华文", "方正", "汉仪", "华康", "文鼎")
_VENDOR_PREFIX_EN = ("st", "fz", "hy")


def _fallback_names(name):
    """厂商族名的兜底候选名：华文楷体 -> 楷体；stkaiti -> kaiti。"""
    out = []
    low = _norm(name)
    for cand in VENDOR_FALLBACK.get(low, []):
        if cand not in out:
            out.append(cand)
    for pref in _VENDOR_PREFIX_ZH:
        if name.startswith(pref) and len(name) > len(pref):
            rem = name[len(pref):]
            if rem not in out:
                out.append(rem)
    for pref in _VENDOR_PREFIX_EN:
        if low.startswith(pref) and len(low) > len(pref):
            rem = low[len(pref):]
            if rem not in out:
                out.append(rem)
    return out


def _norm(name):
    n = (name or "").strip().lower()
    n = re.sub(r"\s*\((truetype|opentype)\)$", "", n)
    n = n.replace("-", " ")
    return n


def _strip_style(name):
    n = _norm(name)
    for suf in (" extra light", " semilight", " semibold", " extralight",
                " light", " bold", " regular", " italic", " medium", " thin",
                " black", " heavy", " condensed", " narrow"):
        if n.endswith(suf):
            n = n[: -len(suf)].strip()
    return n.strip()


def is_common(name):
    """白名单判断要剥离字重后缀，否则 "等线 Light" 会被误判为非常见。"""
    n = _norm(name)
    if n in COMMON:
        return True
    base = _strip_style(name)
    if base in COMMON:
        return True
    for zh, en in ZH2EN.items():
        if base == _norm(zh) or base == _norm(en):
            return True
    return False


def is_free(name):
    """字体本身是否允许随生成文件分发（开源或厂商免费商用授权）。

    只做「去空格后全等」，英文名另允许前缀包含，避免「宋体」被
    「思源宋体」这类子串误判成可自由分发。
    """
    for key in (_norm(name), _strip_style(name)):
        k = key.replace(" ", "")
        if not k:
            continue
        for free in FREE_FONTS:
            f = free.replace(" ", "")
            if not f:
                continue
            if k == f:
                return True
            if k.isascii() and f.isascii() and min(len(k), len(f)) >= 6:
                if k.startswith(f) or f.startswith(k):
                    return True
    return False


# ------------------------------------------------------------------ 系统字体
def system_fonts():
    """{小写字体名: 文件路径}"""
    table = {}
    if sys.platform.startswith("win"):
        try:
            import winreg
            roots = [
                (winreg.HKEY_LOCAL_MACHINE,
                 r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
                (winreg.HKEY_CURRENT_USER,
                 r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
            ]
            win_dir = os.environ.get("WINDIR", r"C:\Windows")
            for hive, key in roots:
                try:
                    with winreg.OpenKey(hive, key) as k:
                        i = 0
                        while True:
                            try:
                                name, val, _ = winreg.EnumValue(k, i)
                            except OSError:
                                break
                            i += 1
                            if not isinstance(val, str) or not val:
                                continue
                            path = val if os.path.isabs(val) else os.path.join(win_dir, "Fonts", val)
                            if not os.path.exists(path):
                                continue
                            base = _norm(re.sub(r"\s*\((TrueType|OpenType)\)$", "", name, flags=re.I))
                            for part in base.split("&"):
                                for alias in (part.strip(), _strip_style(part)):
                                    if alias and alias not in table:
                                        table[alias] = path
                except OSError:
                    continue
        except Exception:
            pass
        # 中文名映射
        for zh, en in ZH2EN.items():
            p = table.get(en)
            if p:
                table.setdefault(_norm(zh), p)
    else:
        for root in ("/usr/share/fonts", "/usr/local/share/fonts",
                     os.path.expanduser("~/.fonts")):
            for dirpath, _, files in os.walk(root):
                for f in files:
                    if f.lower().endswith((".ttf", ".otf", ".ttc")):
                        table.setdefault(_norm(os.path.splitext(f)[0]), os.path.join(dirpath, f))
    return table


def resolve_system(name, table=None):
    """在本机字体表里查字体，返回 (路径, 实际命中的族名)；未命中 (None, None)。

    命中顺序：原名 → 去字重后缀 → 中英映射 → 包含匹配 → 厂商族名兜底
    （本机没有「华文楷体」时退到「楷体」）。
    """
    table = table if table is not None else system_fonts()

    def hit(cand):
        for key in (_norm(cand), _strip_style(cand), _norm(ZH2EN.get(cand, ""))):
            if key and key in table:
                return table[key]
        return None

    path = hit(name)
    if path:
        return path, name
    # 包含匹配（"Microsoft YaHei UI" -> "microsoft yahei"）
    base = _strip_style(name)
    for key, p in table.items():
        if base and (key.startswith(base) or base in key):
            return p, name
    # 厂商兜底：华文楷体 -> 楷体
    for cand in _fallback_names(name):
        path = hit(cand)
        if path:
            return path, cand
    return None, None


def lookup_system(name, table=None):
    """兼容旧调用：只返回路径。"""
    path, _ = resolve_system(name, table)
    return path


# ------------------------------------------------------------------ 解包 .fntdata
def unwrap_fntdata(blob):
    """返回 (字体字节, 格式) 或 (None, 失败原因)。"""
    if not blob:
        return None, "空文件"
    head = blob[:4]
    if head in (b"\x00\x00\x01\x00", b"OTTO", b"true", b"ttcf"):
        return blob, "ttf"
    if blob[:4] == b"wOFF" or blob[:4] == b"wOF2":
        return blob, "woff"
    # EOT 包装
    try:
        eot_size = int.from_bytes(blob[0:4], "little")
        font_size = int.from_bytes(blob[4:8], "little")
    except Exception:
        eot_size = font_size = 0
    if font_size and eot_size and eot_size >= font_size and eot_size <= len(blob) + 16:
        start = max(0, eot_size - font_size)
        data = blob[start:start + font_size]
        if data[:4] in (b"\x00\x00\x01\x00", b"OTTO", b"true", b"ttcf"):
            return data, "ttf"
        if data[:4] in (b"wOFF", b"wOF2"):
            return data, "woff"
    # MTX 压缩（标准库解不开）
    if blob[:4] == b"MTX\x00" or blob[:3] == b"MTX":
        return None, "MTX 压缩格式（标准库无法还原）"
    return None, "未知嵌入格式"


class FontBook:
    """收集字体并生成 @font-face。"""

    def __init__(self, pkg, out_dir, enabled=True, single_limit=26 * 1024 * 1024,
                 total_limit=160 * 1024 * 1024, mode="multi", policy="all"):
        self.pkg = pkg
        self.out = out_dir
        self.enabled = enabled
        # policy: all = 本机有什么嵌什么（自用）；free = 只嵌可自由分发的字体（对外传播）
        self.policy = "all" if policy not in ("all", "free", "off") else policy
        if self.policy == "off":
            self.enabled = False
        self.single_limit = single_limit
        self.total_limit = total_limit
        self.mode = mode
        self.css = []
        self.embedded = {}      # 小写名 -> 实际 family 名（用于替换 font-family）
        self.skipped = []       # 因授权未嵌入的字体名
        self.used = 0
        self.warnings = []
        self._sys = None
        self._done = set()

    def sys_fonts(self):
        if self._sys is None:
            self._sys = system_fonts()
        return self._sys

    def add(self, name):
        """尝试为一个字体名建立 @font-face。返回 family 名或 None。"""
        low = _norm(name)
        if not self.enabled or not low or low in self._done:
            return self.embedded.get(low)
        self._done.add(low)
        if self.policy == "free" and not is_free(name):
            # 商业字体（微软雅黑、华文、方正等）的授权不允许随文件分发，
            # 这类只写字体名，让看的人用自己的字体渲染。
            if name not in self.skipped:
                self.skipped.append(name)
            return None
        if self.used >= self.total_limit:
            return None
        data, kind, src = None, None, ""

        emb = self._embedded_font(name)
        if emb:
            data, kind = emb[0], emb[1]
            src = "内嵌"
        if data is None:
            path, matched = resolve_system(name, self.sys_fonts())
            if path:
                if matched and _norm(matched) != _norm(name) \
                        and _norm(ZH2EN.get(name, "")) != _norm(matched):
                    self.warnings.append(
                        "「%s」本机未安装，已用「%s」顶替" % (name, matched))
                ext = os.path.splitext(path)[1].lower()
                kind = {".ttf": "ttf", ".otf": "otf", ".ttc": "ttc",
                        ".woff": "woff", ".woff2": "woff2"}.get(ext)
                if kind:
                    try:
                        with open(path, "rb") as f:
                            data = f.read()
                        src = "本机字体"
                    except OSError:
                        data = None
        if not data:
            return None
        if len(data) > self.single_limit:
            self.warnings.append("字体「%s」体积 %.1fMB 超过单个上限，未内置"
                                 % (name, len(data) / 1048576.0))
            return None
        if self.used + len(data) > self.total_limit:
            self.warnings.append("字体总量已到上限，跳过「%s」" % name)
            return None

        family = name.strip()
        url, fmt = self._store(data, kind, family)
        if not url:
            return None
        self.used += len(data)
        self.embedded[low] = family
        local = ",".join("local('%s')" % v for v in {family, name.strip()} if v)
        self.css.append(
            "@font-face{font-family:'%s';src:%s%s url('%s') format('%s');"
            "font-display:swap}" % (family, local + "," if local else "",
                                    "" if local else "", url, fmt))
        return family

    def _embedded_font(self, name):
        """从 ppt/fonts 里取 PPT 内嵌字体。"""
        root = self.pkg.xml("ppt/presentation.xml")
        if root is None:
            return None
        lst = root.find(P + "embeddedFontLst")
        if lst is None:
            return None
        target = _norm(name)
        for ef in lst.findall(P + "embeddedFont"):
            font = ef.find(P + "font")
            tf = font.get("typeface") if font is not None else ""
            if _norm(tf) != target and _strip_style(tf) != _strip_style(name):
                continue
            for tag in ("regular", "bold", "italic", "boldItalic"):
                node = ef.find(P + tag)
                if node is None:
                    continue
                rid = node.get(R + "id")
                tp = self.pkg.target_of("ppt/presentation.xml", rid)
                if not tp:
                    continue
                blob = self.pkg.blob(tp)
                data, kind = unwrap_fntdata(blob)
                if data:
                    return data, kind
                if kind:
                    self.warnings.append(
                        "「%s」是%s，改用本机同名字体代替" % (tf or name, kind))
                    break
        return None

    def _store(self, data, kind, family):
        fmt = {"ttf": "truetype", "otf": "opentype", "ttc": "truetype",
               "woff": "woff", "woff2": "woff2"}.get(kind or "ttf", "truetype")
        ext = {"ttf": ".ttf", "otf": ".otf", "ttc": ".ttc",
               "woff": ".woff", "woff2": ".woff2"}.get(kind or "ttf", ".ttf")
        if self.mode == "single":
            url = "data:font/%s;base64,%s" % (
                "woff2" if ext == ".woff2" else ("woff" if ext == ".woff" else "ttf"),
                base64.b64encode(data).decode("ascii"))
            return url, fmt
        d = os.path.join(self.out, "assets", "fonts")
        os.makedirs(d, exist_ok=True)
        safe = re.sub(r"[^\w\u4e00-\u9fa5-]+", "_", family)[:40] or "font"
        name = "%s%s" % (safe, ext)
        i = 1
        while os.path.exists(os.path.join(d, name)):
            if _read_maybe_same(os.path.join(d, name), data):
                break
            name = "%s_%d%s" % (safe, i, ext)
            i += 1
        with open(os.path.join(d, name), "wb") as f:
            f.write(data)
        return "assets/fonts/%s" % name, fmt


def _read_maybe_same(path, data):
    try:
        if os.path.getsize(path) == len(data):
            with open(path, "rb") as f:
                return f.read(2048) == data[:2048]
    except OSError:
        return False
    return False
