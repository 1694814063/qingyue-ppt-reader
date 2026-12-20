# -*- coding: utf-8 -*-
# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

"""解析 p:transition（页面切换）与 p:timing（元素动画）。

只做"放映能看到"的部分：切换用 CSS 动画近似，元素入场按点击次序分步出现。
运动路径、强调、退出、Morph 一律降级，不假装能还原。
"""
from __future__ import annotations

import re

from .ooxml import P, A, ln, safe_float

TRANS_MAP = {
    "fade": "fade", "dissolve": "fade", "cut": "cut",
    "push": "push", "pull": "pull", "cover": "cover",
    "wipe": "wipe", "split": "split", "zoom": "zoom",
    "wheel": "zoom", "blinds": "fade", "checker": "fade",
    "circle": "zoom", "diamond": "fade", "plus": "fade",
    "randombar": "fade", "strips": "fade", "wedge": "zoom",
    "newsflash": "fade", "ripple": "zoom", "reveal": "wipe",
    "shred": "fade", "flash": "fade", "vortex": "zoom",
    "random": "random", "morph": "fade", "pan": "push",
    "gallery": "push", "conveyor": "push", "doors": "split", "window": "split",
    "ferris": "zoom", "prism": "zoom", "cube": "push", "flip": "zoom",
    "switch": "push", "flythrough": "zoom", "orbit": "zoom", "curtains": "split",
    "prestige": "split", "wind": "push", "glitter": "fade", "warp": "zoom",
    "honeycomb": "fade", "shred": "fade", "vortex": "zoom", "flash": "fade",
}

SPD_MS = {"slow": 900, "med": 700, "fast": 450}


RANDOM_KINDS = ["fade", "push", "wipe", "zoom", "split", "cover"]


def parse_transition(root, index=0):
    """返回 {'kind':..,'dir':..,'dur':ms} 或 None"""
    mc = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
    choice = root.find(".//" + mc + "Choice/" + P + "transition")
    fb = root.find(".//" + mc + "Fallback/" + P + "transition")
    tr = fb if fb is not None else root.find(P + "transition")
    if tr is None:
        tr = root.find(".//" + P + "transition")
    if tr is None:
        return None
    kind, direction, raw = None, "", ""
    for src in (choice, tr):
        if src is None:
            continue
        for child in src:
            name = ln(child.tag)
            key = TRANS_MAP.get(name.lower())
            if key is None:
                continue
            kind, raw = key, name.lower()
            direction = child.get("dir") or ""
            if raw == "split":
                direction = child.get("orient") or ""
            break
        if kind:
            break
    # 「随机」按页号轮换，模仿 PowerPoint 每次不同的效果（同一页每次都一样，别闪）
    if kind == "random":
        kind = RANDOM_KINDS[index % len(RANDOM_KINDS)]
        if kind in ("push", "wipe", "cover", "split") and not direction:
            direction = ["l", "u", "r", "d"][index % 4]
    if kind is None:
        return None
    dur = 0
    for src_tr in (choice, tr):
        if src_tr is None:
            continue
        for k, v in src_tr.attrib.items():
            if k.endswith("}dur"):
                dur = max(dur, int(safe_float(v, 0)))
    if not dur:
        dur = SPD_MS.get(tr.get("spd") or "med", 700)
    auto = tr.get("advTm")
    return {"kind": kind, "dir": direction, "dur": max(120, min(dur, 3000)),
            "auto": int(safe_float(auto, 0))}


def _first_delay(cTn):
    st = cTn.find(P + "stCondLst")
    if st is None:
        return 0, False
    delay, need_click = 0, False
    for cond in st.findall(P + "cond"):
        d = cond.get("delay")
        if d == "indefinite":
            need_click = True
        elif d is not None:
            try:
                delay = max(delay, int(d))
            except ValueError:
                pass
    return delay, need_click


def _effect(cTn, sw, sh):
    cls = cTn.get("presetClass") or ""
    if cls not in ("entr", "exit", "emph"):
        return None
    delay, _ = _first_delay(cTn)
    dur = int(safe_float(cTn.get("dur"), 500) or 500)
    kind = "appear"
    dx = dy = 0.0
    s0 = 1.0
    for el in cTn.iter():
        tag = ln(el.tag)
        if tag == "animEffect":
            f = (el.get("filter") or "").lower()
            if "fade" in f or "dissolve" in f or "flash" in f:
                kind = "fade"
            elif "wipe" in f:
                kind = "wipe"
            elif "circle" in f or "wheel" in f:
                kind = "zoom"
        elif tag == "animMotion":
            path = el.get("path") or ""
            m = re.match(r"\s*M\s+(-?[\d.]+)[ ,]+(-?[\d.]+)", path)
            if m:
                dx += float(m.group(1)) * sw
                dy += float(m.group(2)) * sh
                kind = "fly" if kind == "appear" else kind
        elif tag == "animScale":
            frm = el.find(P + "from")
            if frm is not None:
                s0 = min(s0, safe_float(frm.get("x"), 100000) / 100000.0)
                kind = "zoom" if kind == "appear" else kind
    return {"cls": cls, "kind": kind, "delay": delay,
            "dur": max(60, min(dur, 4000)),
            "dx": round(dx, 1), "dy": round(dy, 1),
            "s0": round(max(0.05, s0), 3)}


def parse_timing(root, sw, sh):
    """返回 (steps, has_anim)。steps = [{auto, delay, items:[{spid, eff}]}]"""
    timing = root.find(P + "timing")
    if timing is None:
        return [], False
    tn = timing.find(P + "tnLst")
    if tn is None:
        return [], False
    seq = tn.find(".//" + P + "seq")
    if seq is None:
        return [], False
    main = seq.find(P + "cTn")
    if main is None:
        return [], False
    holder = main.find(P + "childTnLst")
    if holder is None:
        return [], False

    steps = []
    for par in holder.findall(P + "par"):
        c = par.find(P + "cTn")
        if c is None:
            continue
        delay, need_click = _first_delay(c)
        items = []
        for sub in c.iter(P + "cTn"):
            if sub is c:
                continue
            e = _effect(sub, sw, sh)
            if not e:
                continue
            spids = [t.get("spid") for t in sub.iter(P + "spTgt")]
            if not spids:
                continue
            items.append({"spid": spids[0], "eff": e})
        # 同一个元素在一次点击里可能挂着多个效果，只留最强的那个
        merged = {}
        for it in items:
            cur = merged.get(it["spid"])
            if cur is None or _rank(it["eff"]["kind"]) > _rank(cur["kind"]):
                merged[it["spid"]] = it["eff"]
            elif it["eff"]["delay"] or it["eff"]["dur"] > cur["dur"]:
                merged[it["spid"]] = dict(cur, delay=max(cur["delay"], it["eff"]["delay"]),
                                          dur=max(cur["dur"], it["eff"]["dur"]))
        if not merged:
            continue
        steps.append({"auto": not need_click, "delay": delay,
                      "items": [{"spid": k, "eff": v} for k, v in merged.items()]})
    return steps, bool(steps)


def _rank(kind):
    return {"appear": 0, "fade": 1, "wipe": 2, "zoom": 3, "fly": 4}.get(kind, 0)


def shape_anim_map(steps):
    """spid -> (step_index, eff)"""
    m = {}
    for i, st in enumerate(steps):
        for it in st["items"]:
            m[it["spid"]] = (i, it["eff"])
    return m
