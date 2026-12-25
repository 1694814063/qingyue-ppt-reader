# -*- coding: utf-8 -*-
# 轻阅 · PPT 阅读器 —— 把 PPTX 转成双击即放映的离线 HTML
# Copyright © 2026 1694814063
#
# 本程序是自由软件：你可以依据自由软件基金会发布的 GNU Affero 通用公共许可证
# 第 3 版（或你选择的任何更新版本）重新分发和／或修改它。本程序按“原样”提供，
# 不附带任何担保；甚至不附带适销性或特定用途适用性的默示担保。详见 LICENSE。
# 完整条款：<https://www.gnu.org/licenses/agpl-3.0.html>

"""图形界面（只用 Python 自带的 Tkinter，不依赖任何第三方库）。"""
from __future__ import annotations

import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from . import core
from . import pack as packmod
from .office import available as office_available

BG = "#f6f7f9"
ACCENT = "#2b6cf6"

# 字体策略三选一：(界面上显示的文字, 传给 FontBook 的 policy)
FONT_MODES = (
    ("全部字体（最接近原 PPT，体积最大）", "all"),
    ("只嵌可自由分发的字体（可公开传，字形略有差异）", "free"),
    ("不嵌字体（用本机字体，体积最小）", "off"),
)
PACK_NONE = "不打包"


def is_self_use():
    """内部判定：程序所在目录放了「自用」标记时，生成的文件不写来源信息。

    这是作者自用的唯一出口，**不对界面暴露、不在任何文档里说明**。
    对外一律写来源信息；只有放了这个标记文件的那份才不写。
    """
    import sys
    if getattr(sys, "frozen", False):
        dirs = [os.path.dirname(os.path.abspath(sys.executable))]
    else:
        here = os.path.dirname(os.path.abspath(__file__))
        dirs = [here, os.path.dirname(here)]
    for base in dirs:
        for name in ("自用", "自用.txt", "selfuse.txt"):
            if os.path.exists(os.path.join(base, name)):
                return True
    return False


def default_out(pptx):
    base = os.path.splitext(os.path.basename(pptx))[0]
    parent = os.path.dirname(os.path.abspath(pptx))
    return os.path.join(parent, base + "_阅读版")


class App:
    def __init__(self, root):
        self.root = root
        self.path = tk.StringVar()
        self.out = tk.StringVar()
        self.single = tk.BooleanVar(value=False)
        # 字体：三选一，用户自己定（默认只嵌可自由分发的，公开传不会踩授权）
        self.font_mode = tk.StringVar(value=FONT_MODES[1][0])
        self._font_map = dict(FONT_MODES)
        # 来源信息：始终写入，界面上只做提示，不可取消
        self.notice_always = tk.BooleanVar(value=True)
        # 输出目录里附一份第三方声明（对外分发时用，默认附）
        self.with_notices = tk.BooleanVar(value=True)
        # 图表/SmartArt 转图：默认关，要用 Office 才勾
        self.office = tk.BooleanVar(value=False)
        # 逐条自动播放：{页号(str): [媒体序号…]}，没设就 None（跟全局开关）
        self.auto_map = {}
        # 打包：下拉里连「不打包」一起选，默认不打包
        self.pack_fmt = tk.StringVar(value=PACK_NONE)
        self._pack_map = dict((packmod.FORMATS[k], k) for k in packmod.ORDER
                              if packmod.is_available(k))
        self._pack_choices = [PACK_NONE] + list(self._pack_map.keys())
        self._pack_map[PACK_NONE] = None
        self.with_hidden = tk.BooleanVar(value=False)
        self.autoplay = tk.BooleanVar(value=True)
        self.audio_autoplay = tk.BooleanVar(value=False)
        self.busy = False
        self._build()

    # ------------------------------------------------------------ 界面
    def _build(self):
        r = self.root
        r.title("轻阅 · PPT 阅读器")
        r.geometry("760x540")
        r.minsize(680, 480)
        r.configure(bg=BG)

        top = tk.Frame(r, bg=BG)
        top.pack(fill="x", padx=18, pady=(16, 6))
        tk.Label(top, text="PPT 阅读器", font=("Microsoft YaHei UI", 15, "bold"),
                 bg=BG, fg="#1c1f26").pack(side="left")
        tk.Label(top, text="打开就能放映 · 字体内置 · 无需装 Office",
                 font=("Microsoft YaHei UI", 9), bg=BG, fg="#8a909c").pack(
            side="left", padx=10, pady=(6, 0))

        box = tk.LabelFrame(r, text=" 文件 ", bg=BG, fg="#4a505c",
                            font=("Microsoft YaHei UI", 9), bd=1, relief="solid",
                            labelanchor="nw")
        box.pack(fill="x", padx=18, pady=8)
        row = tk.Frame(box, bg=BG)
        row.pack(fill="x", padx=12, pady=(10, 6))
        tk.Entry(row, textvariable=self.path, font=("Microsoft YaHei UI", 9),
                 relief="solid", bd=1, bg="#fff").pack(side="left", fill="x",
                                                       expand=True, ipady=4)
        tk.Button(row, text="选择文件", command=self.pick,
                  font=("Microsoft YaHei UI", 9), relief="flat", bg="#e8ebf0",
                  activebackground="#dde1e8", padx=12, cursor="hand2").pack(
            side="left", padx=(8, 0))

        row2 = tk.Frame(box, bg=BG)
        row2.pack(fill="x", padx=12, pady=(0, 10))
        tk.Label(row2, text="输出到", font=("Microsoft YaHei UI", 9), bg=BG,
                 fg="#6b7280").pack(side="left")
        tk.Entry(row2, textvariable=self.out, font=("Microsoft YaHei UI", 9),
                 relief="solid", bd=1, bg="#fff").pack(side="left", fill="x",
                                                       expand=True, ipady=3, padx=6)
        tk.Button(row2, text="换目录", command=self.pick_out,
                  font=("Microsoft YaHei UI", 9), relief="flat", bg="#e8ebf0",
                  activebackground="#dde1e8", padx=10, cursor="hand2").pack(side="left")

        opt = tk.LabelFrame(r, text=" 选项 ", bg=BG, fg="#4a505c",
                            font=("Microsoft YaHei UI", 9), bd=1, relief="solid",
                            labelanchor="nw")
        opt.pack(fill="x", padx=18, pady=6)
        frow = tk.Frame(opt, bg=BG)
        frow.pack(anchor="w", padx=12, pady=(8, 0), fill="x")
        tk.Label(frow, text="字体", font=("Microsoft YaHei UI", 9), bg=BG,
                 fg="#6b7280").pack(side="left")
        ttk.Combobox(frow, textvariable=self.font_mode, width=40,
                     state="readonly",
                     values=[m[0] for m in FONT_MODES]).pack(side="left", padx=(6, 0))
        tk.Checkbutton(opt, text="生成的文件会写入来源信息（AGPL-3.0 要求，不可关闭）",
                       variable=self.notice_always, bg=BG, state="disabled",
                       font=("Microsoft YaHei UI", 9), activebackground=BG,
                       disabledforeground="#8a909c").pack(
            anchor="w", padx=12, pady=(2, 0))
        tk.Checkbutton(opt, text="在输出目录附一份第三方声明（对外分发用）",
                       variable=self.with_notices, bg=BG,
                       font=("Microsoft YaHei UI", 9), activebackground=BG).pack(
            anchor="w", padx=12, pady=(2, 0))
        tk.Checkbutton(opt, text="单文件 HTML（图片视频字全都塞进一个文件，方便拷走）",
                       variable=self.single, bg=BG,
                       font=("Microsoft YaHei UI", 9), activebackground=BG).pack(
            anchor="w", padx=12, pady=(2, 0))
        pk = tk.Frame(opt, bg=BG)
        pk.pack(anchor="w", padx=12, pady=(2, 0), fill="x")
        tk.Label(pk, text="转换完打包", font=("Microsoft YaHei UI", 9), bg=BG,
                 fg="#6b7280").pack(side="left")
        self.pack_box = ttk.Combobox(pk, textvariable=self.pack_fmt, width=26,
                                     state="readonly",
                                     values=self._pack_choices)
        self.pack_box.pack(side="left", padx=(6, 0))
        tk.Checkbutton(opt, text="也放隐藏幻灯片（默认跟 PowerPoint 放映一样跳过）",
                       variable=self.with_hidden, bg=BG,
                       font=("Microsoft YaHei UI", 9), activebackground=BG).pack(
            anchor="w", padx=12, pady=(2, 0))
        self.b_office = tk.Checkbutton(
            opt, text="用本机 PowerPoint 把图表/SmartArt 转成图片（默认关，转换时多开一次 Office）",
            variable=self.office, bg=BG,
            font=("Microsoft YaHei UI", 9), activebackground=BG)
        self.b_office.pack(anchor="w", padx=12, pady=(2, 0))
        if not office_available():
            self.b_office.configure(state="disabled", fg="#8a909c",
                                    text="用本机 PowerPoint 把图表/SmartArt 转成图片（本机没检测到 Office）")
        tk.Checkbutton(opt, text="视频进入本页自动播放（没勾逐条时按 PPT 设置，这里是兜底）",
                       variable=self.autoplay, bg=BG,
                       font=("Microsoft YaHei UI", 9), activebackground=BG).pack(
            anchor="w", padx=12, pady=(2, 0))
        audio_row = tk.Frame(opt, bg=BG)
        audio_row.pack(anchor="w", padx=12, pady=(2, 10), fill="x")
        tk.Checkbutton(audio_row, text="音频进入本页自动播放（同上，兜底）",
                       variable=self.audio_autoplay, bg=BG,
                       font=("Microsoft YaHei UI", 9), activebackground=BG).pack(side="left")
        self.b_auto = tk.Button(audio_row, text="逐条挑…", command=self.pick_autoplay,
                                font=("Microsoft YaHei UI", 9), relief="flat",
                                bg="#e8ebf0", activebackground="#dde1e8",
                                padx=10, cursor="hand2")
        self.b_auto.pack(side="left", padx=(10, 0))

        btns = tk.Frame(r, bg=BG)
        btns.pack(fill="x", padx=18, pady=(10, 4))
        self.b_open = tk.Button(btns, text="打开阅读", command=lambda: self.run(True),
                                font=("Microsoft YaHei UI", 10, "bold"),
                                bg=ACCENT, fg="#fff", relief="flat",
                                activebackground="#1f5ae0", activeforeground="#fff",
                                padx=22, pady=7, cursor="hand2")
        self.b_open.pack(side="left")
        self.b_export = tk.Button(btns, text="只导出 HTML", command=lambda: self.run(False),
                                  font=("Microsoft YaHei UI", 10), bg="#e8ebf0",
                                  relief="flat", activebackground="#dde1e8",
                                  padx=16, pady=7, cursor="hand2")
        self.b_export.pack(side="left", padx=8)
        self.b_edit = tk.Button(btns, text="编辑版式…", command=self.open_edit,
                                font=("Microsoft YaHei UI", 10), bg="#e8ebf0",
                                relief="flat", activebackground="#dde1e8",
                                padx=14, pady=7, cursor="hand2", state="disabled")
        self.b_edit.pack(side="left", padx=(0, 8))
        tk.Button(btns, text="打开输出目录", command=self.open_out,
                  font=("Microsoft YaHei UI", 10), bg="#e8ebf0", relief="flat",
                  activebackground="#dde1e8", padx=14, pady=7, cursor="hand2").pack(
            side="left")

        self.log = tk.Text(r, height=9, bg="#1f2228", fg="#c9d1dc", bd=0,
                           font=("Consolas", 9), padx=10, pady=8, wrap="word")
        self.log.pack(fill="both", expand=True, padx=18, pady=(6, 4))
        self.log.configure(state="disabled")

        self.status = tk.Label(r, text="选择一个 .pptx 文件开始", anchor="w",
                               bg=BG, fg="#8a909c", font=("Microsoft YaHei UI", 9))
        self.status.pack(fill="x", padx=18, pady=(0, 10))
        self.root.bind("<Return>", lambda e: self.run(True))

    # ------------------------------------------------------------ 交互
    def pick(self):
        p = filedialog.askopenfilename(
            title="选择 PPTX",
            filetypes=[("PowerPoint 文件", "*.pptx *.pptm *.ppsx"), ("所有文件", "*.*")])
        if p:
            self.path.set(p)
            self.out.set(default_out(p))
            self.auto_map = {}
            try:
                self.b_auto.configure(text="逐条挑…")
            except Exception:
                pass

    def pick_out(self):
        p = filedialog.askdirectory(title="选择输出目录")
        if p:
            self.out.set(p)

    def pick_autoplay(self):
        p = self.path.get().strip().strip('"')
        if not p or not os.path.isfile(p):
            messagebox.showinfo("先选文件", "先选一个 .pptx，再来挑哪条音视频自动播。")
            return
        items = self._scan_or_warn(p)
        if items is None:
            return
        if not items:
            messagebox.showinfo("没有音视频", "这份稿子里没有音视频，用上面的全局开关就够。")
            return
        spec = self.media_dialog(items, first=True)
        if spec is None:
            return
        self.auto_map = spec

    def _scan_or_warn(self, p):
        try:
            return core.scan_media(p)
        except Exception as exc:
            messagebox.showerror("扫不动", "这个文件读不了音视频清单：%s" % exc)
            return None

    def _preview(self, pptx, part, name):
        """把包里的音视频解到临时目录，用系统默认播放器打开试看。"""
        import shutil
        import tempfile
        import zipfile
        try:
            d = os.path.join(tempfile.gettempdir(), "qingyue-preview")
            os.makedirs(d, exist_ok=True)
            dst = os.path.join(d, os.path.basename(part) or name or "media")
            if not os.path.isfile(dst) or os.path.getsize(dst) == 0:
                with zipfile.ZipFile(pptx) as z:
                    with z.open(part) as src, open(dst, "wb") as f:
                        shutil.copyfileobj(src, f, 1 << 20)
            os.startfile(dst)  # type: ignore[attr-defined]
        except Exception as exc:
            messagebox.showwarning("试看失败", "没能打开这个文件试看：%s" % exc)

    def media_dialog(self, items, first=False):
        """音视频自动播放弹窗：默认按 PPT 自己的设置，每条都能改，能试看。

        返回 {页号(str): [要自动播的序号]}（会覆盖全局开关）；取消返回 None。
        """
        p = self.path.get().strip().strip('"')
        n_ppt = sum(1 for it in items if it.get("auto"))
        win = tk.Toplevel(self.root)
        win.title("音视频自动播放" if first else "逐条选：哪个音视频进页就自动播")
        win.configure(bg=BG)
        win.geometry("640x600")
        win.transient(self.root)
        win.grab_set()
        tk.Label(win, text=("这份稿子有 %d 条音视频。默认按 PPT 里的设置：%d 条进页就播，"
                            "其余点了才播。\n想改就勾／取消，不确定就点「试看」。"
                            "确认后才开始转换。")
                           % (len(items), n_ppt),
                 bg=BG, font=("Microsoft YaHei UI", 9), fg="#4a505c",
                 wraplength=600, justify="left").pack(anchor="w", padx=14, pady=(12, 6))
        wrap = tk.Frame(win, bg=BG)
        wrap.pack(fill="both", expand=True, padx=14)
        cv = tk.Canvas(wrap, bg="#fff", highlightthickness=1,
                       highlightbackground="#d6d9df")
        sb = tk.Scrollbar(wrap, orient="vertical", command=cv.yview)
        inner = tk.Frame(cv, bg="#fff")
        inner.bind("<Configure>",
                   lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.create_window((0, 0), window=inner, anchor="nw")
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        rows = []
        for it in items:
            dflt = it.get("auto")
            if dflt is None:
                dflt = False          # PPT 没标注：按"点了才播"，最安全
            v = tk.BooleanVar(value=bool(dflt))
            rows.append((it, v))
            line = tk.Frame(inner, bg="#fff")
            line.pack(fill="x", padx=6, pady=2)
            txt = "第 %d 页 · %s · %s · %.2f MB%s   PPT：%s" % (
                it["page"], "视频" if it["kind"] == "video" else "音频",
                it["name"] or "（无名）", it["mb"],
                "（隐藏页）" if it["hidden"] else "",
                {True: "进页就播", False: "点了才播"}.get(it.get("auto"), "未标注"))
            tk.Checkbutton(line, text=txt, variable=v, bg="#fff",
                           font=("Microsoft YaHei UI", 9), activebackground="#fff",
                           anchor="w").pack(side="left")
            part = it.get("part") or ""
            if part:
                tk.Button(line, text="试看",
                          command=lambda q=part, n=it["name"]: self._preview(p, q, n),
                          font=("Microsoft YaHei UI", 8), relief="flat", bg="#eef1f6",
                          activebackground="#e2e6ee", padx=8).pack(side="right")

        row = tk.Frame(win, bg=BG)
        row.pack(fill="x", padx=14, pady=(10, 4))

        def bulk(kind, val):
            for it, v in rows:
                if kind == "*" or it["kind"] == kind:
                    v.set(val)

        def by_ppt():
            for it, v in rows:
                v.set(bool(it.get("auto")))

        for txt, fn in (("按 PPT 设置", by_ppt),
                        ("全部自动播", lambda: bulk("*", True)),
                        ("全部不自动播", lambda: bulk("*", False)),
                        ("视频全不勾", lambda: bulk("video", False)),
                        ("音频全不勾", lambda: bulk("audio", False))):
            tk.Button(row, text=txt, command=fn,
                      font=("Microsoft YaHei UI", 9), relief="flat", bg="#e8ebf0",
                      activebackground="#dde1e8", padx=8).pack(side="left", padx=(0, 6))

        def ok():
            spec = {}
            for it, v in rows:
                spec.setdefault(it["page"], [])
                if v.get():
                    spec[it["page"]].append(it["i"])
            self.auto_map = dict((str(k), sorted(v)) for k, v in spec.items())
            self._dlg_spec = self.auto_map
            n = sum(len(v) for v in spec.values())
            try:
                self.b_auto.configure(text="逐条挑…（%d 条自动播）" % n)
            except Exception:
                pass
            self.say("音视频自动播放：%d 条进页就播，%d 条点了才播"
                     % (n, len(items) - n))
            win.destroy()

        btn = tk.Frame(win, bg=BG)
        btn.pack(fill="x", padx=14, pady=(4, 12))
        tk.Button(btn, text="就按这个转", command=ok, font=("Microsoft YaHei UI", 10),
                  bg=ACCENT, fg="#fff", relief="flat", activebackground="#1f5ae0",
                  activeforeground="#fff", padx=20, pady=4).pack(side="right")
        tk.Button(btn, text="取消", command=win.destroy,
                  font=("Microsoft YaHei UI", 10), bg="#e8ebf0", relief="flat",
                  activebackground="#dde1e8", padx=16, pady=4).pack(
            side="right", padx=8)
        self._dlg_spec = None
        self.root.wait_window(win)
        try:
            self.root.lift()
        except Exception:
            pass
        return self._dlg_spec

    def ask_media(self, p):
        """转换前：有音视频就弹窗让用户定，返回 True 表示可以继续。"""
        items = self._scan_or_warn(p)
        if not items:
            self.auto_map = None
            return True
        # 上次这个输出目录里的选择优先当默认，其次才是 PPT 自己的设置
        out = self.out.get().strip()
        if out:
            try:
                import json
                with open(os.path.join(out, core.AUTOPLAY_NAME), encoding="utf-8") as f:
                    saved = json.load(f)
                for it in items:
                    lst = saved.get(str(it["page"]))
                    if lst is not None:
                        idx = set(int(x) for x in lst)
                        it["auto"] = it["i"] in idx
                self.say("沿用上次这个目录里的自动播放选择（改了就按新的记）")
            except Exception:
                pass
        spec = self.media_dialog(items, first=True)
        if spec is None:
            self.say("已取消：没有开始转换")
            return False
        return True

    def open_out(self):
        d = self.out.get().strip()
        if d and os.path.isdir(d):
            try:
                os.startfile(d)  # type: ignore[attr-defined]
            except AttributeError:
                import webbrowser
                webbrowser.open("file://" + d)
        else:
            messagebox.showinfo("提示", "还没有输出目录，先转换一次吧。")

    def say(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
        self.status.configure(text=text)
        self.root.update_idletasks()

    def run(self, open_after=True):
        if self.busy:
            return
        p = self.path.get().strip().strip('"')
        if not p:
            self.pick()
            p = self.path.get().strip().strip('"')
            if not p:
                return
        if not os.path.isfile(p):
            messagebox.showwarning("找不到文件", "这个路径下没有文件：\n%s" % p)
            return
        out = self.out.get().strip() or default_out(p)
        self.out.set(out)
        # 有音视频就先弹窗：默认按 PPT 里的设置，用户定完再开始打包 HTML
        if not self.ask_media(p):
            return
        self.busy = True
        self.b_open.configure(state="disabled")
        self.b_export.configure(state="disabled")
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        threading.Thread(target=self._work, args=(p, out, open_after),
                         daemon=True).start()

    def _work(self, path, out, open_after):
        try:
            policy = self._font_map.get(self.font_mode.get(), "free")
            r = core.convert(path, out, single=self.single.get(),
                             embed_fonts=(policy != "off"),
                             with_hidden=self.with_hidden.get(),
                             autoplay=self.autoplay.get(),
                             audio_autoplay=self.audio_autoplay.get(),
                             font_policy=policy,
                             notice=not is_self_use(),
                             with_notices=self.with_notices.get(),
                             autoplay_list=(self.auto_map or None),
                             office=self.office.get(),
                             pack_fmt=self._pack_map.get(self.pack_fmt.get()),
                             progress=lambda t: self.root.after(0, self.say, t))
            self.root.after(0, self._done, r, out, open_after)
        except Exception as exc:
            self.root.after(0, self._fail, exc)

    def _fail(self, exc):
        self.busy = False
        self.b_open.configure(state="normal")
        self.b_export.configure(state="normal")
        self.say("出错：%s" % exc)
        messagebox.showerror("出错", str(exc))

    def _done(self, r, out, open_after):
        self.busy = False
        self.b_open.configure(state="normal")
        self.b_export.configure(state="normal")
        if not r.ok:
            self.say("✗ " + r.error)
            messagebox.showerror("没有成功", r.error)
            return
        self.say("✓ 完成：%d 页，用时 %.1f 秒" % (r.slides, r.seconds))
        if r.hidden:
            self.say("已跳过 %d 页隐藏幻灯片" % r.hidden)
        self.say("输出：%s" % out)
        self.say("体积：%.1f MB" % (r.size / 1048576.0))
        if r.pack_path:
            self.say("已打包：%s（%.1f MB）" % (r.pack_path, r.pack_size / 1048576.0))
        if r.fonts:
            self.say("已内置字体：%s" % "、".join(r.fonts))
        else:
            self.say("字体：使用本机字体显示")
        if r.notices_path:
            self.say("第三方声明：%s" % os.path.basename(r.notices_path))
        for w in r.warnings:
            self.say("· 提示：" + w)
        if open_after:
            core.open_reader(r.html_path, fullscreen=True)
            self.say("已在放映窗口打开。← → 翻页，F 全屏，N 看备注，D 批注，Q 选页。")
        self.last_result = r
        try:
            state = "normal" if getattr(r, "editable", False) else "disabled"
            self.b_edit.configure(state=state)
        except Exception:
            pass
        if not getattr(r, "editable", False):
            self.say("这份不支持简易编辑（单文件版、页数超过 60 或 HTML 太大），只能放映。")

    def open_edit(self):
        r = getattr(self, "last_result", None)
        if not r or not r.ok:
            messagebox.showinfo("先转一次", "先转换成功，再来编辑版式。")
            return
        if not getattr(r, "editable", False):
            messagebox.showinfo("这份不能编辑",
                                "单文件版、页数超过 60 或 HTML 超过 80MB 的只放映，不支持编辑。")
            return
        core.open_reader(r.html_path, fullscreen=False, edit=True)
        self.say("已打开编辑窗口：拖动元素改位置，双击文字直接改，"
                 "改完点「导出为新 HTML」可以另存一份。")


def run():
    root = tk.Tk()
    try:
        root.tk.call("tk", "scaling", 1.25)
    except Exception:
        pass
    App(root)
    root.mainloop()
