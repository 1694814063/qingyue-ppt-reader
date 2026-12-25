# -*- coding: utf-8 -*-
"""借本机 PowerPoint（COM）把幻灯片导出成 PNG。

为什么是「整页导出再裁」而不是逐个 shape 导出：
  · 只开一次 PowerPoint、只走一遍 Export，几百页的课件也就一两分钟；
  · shape 导出的坐标、旋转、组合层级要一个个对，出错面大；
  · 整页图按占位框的 EMU 坐标在 CSS 里裁，结果和 PowerPoint 里看到的完全一致。

约束（和项目其它部分一致）：不引入 pywin32，只用 subprocess + PowerShell。
失败一律返回空 dict，由调用方回落到占位框，绝不阻断转换。
"""
import hashlib
import json
import os
import shutil
import subprocess
import tempfile

PS_SCRIPT = r"""
param(
  [Parameter(Mandatory=$true)][string]$Pptx,
  [Parameter(Mandatory=$true)][string]$OutDir,
  [Parameter(Mandatory=$true)][string]$Indexes,
  [int]$Width = 1600,
  [int]$Height = 900,
  [int]$TimeoutSec = 0
)
$ErrorActionPreference = 'Stop'
$app = $null
$pres = $null
$done = @()
try {
  $app = New-Object -ComObject PowerPoint.Application
  # Open(FileName, ReadOnly, Untitled, WithWindow)
  $pres = $app.Presentations.Open($Pptx, $true, $false, $false)
  foreach ($raw in $Indexes.Split(',')) {
    $n = 0
    if (-not [int]::TryParse($raw, [ref]$n)) { continue }
    if ($n -lt 1 -or $n -gt $pres.Slides.Count) { continue }
    $p = Join-Path $OutDir ("slide-{0}.png" -f $n)
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force }
    $pres.Slides.Item($n).Export($p, "PNG", $Width, $Height)
    if (Test-Path -LiteralPath $p) { $done += $n }
  }
  Write-Output ("OK " + ($done -join ','))
} catch {
  Write-Output ("ERR " + $_.Exception.Message)
} finally {
  if ($pres -ne $null) { try { $pres.Close() } catch {} }
  if ($app -ne $null) { try { $app.Quit() } catch {} }
}
"""


def _pwsh():
    """优先 pwsh 7，退回 Windows PowerShell 5.1。"""
    p = shutil.which("pwsh") or shutil.which("powershell")
    if p:
        return p
    for cand in (r"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe",):
        c = os.path.expandvars(cand)
        if os.path.isfile(c):
            return c
    return None


def available():
    """本机装了 PowerPoint 吗（只查注册表，不开 COM，秒回）。"""
    if os.name != "nt":
        return False
    try:
        import winreg
    except Exception:
        return False
    keys = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"),
    ]
    for root, path in keys:
        try:
            with winreg.OpenKey(root, path) as k:
                winreg.QueryValueEx(k, None if path.endswith("POWERPNT.EXE") else "ClientVersionToReport")
            return True
        except Exception:
            continue
    return False


def _cache_dir(pptx):
    try:
        st = os.stat(pptx)
        tag = hashlib.sha1(("%s|%d|%d" % (os.path.abspath(pptx), st.st_size,
                                          int(st.st_mtime))).encode("utf-8")).hexdigest()[:16]
    except Exception:
        tag = hashlib.sha1(os.path.abspath(pptx).encode("utf-8")).hexdigest()[:16]
    d = os.path.join(tempfile.gettempdir(), "qingyue-office-cache", tag)
    os.makedirs(d, exist_ok=True)
    return d


def export_slides(pptx, indexes, width=1600, height=900, per_slide_timeout=20,
                  log=None):
    """把 [indexes] 里的页（PowerPoint 的 1 基页号）导出成 PNG。

    返回 {页号: png 绝对路径}；任何失败都返回已成功的那部分（可能为空）。
    """
    log = log or (lambda *a, **k: None)
    want = sorted(set(int(i) for i in indexes if i))
    if not want:
        return {}
    pw = _pwsh()
    if not pw:
        log("找不到 PowerShell，跳过 PowerPoint 转图")
        return {}
    cache = _cache_dir(pptx)
    shots, todo = {}, []
    for n in want:
        p = os.path.join(cache, "slide-%d.png" % n)
        if os.path.isfile(p) and os.path.getsize(p) > 512:
            shots[n] = p
        else:
            todo.append(n)
    if not todo:
        return shots

    script = os.path.join(cache, "_export.ps1")
    try:
        with open(script, "w", encoding="utf-8-sig") as f:
            f.write(PS_SCRIPT)
    except Exception as exc:
        log("写导出脚本失败：%s" % exc)
        return shots

    timeout = per_slide_timeout * len(todo) + 90
    cmd = [pw, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
           "-File", script, "-Pptx", os.path.abspath(pptx), "-OutDir", cache,
           "-Indexes", ",".join(str(n) for n in todo),
           "-Width", str(int(width)), "-Height", str(int(height))]
    try:
        cp = subprocess.run(cmd, capture_output=True, text=True,
                            timeout=timeout)
        out = (cp.stdout or "") + (cp.stderr or "")
    except subprocess.TimeoutExpired:
        log("PowerPoint 转图超时（%d 页），改回占位框" % len(todo))
        _kill_powerpoint()
        out = ""
    except Exception as exc:
        log("调用 PowerPoint 失败：%s" % exc)
        out = ""

    if out.strip().startswith("ERR"):
        log("PowerPoint 报错：%s" % out.strip()[4:][:200])
    for n in todo:
        p = os.path.join(cache, "slide-%d.png" % n)
        if os.path.isfile(p) and os.path.getsize(p) > 512:
            shots[n] = p
    return shots


def _kill_powerpoint():
    """转换卡死时收尾，免得下次打开文件被占用。"""
    try:
        subprocess.run(["taskkill", "/IM", "POWERPNT.EXE", "/F"],
                       capture_output=True, timeout=15)
    except Exception:
        pass
