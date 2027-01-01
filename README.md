# 轻阅 · PPT 阅读器

**简体中文** ｜ [English](#english) ｜ [产品页](https://1694814063.github.io/qingyue-ppt-reader/)

> **English:** An offline PPTX-to-HTML reader for Windows that turns `.pptx` files into a double-click-ready offline show: layout, images, video, audio, hyperlinks, transitions and entrance animations are preserved, fonts are bundled in, and no Python or Office is required.

> **⛔ 当前 Release 暂无可下载的可执行文件。** v1.0.0–v1.0.2 的 exe 已全部下架：那几版界面里还带着「生成的 HTML 里不写来源信息」勾选项，与 AGPL-3.0 的来源声明要求冲突。源码已修正（提交 `797d0e5` 起对外一律写入来源声明），新版构建发布后此处会恢复下载。
> 现在想用，可以直接跑源码（见下方「怎么用」），或按「打包成 exe」一节自行构建。

~~下载 轻阅.exe~~（暂停发布） ｜ 原本是 Windows 单文件，13MB，不用装 Python、不用装 Office。

把 `.pptx` 变成**双击就能放映的网页**：版式、图片、视频、音频、超链接、备注都在，
页面切换和元素入场动画也会跟着动，字体可以打进文件里，换一台没装这个字体的电脑也显示成一样。
没有编辑功能，所以体积很小。

只依赖 Python 标准库，不需要 Office，不需要联网。

---

## 怎么用

**方式一：双击 `启动.bat`** —— 打开小窗口，选 pptx，点「打开阅读」。

**方式二：把 pptx 文件直接拖到 `启动.bat` 上** —— 直接转换并在放映窗口打开。

**方式三：命令行**

```
python pptreader.py 家长会.pptx                 # 转换并打开
python pptreader.py 家长会.pptx --single        # 输出成一个 HTML 文件，方便拷走
python pptreader.py 家长会.pptx --fonts free    # 字体策略：all（全部）/ free（只嵌自由的）/ off（不嵌）
python pptreader.py 家长会.pptx --no-fonts      # 等价于 --fonts off（体积更小）
python pptreader.py 家长会.pptx -o D:\out --no-open
python pptreader.py 家长会.pptx --media-limit 80   # 单文件模式下每个视频最大 80MB
python pptreader.py 家长会.pptx --with-hidden   # 隐藏幻灯片也一起放（默认按 PowerPoint 放映跳过）
python pptreader.py 家长会.pptx --autoplay-list '{}'  # 全部改成点了才播（默认按 PPT 设置）
python pptreader.py 家长会.pptx --pack zip-store  # 转完顺手打包（--pack none 就是不打包）
python pptreader.py 家长会.pptx --no-notices    # 输出目录里不附「第三方声明.txt」
```

输出目录默认是 pptx 旁边的 `文件名_阅读版\`，里面有 `index.html` 和 `assets\`。

> 单文件模式下，图片、音频、视频都以 base64 内嵌，单个音视频默认上限 40MB（`--media-limit` 可调），
> 超限的仍留在 `assets\` 里。同一段视频在多页重复出现时，单文件体积会按出现次数成倍增长，
> 这种稿子建议用默认的多文件模式。

### 转出来多大？会不会比 PPT 小

**基本持平，通常原稿的 95%–100%，小幅偏小。** 图片、音频、视频是**原样拷出来**的，一帧不重编码；
变小的部分来自 PPT 自己的冗余：

- **隐藏页**：默认跳过（和 PowerPoint 放映一致），页上的图片、音视频不拷；
- **图片效果缓存 `.wdp`**：PowerPoint 为"艺术效果 / 柔化边缘"自动缓存的图层，网页只要原图，不带；
- **嵌入字体**：重新子集化，只留用到的字形，通常从几 MB 压到一百多 KB 内联进 HTML。

实测：600 MiB 的稿子（45 页、8 条音视频）转出 588 MiB，是原稿的 98.0%；其中素材 588 MiB、
页面代码 0.2 MiB——**体积就是媒体本身，换格式不会省空间**。

体积大头永远是音视频：那 8 条占 89%，一条 296 MiB 的视频就顶一半。想明显变小只有压视频
（1080p→720p、码率减半，能省一半以上），或者删掉用不上的那几条。

### 关于"视频内嵌"的实际取舍

- 默认（文件夹模式）：视频原样放在 `assets\media\`，页面里就是原生 `<video>`，点播放即放，
  画质无损、转换只要几秒；拷给别的电脑时**把整个 `_阅读版` 文件夹一起拷**。
- 单文件模式：视频转成 base64 塞进 HTML，体积约变成 1.33 倍。300MB 的片子会变成 400MB 的
  单个 HTML，浏览器打开要等很久、还可能卡死；所以默认超过 40MB 就不内嵌，并在日志里列出是哪几个文件。
- 有些课件的 pptx 里，大视频那一项的 CRC 校验字段是坏的（PowerPoint 自己不计较），
  旧版会判成"文件缺失"直接丢片。现在改成绕过校验、按原始字节抠出来，这类片子也能正常播。

## 放映时的按键

| 按键 | 作用 |
| --- | --- |
| → / ↓ / 空格 / PageDown | 先出下一步动画，动画出完再翻页 |
| ← / ↑ / PageUp | 退回上一步动画，回到本页开头再翻上一页 |
| Home / End | 首页 / 末页 |
| F 或 F5 | 全屏 |
| N | 显示/隐藏备注 |
| S | 打开/关闭设置栏 |
| D | 开/关批注（页面上直接用笔画） |
| Q | 开/关快速选页栏 |
| L | 开/关左侧缩略图预览栏 |
| E | 开/关简易编辑（拖动元素、双击改字） |
| 1–7 | 批注模式下切工具：画笔/荧光笔/直线/箭头/矩形/椭圆/橡皮 |
| Ctrl+Z / Delete | 撤掉上一笔 / 清空本页批注 |
| 滚轮 | 上下翻页（放大查看时是缩放图片/视频） |
| Esc | 退出全屏 / 关掉设置栏 / 关掉放大查看 |

批注：按 `D` 之后画面底部中间出现工具条——自由笔、荧光笔（3 倍宽 + 半透明）、直线、箭头、
矩形、椭圆、橡皮，六种颜色、粗细 1–18、撤销、清空。右键快速擦掉一笔。
**批注只在这次放映里有效，不写进 HTML**，关掉窗口就没了。

翻页按键位置：设置栏「翻页」里可以选按钮放右侧或左侧，还能开「滑动换页」
（上/下/左/右拖一下翻页，阈值 70px）。快速选页栏按 `Q` 打开，隐藏页不会出现在里面。

**左侧缩略图预览栏（v3.5）**：默认就开着，画面左边一列按放映顺序排好的缩略图（隐藏页同样不出现），
点哪张就跳到哪张，当前页描蓝边并自动滚到视野中间；按 `L` 或设置栏「翻页 → 显示左侧缩略图预览栏」开关。
它和底部快速选页栏共用同一套缩略图，开一个另一个自动让位，不会多占一倍内存；
全屏放映时鼠标不动它自己隐去，动一下鼠标再出来。

简易编辑（`E`）：拖动元素改位置、双击文字直接改，改动存在浏览器本地；
编辑栏上可以「导出 edits.json」「导入」「导出为新 HTML」「还原」。
原始 `index.html` 一个字节都不改。单文件版、超过 60 页或 HTML 超过 80MB 的只放映不给编辑。

视频用浏览器原生控件播放，**翻到这一页就自动播**，翻走自动暂停；音频是圆形按钮，点一下播放、再点暂停。

**双击图片或视频放大查看（v3.3）**：双击页面上任意一张图或一个视频，弹出全屏深色浮层——
滚轮缩放（0.6×–8×）、按住拖动平移、双击空白复位、`Esc` 或右上角「×」关闭。
视频是**把播放器搬进浮层**继续播（不重新开始、进度不丢），关闭后原样放回页面。
被容器裁掉一部分的图片，放大看到的是整张原图。小图标（宽 <140px 或高 <80px）不响应，
免得误触；设置栏「其它」里有开关可以整个关掉；编辑模式（`E`）下双击仍是改文字。

**又扁又小的视频框（v3.5）**：PPT 里被人拖成一条窄带（高不到 60px，或宽高比超过 6.5:1）的视频，
浏览器原生控件条塞不进去，只会露出进度条、看不到播放键。这类现在改成**封面 + 左侧「▶ 播放」小按钮**，
点一下就把它搬进放大浮层整屏播放（原生控件、自动开播、声音不静音），关掉后原样放回页面；双击它也一样能放大。

### 音视频自动播放：默认跟 PPT 一致（v3.4）

转换前，只要稿子里有音视频，界面会**先弹一个窗**：列出每一页的每一条，默认勾选状态直接
**按 PPT 里自己的播放设置**（PowerPoint 里设成"自动"的才勾上，设成"单击时"的不勾），
旁边有「试看」按钮可以把这条解出来用系统播放器看一眼。确认后才开始打包 HTML。

- 弹窗里能改：单条勾选、「按 PPT 设置」一键还原、「全部自动播 / 全部不自动播」；
- 选择结果写进输出目录的 `autoplay.json`，下次转同一个目录默认沿用上次的选择；
- 命令行：不给 `--autoplay-list` 时同样按 PPT 设置；想强改就传清单，例如
  `--autoplay-list '{"17":[1]}'`（第 17 页第 2 条自动播，`"17":[]` 表示这页全都不自动播）；
- PPT 里读不出来的条目按"点了才播"处理，最安全；
- 界面上那两个全局勾选项（视频/音频进页自动播）现在只是**兜底**：没有逐条信息时才生效。

浏览器有个硬规则——没有用户操作时不允许带声音自动播放，所以第一次进视频/音频页可能是静音在放，
屏幕上会提示"已静音自动播放，点一下画面即可恢复声音"；你按任意键/点一下画面，声音立刻回来，
之后的页面就都正常有声了。

播放设置栏（右上角齿轮，或按 S 开关，Esc 关闭）：视频和音频分开设置——
视频：进页自动播、自动播时先静音、循环、翻走自动暂停、音量；
音频：进页自动播、循环、翻页时继续播（背景音乐，默认开）、音量；另有一项总开关「页面切换与入场动画」。
设置存在浏览器本地，下次打开同一个文件还是这套设置。

超链接：指向某页的链接（`hlinksldjump`）点了直接跳那一页，包括隐藏页；
"下一张/上一张/第一张/最后一张/结束放映"这类（`hlinkshowjump`）按动作执行；
网页链接在新窗口打开；挂在图片/形状上的链接、以及"点一下播放这段视频"的热点也认。

隐藏幻灯片：和 PowerPoint 放映一致，正常翻页会跳过；但超链接可以主动跳到隐藏页。
要连隐藏页一起顺序放，加 `--with-hidden`（界面里也有勾选项）。

切换效果：PowerPoint 的"随机"切换会按页轮换淡入/推进/擦除/缩放/分割/覆盖，
其余常见切换（推入、擦除、分割、缩放、覆盖、揭开等）按方向还原。
点击画面空白处等同于「下一步」；`?static=1` 加在网址后面可以关掉动画（打印、截图用）。

## 字体是怎么"内置"的

1. 先读 PPT 里嵌入的字体（`ppt/fonts/*.fntdata`），能解包就直接用；
2. 解不开（PowerPoint 常见的是 MTX 压缩格式，标准库没法还原）就从**本机**找同名字体补；
3. 常用字体（宋体、微软雅黑、等线、Arial、Calibri 这些谁都有）不打包，省体积；
4. CSS 里 `local()` 优先，找不到才用内嵌文件，所以原生机器上用本机字体、别人的机器上用内嵌字体，观感一致。

单个字体超过 26MB 或总量超过 160MB 会跳过并提示，避免包变得很大。

## 支持 / 不支持（如实说明）

**支持**：母版与版式背景、占位符继承的位置与字号、纯色/渐变/图片填充、边框、阴影、
文字（字号、颜色、文字阴影与描边、渐变字、粗斜体、下划线、字距、上下标、行距、段距、缩进、项目符号、自动编号）、
图片（含裁剪）、自选图形（含自定义路径，例如五角星）、组合、表格（列宽行高、合并、边框含虚线与双层线、
底纹、首行强调与隔行色带、单元格内边距、斜线表头）、视频、音频、超链接、备注、
页面切换（淡入 / 推入 / 擦除 / 缩放等类型，时长按 PPT 里设置的走）、
元素入场动画（淡入、飞入、擦除、缩放，按点击一步步出现，同一元素多次出现取最强的一个）。

**需要 Office 才完整的两项**：图表（chart）、SmartArt、OLE 对象默认画虚线占位框；
在设置里勾「用本机 PowerPoint 处理图表与艺术字」（或命令行加 `--office`）后，
转换时借本机 PowerPoint 把这些对象整页导出成图片再按坐标裁进来，和 PPT 里看到的一致。
**放映永远不需要 Office**，只有转换的那一下需要。

**不支持**：
- 强调动画、退出动画（退出只在极少数情况下淡出）、运动路径的曲线（按起点直线位移近似）、Morph 变形；
- 自动换页（PPT 里设置了「多少秒后自动切页」的会照做，但只是按固定毫秒计时，不识别语音/录像时间轴）；
- 没装 Office 又没勾开关时的图表、SmartArt、OLE 对象 —— 画一个虚线占位框，并在日志里提示；
- EMF/WMF 矢量图（浏览器不认，跳过并提示）；
- 3D 效果、艺术字变形（弯曲/透视路径）、文本框内多栏排版（渐变字、描边、阴影已支持）；
- 老格式 `.ppt` —— 先在 PowerPoint 里另存为 `.pptx`。

## 打包成 exe（可选）

在装了 Python 的 Windows 上，右键 `打包EXE.ps1` → 用 PowerShell 运行：

```
powershell -ExecutionPolicy Bypass -File 打包EXE.ps1            # 安装程序 + 便携版
powershell -ExecutionPolicy Bypass -File 打包EXE.ps1 -Single    # 再加单文件
```

脚本一次做完四件事：PyInstaller 打 onedir → 复制第三方声明/README/使用说明 →
Inno Setup 编译 `安装程序.iss` → 打成便携版 zip。没装 Inno Setup 时自动跳过安装包
（加 `-NoInstaller` 可以直接跳过）。发版时版本号要改三处：脚本顶部、`pptreader\__init__.py`、
`安装程序.iss` 的 `#define`。

**正式发布的产物形态**：从 v2.0.0 起，每个版本都出两个，**每版一个 Release**——

- `qingyue-vX.Y.Z-setup.exe`：onedir 文件夹 + Inno Setup 安装包，装一次长期用（默认推荐），
  装到 `%LOCALAPPDATA%\Programs\轻阅`，不需要管理员权限，带开始菜单/桌面快捷方式和卸载项；
- `qingyue-vX.Y.Z-portable.zip`：同一个文件夹打成 zip，解压即用，不写注册表、免管理员权限
  （机房、教室电脑用这个）。

轻量单文件版（`qingyue-single.exe`，约 12MB）作为可选产物继续提供。两个必发产物同源同版本，
配置统一放 `%APPDATA%\轻阅\`。Release 里的文件名用 ASCII（中文名在部分浏览器/网盘/命令行
下载时会被截断或乱码），安装后程序名和快捷方式仍然是「轻阅」。

仓库还带了 GitHub Actions（`.github/workflows/build-exe.yml`）：推一个 `vX.Y.Z` tag 就在
Windows runner 上打三件套并自动发一个同名 Release，版本号从 tag 取（构建时改写
`__init__.py` 与 `安装程序.iss`）；也可以在 Actions 页手动触发（那时用 3.2.0 兜底）。

## 模块地图（每次更新都要同步这一节）

- `pptreader/ooxml.py`：读 zip、读关系表、读主题配色和字体方案
- `pptreader/render.py`：把一页 slide 翻译成绝对定位的 HTML（表格、媒体、图表占位/裁图都在这）
- `pptreader/office.py`：借本机 PowerPoint（PowerShell + COM）把整页导成 PNG，带缓存与超时
- `pptreader/fonts.py`：内嵌字体解包 + 本机字体兜底 + 生成 `@font-face`
- `pptreader/shell.py`：外壳 HTML、翻页脚本、批注层、快速选页栏、设置面板、简易编辑、放大查看（`#zoom`）
- `pptreader/core.py`：流水线（含备注、标题、逐条自动播放清单、启动浏览器）
- `pptreader/pack.py`：把输出文件夹打成一个包（zip 仅存储 / zip 压缩 / tar.gz / 7z）
- `pptreader/gui.py`：Tkinter 界面

这一节是改代码的入口目录：新增模块、模块职责变化或文件改名时，**同一次提交里必须把这里改到与代码一致**。

## 这一轮（v2.0 → v3.5）做了什么

| 版本 | 内容 | 在哪 |
| --- | --- | --- |
| 2.0.0 | 批注 + 荧光笔（七种工具、六色、撤销、清空） | `shell.py` 的 `#ink` / `#tools` |
| 2.1.0 | 音视频「逐条」自动播放，清单存 `autoplay.json` | `render.py` 写 `data-mi`/`data-auto`、`core.scan_media` |
| 2.5.0 | 翻页键左/右换边 + 滑动换页（70px 阈值） | `shell.py` 的 `#edge` |
| 2.7.0 / 2.7.5 | 快速选页栏（隐藏页不出现）+ 开关 | `shell.py` 的 `#qb` |
| 3.0.0 | 表格四个缺口 + 图表/SmartArt 转图 + 渐变字 | `render.py:_table`、`pptreader/office.py` |
| 3.2.0 | 简易编辑（拖动/改字/导出 edits.json 与新 HTML） | `shell.py` 的 `EDIT_JS` |
| 3.3.0 | 双击图片/视频放大查看（滚轮缩放、拖动平移、视频原地搬运） | `shell.py` 的 `#zoom` |
| 3.4.0 | 自动播放默认跟 PPT 一致；转换前弹窗逐条确认，可试看 | `core.scan_media`/`ppt_autoplay_flags`、`gui.media_dialog` |
| 3.4.1 | 箭头这类连接线跟着一起做入场动画（以前一进页就摆在那） | `render.py` 的 `_conn` |
| 3.5.0 | 左侧缩略图预览栏；窄条视频改「封面 + 点一下放大播放」 | `shell.py` 的 `#rail` / `.mvmini`、`render.py:_media` |
| 3.5.1 | 窄条视频不再点一下放大：换成按视频框大小自动缩小的控件条（播放键、进度、时间跟着缩） | `shell.py` 的 `.vmc` / `mediaMini()` / `vminiSize()` |
| 3.6.0 | 左侧缩略图栏可折叠：收起后只在左边缘留一条把手，舞台自动回到正中 | `shell.py` 的 `#railTab` / `railApply()` / `SET.railFold` |
| 3.7.0 | 兼容翻页笔：PageDown／PageUp、老式蓝牙笔的媒体键、F5 开始放映、B／句号黑屏；连发只算一页 | `shell.py` 的 `clickerAct()` / `nav()` / `#blk` |
| 3.8.0 | 厂商字体兜底：本机没装华文楷体等华文/方正厂商字体时，自动退到楷体/黑体等同族通用字体；输出的字体栈里也带上兜底族名 | `fonts.py` 的 `resolve_system()` / `_fallback_names()`、`render.py` 的 `font_stack` |

## 排版保真（2026-12-19 修正）

对着 PowerPoint 自己导出的 PNG 逐页比对过，修了三处观感差异：

1. **半透明色**：`<a:alpha>` 现在输出成 `rgba()`，半透明填充/线条不再变成实心；
2. **行距**：PPT 里的百分比行距乘的是字体自身行高（约 1.22em），网页里改成同样的系数，
   多行段落行距与 PPT 一致；
3. **折行位置**：PPT 里汉字的步进约 0.97em，浏览器按 1em 排会早一个字折行。
   现在给每段文字补 `letter-spacing:-0.03em`，右内边距也不再算进折行宽度。

已知残留：一段很长的文字，折行位置仍可能与 PowerPoint 差 1 个字（字体度量差异，无法完全消除）。

### 2026-12-19 第二轮修正

4. **色块盖住照片**：`spPr` 里写了 `<a:noFill/>` 的形状，之前会退回去用主题样式
   （`p:style/a:fillRef`）的填充色，于是"只有边框的框"被画成了实心块。现在 noFill 优先，
   照片和框里的字都正常露出来；
5. **连接符颜色**：线本身没写颜色时改用 `a:lnRef` 的主题色，箭头端点（`headEnd/tailEnd`）也一并画出来；
6. **图片透明度**：`<a:alphaModFix>` 现在映射成 CSS opacity。

### 音频图标默认隐藏（2026-12-19）
PPT 里的音频图标是给录制者看的，放映时显得突兀，现在**默认不显示**。想让它出现，按 `S` 打开设置栏 → 「音频」组 → 勾选「在页面上显示音频图标」。对勾选会记住，下次打开保持。
隐藏后音频仍照常播放（自动播放/跨页继续都不受影响），只是不占画面、不遮挡内容。

## 许可证

本项目采用 **GNU Affero 通用公共许可证 3.0（AGPL-3.0）**，OSI 认可的开源协议。
完整条文见仓库根目录 [LICENSE](LICENSE)。

### 可以随便做

- 个人备课、上课放映、装在自己电脑上——什么都不用管；
- 学校、教育机构、公司内部使用；
- 修改代码、按自己学校的版式改一版；
- 原样分发（拷给同事、发网盘、做成 U 盘发给教研组），甚至可以收个工本费——
  AGPL 并不禁止收费。

### 必须遵守的两条

1. **接进自己的软件就要开源**：把本项目（含修改后的版本）嵌入、打包进你自己的程序，
   或者部署成在线服务对外提供，**整套作品都必须以 AGPL-3.0 公开源码**。
   这就是本项目不用 MIT／MPL 的唯一原因——防止「改一点就内嵌进商业软件卖」。
2. **保留声明**：分发时保留 `LICENSE`、源码里的版权声明，以及生成 HTML 头部那行
   `<meta name="generator">` 来源信息；不要删掉作者信息，
   也不要用「轻阅」这个名字和图标暗示获得了作者背书（商标不在 AGPL 授权范围内）。

### 第三方组件

EXE 里打包了 Python、Tcl/Tk、PyInstaller，各自许可见
[THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt)。除此之外**没有任何第三方 Python 依赖**，
PPTX 解析、渲染、放映外壳全部是本项目自己实现的。

### 字体提醒（重要）

软件本身不分发字体，字体怎么处理由你选——界面「选项」里第一个下拉框就是这件事，三选一：

| 选项 | 写进 HTML 的字体 | 能不能公开传 | 适合谁 |
| --- | --- | --- | --- |
| 全部字体（最接近原 PPT，体积最大） | 本机上用到的全部非通用字体 | ❌ 微软雅黑、宋体、华文、方正等属商业字体，传播字体文件本身就超授权 | 自己电脑放映、不往外传 |
| **只嵌可自由分发的字体（默认）** | 思源黑体、霞鹜文楷、文泉驿、Noto 等 | ✅ 随便传 | 要发同事／发网上 |
| 不嵌字体（体积最小） | 只写字体名 | ✅ 不涉及字体文件 | 对方电脑装了同款字体，或不在乎字形差异 |

命令行对应 `--fonts all|free|off`。

### 贡献

欢迎开 Issue 报问题。提 PR 前请先看 [CONTRIBUTING.md](CONTRIBUTING.md)——
代码贡献需要同意「以 AGPL-3.0 授权，并允许作者在其他许可下再许可」。

### 来源信息藏在哪

生成的 HTML 里只留一行元信息：

```html
<meta name="generator" content="轻阅 · PPT 阅读器 · AGPL-3.0 · github.com/1694814063/qingyue-ppt-reader">
```

和 Word、Excalidraw 导出文件里的 generator 标记一样，属于常规元信息：
页面完全看不见、不影响任何渲染，只有查看网页源码时才看得到。

这一行是**固定写入**的：转换界面上有一行灰掉的勾选项提示「生成的文件会写入来源信息
（AGPL-3.0 要求，不可关闭）」，默认打勾、点不动，没有任何办法取消——AGPL-3.0 第 5 条要求
分发时标明作品的来源与许可，这是最低限度的合规做法，也方便拿到文件的人找回项目主页。

## 更新路线图

后续版本的施工单见 [ROADMAP.md](ROADMAP.md)，功能范围严格按它执行：

| 版本 | 内容 |
|---|---|
| `v2.0.0` | 笔迹批注 + 荧光笔（12 色、线宽 3 档）；**发布形态改为「安装包 + 便携版」两个产物** |
| `v2.5.0` | 翻页按键可换到左/右，滑动换页（设置里开关） |
| `v2.7.0` | 快速选页栏，隐藏页不显示，缩略图预览 |
| `v2.7.5` | 选页栏开关 |
| `v3.0.0` | 表格自绘 + 图表/艺术字转图（可选，需本机 PowerPoint） |
| `v3.2.0` | EXE 内查看与简易编辑（拖动、改文字，旁挂 `edits.json`） |
| `v3.3.0` | 双击图片/视频放大查看（滚轮缩放、拖动平移、`Esc` 关闭，可在设置里关） |
| `v3.4.0` | 音视频自动播放默认按 PPT 设置；转换前弹窗逐条确认并可试看 |
| `v3.4.1` | 修：箭头（连接线）不参与入场动画，一进页就出现 |
| `v3.5.0` | 左侧缩略图预览栏（点击跳页、当前页高亮）；窄条视频改成「封面 + 点一下放大播放」 |
| `v3.5.1` | 窄条视频不再点一下放大：控件条按视频框大小自动缩小，又扁又小的框里也能直接看到播放键、点进度条 |
| `v3.6.0` | 左侧缩略图栏可折叠：左边缘一条把手，点一下收起/展开（`L` 也行），折叠时舞台回到正中；状态会记住 |
| `v3.7.0` | 兼容翻页笔：PageDown／PageUp 翻页；老式蓝牙笔发的是「下一曲／播放暂停」媒体键，同样认；开始放映键（F5）进全屏，黑屏键（B 或句号）黑屏、再按一次或点一下恢复；连点只算一页 |
| `v3.8.0` | 厂商字体兜底：PPT 指定华文楷体而本机没装时，用楷体（KaiTi）等同族通用字体顶替嵌入；字体栈里也补上兜底族名，观看端缺字时优先落到同族字体而不是默认黑体 |
| `v4.0.0` | PPT 转视频，三种引擎自选（PowerPoint 导出 / HTML 录帧 / 静态快速）；ffmpeg 打进安装包与便携版；转换前确认是否播完再跳，背景音频跨页连续 |

每个版本发布前都要过一遍 ROADMAP 里的「防崩总则」：新功能带开关、失败只降级不抛异常、
老 HTML 仍能打开、不碰已验证的音视频链路、真实课件全页跑一遍、保留上一版 exe。

---

<a id="english"></a>

# 轻阅 · PPT Reader (English)

> **✅ Downloads are available again since v2.0.0.** Every release tag ships an installer, a portable
> zip and a single-file exe; see [Releases](https://github.com/1694814063/qingyue-ppt-reader/releases).
> The v1.0.0–v1.0.2 builds stay withdrawn: they still had a "don't write the generator line"
> checkbox in the GUI, which conflicts with the attribution requirement of AGPL-3.0. The source is
> fixed (commit `797d0e5` onward always writes the generator line).

Site: <https://1694814063.github.io/qingyue-ppt-reader/> (`docs/index.html`, served by GitHub Pages).

A lightweight, **click-and-present** renderer that turns a `.pptx` into an offline HTML deck:
layout, images, video, audio, hyperlinks and speaker notes are preserved, slide transitions and
element entrance animations still play, and fonts can be embedded so the deck looks identical on a
machine that never had those fonts installed. There is no editing, which is why it stays small.

Pure Python standard library — no Office install required, no network access required.

## Usage

**Option 1: double-click `启动.bat`** — pick a pptx in the small window, click "打开阅读".

**Option 2: drag a pptx onto `启动.bat`** — converts and opens the slideshow directly.

**Option 3: command line**

```
python pptreader.py deck.pptx                   # convert and open
python pptreader.py deck.pptx --single          # one self-contained HTML file
python pptreader.py deck.pptx --fonts free      # font policy: all / free / off
python pptreader.py deck.pptx --no-fonts        # same as --fonts off (smaller output)
python pptreader.py deck.pptx -o D:\out --no-open
python pptreader.py deck.pptx --media-limit 80  # max video size per file in single-file mode
python pptreader.py deck.pptx --with-hidden     # include hidden slides (skipped by default)
python pptreader.py deck.pptx --autoplay-list '{}'  # make everything click-to-play (default: follow the deck)
```

Output goes next to the source file, into `deck_阅读版\` containing `index.html` and `assets\`.

> In single-file mode images, audio and video are base64-embedded. Each media file is capped at
> 40 MB by default (`--media-limit` raises it); anything larger stays in `assets\`. If the same video
> appears on several slides, the single file grows once per occurrence — use the default
> folder mode for those decks.

### How big is the output? Smaller than the deck?

**Roughly the same — typically 95%–100% of the original, a bit smaller.** Pictures, audio and video
are **copied byte for byte**, never re-encoded; whatever disappears is PowerPoint's own redundancy:

- **Hidden slides** are skipped by default (matching PowerPoint's show), so their media is not copied;
- **`.wdp` picture-effect layers** — PowerPoint caches these for artistic effects / soft edges; the web
  page only needs the base picture;
- **Embedded fonts** are re-subset to the glyphs actually used, usually shrinking a few MB to ~100 KB
  inlined into the HTML.

Measured: a 600 MiB deck (45 slides, 8 audio/video files) converted to 588 MiB — 98.0% of the source,
of which 588 MiB is media and 0.2 MiB is page code. **The size is the media; changing the format saves
nothing.**

Audio/video always dominates: those 8 files are 89% of the folder, and one 296 MiB video is half of it.
To really shrink it, transcode the video (1080p→720p, half the bitrate) or delete the clips you don't use.

### Video embedding: the real trade-off

- **Default (folder mode):** video stays as-is in `assets\media\`, referenced by a native `<video>`
  element. No quality loss, conversion takes seconds. When copying to another PC, **copy the whole
  `_阅读版` folder**.
- **Single-file mode:** video becomes base64 inside the HTML, about 1.33× the original size. A 300 MB
  video turns into a 400 MB HTML file that browsers struggle with, so files above 40 MB are left
  external by default and listed in the log.
- Some decks carry a broken CRC field on large video entries (PowerPoint itself ignores it). Older
  versions treated those as missing files and dropped the video; the extractor now bypasses the
  check and pulls the raw bytes out, so those videos play too.

## Keys while presenting

| Key | Action |
| --- | --- |
| → / ↓ / Space / PageDown | play the next animation step, then advance the slide |
| ← / ↑ / PageUp | step back one animation, then back to the previous slide |
| Home / End | first / last slide |
| F or F5 | fullscreen |
| N | toggle speaker notes |
| S | open / close the settings panel |
| D | toggle ink (annotate right on the slide) |
| Q | toggle the quick slide picker |
| L | toggle the left thumbnail rail |
| E | toggle simple editing (drag elements, edit text) |
| 1–7 | ink tools: pen / highlighter / line / arrow / rect / ellipse / eraser |
| Ctrl+Z / Delete | undo the last stroke / clear this slide's ink |
| Mouse wheel | previous / next slide (zooms the picture in zoom view) |
| Esc | leave fullscreen / close the settings panel / close zoom view |

Ink: press `D` and a toolbar appears — freehand pen, highlighter (3× width, semi-transparent),
line, arrow, rectangle, ellipse, eraser; six colors, width 1–18, undo, clear.
Right-click erases one stroke. **Ink lives only for the current session and is never written into
the HTML.** Paging buttons can sit on the left or right, and swipe-to-turn (70px) is a setting too.
The quick picker leaves hidden slides out entirely.

**Left thumbnail rail (v3.5)**: on by default — a column of thumbnails down the left edge in
presentation order (hidden slides excluded again). Click one to jump there; the current slide is
outlined in blue and scrolled into view. Toggle it with `L` or under "Paging → left thumbnail rail".
It shares the very same thumbnail nodes with the bottom quick picker, so enabling one hands the
tiles over from the other instead of cloning them twice; in fullscreen it fades out while the mouse
is idle and comes back as soon as you move.

Simple editing (`E`): drag elements to reposition, double-click text to edit; changes are stored in
the browser, and the edit bar can export `edits.json`, import it, export a new HTML, or reset.
The original `index.html` is never modified. Single-file builds, decks over 60 slides and HTML over
80MB are presentation-only.

Video uses the browser's native controls: **it plays as soon as you land on the slide** and pauses
when you leave. Audio is a round button — click to play, click again to pause.

**Double-click any picture or video to zoom (v3.3)**: a full-screen dark overlay opens — wheel to
zoom (0.6×–8×), drag to pan, double-click the background to reset, `Esc` or the top-right `×` to
close. A video is *moved* into the overlay and keeps playing from where it was; on close it goes back
exactly where it belongs. Pictures that are cropped by their container show in full. Small icons
(under 140px wide or 80px tall) are ignored so you don't trigger it by accident; there is a switch
under "Other" in the settings panel; in edit mode (`E`) double-click still edits text.

**Very thin video boxes (v3.5)**: a video that was dragged into a narrow strip inside PowerPoint
(under 60px tall, or wider than 6.5:1) has no room for the browser's native control bar — only the
progress bar shows and the play button is cut off. Such clips now render as **poster + a small
"▶ play" pill on the left**; one click moves the player into the full-screen zoom overlay and starts
it (native controls, sound on), and closing puts it back exactly where it belongs. Double-click works too.

**Autoplay follows the deck by default (v3.4)**: before converting, if the deck has any audio or
video the app pops up a confirmation window listing every clip. The checkboxes start from
**PowerPoint's own setting for that clip** (automatic = checked, click-to-play = unchecked), and each
row has a **试看 / preview** button that extracts the clip and opens it in your default player. The
HTML is only built after you confirm.

- Editable row by row, plus "按 PPT 设置" (reset to the deck's settings) and "全部自动播 / 全部不自动播";
- The result is saved as `autoplay.json` in the output folder and reused next time;
- CLI: without `--autoplay-list` the deck's own settings are used;
  `--autoplay-list '{"17":[1]}'` forces item 2 on slide 17, `{"17":[]}` forces that page to click-to-play;
- Clips whose setting can't be read are treated as click-to-play (the safe side);
- The two global checkboxes (video / audio autoplay) are now only a fallback when no per-item info exists.

Browsers refuse to autoplay *with sound* before any user interaction, so the first video/audio slide
may start muted with a hint on screen ("playing muted — click anywhere to restore sound"). Any key
press or click restores audio, and later slides behave normally.

The settings panel (gear icon, or press `S`, `Esc` to close) separates video and audio:
video — autoplay on enter, start muted, loop, pause on leave, volume; audio — autoplay on enter, loop,
keep playing across slides (background music, on by default), volume; plus a master switch for
"slide transitions and entrance animations". Settings persist per file in browser storage.

Hyperlinks: slide-jump links (`hlinksldjump`) jump straight to the target slide, hidden slides
included; "next / previous / first / last / end show" (`hlinkshowjump`) execute as actions; web links
open in a new tab; links attached to pictures and shapes, and "click to play this video" hotspots,
are honored too.

Hidden slides behave like PowerPoint's slideshow: skipped during normal paging, but reachable
through hyperlinks. Add `--with-hidden` to include them in sequence (also a GUI checkbox).

Transitions: PowerPoint's "Random" rotates fade / push / wipe / zoom / split / cover per slide;
other common transitions (push, wipe, split, zoom, cover, uncover …) are reproduced with their
direction. Clicking empty canvas area acts as "next"; append `?static=1` to the URL to disable
animations (handy for printing or screenshots).

## How font embedding works

1. Read fonts embedded in the pptx (`ppt/fonts/*.fntdata`); unpack when possible.
2. If unpacking fails (PowerPoint commonly uses MTX compression, not recoverable with the standard
   library), fall back to a font of the same name **on the local machine**.
3. Skip fonts everyone already has (SimSun, Microsoft YaHei, DengXian, Arial, Calibri) to save size.
4. CSS `local()` comes first, embedded files second — so your machine uses its own fonts and other
   machines use the embedded ones, with matching appearance.

A single font over 26 MB, or more than 160 MB in total, is skipped with a warning.

## Supported / not supported (honest list)

**Supported:** master and layout backgrounds; inherited placeholder position and font size; solid,
gradient and picture fills; outlines; shadows; text (size, color, text shadow and outline, gradient
text, bold, italic, underline, letter spacing, super/subscript, line spacing, paragraph spacing,
indents, bullets, auto-numbering); pictures including cropping; freeform shapes including custom
paths (e.g. a star); groups; tables (column widths, row heights, merges, borders including dashed
and double lines, fills, header emphasis with banded rows, cell margins, diagonal header lines);
video; audio; hyperlinks; speaker notes; slide transitions (fade, push, wipe, zoom … with the
durations set in the deck); element entrance animations (fade, fly-in, wipe, zoom — stepped by
click, the strongest effect wins when an element appears more than once).

**The two things that need Office:** charts, SmartArt and OLE objects are dashed placeholders by
default; tick "render charts/WordArt with local PowerPoint" (or pass `--office`) and the converter
uses the local PowerPoint to export those slides as images and crops them into place — pixel-identical
to what PowerPoint shows. **Presenting never needs Office**; only that one conversion pass does.

**Not supported:**
- Emphasis and exit animations (exit only fades out in a few cases), curved motion paths
  (approximated by a straight move), Morph transitions;
- Auto-advance: "advance after N seconds" is honored as a fixed timer, but voice/recording timelines
  are not read;
- Charts / SmartArt / OLE without Office or with the switch off — a dashed placeholder box is drawn
  and a warning is logged;
- EMF/WMF vector images (browsers can't render them; skipped with a warning);
- 3D effects, WordArt warping (bend/perspective paths), multi-column text frames
  (gradient text, outline and shadow are supported);
- The legacy `.ppt` format — save as `.pptx` in PowerPoint first.

## Build a standalone exe (optional)

On Windows with Python installed, right-click `打包EXE.ps1` → run with PowerShell:

```
powershell -ExecutionPolicy Bypass -File 打包EXE.ps1
```

The result, `dist\轻阅.exe`, is a single file you can copy to any PC without Python.
(The author builds with Python 3.14 + PyInstaller 6.22; about 13 MB.)

**Shipping format from v2.0.0 on** — every version ships two builds, **one Release per version**:

- `qingyue-vX.Y.Z-setup.exe` — onedir folder wrapped in an Inno Setup installer (recommended),
  installs to `%LOCALAPPDATA%\Programs\轻阅` without admin rights, with Start-menu/desktop
  shortcuts and an uninstaller;
- `qingyue-vX.Y.Z-portable.zip` — the same folder zipped, no registry writes, no admin rights
  (use this on locked-down school machines).

The lightweight single-file exe (`qingyue-single.exe`, ~12 MB) remains as an optional third build.
Both required builds come from the same source and version; settings live in `%APPDATA%\轻阅\`.
Release asset names are ASCII on purpose — non-ASCII names get truncated or garbled by some
browsers, cloud drives and command-line downloaders — but the installed app is still named 轻阅.

The repo also ships a GitHub Actions workflow (`.github/workflows/build-exe.yml`): pushing a
`vX.Y.Z` tag builds all three on a Windows runner and publishes a Release with the same name,
taking the version from the tag (it rewrites `__init__.py` and `安装程序.iss` at build time).
Manual dispatch falls back to 3.2.0.

## Module map (keep this section in sync with every release)

- `pptreader/ooxml.py` — zip and relationship parsing, theme colors and font scheme
- `pptreader/render.py` — translates one slide into absolutely positioned HTML (tables, media,
  chart placeholders/crops all live here)
- `pptreader/office.py` — drives the local PowerPoint (PowerShell + COM) to export whole slides as
  PNG, with caching and a timeout
- `pptreader/fonts.py` — embedded-font unpacking, local-font fallback, `@font-face` generation
- `pptreader/shell.py` — outer HTML, paging script, ink layer, quick picker, settings panel,
  simple editing, zoom view (`#zoom`)
- `pptreader/core.py` — the pipeline (notes, title, per-item autoplay list, launching the browser)
- `pptreader/pack.py` — packages the output folder (store-only zip, deflate zip, tar.gz, 7z)
- `pptreader/gui.py` — Tkinter UI

This section is the entry map for changing code: whenever a module is added, its responsibility
shifts, or a file is renamed, **this list must be updated in the same commit**.

## What this round (v2.0 → v3.5) added

| Version | Feature | Where |
| --- | --- | --- |
| 2.0.0 | Ink + highlighter (7 tools, 6 colors, undo, clear) | `#ink` / `#tools` in `shell.py` |
| 2.1.0 | Per-item autoplay for audio/video, list kept in `autoplay.json` | `data-mi`/`data-auto` in `render.py`, `core.scan_media` |
| 2.5.0 | Paging keys on either side + swipe to turn (70px) | `#edge` in `shell.py` |
| 2.7.0 / 2.7.5 | Quick slide picker (hidden slides excluded) + its toggle | `#qb` in `shell.py` |
| 3.0.0 | Four table gaps closed + charts/SmartArt as images + gradient text | `render.py:_table`, `pptreader/office.py` |
| 3.2.0 | Simple editing (drag / retype / export edits.json and a new HTML) | `EDIT_JS` in `shell.py` |
| 3.3.0 | Double-click a picture/video to zoom (wheel zoom, drag to pan, video moved in place) | `#zoom` in `shell.py` |
| 3.4.0 | Autoplay defaults to the deck's own settings; confirmation dialog with preview before converting | `core.scan_media` / `ppt_autoplay_flags`, `gui.media_dialog` |
| 3.4.1 | Arrow connectors now take part in entrance animations (they used to be visible from the start) | `_conn` in `render.py` |
| 3.5.0 | Left thumbnail rail; thin video strips become "poster + click to play enlarged" | `#rail` / `.mvmini` in `shell.py`, `_media` in `render.py` |
| 3.5.1 | Thin strips no longer zoom on click: the control bar itself scales down to the video box (play button, progress and time shrink with it) | `.vmc` / `mediaMini()` / `vminiSize()` in `shell.py` |
| 3.6.0 | The left thumbnail rail can be collapsed: it shrinks to a thin handle on the left edge and the slide recentres | `#railTab` / `railApply()` / `SET.railFold` in `shell.py` |
| 3.7.0 | Presentation-remote support: PageDown/PageUp, media keys from older Bluetooth remotes, F5 to start the show, B/dot for a black screen; rapid repeats count as one page | `clickerAct()` / `nav()` / `#blk` in `shell.py` |
| 3.8.0 | Vendor-font fallback: when an ST/FZ family (e.g. STKaiti) is missing, fall back to the generic sibling (KaiTi/SimHei); fallback families are also listed in the CSS font stack | `resolve_system()` / `_fallback_names()` in `fonts.py`, `font_stack` in `render.py` |

## Layout fidelity (fixes from 2026-12-19)

Compared page by page against PNGs exported by PowerPoint itself, three visual gaps were closed:

1. **Semi-transparent colors** — `<a:alpha>` now emits `rgba()`, so translucent fills and lines are no
   longer rendered solid.
2. **Line spacing** — PowerPoint's percentage spacing multiplies the font's own line height (about
   1.22em); the same factor is applied in CSS so multi-line paragraphs match.
3. **Line-break positions** — CJK glyph advance in PowerPoint is about 0.97em, while browsers lay out
   at 1em and wrap one character early. Each paragraph now gets `letter-spacing:-0.03em`, and right
   padding no longer counts toward wrap width.

Known residue: a long paragraph may still wrap one character away from PowerPoint (font metrics; not
fully eliminable).

### Second round of fixes (2026-12-19)

4. **Fill covering photos** — shapes whose `spPr` contains `<a:noFill/>` used to fall back to the theme
   fill from `p:style/a:fillRef`, painting a solid block where only an outline existed. `noFill` now
   wins, so photos and text behind the frame show through.
5. **Connector colors** — lines without an explicit color use the `a:lnRef` theme color, and arrow
   ends (`headEnd`/`tailEnd`) are drawn.
6. **Picture transparency** — `<a:alphaModFix>` maps to CSS opacity.

### Audio icons hidden by default (2026-12-19)

Audio icons in a deck exist for the author, not the audience, so they are **hidden by default**.
Press `S` → "音频" group → "show audio icons on slides" to bring them back; the choice is remembered.
Audio still plays normally (autoplay and cross-slide continuation are unaffected) — it just doesn't
occupy the canvas.

## License

This project is licensed under the **GNU Affero General Public License v3.0 (AGPL-3.0)**, an
OSI-approved open-source license. The full text is in [LICENSE](LICENSE).

### You may freely

- Prepare lessons, present in class, install it on your own machines — no conditions;
- Use it inside schools, educational institutions and companies;
- Modify the code, adapt it to your school's layout;
- Redistribute it as-is (to colleagues, via cloud drives or USB sticks), even for a nominal
  media/handling fee — AGPL does not forbid charging money.

### Two obligations

1. **Embedding it in your software means publishing your source.** If you embed or bundle this
   project (including modified versions) into your own program, or offer it as a hosted service, the
   **entire combined work must be released under AGPL-3.0**. This is the only reason the project is
   not MIT/MPL: to prevent "tweak it slightly, embed it into commercial software, sell it".
2. **Keep the notices.** When redistributing, keep `LICENSE`, the copyright headers in the source,
   and the `<meta name="generator">` line in the `<head>` of generated HTML. Don't remove author
   information, and don't use the name or icon "轻阅" in a way that implies endorsement (trademarks
   are not covered by the AGPL grant).

### Third-party components

The exe bundles Python, Tcl/Tk and PyInstaller; see
[THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt). Beyond that there are **no third-party Python
dependencies** — pptx parsing, rendering and the presentation shell are all implemented here.

### Font warning (important)

The software distributes no fonts; whether fonts get written into the output is your call — the
first dropdown in the options panel offers three choices:

| Option | What goes into the HTML | Safe to publish | Suitable for |
| --- | --- | --- | --- |
| All fonts (closest to the original, largest) | every non-common font used, from this machine | ❌ Microsoft YaHei, SimSun, ST*, Founder etc. are commercial fonts; shipping the font files exceeds their licence | your own screen only |
| **Freely redistributable fonts only (default)** | Source Han Sans, LXGW WenKai, WenQuanYi, Noto … | ✅ anything goes | sharing with colleagues or online |
| No embedded fonts (smallest) | font names only | ✅ no font files involved | the viewer has the fonts, or slight glyph differences are fine |

To publish a deck:

- check "embed only freely redistributable fonts" (Source Han Sans, LXGW WenKai, WenQuanYi, Noto …) —
  those outputs are safe to share;
- or uncheck "embed fonts" and reference font names only, letting the viewer's machine render with
  its own fonts (slightly different glyphs).

### Contributing

Issues are welcome. Before opening a PR, read [CONTRIBUTING.md](CONTRIBUTING.md): code contributions
must be licensed under AGPL-3.0 and allow the author to relicense.

### Where the attribution line lives

Generated HTML carries exactly one piece of metadata:

```html
<meta name="generator" content="轻阅 · PPT 阅读器 · AGPL-3.0 · github.com/1694814063/qingyue-ppt-reader">
```

Like the generator tag in files exported by Word or Excalidraw, it is ordinary metadata: invisible on
the page, no effect on rendering, visible only when viewing source.

This line is **always written**. The conversion window shows it as a greyed-out, pre-checked
statement — "generated files include the origin notice (required by AGPL-3.0, cannot be turned off)" —
that cannot be clicked or cleared. AGPL-3.0 section 5 requires marking the origin and license when
distributing the work; this is the minimum compliance step, and it also lets anyone who receives a
file find the project.

## Roadmap

The construction plan for upcoming versions is in [ROADMAP.md](ROADMAP.md); scope follows it strictly.

| Version | Content | Status |
|---|---|---|
| `v2.0.0` | Ink annotation + highlighter (7 tools, 6 colors, width 1–18); **distribution switches to installer + portable build** | done |
| `v2.1.0` | Per-item autoplay for audio/video (pick item by item, list saved as `autoplay.json`) | done |
| `v2.5.0` | Paging buttons dockable left/right, swipe to change slides (toggle in settings) | done |
| `v2.7.0` | Quick slide picker, hidden slides excluded, thumbnail preview | done |
| `v2.7.5` | Toggle for the slide picker | done |
| `v3.0.0` | Table gaps closed, charts/SmartArt/WordArt exported as images (optional, needs local PowerPoint), gradient text | done |
| `v3.2.0` | In-exe viewing with simple editing (drag, edit text, export `edits.json` or a new HTML) | done |
| `v3.3.0` | Double-click a picture/video to zoom (wheel zoom, drag to pan, `Esc` to close, switchable in settings) | done |
| `v3.4.0` | Autoplay follows the deck; confirmation dialog with a preview button before the HTML is built | done |
| `v3.4.1` | Fix: arrow connectors were not animated and showed up as soon as the slide opened | done |
| `v3.5.0` | Left thumbnail rail (click to jump, current slide highlighted); thin video strips render as poster + click to play enlarged | done |
| `v3.5.1` | Thin strips no longer zoom on click: the control bar scales down to the video box, so even a very short frame shows a usable play button and seek bar | done |
| `v3.6.0` | Collapsible left thumbnail rail: a handle on the left edge folds/unfolds it (`L` too), the slide recentres when folded, and the state is remembered | done |
| `v3.7.0` | Presentation remotes work: PageDown/PageUp, plus the media keys some older Bluetooth remotes send; the start-show key (F5) enters fullscreen, the black-screen key (B or dot) blanks the slide and any key or click brings it back; repeated presses count once | done |
| `v3.8.0` | Vendor-font fallback: if the deck asks for STKaiti and it is absent, KaiTi is embedded instead; fallback families also appear in the CSS stack so viewers without the vendor font land on a sibling face | done |
| `v4.0.0` | PPT-to-video with three selectable engines (PowerPoint export / HTML frame capture / static fast mode); ffmpeg bundled into the installer and the portable build; confirm "wait for media to finish" before converting, background audio continues across slides | planned |

Every release must pass the "don't break it" rules in ROADMAP: new features get switches, failures
degrade instead of raising, old HTML still opens, the verified audio/video paths stay untouched, a
real deck is played end to end, and the previous exe is kept.

Copyright © 2026 1694814063
