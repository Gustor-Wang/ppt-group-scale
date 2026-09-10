<div align="center">

# 📐 PPT Group Scale · 组合等比缩放

**Scale PowerPoint groups *with* their text — the missing feature, in one click.**
**让 PPT 组合缩放时文字同步等比缩放 —— 补上 PowerPoint 缺失的那一块。**

[![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-blue)](#)
[![PowerPoint](https://img.shields.io/badge/PowerPoint-2013%20%7C%202016%20%7C%202019%20%7C%202021%20%7C%202024%20%7C%20365-D24726?logo=microsoftoffice)](#)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![No telemetry](https://img.shields.io/badge/telemetry-none-success)](#)

**English** | [中文说明见下方 ⬇️](#-中文说明)

</div>

---

## 😤 The Problem

In PowerPoint, put a picture, a few text labels and an annotation box into a group (<kbd>Ctrl</kbd>+<kbd>G</kbd>), then resize the group: **shapes and pictures scale proportionally — but font sizes stay frozen**. Text overflows its box, re-wraps at the wrong width, annotations drift off the figure. For anyone building scientific figures, technical diagrams or annotated charts, this is a daily time sink.

The classic workarounds all hurt:

| Workaround | Why it fails |
|---|---|
| Hold <kbd>Shift</kbd> and drag | Shapes scale, text still doesn't |
| Convert text to picture (WMF/PNG) | Text is no longer editable |
| Page Setup → *Scale* | Scales the **entire slide**, not one figure |
| Manual re-typing of font sizes | Error-prone, breaks on nested groups |

No mainstream plugin (iSlide, OK plugin, PocketAnimation, …) fixes it either.

## ✨ The Fix

**Select a group → click one button → type a percentage.** Everything scales together, perfectly aligned:

| | Scaled proportionally ✔ |
|---|---|
| 🅰 | Font size of **every** text run, including **nested groups** |
| ↕ | Line spacing (fixed-pt), space before/after, character spacing |
| ▢ | Text-box internal margins |
| ✏️ | Line / border / connector **weights** |
| 🖼 | Picture & shape geometry, around the selection's center |

Ungrouped elements work too — multi-select anything and scale it around its common bounding box. Layout, aspect ratio and alignment are preserved exactly, and your text stays **fully editable**.

## 📸 Proof

Scaling a composite figure (plot + label + callout + connector) to **150 %**:

| Before | After ×1.5 (with PPT Group Scale) |
|---|---|
| ![before](docs/before.png) | ![after](docs/after.png) |

Font sizes 20→30 / 18→27 / 22→33 pt, picture and group extents ×1.5000 exactly — verified programmatically. The arrow still points at the peak; nothing re-wraps.

## 🚀 Install

**Requirements:** Windows 10/11, desktop PowerPoint 2013 or newer.

### Option A — one command

```powershell
git clone https://github.com/Gustor-Wang/ppt-group-scale.git
cd ppt-group-scale
powershell -ExecutionPolicy Bypass -File installer\install.ps1
```

The installer copies the pre-built add-in (`dist/GroupScaleText.ppam`) into
`%APPDATA%\Microsoft\AddIns`, registers it to auto-load, and adds the folder to
PowerPoint's Trusted Locations (so no macro warnings). **Restart PowerPoint** and
look for the new ribbon tab **组合缩放 (Group Scale)**.

### Option B — manual

1. Download [`dist/GroupScaleText.ppam`](dist/GroupScaleText.ppam) and put it anywhere you like
2. PowerPoint → **File → Options → Add-ins → Manage: PowerPoint Add-ins → Go To… → Add New…**
3. Pick the `.ppam` file (click **Enable** if a macro prompt appears)

### Option C — build from source

Don't trust pre-built macro files? Fair. Build your own from the 140 lines of
readable VBA in [`build/GroupScale.bas`](build/GroupScale.bas):

```powershell
powershell -ExecutionPolicy Bypass -File build\build_addin.ps1   # builds the .ppam via PowerPoint COM
python build\repack_customui.py <built.ppam> packed.ppam          # injects the ribbon UI
powershell -ExecutionPolicy Bypass -File installer\install.ps1
```

## 📖 Usage

1. Select a group — or any bunch of shapes/pictures/text boxes
2. Ribbon tab **组合缩放** → **组合等比缩放**
3. Enter a percentage (`150` = ×1.5, `50` = half) → **OK**

Tips
- Elements don't need to be grouped; multi-selection scales around the common center
- If a scaled figure sticks out of the canvas, just drag it back — relative layout is untouched
- Save your file before batch-scaling; if you don't like the result, close without saving

## 🧠 How it works

A 140-line VBA add-in (`.ppam`) with a [customUI](build/customUI14.xml) ribbon tab:

1. Recursively walks `GroupItems`, scaling `TextFrame2` font sizes (run by run),
   paragraph spacing (points-based rules only), text-frame margins and `Line.Weight`
2. **Turns off "resize shape to fit text" first** — that auto-fit is what re-flows
   layout mid-scale and causes the misalignment in the first place
3. Scales top-level geometry around the selection's bounding-box center, so
   multi-selections stay coherent
4. Ribbon UI, auto-load and trusted location are plain registry entries — nothing
   is installed system-wide, no admin rights, nothing phones home

## ⚠️ Limitations

- Text inside **charts** and **SmartArt** is managed by their own engines — not scaled
- Arrowhead sizes in PowerPoint are fixed presets, not point values — left as-is
- Turns off "shape auto-fits text" inside the selection (that's the point 🙂)
- Windows desktop PowerPoint only; not tested on Mac / web

## 📄 License

[MIT](LICENSE) © 2026 Gustor-Wang — use it, fork it, ship it.

---
---

<div align="center">

# 📐 中文说明

</div>

## 😤 问题

在 PowerPoint 里把图片、文字标注、图形组合（<kbd>Ctrl</kbd>+<kbd>G</kbd>）后缩放：
**图形等比变了，字号却原地不动**。于是文字溢出、换行错乱、标注对不上图。
画学术组图、技术示意图的人每天都在为此浪费生命。

| 常见土办法 | 为什么不行 |
|---|---|
| 按住 <kbd>Shift</kbd> 拖拽 | 图形缩了，文字还是不动 |
| 文字转图片（WMF/PNG） | 文字再也不能编辑 |
| 页面设置 → 缩放 | 缩的是**整页**，没法只缩一张组合图 |
| 手动逐个改字号 | 累，嵌套组合直接崩 |

iSlide、OK 插件、口袋动画等主流插件也都没有解决这个功能缺失。

## ✨ 这插件做什么

**选中组合 → 点一下按钮 → 输入百分比。** 一切同步等比缩放，完全不错位：

- 所有文字字号（递归处理**嵌套组合**）
- 行距（固定值行距）、段前/段后距、字符间距
- 文本框上下左右内边距
- 线条粗细（连接线、边框、描边）
- 图片和形状几何，围绕整体包围盒中心缩放

没组合的散元素也可以直接多选缩放。文字保持**完全可编辑**。

## 📸 效果

把一张「曲线图 + 图注 + 标注框 + 引线」的组合图放大 **150%**：
字号 20→30 / 18→27 / 22→33 pt，图片与组合外框精确 ×1.5000（程序化验证），
引线依然精准指向峰位，零错位。见上面 📸 前后对比图。

## 🚀 安装

**要求：** Windows 10/11，桌面版 PowerPoint 2013 及以上。

```powershell
git clone https://github.com/Gustor-Wang/ppt-group-scale.git
cd ppt-group-scale
powershell -ExecutionPolicy Bypass -File installer\install.ps1
```

安装脚本会把 `dist/GroupScaleText.ppam` 复制到 `%APPDATA%\Microsoft\AddIns`、
注册为自动加载、并加入受信任位置（不弹宏警告）。**重启 PowerPoint**，
功能区多出一个「**组合缩放**」选项卡。

不想跑脚本？手动安装：下载 [`dist/GroupScaleText.ppam`](dist/GroupScaleText.ppam)
→ PowerPoint「文件 → 选项 → 加载项 → 管理：PowerPoint 加载项 → 转到 → 添加」。
担心宏安全？用 `build/` 里的脚本和 140 行 VBA 源码自己构建一个。

## 📖 使用

1. 选中组合（或多选任意元素，不必先组合）
2. 功能区「组合缩放」→「组合等比缩放」
3. 输入百分比：`150` = 放大到 150%，`50` = 缩小一半 → 确定

小提示：缩放后超出画布直接拖回来即可，相对布局不乱；批量操作前先存个盘。

## 🧠 原理

VBA 加载项递归遍历组合内所有形状，按比例缩放 `TextFrame2` 的字号、段距、
边距与线条粗细；**缩放前先关闭「随文字自动调整大小」**（布局重排正是错位的
根源）；几何缩放围绕选区包围盒中心进行。纯用户级安装，无需管理员权限，无任何联网。

## ⚠️ 局限

- 图表（Chart）和 SmartArt 内部文字不缩放（由其自身引擎管理）
- 箭头大小是 PowerPoint 预设档位，无法按比例数值化，保持原样
- Windows 桌面版 PowerPoint；Mac / 网页版未测试

## 📄 协议

[MIT](LICENSE) © 2026 Gustor-Wang
