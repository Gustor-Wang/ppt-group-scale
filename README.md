<div align="center">

# 📐 PPT Group Scale · 组合等比缩放

**Scale PowerPoint groups *with* their text — now with a live-preview slider & zero black-box bugs.**
**让 PPT 组合缩放时文字同步等比缩放 —— 全新实时预览滑块，彻底修复黑框问题。**

<p>
  <a href="https://github.com/Gustor-Wang/ppt-group-scale/releases"><img src="https://img.shields.io/badge/version-v2.0.0-2563EB?style=flat-square" alt="Version v2.0.0"></a>
  <img src="https://img.shields.io/badge/platform-Windows%2010%2F11-0078D6?style=flat-square" alt="Windows 10/11">
  <img src="https://img.shields.io/badge/PowerPoint-2013%20--%20365-D24726?style=flat-square&logo=microsoftoffice&logoColor=white" alt="PowerPoint 2013-365">
  <img src="https://img.shields.io/badge/telemetry-none-16A34A?style=flat-square" alt="No telemetry">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-64748B?style=flat-square" alt="MIT License"></a>
</p>

<p>
  <a href="#-english"><b>English</b></a> ·
  <a href="#-中文说明"><b>中文说明</b></a> ·
  <a href="#-whats-new-in-v20"><b>v2.0 Changelog</b></a> ·
  <a href="#-install"><b>Install</b></a> ·
  <a href="dist/GroupScaleText.ppam"><b>Download .ppam</b></a>
</p>

</div>

---

## 🎉 What's New in v2.0

| | Highlight | Details |
|---|---|---|
| 🎚️ | **Live-Preview Floating Slider** | Non-modal tool window (`10% ~ 300%` slider + `1% ~ 2000%` manual input). Drag to preview instantaneously — no more typing & clicking OK repeatedly. |
| ♻️ | **Lossless Snapshot Engine** | Scaling is always computed from the original 100% snapshot. Drag `180% → 60% → 220% → 100%` freely with **0.00000 pt drift**. |
| 🚫 | **Fixed Black-Box Bug** | Eliminated the PowerPoint `msoGroup.Line.Weight` broadcast bug that forced solid black borders onto borderless pictures & text boxes (and double-scaled visible lines). |
| ⚡ | **One-Click Ribbon Presets** | New **快捷缩放** buttons (`50%` `75%` `80%` `90%` `110%` `125%` `150%` `200%`) directly in the ribbon tab. |
| 📐 | **Anchor Toggle & `cm` Readout** | Switch live between **Center** and **Top-Left** anchor, with real-time `cm` dimensions tailored for journal figure widths. |
| 🔤 | **Clean CP936 VBA Encoding** | Chinese comments & UI strings render cleanly in the VBA Editor on Chinese Windows. |

<p align="center">
  <img src="docs/blackbox_fix.png" alt="v1.0 black-box bug vs v2.0 fix" width="92%">
  <br>
  <sub><i>Real PowerPoint output — v1.0 forced black borders onto borderless pictures/text boxes in mixed groups; v2.0 leaves them spotless and scales visible lines exactly once.</i></sub>
</p>

<p align="center">
  <img src="docs/slider_panel.png" alt="PPT Group Scale v2.0 floating slider panel" width="62%">
  <br>
  <sub><i>Conceptual layout of the new v2.0 modeless slider panel (<code>frmScaleSlider</code>).</i></sub>
</p>

---

# 🇬🇧 English

## 😤 The Problem

In PowerPoint, group a plot, a few text labels, a callout box and a connector (<kbd>Ctrl</kbd>+<kbd>G</kbd>), then resize the group: **shapes and pictures scale proportionally — while font sizes stay frozen**. Text overflows its box, wraps awkwardly, and annotations drift away from the figure. Anyone building scientific figures, technical diagrams, or annotated charts runs into this every single day.

| Common Workaround | Why It Falls Short |
|---|---|
| Hold <kbd>Shift</kbd> and drag | Geometry scales, font sizes still don't |
| Convert text to image (WMF/PNG) | Text is no longer editable |
| Page Setup → *Scale* | Scales the **entire slide**, not one figure |
| Manually re-type every font size | Slow, error-prone, breaks on nested groups |

## ✨ Features

Select a group — or multi-select any ungrouped shapes — and scale everything together while keeping text **fully editable**:

- **Live-preview floating panel** (`缩放滑块`) — drag the slider, use `-5 / -1 / +1 / +5` nudge buttons, click presets (`50% ~ 200%`), or type an exact value (`1% ~ 2000%`)
- **Lossless snapshots** — repeated drags never accumulate rounding error; click **还原 100%** or **撤销退出** to restore the exact original state
- **Switch targets on the fly** — because the panel is modeless, select another group on the slide and click **读取选中** without closing the panel
- **Syncs every visual property**:
  - Font size & character spacing of every text run (including **nested groups** and **tables**)
  - Fixed-point paragraph spacing (`SpaceBefore`, `SpaceAfter`, `SpaceWithin` when rule is fixed-pt)
  - Text-frame internal margins (`MarginLeft/Right/Top/Bottom`)
  - Visible leaf line / border / connector weights (strictly skipping `msoGroup` containers and borderless shapes)
  - Picture & shape geometry around **Center** or **Top-Left** anchor, preserving `LockAspectRatio`
- **Classic Ribbon presets & manual InputBox** — quick one-click scaling from `50%` to `200%` or exact dialog input
- **Live `cm` readout** — displays `original → scaled` width × height in centimeters

## 📸 Scaling Proof

Composite figure (plot + label + callout + connector) scaled to **150%**:

| Before | After ×1.5 (with PPT Group Scale) |
|---|---|
| ![before](docs/before.png) | ![after](docs/after.png) |

Font sizes scale 20→30 / 18→27 / 22→33 pt and picture/group extents scale **×1.5000** exactly. Arrows stay aligned and nothing re-wraps.

## 🚀 Install

**Requirements:** Windows 10/11, desktop PowerPoint 2013 or newer.

### Option A — One-command install (recommended)

```powershell
git clone https://github.com/Gustor-Wang/ppt-group-scale.git
cd ppt-group-scale
powershell -ExecutionPolicy Bypass -File installer\install.ps1
```

This copies `dist/GroupScaleText.ppam` into `%APPDATA%\Microsoft\AddIns`, enables auto-load, and adds the folder to PowerPoint's Trusted Locations. **Restart PowerPoint** and open the **组合缩放 (Group Scale)** tab.

### Option B — Manual install

1. Download [`dist/GroupScaleText.ppam`](dist/GroupScaleText.ppam)
2. PowerPoint → **File → Options → Add-ins → Manage: PowerPoint Add-ins → Go… → Add New…**
3. Select the `.ppam` file (enable macros if prompted)

### Option C — Build from source

Every line of VBA and Ribbon XML is auditable in [`build/`](build/). Requires desktop PowerPoint + Python + `pywin32`:

```powershell
python build\build_addin.py
powershell -ExecutionPolicy Bypass -File installer\install.ps1
```

*(Note: `build/repack_customui.py` is also provided if you want to repack `customUI14.xml` into any compiled `.ppam` standalone.)*

## 🧠 Why the v1.0 Black-Box Bug Happened

In PowerPoint, a `msoGroup` containing **mixed** children — e.g. a borderless `Picture` or `TextBox` alongside a visible `Line` or `Arrow` — can report `grp.Line.Visible = msoTrue (-1)` even though most children have no border.

In v1.0, `ScaleTextAndStyle` recursed into `grp.GroupItems` **and then still ran `grp.Line.Weight = grp.Line.Weight * f` on the group itself**. PowerPoint broadcasts `Line.Weight` on a group to *every* child shape, turning on solid black outlines (`#000000`) for borderless pictures/text boxes and double-scaling genuinely visible lines (`f × f`).

**v2.0 fix:**
1. Immediately `Exit Sub` after recursing into `msoGroup.GroupItems` — never touch `Line`, `TextFrame2`, or `Table` on a group container.
2. For leaf shapes, require `Line.Visible = msoTrue`, `0 < Line.Weight < 1584`, **and** `Line.Transparency < 1`.
3. Check `LineRule* = msoFalse` explicitly (never `Not`, which mishandles `msoTriStateMixed = -2`) and guard mixed sentinel values (`-2147483648`).

## 🗂 Repository Structure

```text
ppt-group-scale/
├── dist/
│   └── GroupScaleText.ppam      # Ready-to-use compiled PowerPoint add-in (v2.0)
├── build/
│   ├── GroupScale.bas           # Core VBA module (snapshot engine + bug fixes)
│   ├── frmScaleSlider.code.vb   # Code-behind for floating live-preview UserForm
│   ├── customUI14.xml           # Ribbon UI definition (slider, input, 8 presets)
│   ├── build_addin.py           # Reproducible PowerPoint COM + Ribbon builder
│   ├── build_addin.ps1          # Convenience PowerShell wrapper
│   └── repack_customui.py       # Standalone customUI XML injector
├── installer/
│   ├── install.ps1              # One-click user-level installer
│   └── uninstall.ps1            # Clean uninstaller
├── test/                        # Regression test assets & scripts
└── docs/                        # Before/after & UI preview images
```

## ⚠️ Limitations

- Text inside **Charts** and **SmartArt** is managed by their own rendering engines and is not scaled.
- PowerPoint arrowhead sizes are fixed enum presets rather than point values, so they remain unchanged.
- Designed for **Windows desktop PowerPoint** (uses built-in `MSForms.ScrollBar` — zero external OCX dependencies, works on both 32-bit and 64-bit Office). Mac/Web are untested.

## 📄 License

[MIT](LICENSE) © 2026 Gustor-Wang

---
---

# 🇨🇳 中文说明

## 😤 痛点

在 PowerPoint 里把图片、文字标注、箭头和文本框组合（<kbd>Ctrl</kbd>+<kbd>G</kbd>）后缩放：**图形和图片等比缩放了，字号却纹丝不动**。结果文字溢出、换行错乱、引线对不上峰位。做学术组图、技术示意图、汇报图表时非常折磨。

| 常见土办法 | 为什么不好用 |
|---|---|
| 按住 <kbd>Shift</kbd> 拖拽 | 图形缩了，文字还是不动 |
| 文字转图片（WMF/PNG） | 文字再也不能编辑 |
| 页面设置 → 缩放 | 缩的是**整页**，没法只缩一个组合图 |
| 手动逐个改字号 | 慢、易错，遇到嵌套组合直接崩 |

## ✨ v2.0 核心功能与修复

**选中组合 → 点一下「缩放滑块」→ 拖动即可实时看到效果。** 一切同步等比缩放，文字保持**完全可编辑**：

- **实时预览浮动滑块（新增）**：非模态面板，拖动 `10% ~ 300%` 滑块即时响应，告别每次手动输入数字再点确定的繁琐操作
- **无损快照引擎（新增）**：每次拖动都基于原始 `100%` 快照重算，反复来回拖动 `180% → 60% → 220% → 100%` 实测**零累积误差（0.00000 pt）**
- **彻底修复黑框 Bug（修复）**：不再对 `msoGroup` 组合容器本身修改 `Line.Weight`，彻底杜绝无边框图片/文本框被强行加上纯黑边框、以及可见线条被二次放大的问题
- **快捷预设与微调（新增）**：面板内提供 `-5 / -1 / +1 / +5` 微调、`50% ~ 200%` 快捷档位与精确输入（`1% ~ 2000%`）；功能区自带 8 个一键快捷缩放按钮
- **中心 / 左上角基准切换（新增）**：实时切换缩放锚点，并同步显示换算后的 **`cm` 尺寸**（论文配图控宽神器）
- **无缝切换对象**：面板打开时可直接在幻灯片上选中另一个组合，点 **`读取选中`** 即可继续调整
- **同步缩放范围**：嵌套组合与表格内的文字字号、字符间距、固定值段距/行距、文本框内边距、真正可见的叶子线条粗细

> 上方两张图分别为 **v1.0 黑框 Bug 与 v2.0 修复对比**（PowerPoint 实测导出）以及 **v2.0 浮动滑块面板布局示意**。

## 🚀 安装

**环境要求**：Windows 10/11，桌面版 PowerPoint 2013 及以上（32 位 / 64 位均支持，零外部控件依赖）。

### 方式 A：一键安装（推荐）

```powershell
git clone https://github.com/Gustor-Wang/ppt-group-scale.git
cd ppt-group-scale
powershell -ExecutionPolicy Bypass -File installer\install.ps1
```

脚本会将 `dist/GroupScaleText.ppam` 复制到 `%APPDATA%\Microsoft\AddIns`、注册自动加载并加入受信任位置（不弹宏警告）。**重启 PowerPoint** 后即可在功能区看到 **「组合缩放」** 选项卡。

### 方式 B：手动安装

1. 下载 [`dist/GroupScaleText.ppam`](dist/GroupScaleText.ppam)
2. PowerPoint → **文件 → 选项 → 加载项 → 管理：PowerPoint 加载项 → 转到… → 添加…**
3. 选择下载的 `.ppam` 文件（如弹出宏提示点击启用）

### 方式 C：从源码自行构建

全部源码均在 [`build/`](build/) 下开源可审计（需安装桌面版 PowerPoint + Python + `pywin32`）：

```powershell
python build\build_addin.py
powershell -ExecutionPolicy Bypass -File installer\install.ps1
```

## 📖 使用方法

1. 选中一个组合（或多选任意未组合的元素）
2. 打开功能区 **「组合缩放」**：
   - 点 **`缩放滑块`**：打开浮动面板实时拖动、微调、切换基准或查看 `cm` 尺寸
   - 点 **`输入比例…`**：弹出经典输入框，按精确百分比缩放
   - 点 **`快捷缩放`** 组：一键缩放到 `50% ~ 200%`
3. 面板中点 **`完成`**（或右上角 `×`）保留结果（仍支持 `Ctrl+Z` 撤销）；点 **`撤销退出`** 精确还原至缩放前状态。

## 🧠 为什么 v1.0 会出现黑框？

在 PowerPoint 中，当一个组合（`msoGroup`）同时包含**无边框的图片/文本框**和**可见线条/箭头**时，组合容器本身的 `Line.Visible` 往往会返回 `msoTrue (-1)`。

旧版代码递归完子元素后仍对组合容器本身执行了 `grp.Line.Weight = ...`，而 PowerPoint 会把这个赋值**广播到组合里的所有子形状**，结果原本无边框的图片和文本框被强制加上纯黑边框（`#000000`），原有的线条则被二次放大。

v2.0 严格在递归完 `msoGroup.GroupItems` 后立即返回，并只对真正满足 `Line.Visible = msoTrue`、`0 < Line.Weight < 1584` 且 `Line.Transparency < 1` 的叶子形状缩放线宽，同时修复了 `msoTriStateMixed (-2)` 误判和 `LockAspectRatio` 恢复问题。

## ⚠️ 局限

- 图表（Chart）和 SmartArt 内部文字由其自身引擎管理，不参与缩放
- 箭头样式大小是 PowerPoint 预设档位，无法按连续数值缩放，保持原样
- 仅面向 Windows 桌面版 PowerPoint，Mac / 网页版未测试

## 📄 开源协议

[MIT](LICENSE) © 2026 Gustor-Wang — 欢迎 Star、Fork、提 Issue 和 PR！
