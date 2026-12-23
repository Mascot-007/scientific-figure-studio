# Scientific Figure Studio · 科研绘图工作室

把同一份科研示意图制作成可编辑的 PowerPoint 和 Illustrator 文件，也可以在 WPS 演示中逐步绘制。适合机制图、实验流程图、图形摘要和参考图重绘。

**[安装](#安装) · [快速开始](#快速开始) · [命令参考](#命令参考) · [Codex 技能说明](SKILL.md)**

## 四光标绘图演示

三款软件共用一份[机制图底稿](assets/mechanism.svg)。例如，把图中的 “Ligand” 换成实验中的化合物名，只需修改对应文本框。演示图说明排版和绘图过程，图中的生物学关系仅为示意。

### PowerPoint

![PowerPoint 四光标分批创建可编辑的形状与文字](demos/PowerPoint.gif)

| Illustrator | WPS 演示 |
| --- | --- |
| [![Illustrator 逐批创建矢量路径与文字](demos/Illustrator.gif)](demos/Illustrator.gif) | [![WPS 演示逐批创建图形与文字](demos/WPS.gif)](demos/WPS.gif) |
| [查看原尺寸 GIF](demos/Illustrator.gif) | [查看原尺寸 GIF](demos/WPS.gif) |

每个编辑器由一个自动化线程按顺序写入真实对象。彩色光标表示当前一批的绘制区域。GIF 使用各软件逐批导出的画布 PNG 和同一批次的光标坐标合成，未录制桌面。光标不会写进成品。

WPS 示例用同一底稿在 WPS 中导出的五个阶段画面和公开版回放程序生成。公开版 WPS 实时定位仍受窗口状态影响，复测时曾无法定位画布。如遇该情况，保持窗口可见，在新目录使用 `--manual-align`。

## 安装

推荐 Windows、Python 3.12 和 PowerShell。只生成离线 PPTX 不需要安装 Office。实时绘制需要对应的桌面软件已安装并完成首次启动设置，多光标模式还需 Python 的 Tk 支持。

在希望存放项目的目录中运行以下 PowerShell 命令。依赖仅安装到项目虚拟环境。

```powershell
git clone https://github.com/Mascot-007/scientific-figure-studio.git
Set-Location scientific-figure-studio
py -3.12 -m venv .venv
$py = (Resolve-Path .\.venv\Scripts\python.exe).Path
& $py -m pip install -r requirements.txt
```

**作为 Codex Skill 使用**　将仓库克隆到自己的 Skills 目录，保持目录名为 `scientific-figure-studio`，确保 [SKILL.md](SKILL.md) 位于目录顶层。也可让 Codex 读取本地克隆目录的 SKILL.md，并告知虚拟环境的位置。

## 快速开始

先运行不启动桌面程序的示例。每次运行使用一个新输出目录，防止覆盖原稿。

```powershell
& $py scripts/studio.py --svg assets/mechanism.svg --targets pptx --out builds/first
```

打开 `builds/first/figure.pptx`，尝试单独移动形状和修改文字。还可以换用[实验流程图](assets/workflow.svg)、[图形摘要](assets/abstract.svg)或[节点布局示例](assets/steps.json)。

### 直接对 Codex 说

> 使用 $scientific-figure-studio 按照我的实验设计画一张流程图。把尚待验证的关系标成虚线，给我可编辑的 PPTX 和 AI 文件。

> 使用 $scientific-figure-studio 在 PowerPoint 中用四个光标演示这张机制图的绘制过程，保存 PPTX，并导出带光标和不带光标的两份 GIF。

### 复现演示

以下命令各自独立。桌面模式会创建可见新文档，演示时请保持画布可见并避免切换窗口或更改缩放。

```powershell
& $py scripts/studio.py --svg assets/mechanism.svg --targets powerpoint --style swarm --cursors 4 --duration 5 --gif --save-live --out builds/ppt
& $py scripts/studio.py --svg assets/mechanism.svg --targets ai --style swarm --cursors 4 --duration 5 --gif --out builds/ai
& $py scripts/studio.py --svg assets/mechanism.svg --targets wps --style swarm --cursors 4 --duration 5 --gif --save-live --out builds/wps
```

回放文件位于各自输出目录的目标子目录中，例如 `builds/ppt/powerpoint/cursors.gif`。同目录的 `build.gif` 仅含逐步变化的画布。实时 PPT 默认留在编辑器中等待手动保存，示例中的 `--save-live` 明确要求写入文件。

## 命令参考

| 想做的事 | 参数 |
| --- | --- |
| 同一底稿输出两种可编辑格式 | `--targets ai powerpoint`，依次执行 |
| 只写入 PPTX 文件 | `--targets pptx` |
| 向已有演示文稿副本追加一页 | `--targets pptx --deck source.pptx --slide 0`，正整数指定现有页码 |
| 逐个绘制 | `--style progressive --batch 1` |
| 多光标展示 | `--style swarm --cursors 4`，可选 2 到 30 个，实际数量取决于当前批次 |
| 调节节奏 | `--duration 15`，为目标演示秒数，另计软件启动、写入与导出时间 |
| 手动对准画布 | `--manual-align`，按提示从画布左上角拖到右下角 |
| 从节点和连线生成 SVG | `--spec assets/steps.json`，替代 `--svg` |
| 对核对过的无字副本描摹并恢复文字 | `--clean-image cleaned.png --manifest labels.json`，见[描摹流程](references/redraw.md)与[文字清单](references/text-workflow.md) |
| 检查输入，不启动桌面应用 | `--check`，每次使用新目录 |

## 使用边界

- 参考图的文字与图意由当前智能体或使用者核对。CLI 读取底稿和标注文件，不提供独立的图片识别服务。实测热图和照片应保留原始图像数据。
- 支持常用路径、基础形状、纯色和可编辑文字。复杂渐变、滤镜、嵌入图像及外部资源需提前整理，详见 [SVG 约定](references/workflow.md)。[WPS 曲线](references/wps-compatibility.md)以可编辑折线近似。
- PowerPoint 和 WPS 实时模式每次选一个。屏幕缩放、窗口最小化或遮挡可能影响光标定位。检查 `studio.json` 与目标目录日志，无法定位时可在新目录使用手动校准。
- 公开版使用独立的光标、节点布局和 Illustrator 分批绘制实现，未包含其他项目的专用场景 JSON 引擎。组件来源及 MIT 许可见[第三方说明](licenses/NOTICE.md)。

运行 `& $py -m unittest discover -s tests` 可检查离线输出和示例 GIF，无需打开桌面软件。
