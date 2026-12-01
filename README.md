# image-to-editable-ppt

把论文里的流程图、系统架构图、示意图和小图表，**照着参考图重绘成原生可编辑的 PowerPoint**：热图、色棒、曲线、波形、方向色球、公式和连接箭头，全部是 PowerPoint 自己的形状、渐变、自由曲线和文本框，文件里**不嵌入任何图片**。

> **English.** An agent skill (Claude Code / Codex) that re-draws a reference figure, such as a paper pipeline diagram, as a fully editable PowerPoint file built only from native shapes, gradients, freeform paths, and text boxes, with zero embedded images. It covers heatmaps, colour bars, curves, waveforms, direction orbs, equations, and arrows, ships a structural audit, and needs only the Python standard library.

## 效果

左边是参考图的局部，右边是同一区域的 PPT 重绘结果（PowerPoint 导出的预览）。下面都是局部截图，完整的图属于未公开的论文配图，所以不放。

| | |
|---|---|
| ![波形](examples/images/01_waveforms.png) | ![帧差热图与运动曲线](examples/images/06_panoramic_cues.png) |

![FOA 频谱与声学描述符](examples/images/02_spectra_descriptors.png)

![方向色球与热图](examples/images/03_orbs_heatmaps.png)

![公式](examples/images/04_formula.png)

![残差增益热图与色棒](examples/images/05_gain_colorbar.png)

![时间变化曲线](examples/images/07_temporal_curves.png)

| 局部 | 用到的原生对象 |
|---|---|
| 四通道波形 | 每条波形一个自由形状，可右键“编辑顶点” |
| 频谱与描述符小图 | 热图由小矩形拼成，每块可单独改色；曲线、柱状图各自独立 |
| 方向色球 | 圆形多边形网格，没有彩虹同心环和拼缝 |
| 公式 | 可编辑文本、独立上下标、分数线和根号路径 |
| 增益热图与色棒 | 色棒是 PowerPoint 原生多节点渐变，可改颜色节点 |
| 帧差热图、运动曲线 | 不同纹理用不同的场函数，不套同一种色场 |

这些局部来自我们重绘过的三张音视频处理流程图。每张图都交付为多页 PPT：完整图、各阶段分区页，以及一页放大的可复用组件。

| 案例 | 画布（设计像素） | 页数 | 第 1 页原生形状 | 分组 | 文本框 | 嵌入图片 |
|---|---|---|---|---|---|---|
| 音视频精修流程图 | 2048 × 768 | 6 | 11 313 | 84 | 221 | 0 |
| 3D 视频流程图 | 1672 × 941 | 5 | 19 972 | 58 | 109 | 0 |
| 音视频预处理流程图 | 1774 × 887 | 5 | 10 352 | 42 | 46 | 0 |

数字来自 skill 自带的 `audit_pptx.py`，三份文件都用 Microsoft PowerPoint 实际打开并逐页导出检查过。曲线和热图是按参考图的视觉特征重绘的，不是恢复原始实验数据；照片区域用原生多边形简化表示。

## 安装

skill 本体在 [`skill/image-to-editable-ppt/`](skill/image-to-editable-ppt)。

**Claude Code**：把这个文件夹复制到个人 skills 目录，重启 Claude Code。

```bash
git clone https://github.com/zhengnaichuan2022/image-to-editable-ppt.git
# macOS / Linux
cp -r image-to-editable-ppt/skill/image-to-editable-ppt ~/.claude/skills/
# Windows (PowerShell)
Copy-Item -Recurse image-to-editable-ppt\skill\image-to-editable-ppt $HOME\.claude\skills\
```

**Codex**：同一个文件夹放到 `~/.codex/skills/`，用 `$image-to-editable-ppt` 调用（`agents/openai.yaml` 里有默认提示词）。

**依赖**

- 绘图和结构检查只用 Python 3 标准库，不需要 `pip install`。
- 导出预览图需要 Windows 和 Microsoft PowerPoint；没有 PowerPoint 时仍能生成 PPT，只是只做结构检查。

## 使用

在对话里给出参考图，直接说需求即可，例如：

> 用 `/image-to-editable-ppt` 把这张流程图重绘成纯 PPT 可编辑版，按原图比例，导出预览检查排版。

skill 会按下面的流程工作，也可以自己手动跑这些脚本：

1. **读图拆解**：确认原图尺寸，列出各模块的像素范围、图形类型和连接关系。特别核对热图叠放顺序、旁路、分支、箭头方向和图注留白。
2. **建立绘制项目**：

   ```powershell
   python <skill-dir>/scripts/new_drawing.py --output <project-dir> --width 1774 --height 887 --title "Editable reconstruction"
   ```

   这一步会复制三个绘图模块，并生成 `draw.py`。`draw.py` 一开始只是 API 示例，要按参考图改写其中的 `build_main()`。坐标和字号都用设计像素：100 px 等于 1 inch，16 px 字号等于 11.52 pt，直接照原图像素画最方便。
3. **生成 PPT**：`python <project-dir>/draw.py`。
4. **结构检查**：

   ```powershell
   python <skill-dir>/scripts/audit_pptx.py <output.pptx> --json <audit.json>
   ```

   原生重绘应当是零媒体文件、零图片、零 OLE 对象，XML 和内部关系完整，对象 ID 不重复。
5. **导出预览逐页检查**（Windows + PowerPoint）：

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File <skill-dir>/scripts/export_powerpoint.ps1 -Path <output.pptx> -OutputDirectory <preview-dir>
   ```

   脚本只读打开文稿，按实际页面比例导出，用完关闭自己打开的文稿，不影响你已经打开的其他 PowerPoint 窗口。

## 绘图接口

| 模块 | 内容 |
|---|---|
| `native_ppt.py` | `Canvas`：`rect`（可带渐变）、`ellipse`、`polygon`、`path`、`line`（`arrow=True` 或 `"both"`）、`text`、`group`；`bounds` 和 `transformed_group` 用来做放大页；`save_pptx` 写出 PPT |
| `native_heatmaps.py` | `heatmap`（`spectrum`、`attenuated`、`warm`、`gain`、`motion` 五种纹理）、`edge_heatmap`（室内边缘和帧差）、`colorbar`（原生渐变，`jet`、`validity`、`confidence`）、`orb`（方向色球） |
| `native_charts.py` | `chart`（`rt60`、`diffuseness`、`drr`、`energy`、`yaw`、`shift`、`distance`、`uncertainty`、`motion` 等小图）、`waveform`、`room_scene`（简化室内场景） |

完整的函数签名见 [`references/native-api.md`](skill/image-to-editable-ppt/references/native-api.md)，各类图形怎么选组件见 [`references/visual-reconstruction.md`](skill/image-to-editable-ppt/references/visual-reconstruction.md)。

## 在 PowerPoint 里怎么改

- 每个大模块一组，曲线、热图、色球各自是子组。按住 Ctrl 单击可以选中组合里的单个对象，也可以右键“组合 → 取消组合”。
- 曲线和波形：右键“编辑顶点”。
- 热图：每个小色块都能单独改颜色和大小。
- 色棒：在“设置形状格式 → 渐变填充”里调整颜色节点。

## 适用范围

- **适合**：论文流程图、系统架构图、示意图，以及其中的热图、频谱、曲线、色棒和公式。
- **不适合**：只是把截图贴进幻灯片，或者做普通的演讲稿。
- **注意**：
  - 曲线和热图只还原视觉效果，不包含真实数据；需要和实测数据完全一致时，用原始数据替换对应对象。
  - 公式由文本和路径组合而成，不是 Office 数学公式对象。
  - PowerPoint 单边最大 56 inch。源图过大时，先把所有坐标统一缩放到 5600 设计像素以内。

## 许可证

本仓库（skill 代码、文档和示例图）采用 [CC BY-NC-SA 4.0](https://creativecommons.org/licenses/by-nc-sa/4.0/)（署名—非商业性使用—相同方式共享）许可，全文见 [`LICENSE`](LICENSE)：

- 可以自由使用、修改和再分发，但须注明出处并链接本仓库；
- 不得用于商业目的；
- 修改后再发布的作品须采用相同许可。

用本 skill 为自己的论文或报告生成的 PPT 归使用者所有，不受此许可约束。
