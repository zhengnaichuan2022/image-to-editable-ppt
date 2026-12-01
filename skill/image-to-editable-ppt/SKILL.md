---
name: image-to-editable-ppt
description: 将参考图片中的论文流程图、系统架构图、示意图和图表重绘为原生可编辑 PowerPoint，包含热图、色棒、曲线、波形、方向色球和连接箭头。适用于“照图画 PPT”“纯 PPT 重绘”“图片转可编辑 PPT”；不用于仅把截图放进幻灯片或制作普通演讲稿。
---

# 图片重绘为可编辑 PPT

目标：从用户提供的参考图生成可编辑 `.pptx`，保持原图的布局和视觉关系。沿用用户已说明的文字、保真度、输出位置和页数偏好；“和上次一样”优先沿用当前对话的约定。

## 读取和拆解参考图

先用可用的图片查看工具看图，确认实际尺寸和纵横比。列出主要模块的像素范围、图形类型、数量和连接关系，再实现绘制。复杂图片可并行委派不同区域，约定坐标和 Canvas 接口，分别写文件后合并。

特别核对：叠放热图的层数和遮挡顺序、旁路、分支端口、箭头方向、双向时间窗、汇合括号、正文与图注的留白。参考图之间即使标题相似，也可能更换坐标轴、颜色、公式和连线，不能直接复用上次布局。

原图若有明确的语义矛盾，不要悄悄改写其含义；可修正不影响含义的悬空连接，并在交付时简述实质改动。文字可省略时，保留原文字区空间；不要为了填空重新排布流程。

## 建立绘制项目

内置工具只用 Python 标准库。脚本路径相对本技能目录解析，不依赖安装目录或用户原来的工作目录。

```powershell
python <skill-dir>/scripts/new_drawing.py --output <project-dir> --width 1774 --height 887 --title "Editable reconstruction"
```

这会复制三个绘图模块并生成 `<project-dir>/draw.py`。**其初始内容是示例，不是用户参考图的成品**；按参考图改写 `build_main()` 后运行：

```powershell
python <project-dir>/draw.py
```

`Canvas(width, height, title)` 的坐标和字号均为设计像素，100 px = 1 inch，16 px 字号 = 11.52 pt。按原图像素绘制通常最方便。PowerPoint 单边上限为 56 inch，超大源图先统一缩放所有坐标到不超过 5600 设计像素。详细接口见 [references/native-api.md](references/native-api.md)。

## 原生对象绘制规则

- 框、背景、色块：`rect` / `ellipse` / `polygon`。色棒优先原生多节点渐变，离散向量按原图分块。
- 折线、波形和面积：使用 `path`。每条曲线尽量一个自由形状；面积填充另一个闭合自由形状。柱状图的每根柱独立。
- 热图：用 `native_heatmaps.heatmap` 或按参考结构写场函数。频谱、帧差边缘、暖色强度、残差横纹应使用不同纹理，不能套同一种色场。让相邻色块轻微重叠消除白缝，小图适当降低网格密度。
- 方向色球：`orb` 用圆形多边形网格，避免彩虹同心环和深色拼缝；不同方向通过场函数或局部旋转区分。
- 室内照片：用户要求纯 PPT 时，用简化的墙面、窗、家具和人物多边形表达。用户明确要保留照片时，按其要求处理并如实说明可编辑范围。
- 公式：用可编辑文本、独立上下标、分数线与根号路径组合；无需公式时不要额外添加。此工具不创建 Office 数学公式对象。
- 连线：用 `line` 的 `arrow=True` 或 `arrow="both"`；折线路由只在最后一段加箭头，避免转弯处多出箭头。
- 分组：每个大模块一组，曲线、热图、色球各自子组，名称可辨认。热图小色块不要全部挤进幻灯片顶层；也不要把整图合并成一个无法方便选取的对象。

选择组件时读 [references/visual-reconstruction.md](references/visual-reconstruction.md)，查具体函数签名读 `scripts/native_charts.py` 和 `scripts/native_heatmaps.py`。这些模块提供视觉重绘素材，不代表恢复了真实实验数据。

默认交付完整图；若图很密且用户未限定页数，可增加少量分区放大页或素材页，便于复制和编辑。不要机械固定为五页或六页。

## 验证与预览

先做结构检查：

```powershell
python <skill-dir>/scripts/audit_pptx.py <output.pptx> --json <audit.json>
```

原生重绘应为零媒体文件、零图片/图片引用和零 OLE 对象，XML 与内部关系完整、对象 ID 不重复。检查报告仅证明结构，不能证明视觉效果和文字不溢出。

Windows 有 Microsoft PowerPoint 时，用内置脚本只读打开并导出所有页：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File <skill-dir>/scripts/export_powerpoint.ps1 -Path <output.pptx> -OutputDirectory <preview-dir>
```

脚本按实际页比例导出，关闭自己打开的文稿，保留已有 PowerPoint 会话。路径有空格时按所用 shell 正确引用。若当前执行环境需要提升权限，沿用工具权限流程；不要因为“验证”而关闭用户其他文稿。

逐页查看导出图，核对布局、文字与公式边界、曲线趋势、热图差异、叠片顺序、分支与旁路。修正后重新生成和导出受影响的最终版本。PowerPoint 不可用时可用已安装的其他渲染器；仍不能渲染则交付并明确说仅做了结构验证，不声称实际打开过。

最终简短给出 PPT 与预览的本地链接，说明可编辑范围；涉及视觉拟合时说明曲线/热图按图重绘，照片区域若简化也应说明。保留生成脚本方便继续修改，不要覆盖无关原图或既有文件。
