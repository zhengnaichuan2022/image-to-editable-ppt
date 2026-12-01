# 原生 PPT 绘图接口

`scripts/new_drawing.py` 将三个独立模块复制到绘制项目，可在项目中直接导入。运行时无第三方依赖。`save_pptx` 创建原生 DrawingML 形状，不嵌 PNG/SVG、图表工作簿或 OLE。

Office 对包根标签和内容 XML 的命名空间序列化存在兼容要求；内置引擎已处理默认命名空间与稳定前缀。修改 OOXML 时沿用引擎序列化方法，不要直接用普通 ElementTree 重新打包并仅凭 XML 可解析就宣称兼容。

```python
from native_ppt import Canvas, bounds, save_pptx
from native_heatmaps import heatmap, colorbar, orb
from native_charts import chart, waveform, room_scene

c = Canvas(width=1600, height=900, title="Editable diagram")
with c.group("Spectrum panel"):
    c.rect("Panel", 40, 60, 600, 420,
           fill="F4FAFF", stroke="8BBBE0", width=1, radius=12)
    c.text("Heading", "FOA Spectrum", 60, 72, 560, 42,
           size=28, bold=True, color="071143", font="Times New Roman")
    heatmap(c, "Spectrum", 70, 140, 500, 280,
            mode="spectrum", seed=3, cols=48, rows=30)
    colorbar(c, "Scale", 585, 140, 14, 280, vertical=True)
c.line("Flow", 660, 250, 760, 250, color="151515", width=2, arrow=True)
save_pptx([c], "editable.pptx")
```

## 基础方法

坐标、大小、线宽与字号均为设计像素，100 px = 1 inch。RGB 为不带 `#` 的六位十六进制颜色。`fill=None`、`stroke=None` 表示无填充/无描边。每个 Canvas 有独立尺寸，同一 PPT 内所有页必须同尺寸。

```python
c.rect(name, x, y, w, h, fill=None, stroke=None, width=1,
       radius=0, dash=False, gradient=None)
c.ellipse(name, x, y, w, h, fill=None, stroke=None, width=1)
c.path(name, points, fill=None, stroke=None, width=1, close=False)
c.polygon(name, points, fill=None, stroke=None, width=1)
c.line(name, x1, y1, x2, y2, color="000000", width=1,
       arrow=False, dash=False)  # arrow=True 或 "both"
c.text(name, text, x, y, w, h, size=16, bold=False,
       color="071143", align="center", font="Times New Roman",
       rotation=0, italic=False)
```

渐变：`gradient={"stops": [(0,"1833AD"), (.5,"10D0C0"), (1,"F88920")], "angle": 0}`。0 度从左到右，90 度从上到下。渐变是一个对象，可在 PPT 填充设置中编辑。

`path` 的点按实际顺序记录，负斜率不需要手动翻转。路径坐标可为小数。折线路由多个 line 时，只有最后一段 `arrow=True`。

文字支持换行、对齐和旋转；不自动判断溢出，也不自动排版上下标。上、下标可用独立的小字号文本框，公式分数线用 line。字号16是16设计像素，而非16磅。

## 分组和放大页

```python
with c.group("Module"):
    # 子对象仍用整张画布的绝对坐标，可嵌套 group。
    ...

item = c.shapes[0]
sx, sy, sw, sh = bounds(item)
zoom = Canvas(c.width, c.height, "Detail")
scale = min((zoom.width-80)/sw, (zoom.height-100)/sh)
zoom.transformed_group(item, 40, 70, scale, sx, sy)
save_pptx([c, zoom], "diagram.pptx")
```

`transformed_group` 深拷贝对象并等比变换；原图对象不变。旋转文字的边界目前按未旋转框估算，放大页有旋转文字时预留边距。嵌套层级一般控制在阶段、模块、组件三级以内。

## 图表与场景组件

`chart(c,name,x,y,w,h,kind="rt60",seed=1,axes=True,grid=False)` 的尺寸为绘图区，不包含标题标签。kind 包括 `rt60` 蓝色平滑衰减面积、`diffuseness` 蓝柱、`drr` 绿色衰减起伏、`energy` 红色衰减尖峰、`yaw` 蓝色运动曲线、`shift` 红色位移、`distance` 蓝色状态距离、`uncertainty` 红色波动、`motion` 绿色尖峰。

名称、颜色和趋势是组件默认值，不应代替读图；例如参考图的 RT60 是绿色锯齿，可选择 `kind="drr"` 再标正确标题。若趋势不符，按参考图另写一个 path。

`waveform(c,name,x,y,w,h,color="1671E8",seed=1)` 生成一个填充轮廓和基线。`room_scene(c,name,x,y,w,h,person=False,variant=0)` 生成简化室内图形，可在项目内改为源图更合适的场景。

## 热图、色球与色棒

`heatmap(c,name,x,y,w,h,mode="spectrum",seed=1,cols=48,rows=30)` 支持蓝紫到黄的 `spectrum`、暗蓝 `attenuated`、橙黄 `warm`、横纹 `gain`、帧差热点 `motion`。室内边缘图另用 `edge_heatmap`，具体签名查看模块。颜色由场函数生成，不是源图像素或测量值。

`orb(c,name,x,y,d,seed=1)` 生成圆形方向场，约960个多边形。`colorbar(c,name,x,y,w,h,kind="jet",vertical=False)` 是原生渐变矩形，kind 还包括 `validity` 灰色、`confidence` 紫色。

一张小热图用数百到约一千格通常够用。先保证总体结构和纹理，再增加网格；色块数量直接影响 PPT 的选择、拖动与打开速度。
