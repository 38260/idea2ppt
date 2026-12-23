# 原生 PowerPoint 对象实现

`scripts/deck_lib.py` 封装了本次实际验证过的 OOXML 操作。它依赖 `python-pptx`、`Pillow` 和 `lxml`。

## 1. 最小示例

```python
from pathlib import Path
from deck_lib import Deck

deck = Deck(
    template_path=Path("template.pptx"),
    canvas_width=1280,
    canvas_height=720,
)

slide = deck.add_slide()
deck.rect(0, 0, 1280, 720, fill="FFFFFF")
deck.gradient(
    90, 23, 827, 59,
    [(0.0, "E2EAF2"), (0.35, "E2EAF2"), (0.93, "FFFFFF"), (1.0, "FFFFFF")],
    angle_deg=0,
)
deck.text(115, 23, 780, 59, "报告标题", size_px=35, color="003690", bold=True, valign="middle")
deck.chevron(231, 134, 281, 58, fill="003690")
deck.text(231, 134, 281, 58, "第一步", size_px=24, color="FFFFFF", bold=True, align="center", valign="middle")
deck.notes("这里是隐藏的口播备注。")
deck.save(Path("output.pptx"))
```

`Deck` 从模板读取实际尺寸并计算 `EMU / 设计像素` 和 `磅 / 设计像素`。所有坐标、字号、线宽均使用参考画布的 px。

## 2. 原生文本

`deck.text(...)` 参数：

| 参数 | 作用 |
|---|---|
| `x, y, width, height` | 设计像素坐标 |
| `lines` | 字符串或显式行列表 |
| `size_px` | 设计字号 |
| `color` | RGB 十六进制 |
| `bold` | 是否加粗 |
| `align` | left、center、right |
| `valign` | top、middle、bottom |
| `line_height_px` | 绝对行距 |
| `name` | 字体名 |

文本函数关闭自动换行，按显式行列表排版。这样 PowerPoint 与浏览器更一致，也避免句号或单个字孤行。需要多行时直接传列表。

### 富文本标记

当前库支持 `<em>重点</em>`，会渲染为加粗主蓝色。其余字符原样显示。

```python
deck.text(
    125, 219, 557, 78,
    ["126 条记录中，<em>110 条</em>下降。", "第二行保持正文色。"],
    size_px=22,
    line_height_px=32.12,
)
```

若扩展标记语法，务必同时更新解析器和审计脚本。曾出现的错误是切片少了闭合标签长度，结果把 `>32.1%<` 这样的符号写进幻灯片。测试时应断言最终文本中没有 `em` 标签残留。

### 字体

库会同时设置 `a:latin`、`a:ea` 和 `a:cs`。这是中文 PowerPoint 不静默回退的关键。

### 行距

多行正文使用固定磅值，而不是倍数行距。倍数会随字体度量变化。若参考行高为 32.12 px，则传入 `line_height_px=32.12`。

## 3. 形状与线条

`rect` 支持实色、无填充、圆角、边框和虚线。

```python
deck.rect(33, 201, 825, 438, fill="FFFFFF", line="ACB4BC", radius_px=7)
deck.rect(33, 626, 135, 53, fill="003690", radius_px=8)
deck.oval(205, 178, 50, 50, fill="003690")
deck.chevron(231, 134, 281, 58, fill="003690")
```

`hline` 与 `vline` 适合精确分隔线。虚线边框用 `MSO_LINE_DASH_STYLE.DASH`。

PowerPoint 自动形状默认可能带主题阴影。库关闭 `shadow.inherit`，避免浏览器参考没有阴影而 PPT 出现灰边。

### 圆角标题栏

圆角矩形会四角都圆。模板侧栏常见“顶部圆角、底部平直”的标题块，可先画圆角蓝块，再在其下半部叠加同色直角矩形覆盖底部圆角。

## 4. 渐变

`gradient` 接收 `(position, color)` 列表，position 为 0 到 1。角度为 DrawingML 角度。

- `0` 通常表示从左到右。
- `90` 通常表示从上到下。

常见样式：

```python
deck.gradient(
    90, 23, 827, 59,
    [(0.0, "E2EAF2"), (0.35, "E2EAF2"), (0.93, "FFFFFF"), (1.0, "FFFFFF")],
    angle_deg=0,
)
```

实现方式先调用 `shape.fill.gradient()` 得到合法 `a:gradFill`，再重建 `a:gsLst` 的 stop。不要直接插入无序 XML 子节点，PowerPoint 可能修复文件。

## 5. 图片

`picture_fit(asset, x, y, width, height)` 等比缩放并居中，等价于 CSS `object-fit: contain`。

```python
deck.picture_fit("architecture.png", 79, 161, 1122, 284)
```

优先嵌入论文原图，不要截取预览 HTML 的合成 PNG。图像源可从 PDF 提取，见 `extract_pdf_assets.py`。

## 6. 原生表格

`deck.table` 使用 `add_table` 并移除主题表样式，再逐单元格设置：

- 列宽、行高。
- 字体和字号。
- 水平居中、垂直居中。
- 单元格边距为零。
- 背景填充。
- 底部边框。
- 强调单元格。

示例：

```python
deck.table(
    x=34, y=245, width=823, height=392,
    data=rows,
    column_widths=[182, 154, 206, 281],
    highlights={(3, 3), (6, 2)},
)
```

表格默认第一行为表头，第一列为粗体，奇偶正文行可自动底色。可在副本中扩展配置。

检查重点：

- 表格数据与论文逐格一致。
- 高亮位置对应正确的行和列。
- 单元格文字不依赖自动换行。
- 边框线宽、颜色与参考一致。

## 7. 演讲者备注

```python
deck.notes("各位老师好，本次汇报的问题是……")
```

备注通过 `slide.notes_slide.notes_text_frame.text` 写入。加入备注后再次渲染，检查页面像素或哈希不变。

## 8. 保存与幂等

每次生成使用明确输出路径。若覆盖的是本任务前一批生成的最终文件，先确认路径和内容归属。不要覆盖用户刚改名或手工编辑的版本。

PowerPoint 打开并再次保存后，文件大小和哈希可能变化。结构和渲染才是更可靠的内容判断。

## 9. 常见问题

| 现象 | 常见原因 | 处理 |
|---|---|---|
| 整页字号偏小 | 使用了错误的 px 到 pt 比例 | 从模板尺寸重新计算 |
| 中文变成其他字体 | 未写东亚字体 | 设置 `a:ea` |
| 文本多出空行 | 把显式行拆成多个段落后仍使用过大行距 | 统一段前段后为零，设置绝对行距 |
| 形状有灰边 | 继承主题阴影 | 关闭阴影继承 |
| 渐变方向反了 | DrawingML 角度理解错误 | 用一页测试后调整角度 |
| 表格有主题蓝白条 | 未移除表格样式 | 设置无样式并显式填充 |
| 富文本出现尖括号 | 标签解析切片错误 | 修正解析器并加审计断言 |
| 圆角块底部也圆 | 自动形状四角同半径 | 叠加直角同色形状修平底边 |
