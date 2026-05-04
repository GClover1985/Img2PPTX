# Img2PPTX

Image-to-PowerPoint converter for 16:9 infographic-style images. It uses OCR to detect text, removes the detected text from the raster background, and places editable PowerPoint text boxes back at the detected positions.

This project is layout-agnostic: it does not assume a fixed four-panel layout, a specific source image, or a specific business topic.

## 中文说明

### 功能定位

Img2PPTX 用于把一张信息图转换成一页可编辑的 `.pptx`。默认策略是：

- 原图中的背景、装饰图形、图标、插画、图表底图作为图片背景保留
- OCR 识别到的文字尽量全部转换为 PowerPoint 可编辑文本框
- 自动推断文字颜色、字号、位置、粗细和对齐方式
- 对被 OCR 合并的紧密表头、竖向短单元格文本做通用拆分
- 在 Windows 且安装 PowerPoint 时，可导出真实打开后的 PNG 预览用于检查

### 安装

建议使用 Python 3.10 或更新版本。

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

### 快速开始

仓库内提供一个样例图片：

```powershell
python auto_image_to_pptx.py examples\sample_infographic.png --output sample_output.pptx --render sample_render.png
```

运行后会生成：

- `sample_output.pptx`：可编辑 PPT 文件
- `sample_render.png`：由 PowerPoint 真实导出的预览图，仅 Windows + PowerPoint 可用
- `.auto_img2pptx/`：中间背景图缓存，可删除

如果当前机器没有 PowerPoint，可以跳过真实预览：

```powershell
python auto_image_to_pptx.py examples\sample_infographic.png --output sample_output.pptx --no-render
```

### 使用配置文件

你也可以复制 `img2pptx_config.example.json`，改成自己的配置：

```json
{
  "source": "examples/sample_infographic.png",
  "output": "sample_output.pptx",
  "render": "sample_render.png",
  "font": "Microsoft YaHei",
  "min_conf": 0.5,
  "min_font_size": 5.5,
  "max_font_size": 44,
  "font_scale": 1.0,
  "preserve_dense": false,
  "preserve_chart_labels": false,
  "no_render": false
}
```

然后运行：

```powershell
python auto_image_to_pptx.py --config img2pptx_config.example.json
```

### 常用参数

```powershell
python auto_image_to_pptx.py <图片路径> `
  --output <输出PPTX路径> `
  --render <预览PNG路径> `
  --font "Microsoft YaHei" `
  --min-conf 0.5
```

参数说明：

- `source`：必填，输入图片路径，建议使用 16:9 PNG/JPG
- `--output`：输出 `.pptx` 路径
- `--render`：输出真实 PowerPoint 预览 PNG 路径
- `--font`：PPT 中使用的字体，默认 `Microsoft YaHei`
- `--min-conf`：OCR 置信度阈值，默认 `0.5`；识别漏字可适当降低，误识别多可适当提高
- `--min-font-size`：最小字号，默认 `5.5`
- `--max-font-size`：最大字号，默认 `44`
- `--font-scale`：整体字号缩放，默认 `1.0`；例如 `1.1` 表示整体放大 10%
- `--no-render`：不导出 PowerPoint 预览
- `--preserve-dense`：把识别为密集表格/图表的区域保留为图片，适合表格极密且更重视视觉保真时使用
- `--preserve-chart-labels`：把旋转坐标轴、图表标签保留为图片，适合图表标签转成文本后跑版时使用

### 推荐工作流

1. 先用默认模式转换，保证“凡是 OCR 识别到的文字都尽量可编辑”。
2. 打开生成的 `.pptx`，同时查看 `--render` 导出的 PNG。
3. 如果表格太密、编辑意义不大且视觉失真明显，再追加 `--preserve-dense`。
4. 如果坐标轴或图表标签跑版，再追加 `--preserve-chart-labels`。
5. 如果字体不符合你的模板规范，使用 `--font` 指定字体。

### 适用场景与限制

适合：

- GPT-image、设计稿截图、信息图、单页报告图
- 背景图形复杂，但文字需要可编辑的 PPT 场景
- 需要批量把图片初步转成 PPT，再人工微调的工作流

限制：

- OCR 质量决定文字还原上限，少数字符可能需要人工校对
- 复杂表格可以拆成可编辑文本，但不会自动生成真正的 PowerPoint 原生表格
- 背景、图标、插画、图表形状默认仍是图片，不会自动转成可编辑矢量
- 非 16:9 图片会被缩放到 16:9 幻灯片

## English

### What It Does

Img2PPTX converts a single infographic image into an editable one-slide PowerPoint file. By default, it:

- Keeps backgrounds, decorative shapes, icons, illustrations, and chart artwork as raster background
- Converts OCR-detected text into editable PowerPoint text boxes
- Infers text color, size, position, weight, and alignment
- Splits generic OCR-joined table headers and vertical compact cell strings
- Exports a real PowerPoint-rendered PNG preview on Windows when Microsoft PowerPoint is available

### Installation

Python 3.10 or newer is recommended.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

### Quick Start

Run the bundled sample:

```powershell
python auto_image_to_pptx.py examples\sample_infographic.png --output sample_output.pptx --render sample_render.png
```

Outputs:

- `sample_output.pptx`: editable PowerPoint file
- `sample_render.png`: real PowerPoint-rendered preview, Windows + PowerPoint only
- `.auto_img2pptx/`: temporary background cache

Without PowerPoint:

```powershell
python auto_image_to_pptx.py examples\sample_infographic.png --output sample_output.pptx --no-render
```

### Config File

You can also copy and edit `img2pptx_config.example.json`:

```json
{
  "source": "examples/sample_infographic.png",
  "output": "sample_output.pptx",
  "render": "sample_render.png",
  "font": "Microsoft YaHei",
  "min_conf": 0.5,
  "min_font_size": 5.5,
  "max_font_size": 44,
  "font_scale": 1.0,
  "preserve_dense": false,
  "preserve_chart_labels": false,
  "no_render": false
}
```

Run:

```powershell
python auto_image_to_pptx.py --config img2pptx_config.example.json
```

### CLI Options

```powershell
python auto_image_to_pptx.py <image_path> `
  --output <output_pptx> `
  --render <preview_png> `
  --font "Microsoft YaHei" `
  --min-conf 0.5
```

Options:

- `source`: input image path, preferably a 16:9 PNG/JPG
- `--output`: output `.pptx` path
- `--render`: PowerPoint-rendered PNG preview path
- `--font`: font used in generated text boxes, default `Microsoft YaHei`
- `--min-conf`: OCR confidence threshold, default `0.5`
- `--min-font-size`: minimum generated font size, default `5.5`
- `--max-font-size`: maximum generated font size, default `44`
- `--font-scale`: global font scale, default `1.0`
- `--no-render`: skip PowerPoint preview export
- `--preserve-dense`: keep detected dense table/chart-like regions as raster for stronger visual fidelity
- `--preserve-chart-labels`: keep rotated axis labels and chart labels as raster if editable labels are unstable

### Recommended Workflow

1. Start with the default mode so OCR-detected text becomes editable.
2. Open the `.pptx` and inspect the rendered PNG preview.
3. Use `--preserve-dense` only when a dense table is visually more important than editability.
4. Use `--preserve-chart-labels` only when chart labels become misaligned.
5. Use `--font` to match your presentation template.

### Scope And Limits

Good for:

- GPT-image outputs, design screenshots, infographics, one-page report visuals
- Complex image backgrounds with editable text overlay needs
- First-pass conversion before human PowerPoint cleanup

Limits:

- OCR quality determines text accuracy
- Dense tables become editable text boxes, not native PowerPoint tables
- Backgrounds, icons, illustrations, and charts remain raster by default
- Non-16:9 images are scaled into a 16:9 slide
