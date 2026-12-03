# 原生 PPTX 输入格式

`scripts/build_deck.py` 是本地确定性生成器，不调用模型、网络或付费服务。它不批准制作阶段；顾问必须先取得工作流要求的用户确认，再运行样页或整套制作。

```sh
<skill>/.venv/bin/python <skill>/scripts/build_deck.py deck.json --out deck.pptx
```

实际项目使用 `--project project.json --stage sample` 或 `--stage final`。sample 检查当前版本任务书与大纲确认，final 另检查样页确认。确认记录格式为 `approvals.brief: {"confirmed":true,"version":1,"user_message":"用户实际确认的原话"}`，版本必须匹配 `versions.brief`；其他阶段同理。明确豁免可写入 `explicit_waivers:[{"stage":"sample","version":1,"user_message":"用户实际豁免的原话"}]`。代理不能伪造用户答复。未加项目/阶段参数只用于通用风格演示和工具测试，不用于绕过实际项目确认。

输出采用临时文件保存、重新读取成功后原子替换；如果指定输出已存在，会替换该文件，版本管理应使用新的输出名。

## 顶层和页面

```json
{
  "title": "项目汇报", "author": "", "width": 13.333333, "height": 7.5,
  "font": "Arial",
  "slides": [{
    "id": "s01", "title": "本页结论", "background": "FFFFFF",
    "notes": "这一页实际要讲的话。",
    "elements": [
      {"type":"text","name":"headline","x":0.7,"y":0.5,"w":11.9,"h":0.7,
       "text":"标题是可编辑文字","font_size":30,"bold":true,"color":"183445"}
    ]
  }]
}
```

页面 `title` 只用于语义元数据，不自动画出标题。请明确添加标题 text 元素。`notes` 写入原生演讲者备注。所有坐标和尺寸用英寸，字号、线宽、段后间距用磅；颜色为六位 RGB，可带 `#`。`font` 应选目标机器实际安装的字体；程序同时写入西文和东亚字体属性，但不会嵌入字体。默认比例为 16:9。

每个元素必需 `type,x,y,w,h`。除 line 外宽高必须大于零；坐标必须是有限数字。`name` 应表达语义并在单页唯一；省略时按页面 ID、类型、顺序生成。图层顺序就是 elements 数组顺序，由后往前绘制。程序不删除、缩写、缩小或自动挪动用户内容，文字溢出与越界应由制作和审计环节解决。

## 元素

### text

`text` 为字符串，支持换行；也可用 `runs:[{"text":"重点","bold":true,"color":"C35B37"}, {"text":" 解释"}]` 分段指定样式。run 可覆盖 `font,font_size,bold,italic,color`。元素支持 `align:left/center/right`、`vertical_align:top/middle/bottom`、`margin`（英寸，默认 0.06）、`line_spacing`（倍数，默认 1.12）、`space_after`（磅，默认 0）。

```json
{"type":"text","name":"key-message","x":0.7,"y":1.5,"w":5.2,"h":1.5,
 "text":"第一行\n第二行","font_size":22,"line_spacing":1.2}
```

### rect / line

rect 为可改填充和线条的原生形状，支持 `fill`、`line_color`、`line_width` 和 `rounded:true`。颜色为 null 或省略时，相应填充/边线透明。文字请作为独立 text 放在形状之上。

line 为原生直线连接符，起点 `(x,y)`，终点 `(x+w,y+h)`，允许零或负的 w/h，支持 `line_color` 和 `line_width`。`start_arrow:true` 在起点显示三角箭头，`end_arrow:true` 在终点显示三角箭头，两者默认 false，可同时开启。箭头写入连接符原生端点样式（起点 `a:headEnd`、终点 `a:tailEnd`），并非叠放的图片或三角形，负 w/h 仍按上述实际起终点解释。

```json
{"type":"line","name":"stage-a-to-b","x":4.2,"y":3,"w":1.3,"h":0,
 "line_color":"245E78","line_width":2,"end_arrow":true}
```

### image

`path` 是相对于 deck.json 所在目录的本地图片路径，也可使用绝对路径。图片必须存在且可读取；不会用空白占位掩盖缺失素材。

```json
{"type":"image","name":"product-photo","x":7,"y":1.7,"w":5.4,"h":3.6,
 "path":"assets/product.jpg","fit":"cover","alt_text":"产品真实照片"}
```

支持常见 PNG/JPEG 等 python-pptx 可嵌入的位图；不处理 SVG。`cover` 为等比例中心裁剪填满（默认）；`contain` 为等比例完整显示并在框内居中。图片保存为独立 picture 对象，可在 PowerPoint 中移动、裁切、更改图片；不是可逐像素修改的矢量。重要结构图应使用原生文字/形状重建，不应放成整页图片。

### chart

生成原生图表和嵌入 XLSX 数据，支持 `chart_type:column/line`。`categories` 与每个 series 的 `values` 长度必须相等；值必须为有限数，不接受缺失值或自行估计。支持 `legend`、`chart_title`、`font` 和 `font_size`；每条 series 可指定六位 `color`。

```json
{"type":"chart","name":"quarterly-results","x":0.8,"y":2,"w":6,"h":3.6,
 "chart_type":"column","categories":["一季度","二季度","三季度"],
 "series":[{"name":"收入","values":[10,14,17],"color":"245E78"}],"legend":false}
```

示例数字仅为格式演示，不能作为实际汇报数据。缺少真实图表数据时先问用户，不从截图猜出看似精确的数值。

### table

`rows` 为等列数的二维矩阵，单元格可以是字符串、数字，或 `{"text":"内容","fill":"EDF1F4","bold":true,"color":"183445","font_size":18}`。生成原生表格，可逐单元格编辑。`header` 默认 true，首行默认加粗，`header_fill` 默认 `E8EDF2`。支持元素级文字样式和 `fill`。可选 `column_widths` 为英寸数组，长度等于列数，总和必须等于元素 w（容差 0.01 英寸）。

```json
{"type":"table","name":"comparison","x":0.8,"y":2,"w":10.8,"h":2.2,
 "font_size":18,"column_widths":[3.6,3.6,3.6],
 "rows":[["方案","适用场景","限制"],["方案 A","常规汇报","待用户确认"]]}
```

## 验收边界

脚本校验输入基本结构、必需图片、序列长度、坐标数值，并在保存后用 python-pptx 重新打开。这个检查不证明实际 PowerPoint/WPS 的字体、裁剪、换行和排版表现，也不等于用户满意。交付前仍需渲染全部页面、视觉检查、审计对象类型和真实软件打开验证；未执行的检查应如实标明。
