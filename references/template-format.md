# 从用户真实模板制作 PPT

`scripts/template_deck.py` 直接选择并复制原始 PPTX 页面，在 OOXML 中替换指定原生文字或图片。不从截图重画，也不把模板压平。原背景、主题、母版、原生形状、动画、布局及素材关系会保留；只读取源模板，所有修改输出到新文件。

## 先检查对象

```sh
<skill>/.venv/bin/python <skill>/scripts/template_deck.py inspect template.pptx --out inventory.json
```

清单记录源页码（从1开始）、比例、layout、对象 `shape_id`、名称、文字、位置、显式字体/字号、图片尺寸与裁剪、分组层级，以及原生图表/表格状态。分组内坐标是组内坐标，不是页面绝对坐标；未显式指定的字体继续从原布局、母版与主题继承。不要把继承字体缺省误判为没有字体。

按清单定位要替换的对象，不用同一页中可能重复的文本猜对象。`shape_id` 是源页面中的稳定数字ID，分组内也可定位。选择的页要匹配实际内容关系，封面/图文/对比/流程/表格不能任意互换。

## 组合与填充

```json
{
  "default_ea_font": "PingFang SC",
  "default_latin_font": "Arial",
  "slides": [
    {
      "source_slide": 1,
      "text_replacements": [
        {"shape_id": 4, "text": "新的汇报标题"},
        {
          "shape_id": 7,
          "runs": [
            {"text": "干预组 12 周发作频率降低 "},
            {"text": "42.3%", "bold": true, "color": "#1B4F9C"},
            {"text": "（"},
            {"text": "p", "italic": true},
            {"text": " < 0.001，R"},
            {"text": "2", "baseline": "sup"},
            {"text": " = 0.84）"}
          ]
        }
      ],
      "image_replacements": [
        {"shape_id": 12, "path": "assets/new-photo.png", "fit": "contain"}
      ],
      "notes": "各位老师同学大家好，这张图先看左上角面板 A……"
    },
    {"source_slide": 6},
    {"source_slide": 6}
  ]
}
```

例子中的对象ID只是格式演示，必须替换为实际 `inspect` 结果。同一源页可以重复选择，得到独立的页面；文字、表格和原生形状是每页自己的对象，图表与数据工作簿也按页克隆。每页备注独立复制，备注的关系指向新的页面。

```sh
<skill>/.venv/bin/python <skill>/scripts/template_deck.py compose template.pptx plan.json \
  --out output/sample-v1.pptx --project project.json --stage sample
```

真实项目使用 `--project` 与 `--stage sample/final` 检查当前版本的用户确认，与 `build_deck.py` 的确认格式一致。通用模板预览可以不传这两个参数，但不能据此绕过真实项目的确认。

## 替换规则

- 文字替换只作用于指定原生文字形状，递归支持分组中的对象。可选附加 `"x", "y", "w", "h"`（英寸）微调文本框尺寸（例如扩宽过窄的模板标题框，防止结论标题折行撞击页眉横线）。支持三种写法：
  1. **纯文本** `{"shape_id": 4, "text": "..."}`：保留原段落样式和对应段落首 run 的字体/字号/颜色；新行沿用相应原段落，超出原段落数则沿用最后一段。
  2. **句内富文本 `runs`** `{"shape_id": 7, "runs": [{"text": "...", "bold": true, "italic": true, "color": "#1B4F9C", "size_pt": 18, "baseline": "sup"|"sub", "ea_font": "PingFang SC", "latin_font": "Arial"}]}`：支持在原段落基准样式上做局部加粗、斜体、颜色强调、字号微调、上下标（`sup`/`sub` 或整数基线偏移）与中英分字体；run 内含 `\n` 自动分段。
  3. **多段富文本 `paragraphs`** `{"shape_id": 7, "paragraphs": [{"runs": [...]}]}`：逐段精确控制每段内的多组 run。
- 可在顶层 plan 设置 `default_ea_font` / `default_latin_font`，或在单条替换/单个 run 覆盖 `ea_font` / `latin_font`，实现中文无衬线（如 `PingFang SC`）与英文/数字无衬线（如 `Arial`）分离。
- 不自动改字号、不静默压缩文字。禁用该文本框的自动缩字，长内容会提示需要检查真实换行/溢出。应调整文案、换相应版式或与用户确认拆页，不把字体缩到难读。
- 未列入替换的对象保持不变。正式内容需要逐一核对模板中的旧标题、旧作者、数字、图片和脚注，不能因为它们不在计划里就当成新项目事实。
- **默认剥离翻页与元素动画**：`compose` 默认自动清除每页的 `<p:transition>`（含 `<mc:AlternateContent>` 封装切换）与 `<p:timing>`，保证学术汇报干脆利落；如个别项目确实需要保留原动画，可在 `plan.json` 设 `"keep_animations": true` 或传 `--keep-animations`。
- **清理母版示例校徽**：若原模板在 `slideLayout` 或 `slideMaster` 中嵌入了无关示例院校 Logo（`inspect` 的 `inherited_layout_master_pictures` 与 `audit_deck.py` 会自动提示），可在 `plan.json` 顶层设 `"strip_inherited_logos": true`，一键清除成品副本母版上的示例小 Logo，原模板保持只读不变。
- **母版合成新页（Level-2 Layout Synthesis）**：当原模板没有适合本页内容的排版时，选一页干净正文页保留原母版、主题色、页眉导航与页码，然后：
  - 使用 `"remove_shape_ids": [12, 15, ...]` 清空内容区的旧文本框/多余装饰图标；
  - 使用 `"add_elements": [...]` 添加全新原生可编辑元素，全部颜色字段支持**模板自动吸色令牌**（`theme:accent1`..`accent6`、`theme:dk1/dk2/lt1/lt2`，以及自动派生后缀 `_tint` 12% 柔和浅底、`_soft` 28% 轻边框、`_dark` 20% 压暗文字），内置 **9 种学术组件**：
    - `text`：富文本/纯文本框（支持 `runs`、`ea_font`/`latin_font`、`baseline`、可选 `fill`/`border_color`）；
    - `badge`：轻量方法语境胶囊标签（默认自动吸取 `theme:accent1_tint` 浅底 + `theme:accent1` 文字）；
    - `image`：高清自适应图片（自动等比居中 `contain`，零拉伸畸变，支持 `border_color`/`border_pt` 极细灰框托底）；
    - `line`：细分隔线（用于无框网格分区）；
    - `highlight_box`：透明聚焦框（用于高亮论文原图的指定 panel 或曲线，支持 `dash: "dash"`）；
    - `three_line_table`：原生可编辑标准学术三线表（顶线 1.5pt、表头下线 0.75pt、底线 1.5pt、零竖线、`highlight_rows` 自动用 `theme:accent1_tint` 高亮行、首列左对齐、数值右对齐）；
    - `stat_callout`：核心效应量数字卡（超大加粗 `theme:accent1` 数字 + 短标签 + 可选副标签 + 单条 2pt 强调细线，零笨重方框）；
    - `flow_steps`：原生等距学术流程/队列/Known→Gap→Approach 递进条（自动均分卡片与顶部主题色条 + 居中原生向右/向下箭头）；
    - `callout_annotation`：论文原图外部中文引导标注（`focus_box` 透明框 + 自动最近边中点直线引线 + `label_box` 左侧强调竖条标签，绝不糊在坐标轴上）。
- 每页可附加 `"notes": "第一人称讲稿..."` 直接写入或更新该页演讲备注（即使原模板页没有备注也会自动创建并内嵌）。
- 图片必须是本地可读 PNG/JPEG等常见位图。新增图片关系仅指向该对象，其他共用原图的对象不会被改变。可选 `"fit": "contain"` 清除原图槽位的裁切并按新图原纵横比居中适配原框（彻底防止学术原图拉伸畸变）；未传 `fit` 时保留原图片几何与裁剪，若新图与原槽位纵横比偏差超过 10% 会发出明确警告。若对象含旧 SVG 备用图，替换成位图时仅移除该对象的 SVG 备用扩展，并仅清理已无其他引用的旧图关系，避免 Office 仍优先显示旧 SVG。外链图片、创意效果 `imgProps` 或未支持的其他嵌入图层会明确拒绝，不静默留下旧图。
- 原生表格和图表会完整保留；本工具不隐式把文本替换应用到表格单元格，也不猜测图表数据。需要改表格/图表时用明确的原生数据编辑代码，并重新验证。

## 文件与导航处理

输出为新文件，默认不覆盖已有结果；明确要覆盖时加 `--overwrite`。源文件永远不能作为输出路径。保存使用同目录临时文件，CRC/XML检查及 python-pptx 重开成功后才原子写入目标文件。

选页后清理未被引用的旧页和素材。内部自链接指向当前副本，所选页之间的其他内部链接指向对应源页的第一份新副本；指向未选页的普通点击链接被移除，避免旧内容通过链接重新进入演示。备注中的链接采用相同规则。旧自定义放映/章节成员表因页码已变而删除，原视觉设计不变。旧缩略图和失效数字签名不复制；实际预览必须重新渲染。其他仍被引用的主题、母版、布局、字体和资源保留。

输出旁生成 `*.report.json`，记录来源页、替换数量、警告、文件哈希及未完成的真实渲染/目标软件检查。ZIP/XML可解析与重开成功不代表视觉效果、动画或 PowerPoint/WPS 兼容性已经实测。正式样页仍应在真实渲染中检查并由用户确认。
