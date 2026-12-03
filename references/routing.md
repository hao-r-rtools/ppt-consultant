# 制作路线与可选 Skill

用户不选择 Skill。默认采用本 Skill 的访谈/设计/验收和本地原生生成器；按输入材料增加专业能力。不把下列仅在网上存在的项目说成已安装。

## 默认本地模板路线

`用户模板实页预览 → 需求与来源 → 逐页匹配原模板布局 → 副本中替换文字/图片并按需扩展原生对象 → PPTX → 真实渲染 → 用户修订`。

优先 `scripts/template_deck.py` 保留所选PPTX的原母版、主题、布局、原生对象与关系；用户模板源文件原位只读。详情见 [template-library.md](template-library.md)。`build_deck.py` 是原创/新增布局的备用工具，不用于把所有已选模板重绘成通用版式。

内置 python-pptx 生成器不调用网络或付费服务。照片/复杂图独立嵌入，标签、说明与简单结构保持原生。基础生成器的 JSON 只覆盖常见元素；复杂页可用直接代码实现。PptxGenJS 是可选同类实现，当前环境有 Node 才考虑，不为切换语言增加无关安装。

## 条件分支

| 任务 | 优先选择 | 约束 |
|---|---|---|
| 新主题、项目汇报、培训/答辩 | 本 Skill＋用户模板原生复用 | 按内容匹配模板页，不先整页生图再识别 |
| 一篇论文/组会文献汇报 | 已安装可用的 nature-paper2ppt | 只加载所需论文类型；保留本顾问流程的任务书/大纲/样页确认 |
| 论文图/数据图需要高质量重绘 | 有数据时可用 nature-figure | 标注来源，不补造数据；需编辑图表数据时优先原生 chart，科学特殊图可保留矢量/图片并说明 |
| 图片、扫描PDF、图片式PPT恢复编辑 | 已安装可用的 nature-image2ppt；其他环境可评估 ningzimu/image-to-editable-ppt-skill | 原生文字/简单几何＋独立复杂图片，不承诺每个像素矢量化；先检查依赖与外部调用费用 |
| 用户提供真实PPT模板或成品需修改 | 保留对象与布局后修改；可用可用的 pptx 能力 | 不重建整套，不把文字栅格化 |
| 需要母版/原生SVG转换等高级能力 | 可评估 PPT Master | MIT；可选后端，安装及版本单独验证，不与默认引擎同时制作同一页 |
| 特别指定网页演讲或动画 | 可评估归藏 HTML 路线 | 当前用户默认交付 PPTX，不用HTML替代；网页与PowerPoint编辑是不同能力 |
| 需要直接操控打开的PowerPoint | 有可用桌面连接才启用MCP/插件 | 当前不假设Windows COM或PowerPoint已存在；先检查目标软件和连接 |

调用子 Skill 前读其入口。上层项目记录是需求与批准的唯一来源；子 Skill 可有自己合法的文件清单和执行状态，不擅自旁路其数据一致性规则。某个子 Skill 只适用于特定系统、要求新增收费或不可满足编辑合同，退回本地路线并说明具体差异。

## 本次不纳入默认链路

- Cell `cell_ppt`：远端制作服务客户端，需要密钥与页额度；公开客户端不包含服务端制作引擎。
- Cell `cell_su7`：有本地 SVG/文字→PPTX 代码，但图片→SVG 依赖小描 API；无法仅删除API就得到相同识别能力。要处理已有图，可独立重建其可测量结构。
- GordenSuperPPTSkills：图片层拆分为主，框架/图表默认是图片；不适合用户对原生结构编辑的默认要求。
- GordenPPTSkill：源码与模板许可分别处理，模板不默认打包；企业使用特别留意模板非商业限制。可借鉴版式原则，不能把受限模板变成我们的资产。
- 整页生图类（如 codex-ppt-skill）：可用于经用户选择的视觉探索，但不是最终可编辑正文制作主线。
- 归藏：可参考公开示例讨论视觉方向，不复制整套 HTML 工作流来代替原生 PPTX。

不因项目在GitHub上就假设所有内容免费、算法都公开或模板可商用。本 Skill 的设计规则、演示样式与脚本为独立实现，不需要调用 Cell。

## 调研依据（2026-11-17，使用前可再次核实）

- [python-pptx 入门](https://python-pptx.readthedocs.io/en/latest/user/quickstart.html)、[原生图表](https://python-pptx.readthedocs.io/en/latest/user/charts.html)
- [Cell 图像入口](https://github.com/yrui-cmd/cell_su7/blob/main/plugins/cell_su7/skills/cell_su7/scripts/run_from_image.py)、[远端识别客户端](https://github.com/yrui-cmd/cell_su7/blob/main/plugins/cell_su7/skills/cell_su7/scripts/vectorize_xiaomiao.py)、[本地原生导出](https://github.com/yrui-cmd/cell_su7/blob/main/plugins/cell_su7/skills/cell_su7/scripts/run_cell_ppt_ooxml.py)
- [Cell PPT 远端交接](https://github.com/yrui-cmd/cell_ppt/blob/main/scripts/transfer.py)、[README](https://github.com/yrui-cmd/cell_ppt/blob/main/README.md)
- [PPT Master](https://github.com/hugohe3/ppt-master)、[MIT许可](https://github.com/hugohe3/ppt-master/blob/main/LICENSE)
- [Gorden源码/模板许可](https://github.com/GordenSun/GordenPPTSkill/blob/main/LICENSE)、[NOTICE](https://github.com/GordenSun/GordenPPTSkill/blob/main/NOTICE.md)
- [Gorden图片层转换边界](https://github.com/GordenSun/GordenSuperPPTSkills/blob/main/GordenImage2PPTX/SKILL.md)
- [ningzimu 图片转可编辑](https://github.com/ningzimu/image-to-editable-ppt-skill)
- [Anthropic pptx](https://github.com/anthropics/skills/tree/main/skills/pptx)、[PptxGenJS](https://github.com/gitbrent/PptxGenJS)、[归藏](https://github.com/op7418/guizang-ppt-skill)
