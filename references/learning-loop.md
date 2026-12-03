# 跨电脑同步、模板审美学习与自我迭代闭环

本 Skill 不写死单台电脑的绝对路径，而是通过**本机配置 + 模板设计基因学习 + 个人审美记忆库**实现多电脑开箱即用与越用越精美的自我迭代。

## 1. 新电脑首次接入（两步即可用）

当把本 Skill 与模板文件夹同步到另一台电脑后：

```sh
# 1) 告诉 Skill 这台电脑的模板文件夹路径（支持多个目录）
<skill>/.venv/bin/python <skill>/scripts/library_manager.py set-dir /新电脑的/模板目录路径

# 2) 扫描并学习所有模板的设计基因（支持 SHA256 增量缓存）
<skill>/.venv/bin/python <skill>/scripts/library_manager.py learn
```

- 也可通过环境变量 `PPT_TEMPLATE_DIR` 直接指定模板目录。
- 若模板目录中存在之前导出的 `.ppt-consultant-memory.json`，运行 `scripts/memory_store.py sync-import --src <模板目录>/.ppt-consultant-memory.json` 即可同步所有历史审美偏好与高分版式配方。
- 运行 `scripts/library_manager.py status` 可自动检测当前系统的默认中英文字体（macOS `PingFang SC` / Windows `Microsoft YaHei` / Linux `Noto Sans CJK SC` + `Arial`）与可用渲染器。

## 2. 按题智能选模

拿到汇报题目与用途后，运行：

```sh
<skill>/.venv/bin/python <skill>/scripts/library_manager.py recommend \
  --topic "题目关键词" --purpose literature_sharing --top 5
```

推荐器综合以下 4 个维度排序：
1. **学科与场景标签匹配**（文献汇报/组会/基金申报/答辩/医学临床/实验技术等）；
2. **学术版式丰富度**（是否包含图文证据页、表格页、干净正文母版页）；
3. **文件轻量化与 16:9 适配度**；
4. **历史自我学习反馈**（用户过往高评分模板加分、差评模板降权、常用偏好模板优先）。

## 3. 三层页面创作策略（从“套模板”进化到“借模板的魂造新页”）

不要把不匹配的内容强行塞进模板旧框里：

- **Level 1 · 原生复用**：模板中已有与本页信息关系完全吻合的页面 → 直接替换文字与图片。
- **Level 2 · 母版合成新页**：原模板没有适合本页内容的排布（例如超宽 4 面板电生理图 + 底部三栏结论、三线表 + 森林图、Known→Gap→Approach 三段式）时：
  1. 选定该模板的一页**干净正文母版页**（`clean_canvas` 或普通正文页），保留其母版背景、主题色板、页眉导航、页码与字体体系；
  2. 用 `remove_shape_ids` 清空内容区的旧框与多余装饰；
  3. 用 `add_elements` 按本页学术内容量身编排原生网格（高清自适应图 `image`、轻量方法胶囊 `badge`、细分隔线 `line`、局部聚焦框 `highlight_box`、无竖线标准学术三线表 `three_line_table`、句内富文本 `text`）。
- **Level 3 · 跨模板融合创新**：用 A 模板的母版与主色调，结合从 B 模板或历史高分页面学到的版式几何结构，在保证视觉统一的前提下创造出更高级的学术页面。

## 4. 自我迭代闭环（每次交付后沉淀）

每次完成修订并得到用户确认后，执行轻量沉淀：

1. **提炼审美规则**：若用户提出了新的审美要求或忌讳（例如某类配色、标题风格、图表标注偏好），写入记忆库：
   ```sh
   <skill>/.venv/bin/python <skill>/scripts/memory_store.py add-rule \
     --kind prefer|avoid --category visual|structure|typography|animation|delivery \
     --rule "具体可执行的审美规则"
   ```
2. **记录模板适配反馈**：记录本次题目使用该模板的满意度，持续优化后续推荐：
   ```sh
   <skill>/.venv/bin/python <skill>/scripts/memory_store.py record-feedback \
     --topic "癫痫临床队列文献分享" --template "【潘通蓝】青年申请长江ppt模板.pptx" \
     --purpose literature_sharing --rating 5 --notes "潘通蓝母版配逐图精讲和三线表很清爽"
   ```
3. **沉淀高分自创版式**：若本次通过 `add_elements` 合成了用户称赞的新页面布局，将其保存为可复用配方：
   ```sh
   <skill>/.venv/bin/python <skill>/scripts/memory_store.py save-layout \
     --name "wide-figure-3col-takeaway" --archetype "wide_figure_bottom_3col" \
     --description "上方超宽多面板原图 + 下方细线分隔三栏核心发现" \
     --elements-json recipe.json --tags literature figure
   ```
4. **多机同步**：如需让其他电脑同步最新记忆，导出到模板目录：
   ```sh
   <skill>/.venv/bin/python <skill>/scripts/memory_store.py sync-export \
     --out "<模板目录>/.ppt-consultant-memory.json"
   ```
