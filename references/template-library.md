# 用户收藏模板

用当前机器保存的原始 PPTX 作为制作基底。用 `scripts/library_manager.py set-dir <本机模板目录>` 注册模板库，也可用 `PPT_TEMPLATE_DIR` 指定路径。首次配置或模板变动后运行 `scripts/library_manager.py learn` 建立本机索引。

用 `scripts/library_manager.py recommend --topic "<题目>" --purpose literature_sharing` 查看候选模板和可用原页型。用户指定模板名时，用 `scripts/library_manager.py resolve <文件名>` 定位原文件。从本机原模板生成实际预览，标注源文件和原页码。模板中的示例内容仅用于查看版式。

## 使用步骤

1. 展示本机索引推荐的 3–4 套相关模板的原页预览，允许换批、指定某页或选同族配色变体。先不锁死固定四种风格。
2. 定下主题、材料、受众、时长之后，inspect所选PPT，按信息关系为每页匹配原模板页；把原页码写入大纲。
3. 每页建立对象替换表：保留的装饰/导航、替换的标题/正文/图片、需要清空的样例数据与机构、待补材料。不能把原作者、单位、数值、结论、图注或讲稿当作用户材料。
4. 用 `scripts/template_deck.py compose` 在新路径制作副本。保留母版与主题，不从截图描摹整页，不重画成通用卡片。复制合适页型并调整空间，禁止内容溢出后自动缩成小字。
5. 图片是独立picture对象，替换后保留位置/裁切设置，再检查新构图；原native chart/table仍是原生对象。原模板中的论文图可能只是图片，不能宣称其内部数据可编辑。用户要改数据时，取得数据后另做原生chart并沿用模板视觉语言。
6. 做实际内容样页、真实渲染、用户确认，再制作整套。源模板不覆盖。样页和正式稿遵守主Skill确认规则。

## 渲染与本机工具（跨平台自动探测）

运行 `scripts/library_manager.py status` 自动检测当前机器可用的渲染器：
1. 若存在 `~/.local/share/ppt-consultant-tools/render_pptx.py`，按以下方式渲染：
   ```sh
   <skill>/.venv/bin/python ~/.local/share/ppt-consultant-tools/render_pptx.py preview.pptx --out-dir render --png
   ```
2. 若系统已安装 `soffice` / LibreOffice（macOS `/Applications/LibreOffice.app/Contents/MacOS/soffice` 或 Windows `LibreOffice\program\soffice.exe`），可直接用 `soffice --headless --convert-to pdf` 导出 PDF 后用 `pymupdf` 渲染逐页 PNG。
3. 若新电脑尚未安装 LibreOffice，不要报错卡死——明确记录为待视觉渲染，并请用户在本地 WPS / PowerPoint 直接打开审阅。

LibreOffice 显示是该引擎的实际渲染，不等于 Microsoft PowerPoint/WPS 实测。复制本 Skill 到其他机器时，用 `library_manager.py status` 核对字体和渲染环境。

内嵌 `docProps/thumbnail` 仅是保存时首屏，小图甚至可能过期；全库索引可用它快速定位，正式精选预览使用真实渲染的原页面。索引中没有缩略图不代表模板不可用。

## 用户文件的处理

从本机模板库读取原文件，在项目目录制作副本。
