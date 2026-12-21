# SUBMISSION — 学术 PPT 模板与格式适配（Skill 作品）

作品名称：`academic-slide-template-adapter`（工具包 `pgdeck` v1.3.0）
作品入口：`SKILL.md`（安装到 `/skills/weekly-skill` 后由 Agent 加载）

## 好任务

真实科研汇报里，“把论文做成 PPT”最难的不是写几页文字，而是让**模板真正被套用**、**页内内容对得上原文**、**整册版式与导出结果可被复核**。常见失败包括：母版/版式没有真正继承、表格/图表脱离版式、文本框溢出后靠把字号压到不可读、卡片与标题重叠、图注与图脱节、图表被拉伸变形、图号与正文引用错位、只修好前几页、导出 PDF 后字体替换或图片丢失。

本题提供 3 个固定科研案例（论文/材料 + 模板 + 固定受众/时长/页数/输出契约），对比基础 Agent 与加载 Skill 的 Agent 的实际结果。本作品把这道题转化为一条可执行、可审计的流程：输入材料与模板 → 论文主线与页级证据计划 → 计划预检 → 按模板版式生成可编辑 pptx + 讲稿/备注 → 独立审计 → 导出 PDF/PNG 并核对 → 输出 `result.json`、页级证据映射与变更记录。它值得做，是因为评价点（真实模板继承、内容与源材料一致、可复跑复核）恰好是现有“看起来像 PPT”的方案最容易失守的地方。

## 好作品

**怎么用（Agent 视角）**：加载 `SKILL.md` 后，Agent 先在 `/app/work` 运行 `doctor`，读取 `/input/task.md`、`/input/case.json`、`resources.yaml`；用一条命令抽取 PDF/文本/图注/页面渲染/图注引导裁剪（`extract-source`），用 `inspect-template --brief` 获取紧凑的版式与主题表；然后写一个小的 `deck_plan.json`（每页：主张、版式提示、要点/图表/表格/指标、讲稿、证据锚点、不确定性、可选 alt 文本），`validate-plan` 预检后其余由脚本完成：

1. **模板继承与建页**（`build`）：只从模板的 layout 加页；标题/正文/副标题/图片写入克隆的占位符并保持 `p:ph` 链接（无显式 xfrm，几何从版式继承）；图片进入占位符时转为保留 `p:ph` 的 `p:pic`，按容器比例裁剪而非拉伸；**原生表格/图表替换内容占位符时，将 `<p:ph>` 注入 `p:graphicFrame/p:nvGraphicFramePr/p:nvPr` 并继承占位符名称**，保持版式链接（记录 `placeholder_linked_exhibit`）；内容区起点避开标题占位符实际下沿，避免指标卡与标题重叠；缺失占位符时使用版式几何或安全版心并记录 `placeholder_fallback`；未使用的空占位符清除，避免编辑时出现“单击此处”。
2. **版式、主题与无障碍**：以模板默认字号为基准，按 0.92 阶梯下降并设可读下限（标题 20pt、正文 14pt、图注 9pt、参考文献 11pt）；到下限仍溢出则如实报告；图片支持 contain 与 cover（焦点裁剪），审计有效 PPI 与宽高比误差；表格/图表为原生可编辑对象；表头文字、指标数值和标签使用主题 `schemeClr`（`lt1`/`dk1` 按对比度选择，`accent1`/`dk2`、`tx1`），不再写死 RGB；图片/表格/图表写入 `descr` alt 文本；页脚与页码放在版式潜伏占位符位置；显式颜色检查对比度，不覆盖主题字体。
3. **证据可追溯（页级范围）**：每页内容要求 page/section/figure/table 锚点；`audit` 解析页码与图/表编号并按抽取的图注索引核验；**图注编号/引文存在于文档但不在所引页时降级为告警 `evidence_page_mismatch`**（标记 `partial`、`page_match=false`），引文按 NFKC 与标点/空白规范比较并优先在所引页核验；幻灯片上的数字先与所引页比对，再比对全文，区分 `numeric_page_mismatch`（只在别处出现）与 `numeric_claims_unverified`（全文未找到），派生数字用 `derived_numbers` 显式声明。
4. **独立审计**（`audit`，重新打开 pptx，不信任生成器）：模板尺寸/主题/版式来源、占位符链接与几何偏移（覆盖 `p:sp`/`p:pic`/`p:graphicFrame`）、文本溢出、字号下限、图片变形/PPI/裁剪、越界、表格溢出、空占位符提示、讲稿缺失、页数是否符合固定目标、页脚与页码、标题字号一致性、证据与数字核验；v1.1 新增**形状部分重叠检测**（`shape_overlap`，允许文字位于色块内的包含关系）、**标题换行提示**（`title_wraps`）、**图注错位/脱节检测**（`caption_detached`）以及基于 fontTools 的**主题字体字形覆盖检查**（`glyph_missing`，同时支持 Windows 字体族名解析与 `fc-list`/`fc-match`）。
5. **导出渲染校验**（`render`）：自动探测运行时的 `office-renderer`/LibreOffice 等，解析 `--help` 中的子命令与参数（`convert`、`--output/--out/-o`、`--input/-i`、`--format/-f`、`{in}/{out}/{outdir}` 模板），也接受 `--renderer-cmd` 或环境变量 `PGDECK_RENDERER_CMD`；导出 PDF 必须通过 `%PDF` 校验；核对页数、逐页文本覆盖率、每页图片数、PDF 字体是否嵌入/是否疑似替换/是否支持中文、预览是否空白；Poppler 缺工具时自动回退到 PyMuPDF/pypdf 读取页数、字体与图片，不因缺工具崩溃。
6. **起始稿适配**：已使用目标模板的起始稿走 `inplace`（恢复占位符几何、修复过小/溢出文字、越界形状、拉伸图片、缺失字体回退、补讲稿/页码，并新增**跨页同版式标题字号归一**与**原生表格行高/字号压缩**，字脚下限 10pt，全部记录）；旧模板起始稿走 `extract-deck` 抽取为计划骨架后在目标模板上重建；`extract-deck` 检测分组/SmartArt/OLE/自定义几何/连接线等复杂对象，`--render` 可把起始稿渲染为逐页 PNG 作为有记录的受控回退。
7. **交付与自检**（`finalize` + `verify-output`）：输出到 `/app/output`：`deck.pptx`、`deck.pdf`、`previews/`、`result.json`（**递归保留并填充嵌套 `output_contract` 字段**，含 `case_id`、状态、来源哈希、不确定性、限制、变更记录、`contract_fill` 未解析字段清单）、`page_evidence_map.json/.md`、`speaker_notes.md`、`output_manifest.json`（全部交付文件的 sha256）及模板/审计/渲染/构建/变更/运行日志。状态按审计与渲染结果自动计算（`success/partial/failed`），渲染器不可用等情况如实标为 `partial` 并写明限制。`verify-output` 递归检查嵌套契约键与文件路径，`--strict` 额外把未解析占位符、非 ok 渲染状态、缺 PDF/预览、manifest 不一致判为失败。内置 `selftest` 可在离线环境生成合成模板/源文/图/计划/契约并端到端验证全部环节。
8. **v1.2 增强**：新增 `init`（一次完成 doctor + 抽取 + 模板检查 + `template-lint` + 生成带 `_draft` 标记的草稿计划，并解析 `case.json`/`task.md` 中的页数/时长/受众/语言/模板约束）、`draft-plan`、`plan-autofix`（只补机械字段，不编造内容）、`template-lint`（缺少标题/内容/图片占位符、重复 idx、主题字体/颜色、比例与潜伏页脚几何）与 `route`/`pipeline --mode auto`（若起始稿已全部使用目标模板版式且尺寸一致则走 `inplace`，否则重建）。`build` 支持 `figures` 多图网格（2–6 图、逐图图注/alt）、SVG/EMF/WMF/PDF 转换或优雅跳过、CMYK/超大/TIFF/BMP 归一化；原生图表失败时回退 matplotlib PNG 或原生表格。`extract` 支持 CSV/TSV/XLSX 表格（openpyxl 或原始 XML）、`.potm` 模板、无 PyMuPDF 时用 `pdftotext -bbox-layout` + `pdftoppm` + Pillow 生成图注引导裁剪、扫描 PDF 用 tesseract OCR（按已安装语言自适应，记录 `ocr_pages` 与告警）。`audit` 新增 `chart_data_mismatch` 与内容质量告警（草稿计划/占位文字、缺少封面/结论、标题过长、要点过多/过长、讲稿过短、语言不匹配、节奏过密/过疏）；`render` 自动读取 `environment/resources.yaml` 中的命令模板与工具路径并在报告中记录来源/命令/辅助工具；错误统一输出 `error_code` + `hint`，意外异常写 `work/error_report.json`；`selftest --full` 28 项、`benchmark` 合成基线对比（明确非平台分数）、5 个 JSON Schema、中英/嵌套/绝对路径/类型化占位符契约示例与设计/相关工作/模板制作文档。
9. **v1.3 增强**：`render` 问题分级为 `info/warn/fail`，Type3/合成 mock 字体提示与 mock 图片缺失提示降为 `info`，真实非嵌入字体仍为 `warn`；新增预览图 `preview_ink_ratio`/`preview_bbox`/`preview_border_ink` 与空白/贴边告警，失败渲染器明确报 `failed`/`pdf_export_failed`。`extract-deck --render` 为每个复杂对象（分组/SmartArt/OLE/自定义几何）从页面渲染裁剪 `assets/complex_sNN_k.png` 并写入 `fallback_image`/`complex_fallbacks`。抽取增强：OCR 记录均值置信度与低置信度页、XLSX 合并单元格与 `inlineStr`、DOCX 原始 XML 标题/表格、CSV/TSV 编码回退。`textfit` 增加中文避头尾标点；约束解析支持中文数字（`八页`/`五分钟`）；多图网格优先使用图片占位符几何（`geometry_source: picture_placeholder`）。契约支持按占位符扩展名推断（`<presentation.pptx>`/`<audit.json>`/`<executive_summary>`/`<list>`）与更多中文别名；`result.json` 增加 `executive_summary`、`primary_limitations`、`status_rationale`；`pipeline` 输出分阶段 `timings_s`。`benchmark` 增加单故障消融检查（`image_distorted`/`chart_data_mismatch`/`plan_is_draft`/`notes_missing`）；`selftest --full` 33 项；统一标题字号阈值 8pt；修正 `ENTITY_RE` 正则括号。

**输入输出与适用条件**：输入为 `/input/case.json`、`task.md`、论文/材料（PDF/MD/DOCX/CSV/TSV/XLSX/图片）与 `.pptx/.potx/.potm` 模板（可选起始稿）；输出为上述目录。适用于中英文单篇论文/研究材料的学术汇报（组会、会议、答辩稿等），要求模板为母版/版式驱动的 OOXML 演示文稿。脚本为纯文本 Python（`python-pptx`、`lxml`、`Pillow`；图表需 `XlsxWriter`；PDF 回退与图注裁剪可选 `PyMuPDF`/`pypdf`/`fontTools`；OCR 可选 `tesseract`；矢量图转换可选 `cairosvg`/Inkscape/LibreOffice/ImageMagick），不依赖作者私有文件；Markdown 参考文档覆盖命令行、计划 schema、排版规则、证据与输出契约、QA 清单、故障恢复、错误码与最小示例。

**资源与限制**：作品不含任何预制答案、真实论文数据或模板文件，不含凭据；复杂矢量图示在重建模式下不原生复刻（保留文字/图片/表格/图表；`extract-deck --render` 可为每个复杂对象生成 `fallback_image` 裁剪并记录 `complex_fallbacks`）；SVG/EMF/WMF 需要外部转换器，缺失时跳过该图并告警；图注引导裁剪可用 PyMuPDF 或 Poppler `pdftotext -bbox-layout` + `pdftoppm` + Pillow，二者都缺失时退化为文本抽取；文本适配估计采用字体度量/启发式，最终以渲染件与人工查看 2–4 张预览为准；真实 `office-renderer` 的 PDF 特征尚未在本地验证（本地为合成 mock），评测运行时需按 `docs/renderer-compatibility.md` 校准；OCR 本地仅有 `eng`，`chi_sim` 需在含中文语言包的环境验证。

## 好效果

**机制上的增益（相较于基础 Agent 直接生成）**：
- 模板套用从“看起来像”变为可检查：每页来自模板版式、占位符保持继承关系（`audit` 给出占位符继承率与几何偏移、表格/图表的占位符链接计数）；图片占位符链接后按 `srcRect` 裁剪，宽高比误差可量化。
- 版式问题可定位、可复跑：溢出/过小字号/越界/重叠/图注脱节/表格超界/变形/低分辨率/证据或数字不匹配/字形缺失均有固定错误码与报告，修复后再跑一遍即可对比。
- 交付物满足可复核要求：`result.json`（含嵌套契约填充记录）+ 页级证据映射 + 讲稿 + 审计/渲染/变更/运行日志，全部有哈希与时间记录；离线 `selftest` 可复现工具链本身的健康状态。

**本地合成自测（非正式案例、非平台分数；合成数据仅用于验证流程）**：
- 内置 `selftest`：在约 3 秒内生成合成 16:9 模板、2 页带页码标记的源文、图/图表素材、6 页计划（封面/要点/图/表/图/双栏）与嵌套 dict/list 两种 `output_contract`，**20/20 项断言通过**：计划校验接受与拒绝、建页 6 页、2 处占位符链接的表格/图表（含 `p:graphicFrame` 中 `p:ph` 校验）、审计 0 fail / 0 warn、6/6 证据锚点、页级数字核验启用（2 页）、模拟渲染 6 页 PDF/PNG、嵌套契约 7 个占位符填充且 0 未解析、`verify-output` 通过、列表契约通过、故障注入检出、`inplace` 15 项修改（含标题字号归一 1 项、表格行高修复 1 项、字体回退、字号增减、图片比例）后审计 0 fail、重叠检测告警。`selftest --full` 在基础 20 项外另加 13 项（模板 lint、草稿计划、多图网格、矢量图优雅跳过、图表数据不匹配、中文/嵌套/绝对路径契约、非 ASCII 输出路径、Python 3.9 语法、中文避头尾、中文数字约束、扩展名契约推断、失败渲染器状态、预览视觉统计），**33/33 通过，约 5.5 秒**；合成 mock 渲染状态为 `ok`（Type3/mock 诊断为 `info`，不计入状态）。
- 另一组 8 页合成演示（16:9 模板 11 版式、12 色主题、中英文混排、指标卡/表格/图/双栏，无页码标记的全文来源）在 v1.2 下：16 处占位符链接填充 + 1 处表格/图表占位符链接、1 处有理由记录的版式回退、0 溢出；审计 `pass`（0 fail / 0 warn）；8/8 证据锚点、20/20 数字与原文匹配（全文范围）；`result.json` 状态 `success`，`verify-output` 通过，契约 11 个字段 0 未解析；全链路 `pipeline` 约 2.5 秒。
- v1.2/v1.3 额外本地验证：资源 YAML 自定义渲染命令成功导出 8 页 PDF/8 张预览（报告记录命令来源）；OCR 从扫描 PDF 抽取文本并记录 `ocr_pages`（v1.3 增加置信度/语言包字段）；CSV/XLSX 表格抽取；Poppler-only 图注裁剪生成 `crop_p02_figure1.png`/`crop_p02_table1.png`；`benchmark` 合成对比中 pgdeck 审计 0 fail、朴素 python-pptx 基线 9 fail（占位符继承 0%→100%，图片宽高比误差 50%→0%，返工页 6→4；合成对比不是平台分数），并做单故障消融检查。
- 故障注入（拉伸图片、过小正文、越界文本框、删讲稿、伪造锚点 `p.9 Fig. 7`、原文不存在的数字）被独立审计全部检出；`inplace` 修复后审计 0 fail（仅余人为保留的未溯源数字告警）。
- `extract-deck --render` 对起始稿抽取 8 页结构并生成 8 张页面渲染；`extract-source` 对 2 页 PDF 抽取文本、1 个图注、1 个表注与页面渲染；`.potx` 模板、原生图表、双栏版式、图文并排均在合成环境中测试。
- 本地 Windows 测试环境没有 PPTX→PDF 渲染器，采用合成 PDF/PNG 替身验证渲染校验链路（页数 6/8、逐页文本覆盖 100%、6/8 张预览、`%PDF` 校验、字体/图片回退字段）；评测运行时将自动探测 `office-renderer`、解析其 `--help` 或通过 `--renderer-cmd`/`PGDECK_RENDERER_CMD` 指定。

以上均为合成材料上的自测数据，不是正式三案例的基准分数；正式对比由平台用固定案例与基础 Agent/加载 Skill 的 Agent 生成。作品不声明任何未产生的分数。

## 提交包文件

根目录 `SKILL.md`（YAML frontmatter：`name`、`description`）、`SUBMISSION.md`、`README.md`、`CHANGELOG.md`、`CONTRIBUTING.md`、`LICENSE.txt`、`requirements.txt`、`GITHUB_URL.txt`、`references/`（8 篇，含 `error-codes.md`）、`docs/`（`design.md`、`related-work.md`、`template-authoring.md`、`renderer-compatibility.md`、`security-and-ci.md`）、`templates/`（计划 schema 与示例骨架、`contracts/` 与 5 个 `schemas/` JSON Schema）、`examples/`（合成源文与 case 示例）、`scripts/`（`deckctl.py` 与 `pgdeck/` 模块，含 `plan.py`、`draft.py`、`bench.py`、`selftest.py`）、`.github/`（issue 与 PR 模板），共 48 个 UTF-8 文本文件，无二进制文档，无账号凭据或 API Key。GitHub Actions 工作流定义放在 `CONTRIBUTING.md` 与 `docs/security-and-ci.md`，复制到 `.github/workflows/` 即可启用。

GitHub 公开仓库（评审无需登录即可访问）：<https://github.com/yangpei401-commits/academic-slide-template-adapter>；作品入口为根目录 `SKILL.md`，`GITHUB_URL.txt` 第一行为仓库链接、第二行为 `SKILL.md`。
