# SUBMISSION — 学术 PPT 模板与格式适配（Skill 作品）

作品名称：`academic-slide-template-adapter`（工具包 `pgdeck` v1.0.0）
作品入口：`SKILL.md`（安装到 `/skills/weekly-skill` 后由 Agent 加载）

## 好任务

真实科研汇报里，“把论文做成 PPT”最难的不是写几页文字，而是让**模板真正被套用**、**页内内容对得上原文**、**整册版式与导出结果可被复核**。常见失败包括：母版/版式没有真正继承、文本框溢出后靠把字号压到不可读、图表被拉伸变形、图号与正文引用错位、只修好前几页、导出 PDF 后字体替换或图片丢失。

本题提供 3 个固定科研案例（论文/材料 + 模板 + 固定受众/时长/页数/输出契约），对比基础 Agent 与加载 Skill 的 Agent 的实际结果。本作品把这道题转化为一条可执行、可审计的流程：输入材料与模板 → 论文主线与页级证据计划 → 按模板版式生成可编辑 pptx + 讲稿/备注 → 独立审计 → 导出 PDF/PNG 并核对 → 输出 `result.json`、页级证据映射与变更记录。它值得做，是因为评价点（真实模板继承、内容与源材料一致、可复跑复核）恰好是现有“看起来像 PPT”的方案最容易失守的地方。

## 好作品

**怎么用（Agent 视角）**：加载 `SKILL.md` 后，Agent 先在 `/app/work` 运行 `doctor`，读取 `/input/task.md`、`/input/case.json`、`resources.yaml`；用一条命令抽取 PDF/文本/图注/页面渲染（`extract-source`），用 `inspect-template` 读取母版/版式/占位符/主题；然后写一个小的 `deck_plan.json`（每页：主张、版式提示、要点/图表/表格/指标、讲稿、证据锚点、不确定性），其余由脚本完成：

1. **模板继承与建页**（`build`）：只从模板的 layout 加页；标题/正文/副标题/图片写入克隆的占位符并保持 `p:ph` 链接（无显式 xfrm，几何从版式继承）；图片进入占位符时转为保留 `p:ph` 的 `p:pic`，按容器比例裁剪而非拉伸；缺失占位符时使用版式几何或安全版心并记录 `placeholder_fallback`；未使用的空占位符清除，避免编辑时出现“单击此处”。
2. **版式与字体规则**：以模板默认字号为基准，按 0.92 阶梯下降并设可读下限（标题 20pt、正文 14pt、图注 9pt、参考文献 11pt）；到下限仍溢出则如实报告，不靠不可读小字硬塞；图片支持 contain 与 cover（焦点裁剪），审计有效 PPI 与宽高比误差；表格/图表为原生可编辑对象；指标卡使用主题色；页脚与页码放在版式潜伏占位符位置；正文显式颜色检查对比度，不覆盖主题字体。
3. **证据可追溯**：每页内容要求 page/section/figure/table 锚点；`audit` 解析页码与图/表编号并按抽取的图注索引核验，支持逐字 `quote` 校验；幻灯片上的数字与原文数字集合比对，未匹配项列出，派生数字可用 `derived_numbers` 显式声明算法。
4. **独立审计**（`audit`，重新打开 pptx，不信任生成器）：模板尺寸/主题/版式来源、占位符链接与几何偏移、文本溢出、字号下限、图片变形/PPI/裁剪、越界、表格溢出、空占位符提示、讲稿缺失、页数是否符合固定目标、页脚与页码、标题字号一致性、证据与数字核验。
5. **导出渲染校验**（`render`）：自动探测运行时的 `office-renderer`/LibreOffice 等或接受 `--renderer-cmd`；导出 PDF 与逐页 PNG；核对页数、逐页文本覆盖率、每页图片数、PDF 字体是否嵌入/是否疑似替换/是否支持中文、预览是否空白。
6. **起始稿适配**：已使用目标模板的起始稿走 `inplace`（恢复占位符几何、修复过小/溢出文字、越界形状、拉伸图片、缺失字体回退、补讲稿/页码，全部记录）；旧模板起始稿走 `extract-deck` 抽取为计划骨架后在目标模板上重建。
7. **交付与自检**（`finalize` + `verify-output`）：输出到 `/app/output`：`deck.pptx`、`deck.pdf`、`previews/`、`result.json`（保留 `output_contract` 全部字段并含 `case_id`、状态、来源哈希、不确定性、限制、变更记录）、`page_evidence_map.json/.md`、`speaker_notes.md` 及模板/审计/渲染/构建/变更/运行日志。状态按审计与渲染结果自动计算（`success/partial/failed`），渲染器不可用等情况如实标为 `partial` 并写明限制。

**输入输出与适用条件**：输入为 `/input/case.json`、`task.md`、论文/材料（PDF/MD/DOCX/图片）与 `.pptx/.potx` 模板（可选起始稿）；输出为上述目录。适用于中英文单篇论文/研究材料的学术汇报（组会、会议、答辩稿等），要求模板为母版/版式驱动的 OOXML 演示文稿。脚本为纯文本 Python（`python-pptx`、`lxml`、`Pillow`；图表需 `XlsxWriter`），不依赖作者私有文件；Markdown 参考文档覆盖命令行、计划 schema、排版规则、证据与输出契约、QA 清单、故障恢复与最小示例。

**资源与限制**：作品不含任何预制答案、真实论文数据或模板文件，不含凭据；复杂矢量图示在重建模式下不原生复刻（保留文字/图片/表格/图表，必要时记录高分辨率图回退）；PDF 内嵌图抽取依赖 `pdfimages`，否则使用页面渲染裁剪；文本适配估计采用字体度量/启发式，最终以渲染件与人工查看 2–4 张预览为准。

## 好效果

**机制上的增益（相较于基础 Agent 直接生成）**：
- 模板套用从“看起来像”变为可检查：每页来自模板版式、占位符保持继承关系（`audit` 给出占位符继承率与几何偏移）；图片占位符链接后按 `srcRect` 裁剪，宽高比误差可量化。
- 版式问题可定位、可复跑：溢出/过小字号/越界/表格超界/变形/低分辨率/证据或数字不匹配均有固定错误码与报告，修复后再跑一遍即可对比。
- 交付物满足可复核要求：`result.json` + 页级证据映射 + 讲稿 + 审计/渲染/变更/运行日志，全部有哈希与时间记录。

**本地合成自测（非正式案例、非平台分数；合成数据仅用于验证流程）**：
- 合成 16:9 模板（定制 12 色主题与字体、11 个版式）+ 合成材料/图 + 带 `output_contract` 的 `case.json`：生成 8 页，15 处占位符链接填充、2 处有理由记录的版式回退、0 溢出；占位符链接页占 100%；审计 `pass`（0 fail / 0 warn）；8/8 证据锚点通过、20/20 数字与原文匹配；`result.json` 状态 `success`，`verify-output` 通过。
- 故障注入：拉伸图片、8pt 正文、越界文本框、删讲稿、伪造锚点 `p.9 Fig. 7`、原文不存在的 `42.7%`，审计全部检出（对应 `image_distorted`/`image_low_ppi`、`body_too_small`、`shape_out_of_bounds`/`text_overflow`、`notes_missing`、`evidence_unverified`、`numeric_claims_unverified`）。
- `inplace` 对上述缺陷起始稿修复后审计 0 fail（仅余人为添加的未溯源数字告警）；`extract-deck` 抽取骨架、`.potx` 模板、原生图表、双栏版式、图文并排、2 页 PDF 的文本/图注/页面渲染抽取均通过测试。
- 本地 Windows 测试环境没有 PPTX→PDF 渲染器，因此用合成 PDF/PNG 替身验证了渲染校验链路（页数 8、逐页文本覆盖 100%、图片计数、字体检查、8 张预览）；评测运行时将自动探测 `office-renderer` 或通过 `--renderer-cmd` 指定。
- 一键 `pipeline` 在合成输入上 2.64 秒完成 抽取→建页→审计→渲染校验→汇总→自检。

以上均为合成材料上的自测数据，不是正式三案例的基准分数；正式对比由平台用固定案例与基础 Agent/加载 Skill 的 Agent 生成。作品不声明任何未产生的分数。

## 提交包文件

根目录 `SKILL.md`（YAML frontmatter：`name`、`description`）、`SUBMISSION.md`、`README.md`、`requirements.txt`、`GITHUB_URL.txt`、`references/`（7 篇）、`templates/`（计划 schema 与示例骨架）、`scripts/`（`deckctl.py` 与 `pgdeck/` 模块），共 24 个 UTF-8 文本文件，无二进制文档，无账号凭据或 API Key。

GitHub 公开仓库（评审无需登录即可访问）：<https://github.com/yangpei401-commits/academic-slide-template-adapter>；作品入口为根目录 `SKILL.md`，`GITHUB_URL.txt` 第一行为仓库链接、第二行为 `SKILL.md`。
