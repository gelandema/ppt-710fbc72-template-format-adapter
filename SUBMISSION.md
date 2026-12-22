# 学术 PPT 模板与格式适配：内容迁移、真实模板继承与可复核渲染

## 好任务

本作品解决“论文/旧稿 + 指定模板 → 可编辑、可渲染、可复核的新稿”这一实际问题。目标不是替换封面颜色，而是让每页真正继承目标母版与版式，保持主题和占位符约束，修复整册标题/正文/图表位置，并证明内容没有因适配而脱离原文或旧稿来源。

它针对模板套用中的可检查失败：旧母版被误当目标模板、只修前几页、字体回退被写成满足要求、标题位置逐页漂移、文本溢出靠缩字遮盖、图表被拉伸、迁移时漏页，以及 PPTX 与 PDF/PNG 不一致。正式案例由平台运行时提供，提交包不包含预制答案或二进制演示稿。

## 好作品

### 输入、流程与输出

1. `prepare_case.py` 一条命令完成真实输入盘点与原文归档、提前写出诚实的 partial `result.json`、解析 `case.json`/`task.md` 的受众/语言/时长/页数等官方约束，并从真实输入生成 `pages.json` 草稿。
2. 当存在含文字的起始稿时，草稿按段落提取旧稿标题、正文和讲稿，记录 `from_source_slide`、合并页及 `content_mode:keep/edit`，并定位旧稿数字/论述对应的 PDF 原文页；否则从真实 PDF 抽取草稿。每页草稿带 `needs_source_review:true`，自动草稿只是供 Agent 策展的中间模型，不是最终页面的替代品。
3. Agent 必须阅读真实源文、页面和图注后策展 `/app/work/pages.json`：确立研究问题→方法→结果→限制→结论主线并覆盖主要页型，逐页核对标题、主张、要点、讲稿与引文后清除 `needs_source_review`，全稿策展完成才设 `draft:false`。未策展的草稿在代码层面无法进入 `complete`。
4. `build_pages.py --replace` 采用**源页直接导入**：对映射旧页复制完整可编辑 slide tree 及图片、图表、表格、diagram、嵌入工作簿等依赖 part，保持关系 ID 与 payload 字节，仅将 slide-layout 关系重绑到真实目标版式；源占位符按角色/idx 重映射并继承目标几何，无对应占位符的对象保留为带源几何的普通可编辑 shape。keep 页逐字核对旧页科学文本，edit 页导入后再改最终标题/正文；只有明确标记的合并页走文本重建，且不宣称保留全部原生对象。事务保留旧输出血缘、显式清理模板示例页，生成不可变版本、逐页 diff、证据与 gold，运行独立校验、fresh LibreOffice PDF/Poppler PNG 渲染并绑定动态 `output_contract`。
5. 构建与独立验证通过后，Agent 必须**打开每一页渲染 PNG** 检查溢出、字形、图表比例、图数一致性与页脚，再用 `harbor_case.py review`（逐页 `--reviewed-file` + 检查说明）记录哈希绑定的复核，`finalize` 重算哈希并复核两道门（策展门 + 逐页视觉复核门）后才允许 `passed/complete`；只审部分页会降级为 `issues_found`。若官方 `output_contract` 的某个字段没有可自动证明的值，可用 `work/contract_values.json` 或 `--contract-values` 写入经核实的显式值；无法给出的字段保持 `null`、`partial` 和明确缺失原因，不猜测、不伪造。
6. 全部核心产物都是真实可打开文件：可编辑 `presentation.pptx`、更新后的 `rendered/presentation.pdf` 与逐页 PNG、`verification.json`、`format-report.json`、`page-gold.json`、版本/历史、`visual-review.json` 与 `result.json`。

完整命令与失败边界见 `SKILL.md`、`README.md`、`RUNTIME_SCHEMA.md` 和 `RUNTIME_NOTES.md`。

### 关键方法

- **真实模板基底**：标准库 ZIP/XML 直接编辑 OOXML；master/layout/theme 字节签名、layout 归属、页尺寸和页数均回查。运行时无须 `python-pptx`、PyMuPDF、lxml、Pillow 或 NumPy。目标模板示例页通过显式 `delete_slide` 修订清空，历史标记中间清理状态，最终页数必须等于官方值。
- **源页保留与迁移页账**：旧稿页码通过 `from_source_slide` 映射或合并/排除记录进入 adaptation ledger；直接导入页记录 source/target slide part、占位符映射、每个复制依赖 part 的源/目标 SHA-256 和 payload 一致性。keep 不是标签：最终标题或要点与源页文本不符即拒绝构建。后续修订继承同一 lineage，不允许换源、换模板或漏页。
- **原生对象保留**：图片、表格、组合形状、原生图表及其 chart/workbook 关系随源页一并复制，不把科学页面降格为标题+要点，也不用整页截图冒充可编辑稿。直接导入的图表同样进入 `chart-assets.json`；合并页的重建边界单独披露。
- **证据与事实边界**：页面引文必须连续出现在真实 PDF 页；展示或讲稿中的数字/单位必须出现在引用页；证据图保留原图比例并用真实 300-DPI 裁片核验。`scientific=false` 明确表示该页未被原文证据充分覆盖。
- **受控几何修复**：低层高级路径仍提供 `set_shape_geometry`，只改明确目标矩形，要求原件 hash、页内边界和防遮挡，禁止改页脚/页码等固定占位符，非目标形状逐字节审计。
- **字体与主题**：未指定字体时继承实际 run/theme；明确指定时同时检查目标 run、系统字体和实际 PDF 字体匹配，回退不算满足。主题色按真实 sRGB/sysClr 计算声明配对的 WCAG 对比度。
- **版本与渲染**：不可变 PPTX/spec/revision/diff/gold、hash chain、逐页 diff；fresh LibreOffice PDF 与 Poppler PNG；工具缺失或渲染失败明确 non-pass，绝不以“已检查”口径掩盖。

适用于有可提取文本的研究 PDF、真实 OOXML 模板/起始稿，以及 Poppler/LibreOffice/字体发现可用的环境。扫描 OCR、旋转页裁片、group 内部编辑、SmartArt/表格数据改写、旧二进制 PPT、完整段落/list-style 继承求解与逐字形 PDF-to-shape 字体归因不在已验证范围。格式与技术检查不替代科学和视觉审查。

## 好效果

v4（本轮）更换核心迁移架构，不再把独立旧稿重建为文本页。实际验证结果：

- 中文 4 页旧稿 + 独立真实模板：构建报告模式为 `direct_import_starting_slides_into_target_template`，第 2–4 页 keep 校验通过，第 1 页导入后编辑；源图只保留一份且字节一致，4 页 fresh PDF/PNG 与独立验证通过，Agent 实际打开全部 4 页后 `complete`。
- 原生图表旧稿：chart XML 与嵌入工作簿的源/目标 SHA-256 完全一致，真实渲染可见；整页导入的图表被写入 `chart-assets.json`，最终门控后 `complete`。
- 负例：把 keep 页要点改成源页不存在的话，构建以 `content_mode=keep but final title/bullet differs...` 拒绝，不允许伪保留。
- 既有五组策展/逐页复核门控及模板示例页清理回归全部通过；PDF 文本核验增加按 shape 实际 bbox 裁取，避免图表标题穿插在换行正文之间造成误报。
- 当前源码完整套件在 `work/v8-full-suite7` 通过 **66/66（28 正向、38 负向）**，六个子进程全部返回 0；覆盖 18 个生产资源。该运行还修复了 `format_report_path`/`format_audit_path` 动态合同别名映射，测试明确区分合同字段解析与逐页复核完成门。

这些是当前本地合成/高保真接口案例的软件行为证据，不是正式三案例成绩，也不证明科学叙事或相对基础 Agent 的官方增益。详见 `TEST_RESULTS.md` v4 节。

v3 曾把"完成"从自报状态改为代码强制质量门，并修复中文语言/时长、段落合并、标题/主张重复、数字截断、零高度占位符及同版式几何冲突；五组门控、图表与模板清理回归及中文逐页人工复核通过。

此前 v2 的本地验证记录：

原始低层基线曾在 2026-12-15 通过同一套件的早期版本；当前 v4 的 66/66 是上文 `work/v8-full-suite7` 的重新实测，不沿用旧结果。v2 改动后的历史验证记录包括：

- 全部核心模块 `py_compile` 通过；`harbor_case.py selftest` 通过（早写 partial、动态字段、缺验证保持 partial、case_id 不符拒绝）。
- 起始稿内容端到端迁移：3/3 旧页映射到零页目标模板，标题/正文/讲稿迁移并通过独立验证与 fresh 渲染，`status=passed`、合同字段全部解析。
- 图片迁移：旧稿真实图片字节哈希保持一致，显示比例检查通过。
- 原生图表迁移：图表 `chart1.xml` 与嵌入工作簿复制到最终包，验证脚本确认目标图表及依赖 part 存在，fresh LibreOffice 渲染可见柱状图，`status=passed`。
- 固定页数合并：3 页旧稿适配为官方 2 页，第 2 页合并旧稿第 2/3 页并保留证据与合并排除说明，`status=passed`。
- 目标模板含 2 张示例页：通过 2 个显式中间删除修订清空后加入 3 页新稿，最终验证确认模板 part 未改、官方页数正确，`status=passed`。
- 动态 `output_contract` 覆盖测试中 `timing`、`geometry_consistency`、`batch_consistency`、`claim_evidence`、`citation_audit`、`preservation`、`comparison`、`run_log`、`previews` 等字段成功绑定；`missing_information`/`uncertainty` 不再自引用为未解析字段。复杂任意字段仍可能需要显式 `contract_values.json`。

完整本地证据目录为 `work/v3-deck-test`、`work/v3-image-deck-test`、`work/v4-chart-test`、`work/v5-merge-test`、`work/v6-template-slides-test` 与 `work/v2-contract-test3`（不在提交文本包内）。这些是合成接口测试上的软件行为证据，不是正式三案例的科学质量、相对基础 Agent 增益或官方得分。未执行官方白板对照，未预填 benchmark 分数。
