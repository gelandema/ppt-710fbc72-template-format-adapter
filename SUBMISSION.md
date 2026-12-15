# 学术 PPT 模板与格式适配：真实继承、迁移页账与受控几何修复

## 好任务

本作品解决“论文/旧稿 + 指定模板 → 可编辑、可渲染、可复核的新稿”这一实际问题。目标不是替换封面颜色，而是让每页真实继承目标母版与版式，保持主题字体和颜色，修复整册标题、正文和图表位置，并证明内容没有因适配而脱离原文或旧稿来源。

它针对模板套用中的可检查失败：旧母版被误当目标模板、只修前几页、字体回退被写成满足要求、标题位置逐页漂移、文本溢出靠缩字掩盖、图表被拉伸、迁移时漏页，以及 PPTX 与 PDF/PNG 不一致。固定正式案例由平台运行时提供，提交包不包含预制答案或二进制演示稿。

## 好作品

### 输入、流程与输出

1. `inspect_materials.py` 盘点真实 case/task、论文、旧稿和目标模板，提取 PDF 文本/坐标以及 slide/master/layout/placeholder。
2. `archive_sources.py` 原字节归档论文、旧稿和模板；`evidence_search.py` 有界定位图、表、章节与数值。
3. Agent 根据论文主线和官方页数编写 Plan。普通生成、同稿格式修改和“旧稿 → 不同目标模板”使用明确区分的基底与迁移规则。
4. `prepare_spec.py` 只补真实路径、case/version ID、文件和页面前置 hashes；`revise_deck.py` 执行可编辑 OOXML 修改并保存不可变版本。
5. `verify_revision.py` fresh 导出 PDF/PNG，联合 `format_audit.py` 独立检查内容、模板、字体、颜色、图片比例、标题几何、迁移页账和非目标边界。
6. Agent 打开实际 PNG 检查后，`harbor_case.py` 绑定全部动态 output contract 并保留诚实状态和不确定性。

完整命令见 `SKILL.md`、`README.md`、`RUNTIME_SCHEMA.md` 和 `RUNTIME_NOTES.md`。

### 关键方法

- **真实模板基底**：标准库 ZIP/XML 直接编辑 OOXML；master/layout/theme 字节签名、layout 归属、页尺寸和页数均回查。没有 `python-pptx`、PyMuPDF、lxml、Pillow 或 NumPy 的运行依赖。
- **双文件迁移页账**：旧稿与新模板同时存在时，必须以目标模板为基底；旧稿每页只能映射到一个目标页或显式省略，记录真实 source/target hash 和源页文本身份。后续版本继承同一 lineage，不允许换源、换模板或漏页。
- **受控几何修复**：`set_shape_geometry` 只修改明确目标的矩形，要求原始 shape hash、页内边界和非遮挡；页脚/页码等固定占位符不可改。不同目标可批量修复，非几何文字、字体、样式、图片及其他形状继续逐字节/语义审计。
- **字体与主题**：未指定字体时继承实际 run/theme；明确指定时同时要求目标 run、系统精确字体和实际 PDF 字体匹配，回退不算满足。主题色按真实 sRGB/sysClr 计算 WCAG 对比度，仅对声明的配色对下结论。
- **图表与证据**：真实 300-DPI PDF clip、完整图注与图号验证；原生/srcRect 与显示纵横比误差默认不超过 0.002。几何操作试图拉伸证据图会在提交前拒绝。
- **版本与渲染**：不可变 PPTX/spec/revision/diff/gold、hash chain、逐页 diff 和 restore-as-new-revision；fresh LibreOffice PDF 与 Poppler PNG，缺工具或失败明确 non-pass。

适用于有可提取文本的研究 PDF、真实 OOXML 模板/起始稿以及 Poppler/LibreOffice/font discovery 可用的环境。扫描 OCR、旋转页 clip、group 内部编辑、原生 chart/SmartArt/table 数据改写、旧二进制 PPT 和完整段落/list-style 继承求解不在已验证范围。格式与技术检查不代替科学和视觉审查。

## 好效果

最终全新目录运行 `tests/run_full_suite.py` 达到 **66/66 通过（28 positive、38 negative）**，六个真实 runner 进程均返回 0。13 个正式 resource 全部通过 AST 标准库/local-only 检查，正式 CLI 在主动屏蔽第三方包的环境中完成真实生成、编辑、渲染和拒绝路径。

实测包括：

- 旧 3 页稿迁移到不同空目标模板，完整 page map 和原字节归档，目标 13 个 master/layout/theme part 与模板一致而非旧稿；后续 revision 继承迁移记录。
- 显式 Arial 的目标 run、系统字体文件和 PDF 原始 `ArialMT/Arial-BoldMT` 均匹配；不存在字体被系统与渲染检查同时拒绝，未将 DejaVu fallback 当成功。
- 证据图原始 2084×1209，正常比例误差约 $10^{-8}$；拉伸 20% 被明确拦截。标题批量恢复真实 layout bbox；越界、遮挡、错误前置、文本/几何过期 hash 均不提交。
- 两个真实主题的 dk1/lt1 对比度均为 21.0；模板注释级 byte 变化也能被签名检查识别。
- PPTX 由独立 `python-pptx` 只读交叉打开而不回写；实际 PDF/PNG 已生成并打开代表性页面检查。

这些是合成真实文件上的软件行为证据，不是官方三案例科学质量、相对基础 Agent 增益或得分。未执行官方白板对照，未预填 benchmark 分数。原始测量、负例和剩余边界见 `TEST_RESULTS.md`。
