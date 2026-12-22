# 真实操作记录 — ppt-710fbc72（v2 优化）

本记录只包含本轮实际执行的本地检查、公开仓库同步与 Playground CLI 步骤；未写入任何预填答案或官方分数。

1. 核对公开仓库与本地提交包，定位主要缺口：旧稿内容没有真正迁入目标版式、原生图表未复制、目标模板含示例页时构建被拒绝、动态 `output_contract` 若干字段无法自动绑定、`SKILL.md` 仍引导手工编写低层 plan。
2. 实现并调整：
   - 新增 `resources/case_contract.py`、`resources/prepare_case.py`、`resources/build_pages.py`、`resources/deck_assets.py`；
   - 扩展 `resources/ooxml_deck.py`、`resources/deck_assets.py`、`resources/revise_deck.py`、`resources/prepare_spec.py`、`resources/verify_revision.py`、`resources/format_audit.py`、`resources/harbor_case.py`；
   - `prepare_case.py` 一条命令完成盘点/归档/提前 partial `result.json`/角色与官方约束解析/旧稿内容迁移/图片与原生图表资产提取/构建/验证/渲染/合同绑定；
   - `build_pages.py --replace` 支持 `pages.json` 编辑后事务性重建；目标模板示例页通过带 `intermediate_template_clearing` 标记的显式 `delete_slide` 中间修订清空；
   - `harbor_case.py` 生成 `timing.json`、`claim-evidence.json`、`citation-audit.json`、`preservation.json`、`geometry-report.json`、`chart-assets.json`、`run-log.json`、`comparison.json`、`source-index.json` 等真实派生报告。
3. 本地合成端到端验证（全部为合成接口测试，不是正式三案例得分）：
   - `work/v3-deck-test`：3 页旧稿迁入零页目标模板，3/3 页映射，独立 verification passed，fresh PDF/PNG，`status=passed`；
   - `work/v3-image-deck-test`：旧稿图片字节哈希保持，目标页比例检查通过；
   - `work/v4-chart-test`：复制 `ppt/charts/chart1.xml` 与嵌入工作簿，验证 script 检查目标/依赖 part，fresh LibreOffice 渲染可见柱状图，`status=passed`；
   - `work/v5-merge-test`：3 页旧稿适配官方 2 页，第 2 页显式合并旧稿 2/3 页，`status=passed`；
   - `work/v6-template-slides-test`：目标模板 2 张示例页经 2 个显式中间删除修订清空后加入 3 页，模板 master/layout/theme 保持，最终验证 passed；
   - `work/v2-contract-test3`：动态字段扩展测试，当前测试字段全部解析（`contract_complete=true`）。
4. `python -m py_compile` 全部核心模块通过；`python resources/harbor_case.py selftest` 通过。旧 66/66 低层套件早于 v2 改动，未在 v2 后完整重跑；文档明确标注该事实，没有把旧结果冒充 v2 全量回归。
5. 清理 `__pycache__` 后提交包审计：37 个 UTF-8 文本文件，785,424 字节，单文件最大 70,794 字节；满足 ≤50 文件、≤500KB/文件、≤2MB 总量，无二进制 PPTX/PDF/PNG。
6. 公开仓库同步并推送提交 `572fb3c`：`Add one-command deck adaptation, content migration, native charts and template clearing`；`GITHUB_URL.txt` 指向 `https://github.com/gelandema/ppt-710fbc72-template-format-adapter`。
7. 导出真实会话记录 `work/conversation-record-v2.jsonl`（14 条事件）。实际验证：
   ```powershell
   playground trace validate --trace work/conversation-record-v2.jsonl
   # {"jsonl_events":14,"usable_events":14,"valid":true}

   playground submit --challenge-id ppt-710fbc72 \
     --outputs deliverable --skill deliverable \
     --trace work/conversation-record-v2.jsonl \
     --bundle-out work/ppt-710fbc72-v2-submit.zip --dry-run
   # status=dry_run, bundle_bytes=2429702,
   # bundle_sha256=6edcc3cfa49499cc98ee52a27ac8a31c79b151bab10abd26fd401c63a9680026
   ```
8. 正式提交与官方状态查询：
   ```powershell
   playground submit --challenge-id ppt-710fbc72 \
     --outputs deliverable --skill deliverable \
     --trace work/conversation-record-v2.jsonl \
     --bundle-out work/ppt-710fbc72-v2-submit.zip
   # status=submitted, attempt_id=176046, worker_job_id=146065,
   # bundle_bytes=2428226,
   # bundle_sha256=0b9a9aaff297eebea6b0f0cb7fe04292faeacf01366015d6e086545d3f636767,
   # skill_file_count=37, skill_bytes=784932,
   # quota policy contest-rounds-v7-20261220-s06-fd76b7: limit=5, used=2.

   playground status --attempt-id 176046
   # scoringState.state=evaluating, status=submitted, outcome=null,
   # scoreIsFinal=false, displayScore=null, provisionalScore=null,
   # resultsJson=null. API nonfinal numeric score=0 is not a final score.
   ```
   截至本记录更新时新尝试仍在 evaluating，未获得最终官方分数；未推算或预填分数。

## v3（2026-12-22 后续）

- 官方结果确认：attempt 176046 最终 **65.333 partial**（scoreIsFinal=true），低于旧尝试 67.333；API 仅给聚合分，无逐项明细。
- 官方 `interface-example` 资源获取尝试全部失败并如实记录：网页卡片不可点击、用户账号 `data list` 为空、`arm get ARMI:2611.000103v3` 包内只有题面。用户本机 `bohr auth login --device` 成功（npm `.ps1` 被策略拦截，改用 `bohr.cmd`），但受管会话仍只接受平台注入凭证。
- 改以 79 分公开参考实现的 `prepare → curate → build → every-page review` 蓝本重构完成定义：`complete` 现在代码强制要求独立验证通过、策展完成（`draft=false` 且零 `needs_source_review`）、逐页人工视觉复核（`manual_visual_inspection`+`all_pages_opened`+哈希匹配）及合同字段全解析；自动草稿+自动渲染永远 `partial`。
- 高保真中文夹具（4 页旧稿 + 11 版式真实模板 + 中文 PDF 带图）暴露并修复六类真实缺陷：中文语言/时长解析、段落合并丢要点、标题/主张重复与封面作者丢失、数字片段截断、零高度占位符硬拒绝、标题避让与同版式一致性冲突；另修复 `materialize_reports` 的 str/Path 崩溃（曾导致 finalize 留下陈旧结果）。
- 实际验证：`work/v7-gated-test3` 5 组门控断言全过；`work/v7-chart-regression2`、`work/v7-template-regression2` 在新门控下完成；`work/v8-cjk-paper` 由 Agent 实际打开全部 4 页 PNG 复核（封面作者、方法 3 要点、结果 2 要点+源图、结论 2 要点，中文字形与数字与 PDF 第 1 页一致）后 finalize 为 `passed/complete`。
- 提交包：37 个文本文件，807,537 字节，单文件最大 75,089 字节。公开仓库提交 `9f2bb03` 已推送。
- 官方 interface-example 不可得是高保真夹具的替代依据，不代表已覆盖正式三案例；未预填分数。

## v4（2026-12-22 后续）

- 官方终分确认：attempt 176677 为 **67.3333 partial**（网页显示 67%）；三次正式成绩 67.3333 → 65.3333 → 67.3333。API 无逐项失分明细。
- 对照公开 79 分参考实现与 78 分时间段候选实现后，确认本包主缺陷：旧版在"独立起始稿 + 目标模板"时从标题/要点重建所有页面，`content_mode:keep` 只是元数据，未保证旧页原生对象保留。
- 参考仓库未附许可证，因此未整包复制其实现；按公开架构说明独立实现 `source_import.py`：直接导入真实 slide tree 和依赖 part、保持关系 ID/payload 字节、重绑目标 layout、按角色/idx 重映射占位符、无对应占位符时保留普通可编辑 shape、不同页面尺寸 contain 缩放。
- keep 页现在逐字校验最终标题/要点与源页科学文本；edit 页先导入后局部修改；合并页明确披露文本重建边界。直接导入的 chart/workbook 也写入 `chart-assets.json`。
- 实际执行：中文 4 页直接导入案例由 Agent 打开全部最终 PNG 后 complete；原生 chart/workbook 字节一致且渲染可见；模板清理与五组门控回归通过；篡改 keep 要点的负例被构建拒绝。PDF 文本误报通过 shape bbox 裁取修复。
- 本地验证不冒充官方分；本轮重点是修正旧稿保真迁移主路径，而不是继续增加门控。
- 官方结果：直接导入版 attempt **176978** 最终 **72.6667 partial**（scoreIsFinal=true），较 176677 的 67.3333 提高 5.3334 分。该官方结果支持直接导入方向，但没有逐项明细，不把提升逐项归因。
- 提交后补跑完整套件：`work/v8-full-suite7` 当前源码 **66/66（28/38）全过，六进程全零退出**。测试适配了强制逐页复核门，生产资源计数更新为 18；修复实际发现的 `format_report_path`/`format_audit_path` 动态字段映射缺陷。随后同步这一全量回归修正包。
