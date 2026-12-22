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
