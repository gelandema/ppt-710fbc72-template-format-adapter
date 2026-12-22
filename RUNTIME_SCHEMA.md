# Runtime inspection → revision spec 接口

本文是接口说明。下文的 `<...>` 都是待替换占位符，不是实际材料、证据、测试成绩或可原样执行的答案。

## 1. 从实际 inspection 取值

`inspect_materials.py` 写出：

| 文件 | 用于构造 spec 的真实数据 |
|---|---|
| `materials.json` | case/task 路径和 SHA-256、原样 task 文本、动态 `output_contract`、实际发现文件和 hashes、Poppler 工具发现状态 |
| `source-pages.json` | PDF hash、每页 `pdftotext -layout` 文本、真实尺寸/旋转、line/word PDF-point bbox、caption/section 候选 |
| `deck-inventory.json` | deck hash、slide count/size、master/layout 全称与 partname、全局 layout index、placeholder type/idx、继承后的 `bbox_emu`、逐页 shape paragraphs/runs/fonts/notes |
| `inspection.json` | `ok` 或 `partial`，以及不可读输入警告 |

`deck-inventory.json → presentations[].starting_slides[]` 提供：

- `slide_index`：当前 1-based 页序；多个结构操作按**每个操作执行后**的新页序计算。
- `slide_id`：稳定 ID，用于 diff/history，不用它替代 spec 的当前 slide_index。
- `shapes[].shape_id` 与 `name`：定位目标的稳定组合。
- `shapes[].expected_shape_hash`：`replace_text/replace_bullets/bind_evidence` 的直接前置。
- `expected_slide_hash`：`set_notes/insert_figure/delete_slide/move_slide` 的整页可见 shapes 前置。
- 也可对文本编辑使用 `expected_text` + `expected_bbox_emu`，但两个都必须为原值。

布局引用按 `layouts[].global_index` 和/或精确 `name`。不要猜 `"Title and Content"` 一定存在；index/name 同时给出时，runtime 会检查二者指向同一真实 layout。placeholder 没有直接 xfrm 时，inventory 中的是非零继承几何，不要把缺失写成 `[0,0,0,0]`。

PDF 证据：

- `page` 为 1-based 实际 PDF 页。
- `verbatim_quote` 必须来自该页真实提取文本；runtime 对空白做规范化，但不允许改写、换算、舍入或编造数字/单位。
- `source_bbox` 为 `[x0,y0,x1,y1]`，Poppler PDF points、左上原点，不是 pixels，也不是 `[x,y,w,h]`。要覆盖 figure/table 身份与**完整** caption；identity 和 quote 都会在 bbox 内复核。
- 不要把 `blocks[].max_text_bbox_height_pt` 当成原字号；它是真实 glyph word box 高度。bbox-layout 不提供可伪称为原版字号的通用 span font-size 接口。

## 2. Agent 辅助命令：archive / search / plan → spec

### 2.1 原始输入归档

精确 CLI：

```bash
python resources/archive_sources.py --inventory INSPECTION_DIR --out OUTPUT/sources
```

`INSPECTION_DIR` 必须含真实 `materials.json/source-pages.json/deck-inventory.json`。工具归档其中实际发现的全部 PDF/deck（包括完整 source PDF、template 和 starting deck），不修改原输入。单名冲突时保留第一个原名，后续使用 `<stem>.<short-sha256><suffix>`；它不按文件名猜测角色。

成功才创建目标目录和 `OUTPUT/sources/manifest.json`。`sources[]` 每项有：

- `original_path/original_name/original_sha256`；
- `copied_relative_path/copied_sha256/bytes`；
- `match: true`、`kinds/inventory_origins`。

原路径不存在、inventory hash 与真实文件不符、复制前后 hash/bytes 不符均返回 `2`，删除未完成 staging，不创建“已归档”manifest。目标目录已存在也拒绝，避免把旧目录当成本次归档。

### 2.2 Plan 边界与 prepare 精确 CLI

```bash
python resources/prepare_spec.py \
  --plan PLAN.json --inventory INSPECTION_DIR \
  --output-dir OUT --out SPEC.json
```

**PLAN 是 Agent 工作输入，不是另一个正式 revision 状态，也不能直接传给 revise。只有这里输出的 SPEC.json 才是 `revise_deck.py --spec` 的输入。** 一个最小结构（以下仅为 schema 占位，不是可填答案）：

```json
{
  "source_pdf": {"role": "source_pdf"},
  "base_deck": {"role": "starting_deck"},
  "official": {"audience": "<official>", "language": "<official>", "time_minutes": 9, "target_slide_count": 3},
  "reason": "<Agent reason from actual task/materials>",
  "font_policy": {"font_family": null, "title_pt": 30, "body_pt": 20, "caption_pt": 18},
  "allowed_regions": [],
  "operations": [],
  "uncertainty": ["<actual unresolved item>"]
}
```

可作为语法起点的明显 synthetic 文件在 `examples/minimal-plan.example.json`，其中字符串/数值均非正式 case 答案，仍须按真实材料改写。plan 必须显式有 `source_pdf/base_deck/reason/operations` 和四个 `official` 字段；不得含 `id/parent/base_deck_sha256/source_pdf_sha256`，这些由真实 history/files 决定。`case_id` 只能省略或与实际 case 一致，输出始终从实际 case 复制。

路径选择规则：

- `source_pdf` 接受实际 inventory 中 PDF 的精确路径或 `{"role":"source_pdf"}`；`base_deck` 接受实际 deck 精确路径或 `{"role":"template"}` / `{"role":"starting_deck"}`。也接受等价字符串 `role:<name>`。
- 相对精确路径只在能解析到一个真实文件时接受，推荐绝对路径；必须是 inventory 文件，history 下唯一额外的合法 base 是经验证的 `OUT/presentation.pptx`。
- role 候选来自实际 case 同名字段对 inventory 的绑定；case 无该字段时，候选是该类型的全部真实 inventory 文件。候选必须恰好一个，候选集合与实际路径/hash 写入 sidecar。零个/多个均拒绝，绝不使用 `role_hint`、basename 或 “template/start” 名称盲选。
- 两个 hash 都重新读取真实文件计算，不信任 plan 预填值。official 不从 task 自动猜值；Agent 必须显式复制，prepare 只检查必需字段/类型及 history 不可变性。

history 规则：首次自动 `id=v001,parent=null`。已有 history 时先复核 snapshots、metadata、chain、current deck、current revision 和 case lineage，再自动下一 id/parent；`base_deck` 必须仍是该 OUT 的 current `presentation.pptx`，不能选 template/旧 snapshot。source PDF 路径/hash 与四个官方约束也必须延续。

operations/evidence/claims/notes/allowed_regions/font_policy/font_minima/uncertainty 等原样深拷贝；不会补科学内容，也不会补 `scientific:false` 或空 evidence 来逃逸。自动前置只来自**解析后的真实 current base**：

| 操作 | 自动补齐并核验的真实前置 |
|---|---|
| `replace_text/replace_bullets/bind_evidence` | `target.expected_shape_hash`、`target.expected_text`、`target.expected_bbox_emu`；slide_index + shape_id/name 必须恰好命中一个实际文本 shape |
| `set_notes/insert_figure/delete_slide` | 当前实际 `slide_index` 的 `expected_slide_hash` |
| `move_slide` | 当前实际 `from_index` 的 `expected_slide_hash` |
| `add_slide` | 无 shape/slide 原前置，但仍要求单独 revision |

Agent 已提供前置时只能与真实原值相等，不会被静默修正。`delete_slide/move_slide` 必须是该 revision 的唯一 operation；不会假装仿真结构操作后的 index/hash。**从空模板或现有稿新增多页时，可以提交仅由多个 `add_slide` 组成的批次**；这些操作没有可失效的原 shape/slide 前置，且 `revise_deck` 仍要求批次完成后的页数严格等于官方值，不允许逐页提交中间页数。`add_slide` 不得与 delete/move 或局部编辑混排。可见编辑使同页后续 slide hash 失效、同 shape 二次编辑使 shape hash 失效的组合也明确拒绝并要求拆 revision。非结构局部编辑建议同页顺序为：`set_notes`（不改 visible hash）→ `insert_figure` → 原 shape 的 replace（原 shape precondition 仍有效）。需要后续 insert/notes 或 add/delete/move 时另起 revision 并重新 prepare。

每次成功输出两个新文件：`SPEC.json` 和同目录 `SPEC.mapping.json`（实现为对 `--out` 使用 `with_suffix('.mapping.json')`，例如 `v002.spec.json → v002.spec.mapping.json`）。sidecar 记录 source/base resolution、候选、实际 hashes、case/history、逐操作真实 target/precondition、spec hash；不生成科学答案。任一文件已存在会拒绝覆盖。

### 2.3 有界证据检索

```bash
python resources/evidence_search.py \
  --source-pages INSPECTION/source-pages.json --query TEXT [--limit N] [--out RESULT.json]
```

- 默认 `--limit 10`，允许 1–50；省略 `--out` 输出完整的有界结果 JSON 到 stdout，给出 `--out` 时写文件并在 stdout 输出简短 JSON 摘要。已有输出文件不覆盖。
- `TEXT` 可为 `Figure 1`、`Table 2`、`section:Results`、普通关键词/短语、或 `80 ms` 等 number/unit locator；查询只用于定位，绝不是科学答案，零命中也不证明科学否定。
- 每个 result 含真实 PDF path/SHA-256、页码、排序、matched line 文本及 PDF-point bbox、匹配 word 文本/bbox、前后最多两条 context、该页 caption/section candidates。长行和候选列表有上限，不打印整篇 paper。
- 新 inspection 的 `pages[].lines[].words[]` 直接保存 Poppler line/word geometry。读取没有该字段的旧 inventory 时，工具会在原 PDF 存在且 SHA-256 与 inventory 相同的前提下用 Poppler 重新提取；无法验证则拒绝，不估算 word bbox。

## 3. Revision envelope

```json
{
  "id": "v001",
  "parent": null,
  "reason": "Agent-directed revision based on the actual materials",
  "case_id": "<case.json case_id/id>",
  "base_deck": "<resolved deck path or path relative to this spec>",
  "base_deck_sha256": "<64-hex hash from actual deck inventory>",
  "source_pdf": "<resolved PDF path or path relative to this spec>",
  "source_pdf_sha256": "<64-hex hash from actual PDF inventory>",
  "official": {
    "audience": "<official task/case value>",
    "language": "<official task/case value>",
    "time_minutes": 9,
    "target_slide_count": 3
  },
  "font_policy": {"font_family": null, "title_pt": 30, "body_pt": 20, "caption_pt": 18},
  "font_minima": {"title_min_pt": 26, "body_min_pt": 18},
  "allowed_regions": [],
  "operations": [],
  "uncertainty": ["<real unresolved items, if any>"]
}
```

约束：

- 第一次 revision 必须给出非空 `official`，只能从真实 task/case 取得，不能推断默认值。后续从 `revision.json` 继承，官方字段不可擅改。
- `target_slide_count` 对**最终候选**严格成立。runtime 不自动增删页来凑数。
- `id` 必须连续 `v001/v002/...`；`parent` 是前一个交付 revision 或 null。
- `base_deck_sha256` 与 `source_pdf_sha256` 是强制前置。已有 history 时，base 必须是该输出目录的当前 `presentation.pptx` 和最新 snapshot 的精确字节。
- `font_family: null` 推荐：继承实际 run/layout/master/theme。即使旧 spec 传了 Arial，stdlib OOXML 路径也不会把它全稿硬套到目标。字号可局部固定，auto-shrink 禁用；长文本会拒绝而不是缩小或截断。
- `reason` 必填；revision 成功提交只产出 `status=partial`，须独立 render/verify 后才能更新状态。

## 4. Operations

`operations` 是有序数组；没有隐式全局 purge、重排、换母版或美化。

### 4.1 add_slide

```json
{
  "op": "add_slide",
  "at_index": 1,
  "layout": {"index": 1, "name": "<inventory layouts[1].name>"},
  "title": "<slide title>",
  "claim": "<central claim constrained by the evidence>",
  "bullets": ["<1–8 nonempty visible items>"],
  "body_rect_in": [0.65, 1.65, 8.7, 1.2],
  "scientific": true,
  "evidence": ["<evidence objects; real array, not this string>"],
  "notes_scientific": true,
  "notes_evidence": ["<optional separate evidence array>"],
  "notes": {
    "transition": "<spoken transition>",
    "emphasis": "<presenter emphasis, not copied slide text>",
    "supplemental_evidence": "<speaker-only source pointer>"
  }
}
```

- `at_index/layout/title/claim/notes` 必填。`body_rect_in` 若给，必须是正数 `[left,top,width,height]` **inches**，非 PDF bbox。
- 当前 add_slide 要求选中的真实 layout 有可定位的 title 和 body/object placeholder；不满足时拒绝，不能在任意位置偷偷造一个标题。body-only starting-deck 的**局部编辑**受支持并已有端到端覆盖。
- 新页复制 layout placeholders 并清空提示文字，不复制非 placeholder 装饰。新增 slide XML、presentation rel/sldId 和 content type 都是真实 OOXML。
- `scientific=true` 要求 evidence；可见和 notes 中数字/单位在引用页逐项定位。`notes_scientific/notes_evidence` 不给时继承可见设置。

### 4.2 replace_text / replace_bullets

```json
{
  "op": "replace_bullets",
  "slide_index": 2,
  "target": {
    "shape_id": 3,
    "name": "<inventory exact shape name>",
    "expected_shape_hash": "<inventory original expected_shape_hash>"
  },
  "bullets": ["<source-bound text>"],
  "scientific": true,
  "evidence": [
    {
      "page": 2,
      "kind": "data",
      "section": "Results",
      "verbatim_quote": "<exact source sentence>"
    }
  ],
  "claim": "<optional updated page-gold claim>"
}
```

`replace_text` 将 `bullets` 换成非空 `text`。也可以把 `expected_shape_hash` 放在 operation 顶层。目标必须恰好匹配一个 shape；hash/text/bbox 不符、跨页、溢出、伪 quote/数字/单位都会拒绝。`replace_bullets` 1–8 段，不静默丢弃额外内容。

### 4.3 bind_evidence

与文本编辑相同定位，但不带 `text/bullets`，不会有可见 shape diff。它更新 page-gold 中 shape text hash 与 evidence linkage。非科学内容可显式 `"scientific": false, "evidence": []`，不得用 false 掩盖科学声明的来源缺口。

### 4.4 set_notes

```json
{
  "op": "set_notes",
  "slide_index": 2,
  "expected_slide_hash": "<inventory visible-slide hash>",
  "scientific": false,
  "evidence": [],
  "notes": {
    "transition": "<new speaker transition>",
    "emphasis": "<new presenter emphasis>",
    "supplemental_evidence": "<new speaker-only supplemental source guidance>"
  }
}
```

`notes` 也可用非空自由文本 string。对象形式三字段都必填。可见页文字整段复制到 notes 会拒绝。有科学 notes 时用 `scientific=true` 并提供真实 evidence。

### 4.5 insert_figure

```json
{
  "op": "insert_figure",
  "slide_index": 2,
  "expected_slide_hash": "<visible-slide hash before this operation>",
  "region": "source-figure",
  "pdf_bbox": [50, 115, 550, 405],
  "evidence": {
    "page": 2,
    "kind": "figure",
    "section": "Results",
    "figure": "Figure 1",
    "verbatim_quote": "<complete verbatim caption>",
    "source_bbox": [50, 115, 550, 405]
  },
  "source_text_min_pt": 8.5
}
```

对应 `allowed_regions`：

```json
[{"slide_index": 2, "name": "source-figure", "rect_in": [0.65, 3.0, 8.7, 4.1]}]
```

- 恰好一个非文本 evidence；`kind` 可用 `figure/table/equation/schematic/experimental_data/image/chart`，对应 `figure/table/section` 身份字段。
- `pdf_bbox == evidence.source_bbox`；先验证真实页、identity、完整 quote/caption、非空裁剪，再生成 300-DPI PNG。
- region 是当前 slide_index 下**唯一**白名单自由矩形；与已有非空 text/picture shape 相交会拒绝。
- 源 caption 完整不等于可读。runtime 用 Poppler word-glyph 高度和实际显示宽度估计缩小后的文字；太小会拒绝。此估计明确写入 gold，不伪称原始 PDF font size。
- 同一次 set_notes 后继续使用同一 expected_slide_hash 是合法的，因为该 hash 只保护 visible shapes；任何可见 insert/edit 后，应重新 inspection 获取新前置。

### 4.6 delete_slide / move_slide

```json
{"op": "delete_slide", "slide_index": 2, "expected_slide_hash": "<original>"}
{"op": "move_slide", "from_index": 3, "to_index": 1, "expected_slide_hash": "<original page 3>"}
```

必须显式指定目标和页序。不会自动删除“看起来多余”的页，也不会 purge non-target。删除后 add_slide 分配未占用 part 名，不能覆盖余下滑页；既有页稳定 slide ID 不变。

### 4.7 restore as new revision

```json
{
  "id": "v004",
  "parent": "v003",
  "reason": "Restore reviewed v001 as a new immutable revision",
  "case_id": "<same case>",
  "base_deck": "<output/presentation.pptx>",
  "base_deck_sha256": "<current v003 presentation hash>",
  "source_pdf": "<same source PDF>",
  "source_pdf_sha256": "<same source hash>",
  "restore_version": "v001",
  "operations": []
}
```

不能将 restore 与其他 editing operations 组合。新 `v004.pptx` 与目标旧 snapshot 字节相同，v001–v003 及其 metadata/hash chain 不改。最终 slide count 仍受官方约束，restore core semantics 和 snapshot identity 独立审计。

## 5. 输出及动态 contract

每次 revision 主要输出：

- `presentation.pptx`：当前 editable deck；与 history tip hash 一致。
- `revision.json`、`revision-spec.json`、`slide-diff.json`、`page-gold.json`、`evidence-map.json`。
- `versions/vNNN.pptx/.revision.json/.spec.json/.diff.json/.gold.json` 与 `history.json`。
- `assets/vNNN-op-XX-source.png`：真实 clip 及可复验 hash。
- `rendered/presentation.pdf`、`rendered/slide-NNN.png`、实际 LibreOffice stdout/stderr logs。
- `verification.json`、`render-result.json`、`render-info.json`、`result.json`。

`result.json` 字段由 case 动态 `output_contract` 最终绑定。`harbor_case.py finalize` 对 unresolved 字段写 null、降级 partial，并列出全部 artifact bytes/hash；不存在或验证不通过时不宣称完整成功。

## 6. v2 快速入口：pages.json

默认 Agent 流程不再手工编写 `plan-v001.json`，而是运行 `prepare_case.py` 后仅编辑 `/app/work/pages.json`，再由 `build_pages.py` 自动生成 plan/spec/revision/verification。低层接口仍完整保留用于复杂修复。

`pages.json` 顶层字段：

| 字段 | 含义 |
|---|---|
| `source_pdf` / `starting_deck` / `target_template` | 实际输入路径；目标零页模板或含示例页模板均可，builder 会把模板 master/layout/theme 作为包基底 |
| `official` | `audience`、`language`、`time_minutes`、`target_slide_count`；最终页数必须严格相等 |
| `font_policy` / `format_policy` | 同低层 revision spec；默认标题 30pt、正文 20pt、图注 18pt，禁止 auto-shrink |
| `pages` | 顺序页面数组，长度 = `official.target_slide_count` |

页面对象字段：

| 字段 | 含义 |
|---|---|
| `id` | 稳定页 ID（如 p01） |
| `title` / `claim` / `bullets` / `notes` | 可编辑标题、中心主张、要点数组（1–8 行；允许为空）、独立讲稿 |
| `scientific` | 仅当该页所有展示/讲稿数字与事实主张被证据覆盖时为 true；否则 false 并保留明确不确定性 |
| `evidence` | `[{"page":N,"kind":"text","verbatim_quote":"实际原文连续片段"}]`；数字/单位必须出现在引用页中 |
| `layout` | 目标模板真实布局名称或 index/selector |
| `from_source_slide` / `merged_source_slides` | 旧稿迁移时直接对应旧页 / 显式合并到该页的其它旧页；构建生成不可变 adaptation ledger |
| `images` | `[{"image_path":..., "rect_in":[l,t,w,h], "source_aspect_ratio":..., "source":{...}}]`；图片字节原样复制并 contain-fit |
| `charts` | `[{"source_deck":..., "source_slide_index":N, "source_shape_id":ID, "rect_in":[...], "source":{...}}]`；复制真实 chart graphicFrame、chart XML 与嵌入工作簿 part |

`build_pages.py --pages ... --work ... --out ... --case ... --task ... [--replace]` 会：

1. 校验实际 source/target/starting 文件、官方页数与页面数组长度；
2. 生成 `work/runs/<id>/plan*.json` 并调用 `prepare_spec.py` → `revise_deck.py`；若目标模板含示例页，先用标记为 `intermediate_template_clearing` 的单个 `delete_slide` 修订显式清空，再加最终 batch `add_slide`；
3. 调用 `verify_revision.py` fresh 渲染与独立校验；
4. 物化 speaker notes / outline / page report / change log / derived support reports 并运行 `harbor_case.py finalize`；
5. `--replace` 把旧输出目录移动到 `work/iterations/`，失败时恢复旧输出。

派生支持报告包括：`timing.json`（官方时长平均分配的规划值，不是实测演讲时间）、`claim-evidence.json`、`citation-audit.json`、`preservation.json`、`geometry-report.json`、`chart-assets.json`、`run-log.json`、`comparison.json`、`source-index.json`。这些文件从实际 revision/visual/format/page-gold 证据生成，供动态 contract 字段绑定；不存在/失败不会被写成完整成功。
