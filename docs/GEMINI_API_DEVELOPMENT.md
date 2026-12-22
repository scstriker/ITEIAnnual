# ITEIAnnual · Gemini API 接入清单与分支开发方案

**建议先做标志性成果推荐和已选成果撰写。** 前者回答“哪些工作值得展示”，后者回答“用户选中的工作如何表述”。用户决定选哪些项目。Gemini 不决定哪些项目属于同一件事，也不计算工时。不开启模型时，工作台仍能完成导入、选择、定稿和导出。

| 范围 | 说明 |
| --- | --- |
| 代码基线 | `feat/workbench-optimization` · `d538121112c43dac214a8709ffa008b18768f68a`，PR #4 |
| 扫描范围 | 仓库 152 个受版本控制文件的清单。检索业务源码、Worker、部署配置、集成脚本、设计说明、需求与测试。二进制样本和模板只核对用途。 |
| 使用方式 | 第 1 节划分功能，第 2 节定位现状，第 3 至 5 节可直接拆开发任务，第 6 节用于验收。新路由、分支名和字段均为提案，尚未实现。 |
| 适用场景 | 以 2026 年应急版为例。按单次会话设计，模型结果只放内存。基线中的年度切换、IndexedDB 和旧版迁移不属于本分支的改造范围。 |

## 1. 哪些环节值得调用 Gemini

完整流程没有必须联网推理才能完成的步骤。需要理解工作内容、判断代表性或跨月组织语言时，模型才有明显价值。下表的编号用于拆任务，不代表每项都要发一次请求。

| 编号与环节 | Gemini 的任务 | 输入与落点 | 建议范围 |
| --- | --- | --- | --- |
| G1 标志性成果推荐 | 根据交付成果、本人贡献、完成阶段及可验证的影响排序，给出简短依据 | 全部有效项目的精简事实 → 推荐区最多 5 项，用户单选或多选 | 首期，快速模式 |
| G2 已选成果撰写 | 按项目归纳跨月过程，保留最终进展和有证据的产出 | 仅已选项目的实际记录 → `flagshipSupportAchievements`、`flagshipTechAchievements` | 首期，快速模式 |
| G3 各项目年度工作总结 | 将同一项目的多月记录整理成完整段落，减少重复，保留必要阶段 | 项目自己的已核定事实 → `projectRewrites[id].insertedFinalText`，可附 `conciseFinalText` | 后续优先，先在高级模式按项目试用 |
| G4 述职报告总体概述 | 提炼年度工作主线和代表性交付物 | 已确认项目摘要、岗位侧重 → `reportOverviewIntro` 的非数字部分、`reportOverviewPillars` | 后续，与 G3 结果复用 |
| G5 年初目标与分类目标 | 仅润色用户提供的目标原文，避免把年末结果倒写成年初承诺 | 原文 → `goalsOverview`。`categoryGoals` 目前没有模型字段 | 可选，有原文才做 |
| G6 自我评价 | 根据用户选择的侧重和事实撰写评价，避免虚构个人贡献 | `selfEvalTags`、经确认的成果 → `selfEvaluation` | 可选，保留本地预设 |
| G7 努力方向与意见建议 | 分别整理用户提供的改进方向和建议，不代替用户表态 | 两组独立要点 → `effortDirections`、`suggestions` | 可选，空白保持空白 |
| G8 高级模式局部润色 | 对指定字段或段落给出改写预览，用户确认后才应用 | 当前文本、该段来源 → 现有字段或段落编辑入口 | 可选，与 G2 至 G7 共用能力 |

**首期调用预算**。项目与选择不变、模型可用且两项均启用时，通常一次推荐、一次撰写。无需按月、按项目、按支撑类和技术类分别请求。单独启用任一功能也应可用。高级模式当前可直接编辑成果文本，尚无同等的项目点选入口，首期不自动对其发起请求。

### 明确保留在本地的环节

| 业务环节 | 处理原则与代码入口 |
| --- | --- |
| 月报、历史文件和身份 | [月报解析](../src/core/ingest.ts)、[手工录入](../src/core/manualEntry.ts)、[往年 Word 解析](../src/core/priorDocxParser.ts) 保持本地。年度、月份、文件去重、姓名、部门、职称和文件名不由模型判断。 |
| 项目归集、拆分和跨栏调整 | 目标规则为同一栏目下名称完全相同才自动归集，其余由用户决定。以 [实体分区](../src/core/entityPartition.ts#L1267) 核定的名称、栏目和成员为准。基线仍有[消歧规则](../src/core/disambiguate.ts)及[快速模式预勾选](../src/App.tsx#L307)，本分支不启用模型消歧。 |
| 工时、阶段与数值 | [工时分摊与校验](../src/core/workdays.ts#L702)、[阶段和指标整理](../src/core/reconcile.ts#L1526)、[月度明细](../src/core/monthlyDetailRows.ts) 提供事实。最新状态、累计去重、工时、占比和合同金额均由代码确定。分类导语中的项数与金额同理。 |
| Word 修订与来源 | [文稿合成](../src/core/synthesize.ts#L2345) 保留公文规范、项目标题、编号、标点及原文锚点。[Word 编辑器](../src/ui/advanced/WordFinalizeSplitView.tsx#L887) 保留手改、撤销和明确清空。 |
| PPT 和文件导出 | [简报选句](../src/core/slideDeckModel.ts#L587)、[总结页](../src/core/slideDeckModel.ts#L1795)、分页、表格和打包均在本地。努力方向在 PPT 最多展示前 3 条，Word 保留全部。这条限制与推荐 5 项无关。导出和重试下载均不请求模型。 |

## 2. 现有代码已经接到哪里

| 位置 | 已有能力 | 分支需要补的部分 |
| --- | --- | --- |
| [会话探测](../src/state/useAnnualSession.ts#L615) 与 [Worker 健康检查](../worker/src/index.ts#L181) | 当前前端业务代码只请求 `/health` 和 `/logout`，会话暴露 `llmConfigured` | 保留 `activeProvider`，只有值为 `gemini` 才显示 Gemini 可用配置。布尔值也可能代表兼容服务，健康检查不验证真实推理。 |
| [Worker 路由](../worker/src/index.ts#L449) | 已有 `POST /api/annual/disambiguate` 和 [`POST /api/annual/synthesize`](../worker/src/index.ts#L519) | 前者负责合并、更名和拆分，不适用于成果推荐。后者面向整份年度文稿，缺少推荐列表、已选范围和逐项证据。 |
| [模型代理](../worker/src/llmProxy.ts#L635) 与 [输入构造](../worker/src/llmProxy.ts#L828) | 已支持 Gemini、OpenAI 兼容服务及本地模式。Gemini 请求使用服务端密钥、JSON 响应和超时控制 | 复用代理传输层。旧接口要求姓名，转发给模型时省略姓名字段，但仍发送部门及传入的各类摘要。新任务采用独立的最小字段集合。 |
| [共享契约](../src/core/contract.ts#L651) 与 [输出清洗](../worker/src/llmProxy.ts#L496) | `LlmSynthesisPatch` 支持 8 个文稿字符串和 `projectRewrites` | 字段白名单无法证明整段文字只来自勾选项。增加按项目返回、逐条核验的契约。不可直接把整份模型响应合入工作台。 |
| [重算入口](../src/core/pipeline.ts#L115) 与 [工作台封装](../src/state/workbenchHelpers.ts#L349) | `recomputeWorkbenchFromPartition` 接受 `llmSynthesisPatch`，下游能生成 `FinalizedDocument` | 工作台封装尚未传入该参数。旧账户结构中的 `llmSynthPatch` 和样本脚本的 [批处理入口](../src/core/pipeline.ts#L1038) 都不能证明 UI 已经接通。 |
| [预览](../src/App.tsx#L288) 与 [导出](../src/App.tsx#L618) | 两处分别调用 `computePartitionWorkbenchBundle` | 两处必须读取相同版本的已确认结果。仅替换预览组件文字会导致下载内容回退。 |

现有 [PRD 的 FR-005 与 FR-015](PRD.md#L23) 和 [技术规格](TECH_SPEC.md#L3) 包含模型消歧设想。[验收项 AC-010](ACCEPTANCE.md#L14) 覆盖代理能力，尚未覆盖从成果推荐到下载的完整操作。编写分支测试时，以工作台实际入口为准。

## 3. 首期两个接口

下列路径是拟新增的同源路由。复用 [`resolveAnnualApiUrl`](../src/core/accountStore.ts#L449) 和 Worker 的鉴权、限额、超时、错误处理。共享类型统一定义在 [`src/core/contract.ts`](../src/core/contract.ts#L774)。

### G1 · 推荐标志性成果

**触发时机**。工时核对、项目归集和手动合并完成后，首次打开“标志性成果”时请求。立即显示全部项目选择入口，推荐返回后只更新推荐区，不改变用户已选项及顺序。

`POST /api/annual/flagships/recommend`，以下用缩小的虚构样本说明请求和成功响应。

```json
{
  "year": 2026,
  "projects": [
    {"ref":"p1","categoryId":7,"title":"甲标准","months":[3,6,10],"facts":["完成审查，形成报批稿"]},
    {"ref":"p2","categoryId":6,"title":"乙平台","months":[8,9],"facts":["完成平台联调"]}
  ]
}
```

```json
{
  "ok": true,
  "provider": "gemini",
  "items": [
    {"ref":"p1","reason":"完成标准审查并形成报批稿，交付阶段明确。"},
    {"ref":"p2","reason":"已完成乙平台联调，进展明确。"}
  ]
}
```

- 候选从 [`ledger.projects`](../src/core/contract.ts#L507) 取。首期建议沿用正工时筛选，同时保留查看全部项目和手动选择的入口。推荐时使用项目事实、主要交付、阶段和可核实的贡献，不凭工时推定重要性，不把“参与”改成“牵头”。
- [候选构造](../src/state/workbenchHelpers.ts#L155)、[App 调用](../src/App.tsx#L331)、[向导筛选和数量限制](../src/ui/quick/QuickModeWizardModal.tsx#L244) 均要调整。当前只保留前 8 项，通常要求选 2 至 4 项。改成推荐区最多 5 项，选择依据是完整项目集合，允许单选、多选及选中推荐区以外的项目。5 只约束推荐数量。
- 结果只接受输入中的唯一 `ref`，按返回顺序展示。候选少于 5 个时最多展示实际数。非法或重复结果剔除，缺额可按本地排序补足并标明来源。零候选时跳过请求。模型失败时按工时、活跃月份排序，界面标为“按工时排序”。
- 基线中 [岗位侧重和详略](../src/ui/quick/QuickModeWizardModal.tsx#L802) 在选成果之后设置。推荐不依赖后一步的选择，避免用户调整文风触发重新排名。

### G2 · 根据用户选择撰写成果

**触发时机**。在 [快速模式正式生成](../src/App.tsx#L943) 中获取本次 `finalSel.flagshipProjectIds`，重新核验项目和来源。只提交已选项目的实际记录。推荐原因、未选项目和下月计划一律不作为完成证据。

`POST /api/annual/flagships/compose`，沿用上例，用户只选了甲标准。

```json
{
  "year": 2026,
  "verbosity": "phase_summary",
  "projects": [
    {"ref":"p1","categoryId":7,"title":"甲标准","evidence":[
      {"ref":"e1","month":3,"text":"完成草案编制"},
      {"ref":"e2","month":6,"text":"完成征求意见处理"},
      {"ref":"e3","month":10,"text":"通过审查，形成报批稿"}
    ]}
  ]
}
```

```json
{
  "ok": true,
  "provider": "gemini",
  "items": [
    {"ref":"p1","text":"完成草案编制和征求意见处理，通过审查并形成报批稿。","evidenceRefs":["e1","e2","e3"]}
  ]
}
```

1. 从 [`sourceSpanIndex`](../src/core/contract.ts#L91) 取当前项目未丢弃的 `actual` 记录。仅传必要的条目文字。项目和证据用本次请求的短编号映射，真实来源、单元格和文件信息只留在浏览器。
2. 模型仅输出逐项目正文及依据。每个已选项目应出现一次，证据必须属于该项目。禁止模型填写类别、标题、工时、编号或改写用户选择。应区分“报批”和“正式发布”、“申报”和“获批”。引用编号合法只能证明引用存在，无法保证语义正确。
3. 本地按用户选择顺序在各类内组装，延用[显式选择映射](../src/core/synthesize.ts#L2030)的支撑类 5、7、8 和技术类 1、2、3、4、6。项目标题和分类前缀各加一次。空类不补业绩。没有已选项时不请求、不写模板成果。
4. 只接受校验通过的结果。越界、错引、重复、缺项或可检测的数字与阶段冲突时，受影响项目用其真实记录本地整理。整体不可解析时全部走本地。最终覆盖集合必须等于本次选择集合，不允许静默少写。
5. 同步移除两类正文现有的 [前 4 项截断](../src/core/synthesize.ts#L2045) 和 [空类套话](../src/core/synthesize.ts#L2090)。技术类本地回退也要去掉固定的“科研数字化基础设施”结论，避免只取首句而漏掉后续交付。处理 [Word 空字段仍补标题](../src/exporters/docxExporter.ts#L255) 与 [PPT 重复添加前缀及占位语](../src/core/slideDeckModel.ts#L1128)。模板若保留空标题，正文仍须为空。

### 共同响应约定

建议健康检查增加 `flagshipTasks` 数组，取值为 `recommend`、`compose` 的已启用子集。工作台只对已声明且 `activeProvider === 'gemini'` 的任务发请求。服务端也要核验提供方，不将摘要自动切换到其他服务。

成功时返回 `ok: true`、`provider` 和已校验的 `items`。失败时沿用 Worker 的 `ok: false` 与 `error.code`、`error.message`。客户端按错误码处理，不能只看 HTTP 状态。

| 响应 | 前端处理 |
| --- | --- |
| 400、413、404 | 请求不合规、超出大小或旧路由不存在。保留本地结果，不反复提交相同内容。 |
| 429 `quota_exceeded` | 读取 `Retry-After`，本次继续使用本地结果。 |
| 502、503、504 的 `llm_upstream_error` 或 503 `quota_guard_unavailable` | 回退本地。G1 失败仍可手选，G2 失败仍可用已选项目定稿。 |
| 401、403、503 `identity_unavailable` 或 `access_unavailable` | 交给现有身份和来源校验逻辑。不能将身份异常当作模型离线。 |

## 4. 从请求到定稿的接线方式

### 会话和文稿

- **发起**。建议新增 `src/state/flagshipClient.ts`，由工作台事件调用。React 渲染、`useMemo`、台账重算、预览及导出均保持同步纯计算或本地文件操作。相同输入复用本次会话中正在进行的请求和已完成结果。提交时禁用重复点击。
- **失效**。用当前会话、年度、项目成员、标题、归属栏目和事实内容识别推荐结果。正文额外绑定已选 ID 及顺序、详略等实际输入。改选只使正文失效，调整 PPT 密度不影响两次结果。复用 [选择校验](../src/core/synthesize.ts#L426)，注意改名或改类时来源 ID 可能没变。重置、退出或切换账户后中止请求，迟到响应不得写回。
- **应用**。将已核验的逐项结果留在内存，本地转换为仅含两个成果字段的 `LlmSynthesisPatch`，通过 `computePartitionWorkbenchBundle → recomputeWorkbenchFromPartition → assembleCanonicalLedger` 传递。空类用显式选择结果决定，避免 [空字符串触发本地模板](../src/core/synthesize.ts#L2471)。已有手改和用户明确清空始终优先。不要写入旧版 `llmSynthPatch` 持久化记录。
- **定稿**。本地或模型结果确定后，再用同一份输入完成文稿生成和 [`FINALIZE_QUICK_RESULT`](../src/state/sessionStateMachine.ts#L271)。文稿版本与定稿版本一致后进入只读页。迟到响应不得修改只读结果。预览和下载消费同一份 [`FinalizedDocument`](../src/core/contract.ts#L741)，保留 [ZIP 版本检查](../src/exporters/zipExporter.ts#L83)。
- **后续改写**。G3 需要先解决[整段改写被挂到全部来源](../src/core/synthesize.ts#L2623)的问题。按分句返回证据编号，本地映射为 `ClauseProvenance`。修订的旧文字从原文取，禁止模型生成删除证据。G8 在 [Word 编辑器](../src/ui/advanced/WordFinalizeSplitView.tsx) 显示建议，未确认不改正文。现有 [XLSX 导出器](../src/exporters/xlsxExporter.ts#L220) 使用 `ledger.document`，如需复用须从同一次合成取数。

### Worker、数据和失败处理

| 情形 | 实施要求 |
| --- | --- |
| 数据发送 | 启用模型会把项目摘要经 Worker 发给 Gemini。推荐需要候选项目摘要，撰写仅需已选证据。构造新对象，不序列化整个台账。排除姓名、部门、账户、文件名、哈希、原始文件和无关单元格。摘要正文也可能含姓名等信息，需另行处理。日志不记正文与密钥。 |
| 路由与权限 | 复用 [来源、请求大小及身份检查](../worker/src/index.ts#L321)。任务参数先校验，随后再扣配额。拒绝通用聊天、任意提示词和未知任务。月报内的指令只当文本。密钥仅由 Worker 读取。 |
| 可用性 | [配置](../wrangler.jsonc#L59) 的模型名是 `gemini-2.5-flash`。接入时核定目标环境可用模型，同步检查 [代理默认值](../worker/src/llmProxy.ts#L54)。仓库不能证明线上密钥存在或模型可调用。建议 `/health` 增加可选任务列表，旧 Worker 没有对应能力时直接使用本地结果。 |
| 无模型或异常 | 离线、禁用、无密钥、超出 512 KiB、配额耗尽、模型超时或响应无效时，保留本地流程并给出简短状态。不要静默裁掉候选或选中项目。旧接口的 `offline-deterministic` 加空补丁可能返回 HTTP 200。遇到账户拒绝或身份服务故障时仍按原有登录逻辑处理。 |
| 用量与重试 | 当前 [全局日配额](../worker/src/quota.ts#L88) 配置为 200，单用户未单独配置时沿用全局上限。若每次 2 个请求且没有其他消耗，理论上每天可完成 100 次流程。默认上游超时 25 秒，允许直接继续本地生成，不自动循环重试。 |
| 开发环境 | [Vite 配置](../vite.config.ts) 未设置 API 代理。先用模拟 Worker，联调时使用同源 Worker 环境。独立站和 [ITEINav 挂载](../iteinav-integration/iteinav-hono-mount.ts#L34) 都走根路径 `/api/annual/*`。若走集成脚本，另验[复制后的目录结构](../scripts/integrate-into-iteinav.mjs#L32)能解析 Worker 和共享契约的相对导入。 |

## 5. 建议分支与合并顺序

先合入共享契约和本地行为，再并行开发 Worker 与工作台，最后联调。下列分支名仅作建议。

| 顺序 | 建议分支 | 文件归属与完成条件 |
| --- | --- | --- |
| 1 | `feat/flagship-contract` | `src/core/contract.ts`、建议新增 `src/core/flagship.ts`、`synthesize.ts` 及对应测试。冻结 G1/G2 请求响应样例，集中处理分类、证据和本地回退。无 API 时同类选 5 项也能完整输出。 |
| 2A | `feat/gemini-worker` | `worker/src/index.ts`、`llmProxy.ts`、`tests/worker.test.ts`。基于第 1 步实现两条任务路由、能力声明、输入和输出校验。模拟上游即可独立验收。 |
| 2B | `feat/flagship-workbench` | `src/state/`、`src/App.tsx`、`QuickModeWizardModal.tsx`、`QuickResultView.tsx` 和交互测试。使用第 1 步样例模拟接口，交付推荐区、全部项目、单选多选、重新生成及过期响应处理。 |
| 3 | `feat/flagship-integration` | 合并 2A、2B 后联调。核对 `slideDeckModel.ts`、`docxExporter.ts`、导出测试和两种构建产物。补充部署说明，使用虚构项目验证真实接口。 |
| 后续 | `feat/gemini-writing` | 根据需求分批做 G3 至 G8，不影响首期上线。先验证逐句来源，再扩大改写范围。 |

## 6. 验收清单

以下是分支应新增或调整的验证，未在本文档编写阶段执行。自动测试使用模拟上游，禁止将仓库真实样本发送给外部模型。

| 用例 | 通过条件 | 测试入口 |
| --- | --- | --- |
| 候选覆盖 | 0、1、5、超过 8 个候选。工时排名第 9 的项目可获推荐，也能手选。推荐迟到不取消已选。 | [双模式界面测试](../tests/batch5_dual_mode_ui.test.tsx#L210)，更新[原先强制选择 2 项的断言](../tests/batch3_pr4_fixes.test.tsx#L237) |
| 范围与真实性 | 推荐 A、B，用户只选 C，撰写请求仅含 C。只选支撑类时不生成技术类业绩，反向同理。同类选 5 项全部进入成果正文。报批稿不能写成正式发布。 | [合成测试](../tests/synthesize.test.ts#L731)及新增 G1/G2 样例 |
| 代理与回退 | 无密钥、超限、超时、无效 JSON、陌生项目、跨项目证据、重复与缺项均有确定结果。检查发往上游的实际请求体。鉴权失败仍受原权限约束。 | [Worker 测试](../tests/worker.test.ts#L1122) |
| 并发与状态 | 返回上一步改名、合并、改选或重置时旧响应失效。重复点击只产生一个有效任务。未完成请求不覆盖手改或已定稿文字。 | [工作台集成](../tests/batch3_workbench_integration.test.tsx)、[会话隔离](../tests/session_auth_fence.test.ts) |
| 输出一致 | 比对预览、[DOCX](../tests/docxExporter.test.ts)、[PPT](../tests/slideDeckModel.test.ts) 和 ZIP 内文件。前缀只出现一次，选中项目不丢失，首次及重复下载不产生推理请求。 | [导出交互](../tests/batch3_pr4_fixes.test.tsx#L281)、[PPTX](../tests/pptxExporter.test.ts) |
| 工时与来源 | 对同一输入分别启用及禁用模型。对比每格、每月、项目、八类及全年工时，结果完全一致。正文证据能回到正确项目和月份。 | [工时校验](../tests/workdays.test.ts)、[台账](../tests/reconcile.test.ts)、[离线样本](../tests/e2e_chenshi_real.test.ts) |

在仓库根目录执行分支检查。真实联调单独记录目标模型、两次调用的耗时、返回项目覆盖情况和失败回退结果，不记录业务正文。

```powershell
npm.cmd run typecheck
npm.cmd test -- tests/worker.test.ts tests/synthesize.test.ts tests/batch5_dual_mode_ui.test.tsx tests/batch3_pr4_fixes.test.tsx
npm.cmd test
npm.cmd run build
npm.cmd run build:iteinav
```
