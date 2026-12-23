# ITEIAnnual 2026 年应急版技术规格说明书（TECH_SPEC）

## 1. 单一数据流架构

```text
[1..12 份 2026 月报 .xlsx] + [首屏手填 姓名 / 可选部门]
        │
        ▼ (1. src/core/ingest.ts — 纯原文切片、哈希去重、C3:C10 整数 CentiDays)
  IngestionBundle (RawWorkItem + SourceSpanIndex，记录 sourceFile/rowNumber/cColCellRef/rawAValue)
        │
        ▼ (2. src/core/entityPartition.ts — 1:1 原子分区 + 可选手动合并 + 普通撤销栈)
  EntityPartitionState (零自动合并、零同名归集、零残片丢弃、零二次合并)
        │
        ▼ (3. src/core/reconcile.ts + src/state/workbenchHelpers.ts)
  CanonicalAnnualLedger (总工时 === Σ C3:C10 === Σ 八栏原始工时)
        │
        ▼ (4. src/core/synthesize.ts — 逐字输出、精确合并标点、记录 [bodyStart, bodyEnd))
  FinalizedDocument (非执行章节默认 ''，禁用自动改写与 lintFixesApplied = [])
        │
        ├──► src/ui/advanced/WordFinalizeSplitView.tsx + MonthlyXlsxSliceModal (只读 A4 + 模态溯源)
        ├──► src/exporters/docxExporter.ts (独立 Word 导出，32×10 / 8666 dxa / <w:br/> / 无作者兜底)
        ├──► src/core/slideDeckModel.ts + src/exporters/pptxExporter.ts (2 列表格、完整续页、省略空页)
        └──► src/exporters/zipExporter.ts (原子 2 文件 ZIP，任一失败拒绝不出残包)
```

## 2. 关键实现与契约变更

| 模块 | 核心规格 |
| --- | --- |
| `src/state/useAnnualSession.ts` / `tabExclusivity.ts` | 纯内存会话；每 `accountScope` 单标签独占锁（`pagehide`/卸载释放，`beforeunload` 仅作原生离开提醒）；`runSerialOp` 串行互斥与代际隔离，阻止并发覆盖与过期下载。 |
| `src/core/ingest.ts` / `workdays.ts` | 考评周期结束年优先，跨年文件拦截，未知月份由用户指定；跨队列 SHA-256 文件去重；仅按明确编号拆分 `B3:B10` 并保留内部 `\n`；仅剥离无歧义末尾工时标记；`C3:C10` 独立以整数 `CentiDays` 累加。 |
| `src/core/entityPartition.ts` / `ProjectReconcileMatrixView.tsx` | `createAtomicEntityPartition` 默认 1:1 展示；`stripExactMergeTitlePrefix` 仅第 0 字符精确匹配 `${title}：` / `${title}:`；`manualMergeEntities` 禁二次合并、按 `(month, rowNumber, itemIndex, spanId)` 排序且不转移工时。 |
| `src/core/pipeline.ts` / `synthesize.ts` | `runAnnualSynthesisPipeline` 统一采用原子分区且不调用 `disambiguateProjects` 或 `parsePriorAnnualDocx` 注入正文；`ClauseProvenance` 记录 `[bodyStart, bodyEnd)`，保障重复文本各自独立溯源。 |
| `src/ui/advanced/WordFinalizeSplitView.tsx` / `MonthlyXlsxSliceInspector.tsx` | 移除 `<textarea>`、封面编辑框、脏草稿拦截与常驻右栏；按 `titlePrefix` + `[bodyStart, bodyEnd)` 切片渲染，`textContent === renderedFullText`；点击或 `Enter`/`Space` 打开 `role="dialog"` 只读溯源弹窗，`Escape`/关闭按钮后焦点归还触发按钮。 |
| `src/exporters/docxExporter.ts` | 严格复刻 `11906×16838 dxa`、27 段封面、32×10（`8666 dxa`）网格、仿宋 `w:sz="28"` `#000000`、`w:firstLineChars="200"`；`\n` 输出 `<w:br/>`；空标志性成果不加前缀；0 天栏目省略 `（0天）` 但保留跨栏合并正文；`exportFinalizedDocx` 作者元数据默认 `''`（`exportAnnualDocx` 默认 `''` 并保留显式传入值）。 |
| `src/core/slideDeckModel.ts` / `SlideDeckCanvas.tsx` / `slideDeck.css` | `PptDensityOption` 收敛为 `'comprehensive'`；移除 `selectBriefingClauses` 与左下亮点框；表格改为 2 列 `[1.0, 11.28]`（`12.28 in`，表头 `['序号', '工作内容']`，底边 `<= 4.32 in`）；新增离散宽度类 `.p-w-1128`（`84.6cqw` / `84.6%`，零内联样式）；省略空 `overview:flagship`、0 记录栏目及空白 `summary` 页（含 `末` 目录项）。 |
| `src/exporters/pptxExporter.ts` / `zipExporter.ts` / `src/App.tsx` | PPTX 作者元数据默认 `''`；ZIP 以 `Promise.all` 原子打包恰好 2 个文件；`App.tsx` 仅在 `step === 'ppt'` 且 `try/catch` 内懒编译 `slideDeck`，独立 Word 下载永不调用 `buildSlideDeckFromDocument`。 |

## 3. 安全与部署兼容
- 保留 `/api/annual/*` 鉴权与 `ITEINav` 子路径（`base: '/annual/'`）构建；无客户端 API 密钥。
- 遵循 `public/_headers` 严苛 CSP：`style-src 'self'`，零内联 `style=`，零外部 CDN，零 `cqh`。
