# ITEIAnnual 技术规格说明书（TECH_SPEC）

## 1. 总体架构与状态流（Single Source of Truth）

```text
[1..12 月度 .xlsx] + [可选上年 .docx] + [用户补录元数据]
        │
        ▼ (1. 确定性解析与脏数据探针 src/core/ingest.ts & priorDocxParser.ts)
  IngestionBundle + PriorDocxBaseline + IngestionAnomaly[]
        │
        ▼ (2. 双层实体消歧 + 计划桥接 + 裂变 DAG src/core/disambiguate.ts + 可选 Worker LLM)
  DisambiguationResult (DisambiguatedCluster[] + ArbitrationItem[])
        │
        ▼ (3. 用户一键采纳/微调仲裁 + 生命周期状态机 + 工时守恒门禁 src/core/reconcile.ts)
  CanonicalAnnualLedger (totalAnnualDays === Σ category.reconciledDays)
        │
        ▼ (4. 仪综所体裁合成 + 公文 Linter + 语义修订红线对生成 src/core/synthesize.ts)
  SynthesizedAssessmentDoc (含 RevisionSegment[] 跨月溯源与 <del>/<ins> 语义对)
        │
        ├──► Web 端 A4 考核表仿真预览 + 右侧批注溯源栏 (src/ui/StepRevisionPreview.tsx)
        ├──► 年度总结.xlsx (src/exporters/xlsxExporter.ts — ExcelJS 4 表带公式)
        ├──► 年度总结_正式清稿.docx & _修订溯源版.docx (src/exporters/docxExporter.ts — OOXML 精确网格)
        └──► 年度总结.pptx (src/exporters/pptxExporter.ts — PptxGenJS + ITEIPPT 16:9 母版)
```

## 2. 核心边界情况（Edge Cases）工程对策矩阵

| 编号 | 边界场景（源自实测与第一性原理推演） | 确定性处理机制 |
| :--- | :--- | :--- |
| E-01 | `B` 列子项 `- X` 工时之和 ≠ `C` 列分类小计（如 7 月分项和 12 天 vs `C8=5` 天） | 检出 `HOURS_MISMATCH` 并生成仲裁项；若 `itemizedSum > cellDays` 默认推荐 `itemizedSum`（防止漏记），选定后重算分类及全年总工时 |
| E-02 | `B` 列无任何文字但 `C` 列 > 0（如 9 月 `8.其他` 填 2 天） | 检出 `PHANTOM_HOURS`；作为类别内 `nonProjectDaysAdjustment` 计入工时闭环（或按仲裁置零），不在正文中伪造虚假项目条目 |
| E-03 | 残缺半截废片文本（如 7 月 `B7` `"(1) 原子级"` 且 `C7=0`） | 词法完整性探针（字数 `<= 5` 且无动词/宾语闭合且工时为 0）标记 `TRUNCATED_FRAGMENT`，仲裁默认丢弃并记录于审计表 |
| E-04 | `A2` 姓名栏空白（如 1–4 月仅为 `"姓名："`） | 三级回退链：`A2` 正则提取 → Sheet1 名称（排除 `"Sheet1"`/`"模板"`） → 文件名正则 `-([\u4e00-\u9fa5]{2,4})-` |
| E-05 | Sheet2 删行导致“测业转化”横幅覆盖表头（8–10 月）或残留 2025 年旧日期 | 基于锚点关键词（`纵向项目` / `横向项目` / `转化`）动态扫描分区起止行，跳过表头关键字与空行，不依赖固定行号 |
| E-06 | 同一项目跨月更名且跨业务大类游移（如 `MDES` 5月运维 → 6月政府支撑 → 9月运维） | 跨类别全局聚类；以出现频次+最近月份加权选定 `primaryCategoryId`，生成 `CATEGORY_DRIFT` 仲裁项允许确认主归属类，并将各月工时统一归集至主类（或保留发生类，两种模式均保持总工时恒等） |
| E-07 | 单一原型在年中裂变为多个独立子系统（如 6–7 月 `专项管理系统原型` → 8 月 4 个系统） | 建立 `parentProjectId -> childProjectIds[]` 裂变边；6–7 月工时留在原型节点或按比例结转，子系统回溯引用原型起步月份，绝不将 6–7 月工时乘以 4 倍重复累加 |
| E-08 | 下月工作计划（`R13:R20`）误混入实际完成工作 | 严格标注 `section: 'plan'`；`plan` 仅用于跨月实体别名桥接与末尾月份“下一年工作方向”参考，严禁计入已完成事实或工时 |
| E-09 | 阶段倒退或指标非单调回落（如 8 月“完成验收”后 10 月又出现“需求调研”） | 状态机权值单调性检查触发 `PHASE_REGRESSION` 告警，提示核查是否为同名二期项目 |
| E-10 | 0 天空业务类别（如 `（2）纵向项目申报`、`（4）横向项目策划`） | `.docx` 中严格复刻《陈实2025》规范：保留加粗分类标题行 `（2）纵向项目申报`（不标注 `（0天）`、不写“无”），`.pptx` 自动跳过空类别不生成空白页 |
| E-11 | Word 原生修订 `<w:del>` 使用 `<w:t>` 导致 Word 拒绝修订损坏 | 严格生成 `<w:del w:id="..." w:author="..." w:date="..."><w:r>...<w:delText xml:space="preserve">...</w:delText></w:r></w:del>`，绝不在 `<w:del>` 内放置 `<w:t>`，且不硬编码红色/删除线 `w:rPr` |
| E-12 | 中文公文《考核表》在 WPS / macOS / Linux 下行高撑破或字体回退为等线 | 四槽位显式声明 `<w:rFonts w:hint="eastAsia" w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="Times New Roman"/>`，段落附加 `<w:snapToGrid w:val="0"/>` |

## 3. `.docx` 字节级物理规格（对齐《陈实2025年度年终总结.docx》并纠偏）

- **页面版心**：A4 纵向（`w:pgSz w="11906" h="16838"` dxa），上下边距 `1440` dxa（`2.54 cm`），左右边距 `1797` dxa（`3.17 cm`）。
- **封面区（27 个自然段，无硬分页符，与原表结构一致）**：
  - `仪综所{YEAR}年度`（居中，仿宋 `20pt / w:sz="40"`）+ `考核表`（居中，仿宋 `28pt / w:sz="56"`）
  - 9 个 `16pt` 空段 + `姓    名：` / `部    门：` / `技术职务：`（仿宋 `16pt / w:sz="32"`，`firstLine="1920"` dxa，双字字段名夹 4 个半角空格对齐四字字段名）+ 12 个固定行距 `320` dxa 空段。
- **主考核表（`32 行 × 10 网格列`）**：
  - `w:tblGrid` 列宽严格锁定为 `[824, 534, 1114, 1236, 775, 357, 1366, 231, 997, 1232]` dxa（总宽 `8666` dxa，`w:tblLayout w:type="fixed"`），内外边框 `single`, `sz="4"` (`0.5pt`)。
  - 完整保留 `TR 00`–`TR 31` 所有纵向合并区（`TR 02–06` 年初目标、`TR 08–15` 述职报告、`TR 20–31` 二、考核结果加权评分矩阵与优秀/合格档次栏）。
  - **样式污染纠偏**：将原文件 `TR 08 p20` 之后误粘入的 `13.5pt #1F2329` 与 `Calibri` 全部纠偏为全表统一的 **`仿宋 14pt（w:sz="28"）纯黑 #000000`**。

## 4. `ITEINav` 接入与部署双模规格

1. **模式一（独立单 Worker：`annual.sensor-cloud.org`）**：`wrangler.jsonc` 开启 `workers_dev: false`, `preview_urls: false`，前端静态资源由 Workers Static Assets 托管，`/api/annual/*` 由 Worker 路由优先拦截（验证 Cloudflare Access RS256 JWT 或 `ITEINav` OIDC/Session），在 `ITEINav` 门户添加应用卡片。
2. **模式二（直装合入 `scstriker/ITEINav`：`nav.sensor-cloud.org/annual`）**：执行 `npm run build:iteinav` 生成 `base: '/annual/'` 无内联样式静态包，通过 `scripts/integrate-into-iteinav.mjs` 自动将静态资源拷入 `ITEINav/public/annual/`、挂载 `/api/annual/*` Hono 子路由并在 `ITEINav` 门户主页注入应用入口卡片。
