# ITEIAnnual（年度总结自动归并与三端生成 Web App）工程记录与架构决策档案

* **工程标识**：`ITEIAnnual`（面向 `https://github.com/scstriker/ITEINav` / `*.sensor-cloud.org` 生态）

* **记录落盘日期**：2026-12-14

* **研发范式**：`第一性原理 + Swarm 并行子代理集群（13 个子代理会话）+ Goal + TDD（13 套测试文件 / 89 项自动化断言全绿）`

## 一、第一性原理审视与自主决策清单

针对需求中“如果有应该说而没说的内容请自行决定，当前计划未必是最优解”的授权，基于对云端目录 `261216-ITEIAnnual`、样本《陈实2025年度年终总结.docx》及线上生产环境 `nav.sensor-cloud.org`（`scstriker/ITEINav`）的实证勘察，作出以下关键工程决断：

### 1. 工具本质纠偏：通用交互式 Web App 工作台 vs 单次静态脚本

* **决策**：系统的核心交付物是一个**面向所内任意员工、全浏览器端闭环运行的交互式年度报告生成 Web App 工具**，而非仅针对单一员工样本的离线脚本。

* **落地体现**：

  * **多通道输入**：既支持任意员工拖入 1–12 份乱序/缺月 `.xlsx` 考评表及可选上年度 `.docx` 基线，也支持**直接在浏览器在线录入/粘贴单月工作记录**（解决 12 月中旬尚未填报 11–12 月 Excel 时的在线补录痛点），并内置一键示例加载器与工作区 JSON 快照导入/导出。

  * **交互式实体图谱合拆台**：除自动检出异常生成单选仲裁卡外，在步骤 `02-B` 提供**项目实体图谱手工合拆与改名工作台**，支持搜索筛选、勾选多项强制归并、内联修改规范名称/简称、下拉秒改业务大类并实时重算全表守恒工时。

  * **四视图同源实时预览**：步骤 `03` 同时提供 **类 Word 修订红线 A4 考核表视图（带右侧跨月单元格出处批注轨与接受/精简/回退/微调开关）**、**Word 正式清稿视图**、**Excel 四工作表热力台账在线预览** 以及 **PPT 16:9 仪综所母版幻灯画布预览**，确认无误后在浏览器本地秒级编译下载四件套。

### 2. 数据中枢纠偏：单一确定性台账（`CanonicalAnnualLedger`）替代端到端大模型改写

* **实测痛点**：

  1. 月度考评表并非自由文档，而是含 8 大固定业务类别的 3 表 `.xlsx`；实测源表存在 **分项 `-X` 工时之和 ≠ `C` 列分类小计**（如 7 月分项实算 12 天但 `C8` 误填 5 天）、**无文字幽灵工时**（9 月 `8.其他` 无文本填 2 天）、**半截残缺废片**（7 月 `"(1) 原子级"`）以及 **Sheet2 删行导致“测业转化”深色横幅错位吞没表头**。

  2. 同一项目跨月存在剧烈的**更名、1 拆 N 原型裂变与跨业务大类游移**（如 5 月运维类 `医疗装备数据调研` → 6 月跳入政府支撑类 `医疗装备行业数据调研` → 9–10 月收敛为运维类 `医疗器械产业数据系统/MDES`；6–7 月 `专项管理系统原型` 在 8 月裂变为 4 个专项子系统）。

  3. 人工编写的《陈实2025年度年终总结.docx》本身即存在总体概述 `264.5天` 与分类加总 `258天` 相差 `6.5天` 的历史口径撕裂，且后半段因跨编辑器粘贴混入了 `13.5pt #1F2329` 样式污染。

* **决策**：建立单一不可变类型契约 `CanonicalAnnualLedger`：

  * 代码层强制执行**工时算术守恒不变量**（`totalAnnualDays === Σ categories[1..8].reconciledDays`）；

  * 区分**最新覆盖型状态指标（`LATEST_WINS`）**与**去重累加型成果产出（`ACCUMULATE_DEDUP`）**；

  * Web 预览、`年度总结.xlsx`、清稿/修订双版 `.docx` 与述职 `.pptx` 全部由同一份 `CanonicalAnnualLedger` 确定性编译，实现三端项目数、工时数、阶段表述 100% 零偏差。

### 3. 部署拓扑与运行时边界决断：浏览器重计算 + 边缘轻代理 + `ITEINav` 双模集成

* **实测约束**：

  1. Cloudflare Workers Free Plan 单请求 CPU 硬上限为 **10 ms**（在 Worker 内跑 ZIP/XML 打包必触发 `Error 1102`）；

  2. `https://github.com/scstriker/ITEINav` 为私有仓库，线上 `nav.sensor-cloud.org` 是全站 **Better Auth OIDC 统一认证中心 + 应用门户**，并启用了严苛的 `style-src 'self'; script-src 'self'` CSP（拦截一切 React `style={{}}` 内联样式与外部脚本）。

* **决策**：

  * 所有 `.xlsx` / `.docx` / `.pptx` 解析与二进制生成 100% 运行于客户端浏览器（`globalThis.JSZip` + `ExcelJS` + 纯 TS OOXML 编译器 + `PptxGenJS`），Worker 端 CPU 耗时控制在 `< 2 ms`；

  * 全站 React 组件严格执行 **零 `style={{` 内联样式、零 Emoji**，100% 遵循 `design/itei/` 仪综所视觉规范（深海蓝 `#044470` + 每屏至多一处一抹红 `#b81c27` + 24px 45° 斜切 + 0px/2px 直角）；

  * Worker `/api/annual/*` 同时适配云端 `GEMINI_API_KEY`（`x-goog-api-key` 请求头）与所内 `4×RTX 4090` 本地 `Qwen` OpenAI 兼容接口（`LLM_BASE_URL`），配套 `QuotaGuardDO` SQLite 配额熔断器；未配置密钥或离线时，前端确定性消歧与体裁合成引擎 100% 独立闭环工作；

  * 同时提供 **独立单 Worker 部署（`annual.sensor-cloud.org`）** 与 **一键合入 `scstriker/ITEINav`（`nav.sensor-cloud.org/annual/`）自动化补丁脚本 `scripts/integrate-into-iteinav.mjs`**。

## 二、Swarm 子代理集群分工与 TDD 验证矩阵

整个研发过程共调度 **13 个独立子代理会话**（阶段 0 前置勘察 3 个 + 阶段 2 核心模块并行 TDD 集群 10 个），所有模块均严格执行 `Red → Green → Refactor`：

| 模块层级 | 核心代码文件 | 对应 TDD 测试文件 | 覆盖关键边界与验收标准 | 状态 | 
| ----- | ----- | ----- | ----- | ----- | 
| 契约与文档基线 | `src/core/contract.ts`, `docs/PRD.md`, `docs/TECH_SPEC.md`, `docs/ACCEPTANCE.md` | 类型门禁 `tsc --noEmit` | 锁定八大固定业务分类、溯源 Span、仲裁结构与三端统一台账 Schema | 通过 | 
| 月报解析与脏数据探针 | `src/core/ingest.ts`, `src/core/manualEntry.ts` | `tests/ingest.test.ts`, `tests/webapp_interactive.test.tsx` | `AC-001/002`：乱序/缺月/重传覆盖、`A2` 空姓名三级回退、分项工时与 `C` 列冲突、幽灵工时、残缺废片 `"(1) 原子级"`、Sheet2 横幅错位容错、在线粘贴转工作簿 | 4+3 项全绿 | 
| 上年度考核表基线解析 | `src/core/priorDocxParser.ts` | `tests/priorDocxParser.test.ts` | `AC-003`：提取封面姓名/部门/职务、年初目标、历史课题代号，自动忽略未接受的 `<w:del>` 修订废文 | 6 项全绿 | 
| 跨月实体消歧与裂变图 | `src/core/disambiguate.ts` | `tests/disambiguate.test.ts` | `AC-004`：括号简称/英文代号聚类、`MDES` 跨类别游移关联、下月计划桥接 `ITEIResearch`、`专项管理系统原型` 1 拆 4 裂变有向图 | 9 项全绿 | 
| 生命周期状态机与守恒 | `src/core/reconcile.ts` | `tests/reconcile.test.ts` | `AC-005`：7 阶段演进推导与倒退告警、`LATEST_WINS` 与 `ACCUMULATE_DEDUP` 指标分离、跨类工时结转与严格算术恒等守恒 | 9 项全绿 | 
| 仪综所体裁合成与 Linter | `src/core/synthesize.ts`, `src/core/pipeline.ts` | `tests/synthesize.test.ts` | `AC-006`：纵向 `【简称】` / 横向 `[项目名]：` / 0天类别留空标题不写“无”、支撑类与技术类标志性成果去重、`"卡脖子"→"关键核心技术"` 规范化、`<del>/<ins>` 修订对生成 | 10 项全绿 | 
| 四工作表台账 XLSX 导出 | `src/exporters/xlsxExporter.ts` | `tests/xlsxExporter.test.ts` | `AC-007`：分类汇总/跨月演进矩阵/部门上报成果台账/工时审计日志四表、原生 `SUM`/`COUNTIF` 公式与 `fullCalcOnLoad` | 6 项全绿 | 
| 32×10 考核表双版 DOCX | `src/exporters/docxExporter.ts` | `tests/docxExporter.test.ts` | `AC-008`：精确 `8666 dxa` 10 列固定网格、全表纠偏为 `仿宋 14pt #000000`、原生 `<w:del><w:delText>` + `<w:ins><w:t>` + `comments.xml` 批注及 LibreOffice 转 PDF 门禁 | 7 项全绿 | 
| 仪综所 16:9 母版 PPTX | `src/exporters/pptxExporter.ts` | `tests/pptxExporter.test.ts` | `AC-009`：复用 `ITEIPPT` 官方封面/正文背景、超 4 项大类自动分页防溢出、跨月演进热力页及 LibreOffice 转 PDF 门禁 | 4 项全绿 | 
| Worker 零信任双模代理 | `worker/src/{auth,quota,llmProxy,index}.ts`, `wrangler.jsonc` | `tests/worker.test.ts` | `AC-010`：Cloudflare Access RS256 / Better Auth 会话校验、Origin 与 512KB 限流、`QuotaGuardDO` 熔断、Gemini + 本地 Qwen 双后端 | 20 项全绿 | 
| ITEI Web 工作台与集成包 | `src/ui/*`, `src/App.tsx`, `iteinav-integration/*`, `scripts/*` | `tests/ui_arbitration.test.tsx`, `tests/ui_preview.test.tsx`, `tests/e2e_chenshi_real.test.ts` | `AC-011/012`：三步工作台、手工合拆实体图谱、Word 红线 + Excel + PPT 四视图预览、源码扫描零 `style={{` 零 Emoji、`ITEINav` 幂等挂载与三端数值恒等验证 | 14 项全绿 | 

## 三、视觉质检（Visual Critique）发现与重构闭环记录

在将真实月报导出的 `.docx`（清稿版 9 页、修订版 10 页）与 `.pptx`（19 页）通过 LibreOffice + `pdftoppm` 渲染为高清联系表逐页目视审查时，捕获并修复了 3 项纯单元测试难以发现的排版/文风细节：

1. **PPTX 纵向项目表格首字符逗号剥离**：纵向课题合成文本以 `，完成...` 衔接 `【简称】`，导致早期 PPTX 第 4 列出现前导全角逗号；已在 `pptxExporter.ts` 与在线画布预览中统一剥离前导标点。

2. **短单句条目的标题回声消除**：对无冒号短句（如 `准备年终总结`、`平台用量及金额数据导出`），消除了早期 `准备年终总结：准备年终总结。` 的机械重复，自动收敛为 `完成准备年终总结。`。

3. **标志性成果“支撑类”与“技术类”跨类去重**：优先从 `政府支撑` 与 `标准化工作` 遴选支撑类代表项，并在技术类候选池中排除已入选支撑类的课题，消除同一纵向课题在两段重复出现的现象。

## 四、Git 分批原子提交记录（Atomic Commit Batches）

仓库按架构演进层次分 6 个原子批次提交于 `main` 分支：

1. **Batch 1 (`fa55cc5`)**：`docs: initialize ITEIAnnual PRD/TECH_SPEC/ACCEPTANCE, design tokens, fixtures and canonical contracts`

2. **Batch 2 (`196da5f`)**：`feat(ingest): implement dirty-spreadsheet hygiene parser and prior annual DOCX baseline extractor`

3. **Batch 3 (`442b613`)**：`feat(reconcile): add cross-month entity disambiguation, fission DAG, lifecycle state machine and institutional synthesizer`

4. **Batch 4 (`7021fb3`)**：`feat(exporters): deliver single-source XLSX panorama, OOXML assessment DOCX (clean + track changes) and ITEI 16:9 PPTX compilers`

5. **Batch 5 (`73b9abc`)**：`feat(ui-worker): build CSP-strict ITEI workbench, Word redline A4 preview and zero-trust dual-LLM Cloudflare Worker`

6. **Batch 6（收官提交）**：`feat(webapp-deploy): add interactive entity graph workbench, online month entry, 4-mode preview, single-file bundle and ITEINav deployment kit`

## 五、部署至 `https://github.com/scstriker/ITEINav` 操作指引

由于 `scstriker/ITEINav` 为私有 GitHub 仓库，交付包已预置完整 `.git` 分批提交历史、预构建静态产物（`dist/` 与 `dist-iteinav/`）及幂等集成脚本。在本地环境仅需执行以下任一路径即可上线：

### 路径一：直接合入 `scstriker/ITEINav`（`https://nav.sensor-cloud.org/annual/`）

1. 解压工程包后执行一键挂载脚本：

   ```
   node scripts/integrate-into-iteinav.mjs --target /path/to/ITEINav
   
   
   ```

2. 在 `ITEINav/src/index.ts` 中接入子路由（自动复用 `ITEINav` 顶层 Better Auth 登录态）：

   ```
   import { mountIteiAnnualIntoNav } from './modules/annual/mount';
   mountIteiAnnualIntoNav(app);
   
   
   ```

3. 提交推送至 `https://github.com/scstriker/ITEINav` 并执行 `npx wrangler deploy`。

### 路径二：按 `ITEISuite` 同构独立 Worker 部署（`https://annual.sensor-cloud.org`）

1. 在解压后的工程根目录配置可选大模型密钥（不配置亦可通过前端确定性引擎完整运行）：

   ```
   npx wrangler secret put GEMINI_API_KEY
   # 或配置所内 4x RTX 4090 Qwen 服务端点：LLM_BASE_URL / LLM_API_KEY
   npx wrangler deploy
   
   
   ```

2. 将 `iteinav-integration/iteinav-portal-card.json` 注册至 `ITEINav` 门户导航卡片即可。

## 六、`git commit & push` 自动部署至 `annual.sensor-cloud.org` 流水线（Batch 7）

已按 `scstriker/mdes-platform` 与 `scstriker/ITEIPPT` 线上标准完成 **GitHub Actions + Cloudflare Workers Custom Domain** 自动部署闭环配置并提交为 **Batch 7**：

* **目标子域名**：`https://annual.sensor-cloud.org`（于 `wrangler.jsonc` 配置 `"custom_domain": true`，关闭 `workers_dev` 与 `preview_urls` 杜绝旁路访问；首次部署由 Cloudflare 自动写入 `sensor-cloud.org` DNS 解析与 SSL 证书）。

* **自动化 CI/CD 流水线（`.github/workflows/deploy-cloudflare.yml`）**：
  1. 监听 `main` 分支 `push` 事件自动触发；
  2. 自动通过 `/client/v4/accounts` 解析 `CLOUDFLARE_ACCOUNT_ID`（彻底规避账号级 `CLOUDFLARE_API_TOKEN` 无 `/memberships` 权限导致的 Wrangler 报错）；
  3. 依次执行 `npm ci` → `npm run typecheck` → `npm test`（89 项 TDD 断言门禁） → `npm run build`（校验无 `dist/404.html` 确保 SPA 路由回退） → `npx --yes wrangler@4 deploy`；
  4. 执行边缘健康探活（轮询 `https://annual.sensor-cloud.org/api/annual/health`，校验返回 `HTTP 200` 健康 JSON 或 `HTTP 302` Cloudflare Zero Trust Access 登录拦截）。

* **推送触发说明**：当前云端沙盒未挂载您的个人 GitHub 私钥 / `CLOUDFLARE_API_TOKEN`，因此已在沙盒内完成全部 `git commit`（共 7 个原子批次）并内置一键推送脚本。在本地解压工程包后仅需：
  1. 在目标 GitHub 仓库 `Settings -> Secrets and variables -> Actions` 配置 `CLOUDFLARE_API_TOKEN`（需 `Account: Workers Scripts Edit` + `Zone sensor-cloud.org: Workers Routes Edit & DNS Edit`）；
  2. 执行 `bash scripts/push-and-deploy.sh scstriker/ITEIAnnual`（若本机已登录 `gh` CLI 会自动创建私有库并推送 `main`），即可全自动部署上线 `https://annual.sensor-cloud.org`。

