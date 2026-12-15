# ITEIAnnual 验收标准（ACCEPTANCE）

| 验收编号 | 关联需求 | 可验证验收条件（Given / When / Then） | 绑定自动化测试文件 |
| :--- | :--- | :--- | :--- |
| **AC-001** | FR-001, FR-002 | 导入陈实 2026 年 1–10 月真实 `.xlsx`（乱序输入），准确解析 10 个月份、自动补全 1–4 月空白 `A2` 姓名为“陈实”、准确报告缺失月份 `[11, 12]`，且在 8–10 月 Sheet2 横幅错位下正常提取 `23球管可靠性` | `tests/ingest.test.ts` |
| **AC-002** | FR-003 | 准确检出陈实真实月报中的账实工时冲突（含 6 月 `B8` `5≠7`、7 月 `B8` `12≠5`、10 月 `B9` `2≠1`）、9 月 `B10` 幽灵工时（2 天无文本）及 7 月 `B7` 残缺废片 `"(1) 原子级"` | `tests/ingest.test.ts` |
| **AC-003** | FR-004 | 解析真实 `陈实2025年度年终总结.docx`，准确提取姓名 `陈实`、部门 `传感与仪器中心`、技术职务 `工程师`、年初目标及历史纵向课题简称（如 `22超声`）与 5 张内嵌媒体元数据 | `tests/priorDocxParser.test.ts` |
| **AC-004** | FR-005, FR-006 | 在陈实 1–10 月数据上，离线消歧引擎将 5–10 月跨类别的 `医疗装备数据调研 / 行业数据调研 / 注册数据调研 / 医疗器械产业数据系统/MDES` 聚类关联并检出类别游移；借助 3 月计划桥接 `ITEIResearch`；识别 `专项管理系统原型` 的中期裂变关系 | `tests/disambiguate.test.ts` |
| **AC-005** | FR-007, FR-008 | 应用推荐仲裁（或自定义仲裁）后，状态机输出单调或显式告警的阶段轨迹，且满足**严格算术守恒不变量**：`ledger.totalAnnualDays === Σ(categories[1..8].reconciledDays)` 误差为 `0` | `tests/reconcile.test.ts` |
| **AC-006** | FR-009 | 合成器生成的考核表文本严格区分纵向 `【简称】`、横向 `**[项目名]：**`、支撑/技术标志性成果，0 天类别保留空标题不写“无”，公文 Linter 自动将输入中的 `"卡脖子"` 替换为 `"关键核心技术"`，每条项目均生成含 `<del>`/`<ins>` 与跨月出处芯片的 `RevisionSegment` | `tests/synthesize.test.ts` |
| **AC-007** | FR-012 | `xlsxExporter` 导出的 `年度总结.xlsx` 可被 `ExcelJS` 重新无损解析，包含 4 张规定工作表、原生 `SUM` 公式、`fullCalcOnLoad=true`，且分类天数总和与 `ledger.totalAnnualDays` 完全一致 | `tests/xlsxExporter.test.ts` |
| **AC-008** | FR-013 | `docxExporter` 导出的清稿版与修订版 `.docx` 均为合法 OOXML 压缩包：包含 32 行 × 10 列（列宽和 `8666 dxa`）主考核表，全表正文统一为 `仿宋` `w:sz="28"` `#000000`（无 `13.5pt` 或 `#1F2329`）；修订版含合法的 `<w:del><w:delText>`、`<w:ins><w:t>` 及 `word/comments.xml`，且能通过 `libreoffice --headless --convert-to pdf` 零错误转出 PDF | `tests/docxExporter.test.ts`, `tests/e2e_chenshi_real.test.ts` |
| **AC-009** | FR-014 | `pptxExporter` 导出的 `年度总结.pptx` 为合法 16:9 OOXML 演示文稿，内嵌仪综所封面与正文母版背景，页数覆盖封面/总览/标志性成果/各非空业务类/演进矩阵/自评规划/封底，空业务类不产生空白幻灯片，且能通过 LibreOffice 零错误转出 PDF | `tests/pptxExporter.test.ts`, `tests/e2e_chenshi_real.test.ts` |
| **AC-010** | FR-015, NFR-004 | Worker `/api/annual/*` 路由拒绝超限/非法 Origin 请求，不在响应中泄露密钥，支持 Gemini 与 OpenAI 兼容（本地 Qwen）双适配器及配额熔断保护 | `tests/worker.test.ts` |
| **AC-011** | FR-010, FR-011, NFR-002, NFR-003 | 前端工作台渲染三步导航（`01` / `02` / `03`）、一键采纳仲裁、A4 考核表红线预览与右侧批注溯源轨切换控制；源码扫描确认 `.tsx` 组件中零 `style={{` 内联样式、零 Emoji | `tests/ui_arbitration.test.tsx`, `tests/ui_preview.test.tsx` |
| **AC-012** | FR-016 | `npm run build` 与 `npm run build:iteinav` 均零警告编译通过，`iteinav-integration` 补丁脚本可在模拟 `ITEINav` 目录结构上幂等完成挂载集成 | `tests/e2e_chenshi_real.test.ts` |
